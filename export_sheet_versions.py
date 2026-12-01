#!/usr/bin/env python3
"""
export_sheet_versions.py — выгружает все версии (ревизии) одного листа Google Таблицы в отдельные CSV-файлы.

Установка:
    pip install -q google-api-python-client google-auth requests openpyxl

Запуск:
    python3 export_sheet_versions.py SPREADSHEET_ID "Имя листа" --creds service_account.json --out versions

Возобновление после обрыва:
    - ревизии, для которых CSV уже лежит в --out, пропускаются без запроса к API
      (распознаётся по revision_id в имени файла);
    - временные ошибки (сеть, 429, 5xx) повторяются с экспоненциальной задержкой;
    - запись атомарная: сначала пишется файл *.part, затем он переименовывается,
      поэтому неполных CSV не остаётся.

Требования:
    - в GCP-проекте включён Google Drive API;
    - сервисный аккаунт имеет доступ на чтение к таблице (добавлен как читатель).
"""
import argparse
import csv
import io
import os
import re
import time
import zipfile

from google.auth.transport.requests import AuthorizedSession
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from openpyxl import load_workbook
import requests

SCOPES = ["https://www.googleapis.com/auth/drive.readonly"]
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

MAX_ATTEMPTS = 5                 # всего попыток на один запрос
BACKOFF_BASE = 1.0               # задержка перед повтором: 1, 2, 4, 8 секунд
RETRY_STATUSES = {429, 500, 502, 503, 504}
PART_SUFFIX = ".part"            # временный файл до успешной записи
PAUSE_BETWEEN_DOWNLOADS = 0.2    # бережём квоту API


def sanitize(text):
    """Делает строку безопасной для имени файла."""
    return re.sub(r'[\\/:*?"<>|\s]+', "_", text)


def list_revisions(drive, file_id):
    """Все ревизии файла, от старых к новым."""
    revisions, page_token = [], None
    while True:
        resp = drive.revisions().list(
            fileId=file_id,
            pageSize=1000,
            pageToken=page_token,
            fields="nextPageToken, revisions(id, modifiedTime)",
        ).execute()
        revisions.extend(resp.get("revisions", []))
        page_token = resp.get("nextPageToken")
        if not page_token:
            return revisions


def get_xlsx_url(drive, file_id, revision_id):
    """Ссылка на экспорт всей таблицы в состоянии заданной ревизии (xlsx)."""
    rev = drive.revisions().get(
        fileId=file_id, revisionId=revision_id, fields="exportLinks"
    ).execute()
    return rev.get("exportLinks", {}).get(XLSX_MIME)


def download_xlsx(session, url):
    """Скачивает xlsx-экспорт и возвращает его содержимое в байтах."""
    resp = session.get(url, timeout=120)
    resp.raise_for_status()
    return resp.content


def read_sheet(xlsx_bytes, sheet_name):
    """Возвращает строки указанного листа из xlsx-файла (KeyError, если листа нет)."""
    wb = load_workbook(io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise KeyError(sheet_name)
        return [["" if v is None else v for v in row]
                for row in wb[sheet_name].iter_rows(values_only=True)]
    finally:
        wb.close()


def is_retryable(exc):
    """Стоит ли повторить запрос при этой ошибке (сетевой сбой, 429, 5xx)."""
    if isinstance(exc, HttpError):
        return exc.resp.status in RETRY_STATUSES
    if isinstance(exc, requests.HTTPError):
        return exc.response is not None and exc.response.status_code in RETRY_STATUSES
    return isinstance(exc, (requests.RequestException, OSError))


def with_retries(func, *args, what):
    """Вызывает func(*args), повторяя временные ошибки с экспоненциальной задержкой."""
    for attempt in range(1, MAX_ATTEMPTS + 1):
        try:
            return func(*args)
        except Exception as e:
            if attempt == MAX_ATTEMPTS or not is_retryable(e):
                raise
            delay = BACKOFF_BASE * 2 ** (attempt - 1)
            print(f"    {what}: попытка {attempt} не удалась ({e}), повтор через {delay:g} с")
            time.sleep(delay)


def revision_filename(safe_name, rev_id, modified_time):
    """Имя файла: {лист}_{revision_id}_{время}.csv — revision_id делает имя уникальным."""
    ts = modified_time[:19].replace(":", "-")
    return f"{safe_name}_{sanitize(rev_id)}_{ts}.csv"


def find_saved_revisions(out_dir, safe_name):
    """Множество (санитизированных) revision_id, CSV для которых уже лежит в out_dir."""
    pattern = re.compile(
        re.escape(safe_name) + r"_(?P<rev>.+)_\d{4}-\d{2}-\d{2}T\d{2}-\d{2}-\d{2}\.csv"
    )
    saved = set()
    if not os.path.isdir(out_dir):
        return saved
    for fname in os.listdir(out_dir):
        m = pattern.fullmatch(fname)
        if m:
            saved.add(m.group("rev"))
    return saved


def remove_stale_parts(out_dir, safe_name):
    """Удаляет *.part, оставшиеся от оборванной записи предыдущего запуска."""
    if not os.path.isdir(out_dir):
        return
    for fname in os.listdir(out_dir):
        if fname.startswith(safe_name + "_") and fname.endswith(".csv" + PART_SUFFIX):
            os.remove(os.path.join(out_dir, fname))


def main():
    p = argparse.ArgumentParser(description="Выгрузка всех версий листа Google Таблицы в CSV")
    p.add_argument("spreadsheet_id", help="ID таблицы (фрагмент URL между /d/ и /edit)")
    p.add_argument("sheet_name", help="Название листа")
    p.add_argument("--creds", default="service_account.json", help="JSON-ключ сервисного аккаунта")
    p.add_argument("--out", default="versions", help="Папка для CSV-файлов")
    p.add_argument("--limit", type=int, default=0, help="Только N последних версий (0 = все)")
    args = p.parse_args()

    creds = Credentials.from_service_account_file(args.creds, scopes=SCOPES)
    drive = build("drive", "v3", credentials=creds, cache_discovery=False)
    session = AuthorizedSession(creds)

    revisions = with_retries(list_revisions, drive, args.spreadsheet_id, what="список ревизий")
    if args.limit > 0:
        revisions = revisions[-args.limit:]
    total = len(revisions)
    print(f"Найдено версий: {total}")

    os.makedirs(args.out, exist_ok=True)
    safe_name = sanitize(args.sheet_name)
    remove_stale_parts(args.out, safe_name)
    already = find_saved_revisions(args.out, safe_name)
    already_count = sum(1 for r in revisions if sanitize(r["id"]) in already)
    print(f"Уже сохранено ранее (будут пропущены): {already_count}")

    saved = existed = failed = 0

    for i, rev in enumerate(revisions, 1):
        rev_id = rev["id"]

        if sanitize(rev_id) in already:
            existed += 1
            print(f"[{i}/{total}] уже есть, пропуск: ревизия {rev_id}")
            continue

        try:
            url = with_retries(get_xlsx_url, drive, args.spreadsheet_id, rev_id,
                               what=f"ссылка на экспорт {rev_id}")
            if not url:
                print(f"[{i}/{total}] пропуск: для ревизии {rev_id} нет ссылки на экспорт")
                failed += 1
                continue
            content = with_retries(download_xlsx, session, url, what=f"скачивание {rev_id}")
            rows = read_sheet(content, args.sheet_name)
        except KeyError:
            print(f"[{i}/{total}] пропуск: лист «{args.sheet_name}» отсутствует в этой версии")
            failed += 1
            continue
        except (HttpError, requests.RequestException, OSError, zipfile.BadZipFile) as e:
            print(f"[{i}/{total}] ошибка для ревизии {rev_id}: {e}")
            failed += 1
            continue

        # Атомарная запись: пишем во временный файл и переименовываем после успеха.
        path = os.path.join(args.out, revision_filename(safe_name, rev_id, rev["modifiedTime"]))
        part_path = path + PART_SUFFIX
        with open(part_path, "w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerows(rows)
        os.replace(part_path, path)

        already.add(sanitize(rev_id))
        saved += 1
        print(f"[{i}/{total}] {path}")
        time.sleep(PAUSE_BETWEEN_DOWNLOADS)

    print(f"Готово: сохранено {saved}, уже были {existed}, не удалось {failed} "
          f"из {total} версий в папке '{args.out}'")


if __name__ == "__main__":
    main()
