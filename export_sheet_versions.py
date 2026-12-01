#!/usr/bin/env python3
"""
export_sheet_versions.py — выгружает все версии (ревизии) одного листа Google Таблицы в отдельные CSV-файлы.

Установка:
    pip install -q google-api-python-client google-auth requests openpyxl

Запуск:
    python3 export_sheet_versions.py SPREADSHEET_ID "Имя листа" --creds service_account.json --out versions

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

from google.auth.transport.requests import AuthorizedSession
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from openpyxl import load_workbook
import requests

SCOPES = ["https://www.googleapis.com/auth/drive.readonly"]
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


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

    revisions = list_revisions(drive, args.spreadsheet_id)
    if args.limit > 0:
        revisions = revisions[-args.limit:]
    print(f"Найдено версий: {len(revisions)}")

    os.makedirs(args.out, exist_ok=True)
    safe_name = re.sub(r'[\\/:*?"<>|\s]+', "_", args.sheet_name)
    saved = 0

    for i, rev in enumerate(revisions, 1):
        try:
            url = get_xlsx_url(drive, args.spreadsheet_id, rev["id"])
            if not url:
                print(f"[{i}] пропуск: для ревизии {rev['id']} нет ссылки на экспорт")
                continue
            resp = session.get(url, timeout=120)
            resp.raise_for_status()
            rows = read_sheet(resp.content, args.sheet_name)
        except KeyError:
            print(f"[{i}] пропуск: лист «{args.sheet_name}» отсутствует в этой версии")
            continue
        except (HttpError, requests.HTTPError) as e:
            print(f"[{i}] ошибка API для ревизии {rev['id']}: {e}")
            continue

        ts = rev["modifiedTime"][:19].replace(":", "-")
        path = os.path.join(args.out, f"{safe_name}_{i:04d}_{ts}.csv")
        with open(path, "w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerows(rows)
        saved += 1
        print(f"[{i}/{len(revisions)}] {path}")
        time.sleep(0.2)  # бережём квоту API

    print(f"Готово: сохранено {saved} из {len(revisions)} версий в папку '{args.out}'")


if __name__ == "__main__":
    main()
