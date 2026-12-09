import os
import re
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import date
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

import httpx

from index import FOLDER_ID, XLSX_MIME, load_index
from uploads import MAX_BYTES, MAX_ROWS, Ledger, read_upload

FOLDER = "application/vnd.google-apps.folder"
SHEET = "application/vnd.google-apps.spreadsheet"
SUFFIXES = {".xlsx", ".xls", ".csv", ".txt",".docx"}
DRIVE_ID = re.compile(r"[A-Za-z0-9_-]{10,150}")
MAX_FILES = 500


def parse_link(link):
    url = urlsplit(link.strip())
    if url.scheme != "https" or url.netloc not in {"drive.google.com", "docs.google.com"}:
        raise ValueError("Paste a Google Drive file or folder link.")
    match = re.search(r"/(?:folders|d)/([^/]+)", url.path)
    key = match[1] if match else parse_qs(url.query).get("id", [""])[0]
    if not DRIVE_ID.fullmatch(key):
        raise ValueError("Paste a Google Drive file or folder link.")
    return key


def sample_ledger(key):
    rows, _ = load_index()
    selected = [(date.fromisoformat(day), profit, name, url) for day, profit, name, url in rows
                if url and (key == FOLDER_ID or parse_link(url) == key)]
    if selected:
        name = "Google Drive Excel sample" if key == FOLDER_ID else selected[0][2]
        return make_ledger(name, selected)


def make_ledger(name, records):
    records.sort(key=lambda row: row[0])
    if not records:
        raise ValueError("No profit records were found.")
    if len(records) > MAX_ROWS:
        raise ValueError(f"Choose a source with up to {MAX_ROWS:,} profit records.")
    return Ledger(name, tuple(row[0] for row in records),
                  tuple(row[:3] for row in records), None,
                  {row[2]: row[3] for row in records})


def connect_drive(link, access_token):
    key = parse_link(link)
    token = access_token or os.getenv("GOOGLE_DRIVE_ACCESS_TOKEN")
    if not token:
        sample = sample_ledger(key)
        if sample:
            return sample
        raise ValueError("Enter a Google Drive access token with read access to this file or folder.")

    with httpx.Client(
        base_url="https://www.googleapis.com/drive/v3/",
        headers={"Authorization": f"Bearer {token}"},
        timeout=25,
    ) as client:
        fields = "id,name,mimeType,size,trashed"
        response = client.get(f"files/{key}", params={"fields": fields, "supportsAllDrives": "true"})
        response.raise_for_status()
        source = response.json()
        if source.get("trashed"):
            raise ValueError("This Drive item is in the trash.")

        def supported(item):
            return item["mimeType"] == SHEET or Path(item["name"]).suffix.lower() in SUFFIXES

        files = []
        if source["mimeType"] == FOLDER:
            page_token = ""
            while True:
                response = client.get("files", params={
                    "q": f"'{key}' in parents and trashed = false",
                    "fields": f"nextPageToken,files({fields})", "pageSize": 500,
                    "pageToken": page_token, "supportsAllDrives": "true",
                    "includeItemsFromAllDrives": "true",
                })
                response.raise_for_status()
                page = response.json()
                files.extend(item for item in page["files"] if supported(item))
                if len(files) > MAX_FILES:
                    raise ValueError(f"Choose a folder with up to {MAX_FILES} supported files.")
                page_token = page.get("nextPageToken")
                if not page_token:
                    break
        elif supported(source):
            files = [source]
        if not files:
            raise ValueError("Choose a Google Sheet, Excel, CSV or TXT file, or a folder containing those files.")

        names = Counter(item["name"] for item in files)

        def read_file(item):
            file_id, name = item["id"], item["name"]
            if not DRIVE_ID.fullmatch(file_id):
                raise ValueError("Google Drive returned an invalid file ID.")
            if int(item.get("size", 0)) > MAX_BYTES and item["mimeType"] != SHEET:
                raise ValueError(f"{name} exceeds the 5 MB limit.")
            if item["mimeType"] == SHEET:
                endpoint = f"files/{file_id}/export"
                params = {"mimeType": XLSX_MIME}
                parse_name = name + ".xlsx"
            else:
                endpoint = f"files/{file_id}"
                params = {"alt": "media", "supportsAllDrives": "true"}
                parse_name = name
            data = bytearray()
            with client.stream("GET", endpoint, params=params) as media:
                media.raise_for_status()
                for chunk in media.iter_bytes():
                    data.extend(chunk)
                    if len(data) > MAX_BYTES:
                        raise ValueError(f"{name} exceeds the 5 MB limit.")
            try:
                parsed = read_upload(parse_name, data)
            except ValueError as exc:
                raise ValueError(f"{name}: {exc}") from exc
            label = name if names[name] == 1 else f"{name} ({file_id})"
            url = f"https://drive.google.com/open?id={file_id}"
            return [(day, cents, f"{label} · {row}", url) for day, cents, row in parsed.rows]

        records = []
        with ThreadPoolExecutor(max_workers=8) as pool:
            for offset in range(0, len(files), 8):
                for rows in pool.map(read_file, files[offset:offset + 8]):
                    records.extend(rows)
                    if len(records) > MAX_ROWS:
                        raise ValueError(f"Choose a source with up to {MAX_ROWS:,} profit records.")
        return make_ledger(source["name"], records)
