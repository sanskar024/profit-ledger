import json
import os
import re
import sqlite3
from concurrent.futures import ThreadPoolExecutor
from datetime import date
from pathlib import Path
from threading import Lock
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from query import FIRST, MONTHS
from uploads import read_upload

ROOT = Path(__file__).resolve().parent
FOLDER_ID = os.getenv("GOOGLE_DRIVE_FOLDER_ID")
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
FOLDER_URL = f"https://drive.google.com/drive/folders/{FOLDER_ID}" if FOLDER_ID else None


def load_index(path=ROOT / "drive_snapshot.json"):
    snapshot = json.loads(path.read_text(encoding="utf-8"))
    if snapshot["folder_id"] not in {None, FOLDER_ID}:
        raise ValueError("The snapshot comes from a different Drive folder.")
    rows = []
    ids = set()
    for file in snapshot["files"]:
        if file["id"] in ids:
            raise ValueError(f"Invalid or duplicate Drive document {file['name']}")
        if file["mime_type"] == XLSX_MIME:
            d = date.fromisoformat(file["date"])
            cents = file["profit_paise"]
            if type(cents) is not int:
                raise ValueError(f"Invalid profit in {file['name']}")
        else:
            match = re.fullmatch(r"Date: (\d{1,2}) ([A-Za-z]+), Profit: Rs\. (\d+)", file.get("content", "").strip())
            if file["mime_type"] != "text/plain" or not match:
                raise ValueError(f"Invalid Drive document {file['name']}")
            day, month, profit = match.groups()
            d = date(FIRST.year, MONTHS[month.lower()], int(day))
            cents = int(profit) * 100
        ids.add(file["id"])
        rows.append((d.isoformat(), cents, file["name"], file["url"]))
    if not rows or len({row[0] for row in rows}) != len(rows):
        raise ValueError("The Drive sample must contain records with unique dates.")
    return rows, snapshot["indexed_at"]


class DriveIndex:
    def __init__(self, path=ROOT / "drive_snapshot.json"):
        self.path = path
        self.lock = Lock()
        self.revision = None
        self.db = None

    def _open(self):
        stat = self.path.stat()
        revision = (stat.st_ino, stat.st_mtime_ns, stat.st_size)
        if revision != self.revision:
            rows, indexed_at = load_index(self.path)
            db = sqlite3.connect(":memory:", check_same_thread=False)
            try:
                db.execute("CREATE TABLE daily (date TEXT PRIMARY KEY, profit_paise INTEGER, name TEXT, url TEXT)")
                db.executemany("INSERT INTO daily VALUES (?, ?, ?, ?)", rows)
                db.commit()
            except sqlite3.Error:
                db.close()
                raise
            db.row_factory = sqlite3.Row
            if self.db is not None:
                self.db.close()
            self.db, self.indexed_at, self.revision = db, indexed_at, revision
        return self.db

    def status(self):
        with self.lock:
            return self._open().execute("SELECT count(*) FROM daily").fetchone()[0], self.indexed_at

    def bounds(self):
        with self.lock:
            start, end = self._open().execute("SELECT min(date), max(date) FROM daily").fetchone()
            return date.fromisoformat(start), date.fromisoformat(end)

    def retrieve(self, start, end):
        with self.lock:
            return [dict(row) for row in self._open().execute(
                "SELECT * FROM daily WHERE date BETWEEN ? AND ? ORDER BY date",
                (start.isoformat(), end.isoformat()),
            )]


def refresh(token):
    if not FOLDER_ID or not re.fullmatch(r"[A-Za-z0-9_-]{10,150}", FOLDER_ID):
        raise ValueError("Set GOOGLE_DRIVE_FOLDER_ID to the ID of your Drive folder.")
    def get(path, **params):
        req = Request(f"https://www.googleapis.com/drive/v3/{path}?{urlencode(params)}",
                      headers={"Authorization": f"Bearer {token}"})
        with urlopen(req, timeout=25) as response:
            return response.read()

    files = []
    next_page = ""
    while True:
        page = json.loads(get("files", q=f"'{FOLDER_ID}' in parents and trashed = false and mimeType = '{XLSX_MIME}'",
                              fields="nextPageToken,files(id,name,mimeType,webViewLink)", pageSize=1000,
                              **({"pageToken": next_page} if next_page else {})))
        files.extend(page["files"])
        next_page = page.get("nextPageToken")
        if not next_page:
            break

    def download(file):
        file_id = file["id"]
        ledger = read_upload(file["name"], get(f"files/{file_id}", alt="media"))
        if len(ledger.rows) != 1:
            raise ValueError(f"Expected one profit row in {file['name']}")
        day, cents, _ = ledger.rows[0]
        return {"id": file_id, "name": file["name"], "mime_type": file["mimeType"],
                "url": file.get("webViewLink") or f"https://drive.google.com/open?id={file_id}",
                "date": day.isoformat(), "profit_paise": cents}

    from datetime import datetime, timezone
    import tempfile
    with ThreadPoolExecutor(max_workers=8) as pool:
        data = {"folder_id": FOLDER_ID, "indexed_at": datetime.now(timezone.utc).isoformat(),
                "files": list(pool.map(download, files))}
    with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=ROOT, delete=False) as out:
        temp = Path(out.name)
        json.dump(data, out, indent=2)
    try:
        load_index(temp)
        temp.replace(ROOT / "drive_snapshot.json")
    finally:
        temp.unlink(missing_ok=True)


if __name__ == "__main__":
    token = os.environ.get("GOOGLE_DRIVE_ACCESS_TOKEN")
    if not token:
        raise SystemExit("Set GOOGLE_DRIVE_ACCESS_TOKEN to an OAuth access token with Drive read access.")
    refresh(token)
    print(f"Indexed {len(load_index()[0])} Excel files from Google Drive.")
