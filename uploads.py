import csv
import re
from bisect import bisect_left, bisect_right
from collections import OrderedDict
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO, StringIO
from pathlib import Path
from secrets import token_urlsafe
from threading import Lock
from time import monotonic
from zipfile import ZipFile
from zoneinfo import ZoneInfo

import openpyxl
import xlrd

from query import DATE, YEARLESS_DATE, parse_date

MAX_BYTES = 5 * 1024 * 1024
MAX_ROWS = 20_000
EXPIRES = 8 * 60 * 60
DATE_HEADERS = {"date", "transaction date", "profit date"}
PROFIT_HEADERS = {"profit", "profit (rs)", "profit (rs.)", "profit (inr)", "profit (₹)", "net profit"}


@dataclass(frozen=True)
class Ledger:
    name: str
    dates: tuple
    rows: tuple
    inferred_year: int | None
    source_links: dict[str, str] = field(default_factory=dict)

    def retrieve(self, start, end):
        return self.rows[bisect_left(self.dates, start):bisect_right(self.dates, end)]


class Uploads:
    def __init__(self):
        self.entries = OrderedDict()
        self.lock = Lock()

    def add(self, ledger):
        key = token_urlsafe(24)
        now = monotonic()
        with self.lock:
            while self.entries and (
                len(self.entries) >= 24 or next(iter(self.entries.values()))[0] <= now
            ):
                self.entries.popitem(last=False)
            self.entries[key] = (now + EXPIRES, ledger)
        return key

    def get(self, key):
        with self.lock:
            entry = self.entries.get(key)
            if entry and entry[0] <= monotonic():
                del self.entries[key]
                return None
            return entry[1] if entry else None


def cell_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = " ".join(str(value).lower().split())
    text = re.sub(r"(?<=\d)[-/](?=[a-z])|(?<=[a-z])[-/](?=\d)", " ", text)
    if not re.fullmatch(DATE, text):
        raise ValueError("Use an Excel date, YYYY-MM-DD, DD/MM/YYYY, or a date such as 1 Jan.")
    if re.fullmatch(YEARLESS_DATE, text):
        # Validate the month and day without imposing a non-leap year.
        day = parse_date(text, 2000)
        return day.month, day.day
    return parse_date(text)


def cell_profit(value):
    text = str(value).strip()
    text = re.sub(r"^(?:rs\.?\s*|inr\s*|₹\s*)", "", text, flags=re.I)
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1].strip()
    text = text.replace(",", "")
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)", text):
        raise ValueError("Profit must be a number.")
    try:
        amount = Decimal(text)
    except InvalidOperation as exc:
        raise ValueError("Profit must be a number.") from exc
    if abs(amount) > 10**8:
        raise ValueError("Profit must have a magnitude up to Rs. 100 million.")
    if amount != amount.quantize(Decimal("0.01")):
        raise ValueError("Profit must have at most two decimal places.")
    return int(amount * 100)


def tabular_rows(rows, sheet):
    for row_num, row in enumerate(rows, 1):
        if not any(cell not in (None, "") for cell in row):
            continue
        headers = [" ".join(str(cell).lower().strip().split()) for cell in row]
        date_cols = [i for i, value in enumerate(headers) if value in DATE_HEADERS]
        profit_cols = [i for i, value in enumerate(headers) if value in PROFIT_HEADERS]
        if not date_cols or not profit_cols:
            return
        if len(date_cols) != 1 or len(profit_cols) != 1:
            raise ValueError(f"{sheet} has duplicate Date or Profit columns.")
        date_col, profit_col = date_cols[0], profit_cols[0]
        break
    else:
        return
    for number, row in enumerate(rows, row_num + 1):
        if not any(cell not in (None, "") for cell in row):
            continue
        yield f"{sheet}, row {number}", (
            row[date_col] if date_col < len(row) else None,
            row[profit_col] if profit_col < len(row) else None,
        )


def excel_rows(data, extension):
    if extension == ".xlsx":
        with ZipFile(BytesIO(data)) as archive:
            if sum(info.file_size for info in archive.infolist()) > 40 * 1024 * 1024:
                raise ValueError("The workbook is too large after decompression.")
        book = openpyxl.load_workbook(BytesIO(data), read_only=True, data_only=True, keep_links=False)
        try:
            for sheet in book.worksheets:
                if (sheet.max_column or 0) > 256 or (sheet.max_row or 0) > MAX_ROWS + 1:
                    raise ValueError("A worksheet exceeds the row or column limit.")
                yield from tabular_rows(sheet.iter_rows(values_only=True, max_col=sheet.max_column or 256), sheet.title)
        finally:
            book.close()
    else:
        book = xlrd.open_workbook(file_contents=data, on_demand=True)
        try:
            for sheet in book.sheets():
                if sheet.ncols > 256 or sheet.nrows > MAX_ROWS + 1:
                    raise ValueError("A worksheet exceeds the row or column limit.")
                rows = (
                    tuple(xlrd.xldate_as_datetime(cell.value, book.datemode)
                          if cell.ctype == xlrd.XL_CELL_DATE else cell.value
                          for cell in sheet.row(i))
                    for i in range(sheet.nrows)
                )
                yield from tabular_rows(rows, sheet.name)
        finally:
            book.release_resources()


def text_rows(data, extension):
    text = data.decode("utf-8-sig")
    if extension == ".txt" and text.lstrip().lower().startswith("date:"):
        for i, line in enumerate(text.splitlines(), 1):
            if not line.strip():
                continue
            match = re.fullmatch(r"\s*Date:\s*(.+?),\s*Profit:\s*(.+?)\s*", line, flags=re.I)
            if not match:
                raise ValueError(f"Line {i}: expected Date: …, Profit: …")
            yield f"Line {i}", match.groups()
        return
    delimiter = "\t" if "\t" in text.split("\n", 1)[0] else ","
    yield from tabular_rows(csv.reader(StringIO(text), delimiter=delimiter), "Data")


def read_upload(name, data, year=None):
    name = Path(name).name
    extension = Path(name).suffix.lower()
    if extension in {".xlsx", ".xls"}:
        entries = excel_rows(data, extension)
    elif extension in {".csv", ".txt"}:
        entries = text_rows(data, extension)
    else:
        raise ValueError("Choose an Excel (.xlsx or .xls), CSV, or TXT file.")
    entries_with_dates = []
    years = set()
    first_yearless_source = None
    for source, (raw_date, raw_profit) in entries:
        if len(entries_with_dates) == MAX_ROWS:
            raise ValueError(f"Upload a file with up to {MAX_ROWS:,} records.")
        try:
            day, profit = cell_date(raw_date), cell_profit(raw_profit)
        except ValueError as exc:
            raise ValueError(f"{source}: {exc}") from exc
        if isinstance(day, date):
            years.add(day.year)
        elif first_yearless_source is None:
            first_yearless_source = source
        entries_with_dates.append((day, profit, source))
    if not entries_with_dates:
        raise ValueError("No records found. Use Date and Profit as column headers in the first non-empty row.")
    inferred_year = None
    if first_yearless_source is not None:
        if year is None and len(years) > 1:
            raise ValueError(f"{first_yearless_source}: Include the year in this date because the file spans several years.")
        inferred_year = year or next(iter(years), None) or datetime.now(ZoneInfo("Asia/Kolkata")).year
    rows = []
    for day, profit, source in entries_with_dates:
        if not isinstance(day, date):
            try:
                day = date(inferred_year, *day)
            except ValueError as exc:
                raise ValueError(f"{source}: This date is invalid in {inferred_year}. Include its year in the file.") from exc
        rows.append((day, profit, source))
    rows.sort(key=lambda row: row[0])
    dates = tuple(row[0] for row in rows)
    return Ledger(name, dates, tuple(rows), inferred_year)
