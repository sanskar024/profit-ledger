import calendar
import re
from datetime import date

YEAR = 2025
FIRST = date(YEAR, 1, 1)
MONTHS = {name.lower(): i for i in range(1, 13)
          for name in (calendar.month_name[i], calendar.month_abbr[i])}
MONTHS["sept"] = 9
MONTH = r"(?:" + "|".join(sorted(MONTHS, key=len, reverse=True)) + ")"
DAY = r"\d{1,2}(?:st|nd|rd|th)?"
NAMED_DATE = rf"(?:{DAY}\s+(?:of\s+)?{MONTH}|{MONTH}\s+{DAY})"
ISO_DATE = r"\d{4}-\d{2}-\d{2}"
DMY_DATE = r"\d{1,2}[/-]\d{1,2}(?:[/-]\d{4})?"
DATE = rf"(?<!\w)(?:{ISO_DATE}|{DMY_DATE}|{NAMED_DATE}(?:,?\s+\d{{4}})?)(?!\w)"
YEARLESS_DATE = rf"(?:\d{{1,2}}[/-]\d{{1,2}}|{NAMED_DATE})"


def parse_date(value, year=None):
    if re.fullmatch(ISO_DATE, value):
        return date.fromisoformat(value)
    if re.fullmatch(DMY_DATE, value):
        day, month, *explicit_year = map(int, re.split(r"[/-]", value))
        return date(explicit_year[0] if explicit_year else year, month, day)
    parts = value.replace(" of ", " ").replace(",", " ").split()
    if len(parts) == 3:
        year = int(parts.pop())
    if year is None:
        raise ValueError("Include a year, for example '1 Jan 2025'.")
    left, right = parts
    day, month = (right, left) if left in MONTHS else (left, right)
    return date(year, MONTHS[month], int(re.match(r"\d+", day)[0]))
