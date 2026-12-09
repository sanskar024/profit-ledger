"""Check that calculations use the uploaded text, including when a profit is edited."""

import json
import os
from datetime import date, datetime
from io import BytesIO
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zoneinfo import ZoneInfo

import httpx
from fastapi.testclient import TestClient
from openpyxl import Workbook

import app
from index import DriveIndex, FOLDER_ID, ROOT

TOKEN_USAGE = {"prompt_tokens": 310, "completion_tokens": 55, "total_tokens": 365}
RANGES = {
    "give me the total profit for the first week of the year.": ("2025-01-01", "2025-01-07"),
    "what was the profit from 10 feb to 3 mar?": ("2025-02-10", "2025-03-03"),
    "2025-02-10 to 2025-03-03": ("2025-02-10", "2025-03-03"),
    "how much did we make in q4?": ("2025-10-01", "2025-12-31"),
    "what was the total for the full year?": ("2025-01-01", "2025-12-31"),
    "profit on 31 dec": ("2025-12-31", "2025-12-31"),
    "profit between 31 dec 2023 and 29 feb 2024": ("2023-12-31", "2024-02-29"),
    "profit on 8 jan": ("2032-01-08", "2032-01-08"),
    "profit on 4 mar": ("2031-03-04", "2031-03-04"),
    "profit on 31 feb": ("2025-02-31", "2025-02-31"),
    "5 mar to 4 mar": ("2025-03-05", "2025-03-04"),
}


class LedgerTestCase(unittest.TestCase):
    def setUp(self):
        self.enterContext(patch.dict(os.environ, {"GROQ_API_KEY": "test-key"}))
        self.provider = self.enterContext(patch("llm.httpx.post", side_effect=self.model_reply))
        self.enterContext(patch.object(app, "interpretations", app.InterpretationCache()))
        self.client = self.enterContext(TestClient(app.app))

    def model_reply(self, url, *, headers, timeout, **kwargs):
        self.assertEqual(headers["Authorization"], "Bearer test-key")
        context = json.loads(kwargs["json"]["messages"][1]["content"])
        self.assertEqual(set(context), {"dataset_start", "dataset_end", "dataset_year", "today", "question"})
        question = context["question"].lower()
        start, end = RANGES.get(question, ("", ""))
        if question == "first week of the year":
            start, end = f'{context["dataset_year"]}-01-01', f'{context["dataset_year"]}-01-07'
        action = "range" if start else "all" if question == "total profit for all dates" else "unsupported"
        decision = {"action": action, "start": start, "end": end}
        return httpx.Response(200, json={
            "choices": [{"message": {"content": json.dumps(decision)}}],
            "usage": TOKEN_USAGE,
        }, request=httpx.Request("POST", url))


class ProfitQueries(LedgerTestCase):
    def setUp(self):
        super().setUp()
        directory = self.enterContext(tempfile.TemporaryDirectory())
        self.path = Path(directory) / "drive_snapshot.json"
        files = []
        for path in sorted((ROOT / "daily").glob("*.txt")):
            files.append({"id": path.stem, "name": path.name, "mime_type": "text/plain",
                          "url": f"https://example.test/{path.name}", "content": path.read_text()})
        self.snapshot = {"folder_id": FOLDER_ID, "indexed_at": "fixture", "files": files}
        self.write_snapshot()
        self.enterContext(patch.object(app, "drive_index", DriveIndex(self.path)))

    def write_snapshot(self):
        self.path.write_text(json.dumps(self.snapshot))

    def ask(self, query):
        return self.client.post("/api/query", json={"query": query})

    def test_date_ranges_and_tokens(self):
        cases = [
            ("Give me the total profit for the first week of the year.", 28, 7),
            ("What was the profit from 10 Feb to 3 Mar?", 1133, 22),
            ("2025-02-10 to 2025-03-03", 1133, 22),
            ("How much did we make in Q4?", 29394, 92),
            ("What was the total for the full year?", 66795, 365),
            ("Profit on 31 Dec", 365, 1),
        ]
        for question, total, days in cases:
            with self.subTest(question=question):
                response = self.ask(question)
                self.assertEqual(response.status_code, 200)
                data = response.json()
                self.assertEqual(data["total"], total)
                self.assertEqual(len(data["sources"]), days)
                self.assertEqual(data["tokens"], {"input": 310, "output": 55, "total": 365})

    def test_changed_source_changes_total(self):
        self.assertEqual(self.ask("first week of the year").json()["total"], 28)
        self.snapshot["files"][0]["content"] = "Date: 1 Jan, Profit: Rs. 101"
        self.write_snapshot()
        result = self.ask("first week of the year").json()
        self.assertEqual(result["total"], 128)
        self.assertEqual(result["sources"][0]["profit"], 101)
        self.assertEqual(result["tokens"]["total"], 0)
        self.assertTrue(result["cached"])
        self.assertEqual(result["original_tokens"], {"input": 310, "output": 55, "total": 365})
        self.provider.assert_called_once()

    def test_bare_dates_prompt_for_a_range_without_model_usage(self):
        for query in ("2026-01-01", "1 Jan", "January 1, 2026", "01/01/2026", "1-Jan-2026", "yesterday"):
            response = self.ask(query)
            self.assertEqual(response.status_code, 400)
            self.assertIn("first 3 months of 2026", response.json()["detail"])
            self.assertEqual(response.json()["tokens"]["total"], 0)
        self.provider.assert_not_called()

    def test_invalid_ranges(self):
        for question in ("Profit on 31 Feb", "5 Mar to 4 Mar", "How is business?"):
            with self.subTest(question=question):
                response = self.ask(question)
                self.assertEqual(response.status_code, 400)
                self.assertEqual(response.json()["tokens"]["total"], 365)


class UploadedProfits(LedgerTestCase):
    def setUp(self):
        super().setUp()
        self.enterContext(patch.object(app, "uploads", app.Uploads()))

    def upload(self, name, data, year=None):
        params = {"filename": name}
        if year is not None:
            params["year"] = year
        return self.client.post("/api/upload", params=params, content=data)

    def ask(self, dataset, query):
        return self.client.post("/api/query", json={"dataset_id": dataset, "query": query})

    def test_excel_leap_day_duplicate_dates_and_cross_year_range(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Ledger"
        sheet.append(["Date", "Profit"])
        sheet.append([date(2024, 2, 29), 18.25])
        sheet.append([date(2023, 12, 31), -5.50])
        sheet.append([date(2024, 2, 29), 0.30])
        sheet.append([date(2024, 3, 1), 900])
        output = BytesIO()
        workbook.save(output)

        upload = self.upload("profits.xlsx", output.getvalue())
        self.assertEqual(upload.status_code, 201, upload.text)
        data = upload.json()
        self.assertEqual((data["start"], data["end"], data["records"]),
                         ("2023-12-31", "2024-03-01", 4))
        reply = self.ask(data["dataset_id"], "Profit between 31 Dec 2023 and 29 Feb 2024")
        self.assertEqual(reply.status_code, 200, reply.text)
        result = reply.json()
        self.assertEqual(result["total"], 13.05)
        self.assertEqual(result["tokens"]["total"], 365)
        self.assertEqual([row["name"] for row in result["sources"]],
                         ["profits.xlsx · Ledger, row 3", "profits.xlsx · Ledger, row 2",
                          "profits.xlsx · Ledger, row 4"])
        self.assertEqual(self.ask(data["dataset_id"], "Profit on 29 Feb").status_code, 400)
        self.assertEqual(self.ask(data["dataset_id"], "Total profit for all dates").json()["total"], 913.05)

    def test_csv_text_and_validation(self):
        current = self.upload("ledger.csv", b"Date,Profit\n1 Jan,19\n")
        self.assertEqual(current.status_code, 201, current.text)
        current_year = datetime.now(ZoneInfo("Asia/Kolkata")).year
        self.assertEqual(current.json()["start"], f"{current_year}-01-01")
        self.assertEqual(current.json()["inferred_year"], current_year)
        mixed = self.upload("ledger.csv", b"Date,Profit\n7-Jan,19\n2032-01-03,41\n")
        self.assertEqual(mixed.status_code, 201, mixed.text)
        self.assertEqual(mixed.json()["end"], "2032-01-07")
        ambiguous = self.upload("ledger.csv", b"Date,Profit\n1 Jan,19\n2032-01-03,41\n2031-12-31,5\n")
        self.assertEqual(ambiguous.status_code, 400)
        good = self.upload("ledger.csv", b"Date,Profit\n1 Jan,19\n7 Jan,41\n", 2032)
        self.assertEqual(good.status_code, 201)
        key = good.json()["dataset_id"]
        self.assertEqual(self.ask(key, "First week of the year").json()["total"], 60)
        self.assertEqual(self.ask(key, "Profit on 8 Jan").json()["sources"], [])
        text = self.upload("daily.txt", b"Date: 2031-03-04, Profit: Rs. 33.25\n")
        self.assertEqual(self.ask(text.json()["dataset_id"], "Profit on 4 Mar").json()["total"], 33.25)
        self.assertEqual(self.ask("1" * 32, "All dates").status_code, 404)


if __name__ == "__main__":
    unittest.main()
