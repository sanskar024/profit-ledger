import re
from datetime import datetime, timedelta, timezone
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError
from zoneinfo import ZoneInfo

import httpx
from defusedxml.common import DefusedXmlException
from fastapi import FastAPI, HTTPException, Query, Request
from fastapi.responses import FileResponse, JSONResponse
from openpyxl.utils.exceptions import InvalidFileException
from pydantic import BaseModel, Field, SecretStr
from starlette.concurrency import run_in_threadpool
from xlrd import XLRDError

from drive_connect import connect_drive
from index import DriveIndex, FOLDER_URL, ROOT
from llm import InterpretationCache, ModelUnavailable
from query import DATE
from uploads import MAX_BYTES, Uploads, read_upload

app = FastAPI(title="Profit Ledger")
drive_index = DriveIndex()
uploads = Uploads()
interpretations = InterpretationCache()


class Question(BaseModel):
    query: str = Field(min_length=1, max_length=300)
    dataset_id: str | None = Field(default=None, min_length=32, max_length=32)
    timezone: str | None = Field(default=None, max_length=100)
    utc_offset_minutes: int = Field(default=330, ge=-840, le=840)


class DriveSource(BaseModel):
    link: str = Field(min_length=1, max_length=1000)
    access_token: SecretStr | None = None


@app.post("/api/drive/connect", status_code=201)
def connect_source(source: DriveSource):
    token = source.access_token.get_secret_value().strip() if source.access_token else None
    try:
        ledger = connect_drive(source.link, token)
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code in {401, 403, 404}:
            raise HTTPException(400, "Google Drive denied access. Check the link and use an access token that can read it.") from exc
        raise HTTPException(502, "Google Drive could not load this source. Try again.") from exc
    except httpx.RequestError as exc:
        raise HTTPException(502, "Google Drive is unavailable. Try again.") from exc
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    except (BadZipFile, InvalidFileException, XLRDError, ParseError, DefusedXmlException) as exc:
        raise HTTPException(400, "A linked workbook could not be read.") from exc
    return {"dataset_id": uploads.add(ledger), "name": ledger.name, "records": len(ledger.rows),
            "start": ledger.dates[0], "end": ledger.dates[-1], "inferred_year": ledger.inferred_year}


@app.get("/")
def home():
    return FileResponse(ROOT / "index.html")


@app.get("/sample.xlsx")
def sample_workbook():
    return FileResponse(ROOT / "sample-profits.xlsx", filename="sample-profits.xlsx")


@app.get("/api/index")
def index_status():
    try:
        documents, indexed_at = drive_index.status()
    except FileNotFoundError:
        return {"documents": 0, "folder": FOLDER_URL, "indexed_at": None}
    return {"documents": documents, "folder": FOLDER_URL, "indexed_at": indexed_at}


@app.post("/api/upload", status_code=201)
async def upload(
    request: Request,
    filename: str = Query(min_length=1, max_length=180),
    year: int | None = Query(default=None, ge=1000, le=9999),
):
    data = bytearray()
    async for chunk in request.stream():
        if len(data) + len(chunk) > MAX_BYTES:
            raise HTTPException(413, "Choose a file up to 5 MB.")
        data.extend(chunk)
    try:
        ledger = await run_in_threadpool(read_upload, filename, bytes(data), year)
    except UnicodeDecodeError as exc:
        raise HTTPException(400, "Save the CSV or TXT file with UTF-8 encoding.") from exc
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    except (BadZipFile, KeyError, InvalidFileException, XLRDError, ParseError, DefusedXmlException) as exc:
        raise HTTPException(400, "This workbook could not be read. Save and upload a fresh Excel copy.") from exc
    return {"dataset_id": uploads.add(ledger), "name": ledger.name, "records": len(ledger.rows),
            "start": ledger.dates[0], "end": ledger.dates[-1], "inferred_year": ledger.inferred_year}


@app.post("/api/query")
def ask(question: Question):
    ledger = uploads.get(question.dataset_id) if question.dataset_id else None
    if question.dataset_id and ledger is None:
        raise HTTPException(404, "This data source has expired. Upload or connect it again.")
    date_text = question.query.strip().rstrip("?.!").strip().casefold()
    date_text = re.sub(r"(?<=\d)[-/](?=[a-z])|(?<=[a-z])[-/](?=\d)", " ", date_text)
    if re.fullmatch(DATE, date_text) or date_text in {"today", "yesterday", "tomorrow"}:
        return JSONResponse(status_code=400, content={
            "detail": "Please enter a full date range, for example “first 3 months of 2026” or “1 Jan to 31 Mar 2026”.",
            "tokens": {"input": 0, "output": 0, "total": 0},
        })
    try:
        first, last = (ledger.dates[0], ledger.dates[-1]) if ledger else drive_index.bounds()
    except FileNotFoundError as exc:
        raise HTTPException(503, "The Drive index is still being prepared.") from exc
    tz = timezone(timedelta(minutes=question.utc_offset_minutes))
    if question.timezone:
        try:
            tz = ZoneInfo(question.timezone)
        except (KeyError, ValueError):
            pass  # Some browsers return zone aliases absent from the server database.
    try:
        result = interpretations.resolve(question.query, first, last, today=datetime.now(tz).date(),
                                         scope=question.dataset_id)
    except ModelUnavailable as exc:
        raise HTTPException(503, str(exc)) from exc
    start, end = result.start, result.end
    usage = {"tokens": result.tokens, "model": result.model, "cached": result.cached}
    if result.original_tokens is not None:
        usage["original_tokens"] = result.original_tokens
    if start is None or end is None:
        return JSONResponse(status_code=400, content={
            "detail": "Ask for one date range and include the year if it is ambiguous.",
            **usage,
        })
    if ledger:
        rows = ledger.retrieve(start, end)
        sources = [{"date": day.isoformat(), "profit": cents / 100,
                    "name": source if ledger.source_links else f"{ledger.name} · {source}",
                    "url": ledger.source_links.get(source)}
                   for day, cents, source in rows]
        total = sum(cents for _, cents, _ in rows) / 100
    else:
        try:
            sources = drive_index.retrieve(start, end)
        except FileNotFoundError as exc:
            raise HTTPException(503, "The Drive index is still being prepared.") from exc
        total = sum(row["profit_paise"] for row in sources) / 100
        for row in sources:
            row["profit"] = row.pop("profit_paise") / 100
    return {"start": start.isoformat(), "end": end.isoformat(),
            "total": total, "sources": sources,
            **usage}
