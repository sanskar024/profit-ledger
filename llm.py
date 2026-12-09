import json
import os
import re
from collections import OrderedDict
from concurrent.futures import Future
from dataclasses import dataclass, replace
from datetime import date
from pathlib import Path
from threading import Lock

import httpx

SYSTEM_PROMPT = """Resolve a profit-total question to ordered inclusive dates. Output dates as YYYY-MM-DD. Read slash dates in questions as day/month/year. After X starts the next day. Before X ends the previous day. Between/from/through include endpoints. Use dataset_year for missing years and today for relative dates. The year's first/last week is Jan 1–7/Dec 25–31. Do not clip to dataset bounds.
Use all for the whole dataset, unsupported for invalid, unrelated or ambiguous questions. Leave dates empty for either. Never compute profit."""

SCHEMA = {
    "type": "object",
    "properties": {
        "action": {"type": "string", "enum": ["range", "all", "unsupported"]},
        "start": {"type": "string"},
        "end": {"type": "string"},
    },
    "required": ["action", "start", "end"],
    "additionalProperties": False,
}


class ModelUnavailable(Exception):
    pass


@dataclass(frozen=True)
class Interpretation:
    start: date | None
    end: date | None
    tokens: dict
    model: str
    cached: bool = False
    original_tokens: dict | None = None


class InterpretationCache:
    def __init__(self, capacity=256):
        self.capacity = capacity
        self.lock = Lock()
        self.values = OrderedDict()
        self.pending = {}

    def resolve(self, question, first, last, *, today, scope):
        normalized = " ".join(question.split()).casefold()
        key = (scope, first, last, today, normalized)
        with self.lock:
            if key in self.values:
                self.values.move_to_end(key)
                return self._reuse(self.values[key])
            pending = self.pending.get(key)
            if pending is None:
                pending = self.pending[key] = Future()
                owner = True
            else:
                owner = False
        if not owner:
            return self._reuse(pending.result())
        try:
            result = resolve_question(question, first, last, today=today)
            with self.lock:
                if result.start is not None and result.end is not None:
                    self.values[key] = result
                    if len(self.values) > self.capacity:
                        self.values.popitem(last=False)
                pending.set_result(result)
            return result
        except Exception as exc:
            pending.set_exception(exc)
            raise
        finally:
            with self.lock:
                self.pending.pop(key, None)

    @staticmethod
    def _reuse(result):
        return replace(result, tokens={"input": 0, "output": 0, "total": 0},
                       cached=True, original_tokens=result.tokens)


def resolve_question(question, first, last, *, today):
    model = os.getenv("LEDGER_LLM_MODEL", "openai/gpt-oss-20b")
    try:
        key = os.getenv("GROQ_API_KEY")
        if not key and (key_file := os.getenv("GROQ_API_KEY_FILE")):
            key = Path(key_file).read_text(encoding="utf-8").strip()
    except OSError as exc:
        raise ModelUnavailable("Groq credentials are unavailable on the server.") from exc
    if not key:
        raise ModelUnavailable("Configure a Groq API key on the server to answer questions.")
    context = {
        "dataset_start": first.isoformat(),
        "dataset_end": last.isoformat(),
        "dataset_year": first.year if first.year == last.year else None,
        "today": today.isoformat(),
        "question": question,
    }
    body = {
        "model": model,
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": json.dumps(context, ensure_ascii=False)},
        ],
        "temperature": 0,
        "max_completion_tokens": 384,
        "reasoning_effort": "low",
        "response_format": {"type": "json_schema", "json_schema": {
            "name": "profit_date_range", "strict": True, "schema": SCHEMA,
        }},
    }
    try:
        response = httpx.post(
            "https://api.groq.com/openai/v1/chat/completions",
            json=body, headers={"Authorization": f"Bearer {key}"}, timeout=30,
        )
        response.raise_for_status()
        reply = response.json()
        usage = reply["usage"]
        counts = (usage["prompt_tokens"], usage["completion_tokens"], usage["total_tokens"])
        if any(type(n) is not int or n < 0 for n in counts) or counts[0] + counts[1] != counts[2]:
            raise ValueError("Invalid model usage")
        tokens = dict(zip(("input", "output", "total"), counts))
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code == 429:
            raise ModelUnavailable("Groq's rate limit was reached. Try again shortly.") from exc
        if exc.response.status_code in (401, 403):
            raise ModelUnavailable("Groq rejected the server credentials.") from exc
        raise ModelUnavailable("Groq could not complete the model request.") from exc
    except (httpx.RequestError, ValueError, KeyError, TypeError) as exc:
        raise ModelUnavailable("The language model is unavailable. Try again once it is ready.") from exc

    try:
        result = json.loads(reply["choices"][0]["message"]["content"])
        action = result["action"]
        if action == "all":
            return Interpretation(first, last, tokens, model)
        if action == "range":
            start, end = result["start"], result["end"]
            if all(re.fullmatch(r"\d{4}-\d{2}-\d{2}", value) for value in (start, end)):
                start, end = date.fromisoformat(start), date.fromisoformat(end)
                if start <= end:
                    return Interpretation(start, end, tokens, model)
    except (ValueError, KeyError, IndexError, TypeError):
        pass
    return Interpretation(None, None, tokens, model)
