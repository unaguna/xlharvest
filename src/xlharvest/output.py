"""レコードを CSV / JSON の文字列にする。"""

from __future__ import annotations

import csv
import datetime as dt
import io
import json
from typing import Any, Dict, Iterable, List, Optional, Tuple

from .convert import to_text
from .template import Change


def _jsonable(value: Any) -> Any:
    if isinstance(value, list):
        return [_jsonable(v) for v in value]
    if isinstance(value, (dt.date, dt.time)):
        return to_text(value) if not isinstance(value, dt.datetime) else _iso_datetime(value)
    return value


def _iso_datetime(value: dt.datetime) -> str:
    return value.isoformat(timespec="seconds" if not value.microsecond else "auto")


def _csv_text(value: Any, sep: str) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, list):
        return sep.join(_csv_text(v, sep) for v in value)
    if isinstance(value, dt.datetime):
        return _iso_datetime(value)
    return to_text(value)


def to_json(records: List[Dict[str, Any]], columns: List[str]) -> str:
    rows = [{c: _jsonable(r.get(c)) for c in columns} for r in records]
    return json.dumps(rows, ensure_ascii=False, indent=2) + "\n"


def to_csv(records: List[Dict[str, Any]], columns: List[str], list_separator: str) -> str:
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\r\n")
    writer.writerow(columns)
    for r in records:
        writer.writerow([_csv_text(r.get(c), list_separator) for c in columns])
    return buf.getvalue()


def to_error_csv(rows: Iterable[Tuple[str, Optional[str], str]]) -> str:
    """(ファイル, フィールド名 or None, 理由) を CSV にする。"""
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\r\n")
    writer.writerow(["file", "field", "reason"])
    for file, field, reason in rows:
        writer.writerow([file, field or "", reason])
    return buf.getvalue()


def to_change_csv(rows: Iterable[Tuple[str, Change]]) -> str:
    """(ファイル, 記入欄以外の変更) を CSV にする。"""
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\r\n")
    writer.writerow(["file", "sheet", "cell", "kind", "before", "after"])
    for file, c in rows:
        writer.writerow([file, c.sheet, c.cell, c.kind, c.before, c.after])
    return buf.getvalue()
