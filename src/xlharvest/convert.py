"""セルの値を文字列や指定の型に変換する。"""

from __future__ import annotations

import datetime as dt
import math
import re
import unicodedata
from typing import Any, Sequence

from openpyxl.utils.datetime import from_excel

TYPES = ("string", "integer", "number", "boolean", "date", "datetime")

DEFAULT_TRUE_VALUES = ["TRUE", "true", "True", "1", "はい", "○", "◯", "✓", "✔"]
DEFAULT_FALSE_VALUES = ["FALSE", "false", "False", "0", "いいえ", "×", "✕"]

_INT_RE = re.compile(r"^[+-]?\d+$")
_DATE_RE = re.compile(
    r"^(?P<y>\d{4})\s*[-/.年]\s*(?P<m>\d{1,2})\s*[-/.月]\s*(?P<d>\d{1,2})\s*日?"
    r"(?:(?:\s+|T)(?P<H>\d{1,2}):(?P<M>\d{2})(?::(?P<S>\d{2})(?:\.\d+)?)?)?$"
)
_COMPACT_DATE_RE = re.compile(r"^(?P<y>\d{4})(?P<m>\d{2})(?P<d>\d{2})$")


def is_empty(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value == "")


def to_text(value: Any) -> str:
    """セルの値を、Excel の見た目に近い文字列にする。"""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return repr(value)
    if isinstance(value, dt.datetime):
        if value.time() == dt.time(0, 0):
            return value.date().isoformat()
        return value.isoformat(timespec="seconds" if not value.microsecond else "auto")
    if isinstance(value, (dt.date, dt.time)):
        return value.isoformat()
    return str(value)


def _normalize_text(value: str) -> str:
    return unicodedata.normalize("NFKC", value).strip()


def _to_integer(value: Any) -> int:
    if isinstance(value, bool):
        raise ValueError
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if value.is_integer():
            return int(value)
        raise ValueError
    if isinstance(value, str):
        s = _normalize_text(value).replace(",", "")
        if _INT_RE.match(s):
            return int(s)
        f = float(s)
        if math.isfinite(f) and f.is_integer():
            return int(f)
    raise ValueError


def _to_number(value: Any) -> "int | float":
    if isinstance(value, bool):
        raise ValueError
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, str):
        s = _normalize_text(value).replace(",", "")
        if _INT_RE.match(s):
            return int(s)
        f = float(s)
        if math.isfinite(f):
            return f
    raise ValueError


def _to_boolean(value: Any, true_values: Sequence[str], false_values: Sequence[str]) -> bool:
    if isinstance(value, bool):
        return value
    text = to_text(value)
    if text in true_values:
        return True
    if text in false_values:
        return False
    raise ValueError


def _to_datetime(value: Any) -> dt.datetime:
    if isinstance(value, bool):
        raise ValueError
    if isinstance(value, dt.datetime):
        return value
    if isinstance(value, dt.date):
        return dt.datetime(value.year, value.month, value.day)
    if isinstance(value, (int, float)):
        # Excel のシリアル値
        result = from_excel(value)
        if isinstance(result, dt.datetime):
            return result
        raise ValueError
    if isinstance(value, str):
        s = _normalize_text(value)
        m = _DATE_RE.match(s) or _COMPACT_DATE_RE.match(s)
        if m:
            parts = m.groupdict()
            return dt.datetime(
                int(parts["y"]),
                int(parts["m"]),
                int(parts["d"]),
                int(parts.get("H") or 0),
                int(parts.get("M") or 0),
                int(parts.get("S") or 0),
            )
    raise ValueError


def convert(
    value: Any,
    type_: str,
    true_values: Sequence[str] = DEFAULT_TRUE_VALUES,
    false_values: Sequence[str] = DEFAULT_FALSE_VALUES,
) -> Any:
    """値を type_ に変換する。変換できなければ ValueError。"""
    try:
        if type_ == "string":
            return to_text(value)
        if type_ == "integer":
            return _to_integer(value)
        if type_ == "number":
            return _to_number(value)
        if type_ == "boolean":
            return _to_boolean(value, true_values, false_values)
        if type_ == "date":
            return _to_datetime(value).date()
        if type_ == "datetime":
            return _to_datetime(value)
    except (ValueError, OverflowError, TypeError):
        raise ValueError(f"{type_} に変換できません: {to_text(value)!r}") from None
    raise ValueError(f"未知の型です: {type_}")
