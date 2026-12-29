"""セルの値を文字列や指定の型に変換する。"""

from __future__ import annotations

import datetime as dt
import math
import re
import unicodedata
from dataclasses import dataclass
from typing import Any, Sequence

from openpyxl.utils.datetime import from_excel

from .numfmt import format_elapsed, format_number, round_float

TYPES = ("string", "integer", "number", "boolean", "date", "datetime")

DEFAULT_TRUE_VALUES = ["TRUE", "true", "True", "1", "はい", "○", "◯", "✓", "✔"]
DEFAULT_FALSE_VALUES = ["FALSE", "false", "False", "0", "いいえ", "×", "✕"]

_INT_RE = re.compile(r"^[+-]?\d+$")
_DATE_RE = re.compile(
    r"^(?P<y>\d{4})\s*[-/.年]\s*(?P<m>\d{1,2})\s*[-/.月]\s*(?P<d>\d{1,2})\s*日?"
    r"(?:(?:\s+|T)(?P<H>\d{1,2}):(?P<M>\d{2})(?::(?P<S>\d{2})(?:\.\d+)?)?)?$"
)
_COMPACT_DATE_RE = re.compile(r"^(?P<y>\d{4})(?P<m>\d{2})(?P<d>\d{2})$")
_WAREKI_RE = re.compile(
    r"^(?P<era>明治|大正|昭和|平成|令和|[MTSHR])\s*(?P<y>\d{1,2}|元)\s*[-/.年]\s*"
    r"(?P<m>\d{1,2})\s*[-/.月]\s*(?P<d>\d{1,2})\s*日?"
    r"(?:(?:\s+|T)(?P<H>\d{1,2}):(?P<M>\d{2})(?::(?P<S>\d{2})(?:\.\d+)?)?)?$",
    re.IGNORECASE,
)
# 元号ごとの開始日。略記（アルファベット 1 文字）も同じ元号を指す。
_ERAS = {
    "明治": dt.date(1868, 10, 23),
    "大正": dt.date(1912, 7, 30),
    "昭和": dt.date(1926, 12, 25),
    "平成": dt.date(1989, 1, 8),
    "令和": dt.date(2019, 5, 1),
}
_ERA_ABBR = {"M": "明治", "T": "大正", "S": "昭和", "H": "平成", "R": "令和"}


@dataclass(frozen=True)
class Displayed:
    """表示形式によって、中身と見た目の文字列が違うセルの値。

    文字列として使うとき（string 型、extract、find など）は見た目、
    ほかの型に変換するときは中身の値を使う。
    """

    value: Any
    text: str


def with_format(value: Any, number_format: str) -> Any:
    """セルの値に表示形式を反映する。見た目が中身と変わらなければ値をそのまま返す。

    日付・時刻は表示形式にかかわらず ISO 形式で出すので対象にしない。
    """
    if isinstance(value, dt.timedelta):
        return Displayed(value, format_elapsed(value, number_format))
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return value
    text = format_number(value, number_format)
    if text is None or text == to_text(value):
        return value
    return Displayed(value, text)


def is_empty(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value == "")


def to_text(value: Any) -> str:
    """セルの値を、Excel の見た目に近い文字列にする。"""
    if value is None:
        return ""
    if isinstance(value, Displayed):
        return value.text
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        value = round_float(value)
        if value.is_integer():
            return str(int(value))
        return repr(value)
    if isinstance(value, dt.timedelta):
        return format_elapsed(value)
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
        value = round_float(value)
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
    if isinstance(value, float):
        return round_float(value)
    if isinstance(value, int):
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
        m = _WAREKI_RE.match(s)
        if m:
            return _wareki_to_datetime(m.groupdict())
    raise ValueError


def _wareki_to_datetime(parts: dict) -> dt.datetime:
    """和暦（令和8年4月1日、R8.4.1 など）を西暦の日時にする。"""
    era = _ERA_ABBR.get(parts["era"].upper(), parts["era"])
    start = _ERAS[era]
    era_year = 1 if parts["y"] == "元" else int(parts["y"])
    if era_year < 1:
        raise ValueError
    result = dt.datetime(
        start.year + era_year - 1,
        int(parts["m"]),
        int(parts["d"]),
        int(parts.get("H") or 0),
        int(parts.get("M") or 0),
        int(parts.get("S") or 0),
    )
    # 元号が始まる前の日付（令和元年4月1日など）は誤記とみなす。
    # 改元後の日付を旧元号で書いたもの（平成31年5月1日など）は受け付ける。
    if result.date() < start:
        raise ValueError
    return result


def convert(
    value: Any,
    type_: str,
    true_values: Sequence[str] = DEFAULT_TRUE_VALUES,
    false_values: Sequence[str] = DEFAULT_FALSE_VALUES,
) -> Any:
    """値を type_ に変換する。変換できなければ ValueError。"""
    shown = value
    if isinstance(value, Displayed) and type_ != "string":
        value = value.value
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
        raise ValueError(f"{type_} に変換できません: {to_text(shown)!r}") from None
    raise ValueError(f"未知の型です: {type_}")
