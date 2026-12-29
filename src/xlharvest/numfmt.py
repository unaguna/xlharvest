"""Excel の表示形式（number_format）に従って、数値を見た目どおりの文字列にする。

日付の表示形式は扱わない（openpyxl が日付に変換し、ISO 形式で出力するため）。
分数・指数・漢数字などの対応していない表示形式では None を返し、呼び出し側が中身の値を使う。
"""

from __future__ import annotations

import datetime as dt
import re
from decimal import ROUND_HALF_UP, Context, Decimal
from functools import lru_cache
from typing import List, NamedTuple, Optional, Tuple, Union

Number = Union[int, float]
Token = Tuple[str, str]
"""(種類, 文字)。種類は digit / point / percent / general / elapsed / time / text"""

_COLOR_RE = re.compile(
    r"^(?:black|blue|cyan|green|magenta|red|white|yellow|color\s*\d+)$", re.IGNORECASE
)
_CONDITION_RE = re.compile(r"^(<=|>=|<>|<|>|=)\s*([+-]?\d+(?:\.\d+)?)$")
_ELAPSED_RE = re.compile(r"^(?:h+|m+|s+)$", re.IGNORECASE)
_GENERAL_RE = re.compile(r"general|G/標準", re.IGNORECASE)
# 引用符なしで書ける記号。英字は日付や指数の記号と区別できないので含めない
_PLAIN_SYMBOLS = set("$-+(): !^&'~{}<>=")

_COMPARE = {
    "<": lambda a, b: a < b,
    "<=": lambda a, b: a <= b,
    ">": lambda a, b: a > b,
    ">=": lambda a, b: a >= b,
    "=": lambda a, b: a == b,
    "<>": lambda a, b: a != b,
}
_TEN = Decimal(10)
_CONTEXT = Context(prec=400)  # 倍精度の最大値（309 桁）でも丸めで桁あふれしないように


class _Unsupported(Exception):
    pass


class _Section(NamedTuple):
    tokens: List[Token]
    condition: Optional[Tuple[str, Decimal]]


def round_float(value: float) -> float:
    """Excel と同じ有効 15 桁に丸める（0.1+0.2 の誤差などを落とす）。"""
    return float(f"{value:.15g}")


def format_number(value: Number, fmt: str) -> Optional[str]:
    """数値を表示形式どおりの文字列にする。

    標準（General）、対応していない表示形式、何も表示されない形式（;;; など）なら None。
    """
    try:
        sections = _parse(fmt)
    except _Unsupported:
        return None
    number = Decimal(repr(round_float(value)) if isinstance(value, float) else value)
    section, show_sign = _select(sections, number)
    if section is None:
        return None
    kinds = {k for k, _ in section.tokens}
    if kinds & {"elapsed", "time"} or section.tokens == [("general", "")]:
        return None
    text = _render(section.tokens, abs(number), show_sign and number < 0)
    # 前後の空白は位置合わせのためのもの
    return text.strip() or None


def format_elapsed(value: dt.timedelta, fmt: str = "[h]:mm:ss") -> str:
    """経過時間を [h]:mm などの表示形式どおりの文字列にする。"""
    tokens: List[Token] = []
    try:
        tokens = _parse(fmt)[0].tokens
    except _Unsupported:
        pass
    if not any(k == "elapsed" for k, _ in tokens) or any(
        k not in ("elapsed", "time", "text") for k, _ in tokens
    ):
        tokens = _parse("[h]:mm:ss")[0].tokens
    seconds = int(abs(value).total_seconds() + 0.5)
    unit = {"h": 3600, "m": 60, "s": 1}
    out = []
    for kind, s in tokens:
        if kind == "text":
            out.append(s)
            continue
        n = seconds // unit[s[0]]
        if kind == "time":
            n %= 24 if s[0] == "h" else 60
        out.append(str(n).zfill(len(s)))
    sign = "-" if value < dt.timedelta(0) and seconds else ""
    return sign + "".join(out).strip()


@lru_cache(maxsize=512)
def _parse(fmt: str) -> List[_Section]:
    sections: List[_Section] = []
    tokens: List[Token] = []
    condition: Optional[Tuple[str, Decimal]] = None
    i = 0
    while i < len(fmt):
        ch = fmt[i]
        general = _GENERAL_RE.match(fmt, i)
        if ch == ";":
            sections.append(_Section(tokens, condition))
            tokens, condition = [], None
        elif general:
            tokens.append(("general", ""))
            i = general.end()
            continue
        elif ch == '"':
            end = fmt.find('"', i + 1)
            if end < 0:
                raise _Unsupported
            tokens.append(("text", fmt[i + 1:end]))
            i = end
        elif ch == "\\":
            tokens.append(("text", fmt[i + 1:i + 2]))
            i += 1
        elif ch in "_*":  # 次の文字の幅の空白、次の文字での埋め草。列幅に合わせる飾り
            i += 1
        elif ch == "[":
            end = fmt.find("]", i)
            if end < 0:
                raise _Unsupported
            body = fmt[i + 1:end]
            i = end
            m = _CONDITION_RE.match(body)
            if m:
                condition = (m[1], Decimal(m[2]))
            elif body.startswith("$"):  # [$¥-411] は通貨記号とロケール
                tokens.append(("text", body[1:].rsplit("-", 1)[0]))
            elif _ELAPSED_RE.match(body):
                tokens.append(("elapsed", body.lower()))
            elif not _COLOR_RE.match(body):
                raise _Unsupported
        elif ch in "0#?":
            tokens.append(("digit", ch))
        elif ch == ".":
            tokens.append(("point", ch))
        elif ch == ",":
            tokens.append(("comma", ch))
        elif ch == "%":
            tokens.append(("percent", ch))
        elif ch == "@":
            tokens.append(("general", ""))
        elif ch in "hmsHMS":
            end = i
            while end + 1 < len(fmt) and fmt[end + 1].lower() == ch.lower():
                end += 1
            tokens.append(("time", fmt[i:end + 1].lower()))
            i = end
        elif ch in _PLAIN_SYMBOLS or ord(ch) > 127:
            tokens.append(("text", ch))
        else:
            raise _Unsupported
        i += 1
    sections.append(_Section(tokens, condition))
    return sections


def _select(sections: List[_Section], number: Decimal) -> Tuple[Optional[_Section], bool]:
    """数値に使う区分と、負の数に「-」を付けるかどうか。"""
    if len(sections) == 4:
        sections = sections[:3]  # 4 つ目は文字列用
    if all(s.condition is None for s in sections):
        if number < 0 and len(sections) >= 2:
            return sections[1], False
        if number == 0 and len(sections) == 3:
            return sections[2], False
        return sections[0], True
    for i, section in enumerate(sections):
        if section.condition is not None:
            op, limit = section.condition
            if _COMPARE[op](number, limit):
                # 負の数だけの区分では、符号は表示形式の側で書く
                only_negative = (op == "<" and limit <= 0) or (op in ("<=", "=") and limit < 0)
                return section, not only_negative
        elif i == len(sections) - 1:
            return section, True
        elif i == 0 and number > 0:
            return section, True
        elif i == 1 and number < 0:
            return section, False
    return None, False  # どの条件にも合わない（Excel では #### になる）


def _render(tokens: List[Token], number: Decimal, negative: bool) -> str:
    kinds = [k for k, _ in tokens]
    point = kinds.index("point") if "point" in kinds else len(tokens)
    int_digits = [i for i in range(point) if kinds[i] == "digit"]
    decimals = sum(k == "digit" for k in kinds[point:])

    # 整数部の最後の桁より後ろのカンマは千単位の省略、桁の間のカンマは桁区切り
    commas = [i for i, k in enumerate(kinds) if k == "comma"]
    last_digit = max((i for i, k in enumerate(kinds) if k == "digit"), default=-1)
    scaling = [
        i for i in commas
        if (int_digits and int_digits[-1] < i < point) or i > last_digit >= 0
    ]
    grouping = any(int_digits and int_digits[0] < i < int_digits[-1] for i in commas)
    general = f"{number:f}"  # 桁の指定がないので丸めない
    exponent = 2 * kinds.count("percent") - 3 * len(scaling)
    number = number.scaleb(exponent, _CONTEXT).quantize(
        _TEN ** -decimals, rounding=ROUND_HALF_UP, context=_CONTEXT
    )
    int_text, _, frac_text = f"{number:f}".partition(".")
    int_text = int_text.lstrip("0")

    out: List[str] = []
    # 小数部。# は末尾の 0 を出さない
    position = 0
    for kind, s in tokens[point:]:
        if kind == "digit":
            if s == "0" or frac_text[position:].strip("0"):
                out.append(frac_text[position])
            position += 1
        elif kind != "comma":
            out.append(general if kind == "general" else s)

    # 整数部。右の桁から埋め、いちばん左の桁に残りをすべて入れる
    left: List[str] = []
    count = 0

    def put(digit: str) -> None:
        nonlocal count
        if grouping and count and count % 3 == 0:
            left.append(",")
        left.append(digit)
        count += 1

    rest = int_text
    if not int_digits and point < len(tokens):  # .00 のように整数部の桁がない形式
        left.extend(reversed(rest))
        rest = ""
    for i in range(point - 1, -1, -1):
        kind, s = tokens[i]
        if kind == "digit":
            if rest:
                put(rest[-1])
                rest = rest[:-1]
            elif s == "0":
                put("0")
            if i == int_digits[0]:
                while rest:
                    put(rest[-1])
                    rest = rest[:-1]
        elif kind == "general":
            left.append(general)
        elif kind != "comma":
            left.append(s)
    body = "".join(reversed(left)) + "".join(out)
    # 丸めて 0 になった負の数には符号を付けない
    shown_zero = number == 0 and bool(int_digits or decimals)
    return f"-{body}" if negative and not shown_zero else body
