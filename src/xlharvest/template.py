"""配布した原本と回答ファイルを比べ、記入欄以外の変更を見つける。"""

from __future__ import annotations

import datetime as dt
import warnings
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, NamedTuple, Optional, Set, Tuple

import openpyxl
from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.worksheet import Worksheet

from . import convert as conv
from .book import Book, cell_name
from .config import Bounds, CellSource, Config
from .errors import ConfigError, HarvestError
from .harvest import check_form
from .numfmt import round_float

MAX_LISTED = 10
"""画面とエラーの理由に並べる変更の数。残りは件数だけにする（--change-report にはすべて出す）"""


@dataclass(frozen=True)
class Change:
    sheet: str
    cell: str
    """回答ファイルでの位置。行の削除だけは原本での位置。シートの増減では空"""
    kind: str
    before: str = ""
    after: str = ""
    detail: str = ""
    """画面用の変更内容。文字列は引用符で囲み、数値や空欄と見分けられるようにする"""

    def __str__(self) -> str:
        where = f"{self.sheet}!{self.cell}" if self.cell else f"シート {self.sheet!r}"
        return f"{where}: {self.detail or self.kind}"


@dataclass
class Comparison:
    changes: List[Change] = field(default_factory=list)
    shifted: Dict[str, str] = field(default_factory=dict)
    """行がずれて別のセルを読んでいるおそれのあるフィールド名 -> 理由"""


def change_lines(changes: List[Change]) -> List[str]:
    lines = [str(c) for c in changes[:MAX_LISTED]]
    if len(changes) > MAX_LISTED:
        lines.append(f"ほか {len(changes) - MAX_LISTED} か所")
    return lines


# ---- reading ---------------------------------------------------------------


class _Cell(NamedTuple):
    key: Tuple[str, Any]
    """比較に使う値。種類を含めるので、True と 1 や、'1' と 1 は区別する"""
    text: str

    def __str__(self) -> str:
        return repr(self.text) if self.key[0] == "text" else self.text

    @property
    def is_formula(self) -> bool:
        return self.key[0] == "formula"


@dataclass
class _Sheet:
    cells: Dict[Tuple[int, int], _Cell]
    merges: Set[Bounds]

    def rows(self) -> Dict[int, Dict[int, _Cell]]:
        result: Dict[int, Dict[int, _Cell]] = {}
        for (r, c), cell in self.cells.items():
            result.setdefault(r, {})[c] = cell
        return result


def _cell(value: Any, epoch: dt.datetime) -> Optional[_Cell]:
    """セルの中身。空欄（空文字も含む）なら None。"""
    if isinstance(value, ArrayFormula):
        return _Cell(("formula", (value.ref, value.text)), f"配列数式 {value.text}（{value.ref}）")
    if isinstance(value, DataTableFormula):
        attrs = tuple(sorted((k, str(v)) for k, v in dict(value).items()))
        return _Cell(("formula", attrs), f"データテーブル {value.ref}")
    if value is None:
        return None
    if isinstance(value, bool):
        return _Cell(("bool", value), conv.to_text(value))
    if isinstance(value, (dt.date, dt.time, dt.timedelta)):
        # 日付かどうかは表示形式で決まるので、中身の数値で比べる
        return _Cell(("number", round_float(float(to_excel(value, epoch)))), conv.to_text(value))
    if isinstance(value, (int, float)):
        return _Cell(("number", round_float(float(value))), conv.to_text(value))
    text = str(value).replace("_x000D_", "").replace("\r\n", "\n")
    if not text:
        return None
    if text.startswith("=") and len(text) > 1:
        # 「=」で始めると、変更の一覧の CSV を Excel で開いたときに計算されてしまう
        return _Cell(("formula", text), f"数式 {text}")
    return _Cell(("text", text), text)


def _read(path: Path) -> Dict[str, Optional[_Sheet]]:
    """シート名 -> 中身（数式は計算結果でなく式）。グラフシートは None。"""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(path)
    sheets: Dict[str, Optional[_Sheet]] = {}
    for name in wb.sheetnames:
        ws = wb[name]
        if not isinstance(ws, Worksheet):
            sheets[name] = None
            continue
        cells = {}
        # iter_rows は、離れた場所に 1 つ書き込まれただけでも間の空欄をすべて作ってしまう
        for pos, c in ws._cells.items():
            cell = _cell(c.value, wb.epoch)
            if cell is not None:
                cells[pos] = cell
        merges = {(m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges}
        sheets[name] = _Sheet(cells, merges)
    return sheets


# ---- areas not compared ------------------------------------------------------


class _Skip:
    """1 枚のシートで比べない範囲（記入欄と ignore）。位置は原本でのもの。"""

    def __init__(self) -> None:
        self.inputs: List[Bounds] = []
        self.ignored: List[Bounds] = []
        self._spans: Dict[int, List[Tuple[int, int]]] = {}

    def covers(self, row: int, col: int) -> bool:
        spans = self._spans.get(row)
        if spans is None:
            spans = [(c1, c2) for r1, c1, r2, c2 in self.inputs + self.ignored if r1 <= row <= r2]
            self._spans[row] = spans
        return any(c1 <= col <= c2 for c1, c2 in spans)

    def ignores(self, b: Bounds) -> bool:
        return any(r1 <= b[0] and c1 <= b[1] and b[2] <= r2 and b[3] <= c2 for r1, c1, r2, c2 in self.ignored)


# ---- matching rows -------------------------------------------------------------

# 行の対応付けのコスト。1 行の書き換え（_ROW まで）が「削除して挿入」より常に安く、
# 下に見出しのある 1 行の挿入は「2 行の書き換え」より安くなるように決めてある
_CELL, _ROW, _GAP, _TAIL = 20, 30, 21, 10
_BAND = 50
"""対応を探すずれの幅（行）"""
_MAX_ROWS = 5000
"""これより長いシートは時間がかかるので、番地どおりに比べる"""


class _RowMap:
    """原本の行と回答の行の対応。"""

    def __init__(self, pairs: Optional[Dict[int, int]] = None,
                 inserted: Tuple[int, ...] = (), deleted: Tuple[int, ...] = ()):
        self._to = pairs or {}
        self._back = {j: i for i, j in self._to.items()}
        # 対応表より先の行は、最後のずれのまま続くとみなす
        self._delta = len(inserted) - len(deleted)
        self.inserted = inserted
        self.deleted = deleted

    @property
    def shifted(self) -> bool:
        return bool(self.inserted or self.deleted)

    def to_answer(self, row: int) -> Optional[int]:
        if row in self._to:
            return self._to[row]
        if row in self.deleted:
            return None
        return row + self._delta

    def to_template(self, row: int) -> Optional[int]:
        if row in self._back:
            return self._back[row]
        if row in self.inserted:
            return None
        return row - self._delta


def _match_rows(a: _Sheet, b: _Sheet, skip: _Skip) -> _RowMap:
    """行の挿入・削除を考えて、違いが最も少なくなる対応を選ぶ（幅を限った編集距離）。"""
    rows_a = {
        r: {c: cell for c, cell in cells.items() if not skip.covers(r, c)} for r, cells in a.rows().items()
    }
    rows_a = {r: cells for r, cells in rows_a.items() if cells}
    rows_b = b.rows()
    last_a = max([0, *rows_a, *(area[2] for area in skip.inputs)])
    if last_a > _MAX_ROWS:
        return _RowMap()
    size = max([last_a, *(r for r in rows_b if r <= last_a + _BAND)])

    def same(x: Optional[_Cell], y: Optional[_Cell]) -> bool:
        if x is None or y is None:
            return x is y
        # 行がずれると Excel は数式の参照先も書き換えるので、数式どうしは同じとみなす
        return x.key == y.key or (x.is_formula and y.is_formula)

    def cost(i: int, j: int) -> int:
        x, y = rows_a.get(i, {}), rows_b.get(j, {})
        total = 0
        for c in x.keys() | y.keys():
            if not same(x.get(c), y.get(c)) and not skip.covers(i, c):
                total += _CELL
                if total >= _ROW:
                    return _ROW
        return total

    if all(cost(r, r) == 0 for r in range(1, size + 1)):
        return _RowMap()

    PAIR, INSERT, DELETE = 0, 1, 2
    steps: Dict[Tuple[int, int], int] = {}
    previous: Dict[int, int] = {}
    for i in range(size + 1):
        current: Dict[int, int] = {}
        for j in range(max(0, i - _BAND), min(size, i + _BAND) + 1):
            if i == j == 0:
                current[j] = 0
                continue
            options = []
            if i > 0 and j - 1 in previous:
                options.append((previous[j - 1] + cost(i, j), PAIR))
            if j - 1 in current:
                tail = i == size and j not in rows_b
                options.append((current[j - 1] + (_TAIL if tail else _GAP), INSERT))
            if i > 0 and j in previous:
                tail = j == size and i not in rows_a
                options.append((previous[j] + (_TAIL if tail else _GAP), DELETE))
            # 同点なら対応する行を優先する。挿入の位置が決まらないときは上のほうになり、
            # ずれたおそれのある記入欄を広めに拾う
            current[j], steps[i, j] = min(options)
        previous = current

    pairs: Dict[int, int] = {}
    inserted: List[int] = []
    deleted: List[int] = []
    i = j = size
    while (i, j) != (0, 0):
        step = steps[i, j]
        if step == PAIR:
            pairs[i] = j
            i, j = i - 1, j - 1
        elif step == INSERT:
            if i < size or j in rows_b:  # 末尾の空行は、削除のぶん下が空いただけ
                inserted.append(j)
            j -= 1
        else:
            if j < size or i in rows_a:  # 末尾の空行は、挿入のぶん押し出されただけ
                deleted.append(i)
            i -= 1
    return _RowMap(pairs, tuple(reversed(inserted)), tuple(reversed(deleted)))


def _runs(rows: Tuple[int, ...]) -> List[Tuple[int, int]]:
    """[8, 9, 12] -> [(8, 9), (12, 12)]"""
    runs: List[Tuple[int, int]] = []
    for r in rows:
        if runs and runs[-1][1] == r - 1:
            runs[-1] = (runs[-1][0], r)
        else:
            runs.append((r, r))
    return runs


# ---- comparing -------------------------------------------------------------------


def _bounds_name(b: Bounds) -> str:
    return f"{cell_name(b[0], b[1])}:{cell_name(b[2], b[3])}"


class Template:
    """配布した原本。設定のフィールドの位置を原本の上で決め、記入欄とする。"""

    def __init__(self, config: Config):
        spec = config.template
        assert spec is not None
        try:
            book = Book(spec.file)
            self._sheets = _read(spec.file)
        except HarvestError as e:
            raise ConfigError([f"template: 原本 {spec.file} を読めません: {e}"]) from None
        errors = [f"template: 原本が form_check に合いません: {reason}" for reason in check_form(config, book)]
        self._skip: Dict[str, _Skip] = {name: _Skip() for name in self._sheets}
        self._fixed: List[Tuple[str, str, Bounds]] = []
        """番地で指定したフィールドの (名前, シート, 範囲)。行がずれると別のセルを読む"""

        for f in config.fields:
            if not isinstance(f.source, CellSource):
                continue
            try:
                ws, bounds = book.locate(f.source, config.sheet)
            except HarvestError as e:
                errors.append(f"template: 原本で {f.name} の位置が決まりません: {e}")
                continue
            self._skip[ws.title].inputs.append(bounds)
            self._skip[ws.title].inputs.extend(
                m for m in self._merges(ws.title) if _overlaps(m, bounds)
            )
            if isinstance(f.source.at, tuple) or isinstance(f.source.range, tuple):
                self._fixed.append((f.name, ws.title, bounds))

        for i, item in enumerate(spec.ignore):
            try:
                ws = book.sheet(item.sheet if item.sheet is not None else config.sheet) \
                    if item.sheet is not None or config.sheet is not None else book.wb.worksheets[0]
                bounds = item.range
                if isinstance(bounds, str):
                    ws, bounds = book.resolve_name(bounds, ws)
            except HarvestError as e:
                errors.append(f"template.ignore[{i}]: {e}")
                continue
            self._skip[ws.title].ignored.append(bounds)
        if errors:
            raise ConfigError(errors)

    def _merges(self, sheet: str) -> Set[Bounds]:
        s = self._sheets[sheet]
        return s.merges if s is not None else set()

    def compare(self, path: Path) -> Comparison:
        try:
            answer = _read(path)
        except Exception as e:
            raise HarvestError(f"原本と比べられません（{type(e).__name__}: {e}）") from None
        result = Comparison()
        matched: Dict[str, _RowMap] = {}
        for name, a in self._sheets.items():
            b = answer.get(name)
            if a is not None and b is not None:  # グラフシートは有無だけを比べる
                matched[name] = _match_rows(a, b, self._skip[name])
        any_shift = any(rows.shifted for rows in matched.values())
        for name, a in self._sheets.items():
            b = answer.get(name)
            if name not in answer:
                result.changes.append(Change(name, "", "シートの削除"))
            elif a is not None and b is not None:
                result.changes.extend(self._compare_sheet(name, a, b, matched[name], any_shift))
        for name in answer:
            if name not in self._sheets:
                result.changes.append(Change(name, "", "シートの追加"))

        for field_name, sheet, (r1, _, r2, _) in self._fixed:
            rows = matched.get(sheet)
            if rows is not None and rows.shifted and any(rows.to_answer(r) != r for r in range(r1, r2 + 1)):
                result.shifted[field_name] = (
                    f"シート {sheet!r} の行が挿入か削除でずれていて、別のセルを読んでいるおそれがあります"
                )
        return result

    def _compare_sheet(self, name: str, a: _Sheet, b: _Sheet, rows: _RowMap, any_shift: bool) -> List[Change]:
        skip = self._skip[name]
        found: List[Tuple[Tuple[int, int], Change]] = []
        for kind, moved in (("行の挿入", rows.inserted), ("行の削除", rows.deleted)):
            for first, last in _runs(moved):
                found.append(((first, 0), Change(name, f"{first}:{last}", f"{kind}（{last - first + 1} 行）")))

        # 原本の位置 -> (原本の中身, 回答の中身)
        both: Dict[Tuple[int, int], List[Optional[_Cell]]] = {}
        for (r, c), cell in a.cells.items():
            j = rows.to_answer(r)
            if j is not None and not skip.covers(r, c):
                both[j, c] = [cell, None]
        for (j, c), cell in b.cells.items():
            i = rows.to_template(j)
            if i is not None and not skip.covers(i, c):
                both.setdefault((j, c), [None, None])[1] = cell
        for (j, c), (x, y) in both.items():
            if x is not None and y is not None:
                if x.key == y.key:
                    continue
                if any_shift and x.is_formula and y.is_formula:
                    continue  # 参照先が書き換わっただけかもしれない
            formula = (x is not None and x.is_formula) or (y is not None and y.is_formula)
            found.append(((j, c), Change(
                name, cell_name(j, c), "数式" if formula else "値",
                x.text if x is not None else "", y.text if y is not None else "",
                f"{x or '（空欄）'} → {y or '（空欄）'}",
            )))

        expected: Set[Bounds] = set()
        for m in a.merges:
            r1, r2 = rows.to_answer(m[0]), rows.to_answer(m[2])
            if r1 is None or r2 is None:
                continue
            expected.add((r1, m[1], r2, m[3]))
        for kind, merges in (("結合の解除", expected - b.merges), ("セルの結合", b.merges - expected)):
            for m in merges:
                i1, i2 = rows.to_template(m[0]), rows.to_template(m[2])
                if i1 is None or i2 is None or skip.ignores((i1, m[1], i2, m[3])):
                    continue
                found.append(((m[0], m[1]), Change(name, _bounds_name(m), kind)))
        found.sort(key=lambda item: (item[0], item[1].kind))
        return [change for _, change in found]


def _overlaps(a: Bounds, b: Bounds) -> bool:
    return a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]
