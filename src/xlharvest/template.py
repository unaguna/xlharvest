"""配布した原本と回答ファイルを比べ、記入欄以外の変更を見つける。"""

from __future__ import annotations

import datetime as dt
import warnings
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, List, NamedTuple, Optional, Set, Tuple

import openpyxl
from openpyxl.utils.cell import get_column_letter
from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.worksheet import Worksheet

from . import convert as conv
from .book import Book, cell_name
from .config import Bounds, CellSource, Config
from .drawings import Drawings, Shape, read_drawings
from .errors import ConfigError, HarvestError
from .harvest import check_form
from .numfmt import round_float

MAX_LISTED = 10
"""画面とエラーの理由に並べる変更の数。残りは件数だけにする（--change-report にはすべて出す）"""


@dataclass(frozen=True)
class Change:
    sheet: str
    cell: str
    """回答ファイルでの位置。行・列の削除だけは原本での位置。シートの増減では空"""
    kind: str
    before: str = ""
    after: str = ""
    detail: str = ""
    """画面用の変更内容。文字列は引用符で囲み、数値や空欄と見分けられるようにする"""

    def __str__(self) -> str:
        where = f"{self.sheet}!{self.cell}" if self.cell else f"シート {self.sheet!r}"
        detail = (self.detail or self.kind).replace("\n", " ")  # 図形の中の文字は改行を含むことがある
        return f"{where}: {detail}"


@dataclass
class Comparison:
    changes: List[Change] = field(default_factory=list)
    shifted: Dict[str, str] = field(default_factory=dict)
    """行や列がずれて別のセルを読んでいるおそれのあるフィールド名 -> 理由"""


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
    drawings: Drawings = field(default_factory=Drawings)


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
    drawings = read_drawings(path)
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
        sheets[name] = _Sheet(cells, merges, drawings.get(name, Drawings()))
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


# ---- matching rows and columns -------------------------------------------------

# 行（列）の対応付けのコスト。次の関係になるように決めてある
# - 1 行の書き換え（_LINE まで）は「削除して挿入」より安い
# - 下に中身のある行が 1 行でもあれば、2 行までの挿入は「元の行が消えて別の行に現れた」より安い
# - 中身のある行の挿入（_CELL を足す）は、空の行への書き込みより高い
_CELL, _LINE, _GAP, _TAIL = 20_000, 40_000, 21_000, 8_000
_HINT = 1
"""中身だけでは位置が決まらないときの手がかり（結合の端）の重み。同点を分けるだけの大きさにする"""
_BAND = 50
"""対応を探すずれの幅（行・列）"""
_MAX_ROWS = 5000
"""これより長いシートは時間がかかるので、番地どおりに比べる"""

_ROUNDS = 6
"""行と列の対応を交互に決め直す回数の上限"""

_Lines = Dict[int, Dict[int, _Cell]]
"""行（列）の番号 -> その中の位置 -> 中身"""


def _runs(rows: Tuple[int, ...]) -> List[Tuple[int, int]]:
    """[8, 9, 12] -> [(8, 9), (12, 12)]"""
    runs: List[Tuple[int, int]] = []
    for r in rows:
        if runs and runs[-1][1] == r - 1:
            runs[-1] = (runs[-1][0], r)
        else:
            runs.append((r, r))
    return runs


class _LineMap:
    """原本の行（列）と回答の行（列）の対応。"""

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

    def moves(self, first: int, last: int) -> bool:
        """原本の first〜last のどれかが、回答では別の番号になっているか。"""
        return self.shifted and any(self.to_answer(n) != n for n in range(first, last + 1))

    def to_answer(self, line: int) -> Optional[int]:
        if line in self._to:
            return self._to[line]
        if line in self.deleted:
            return None
        return line + self._delta

    def to_template(self, line: int) -> Optional[int]:
        if line in self._back:
            return self._back[line]
        if line in self.inserted:
            return None
        return line - self._delta


@dataclass(frozen=True)
class _Grid:
    """行と列の対応の組。"""

    rows: _LineMap = _LineMap()
    cols: _LineMap = _LineMap()

    @property
    def shifted(self) -> bool:
        return self.rows.shifted or self.cols.shifted

    @property
    def signature(self) -> Tuple[Tuple[int, ...], ...]:
        return self.rows.inserted, self.rows.deleted, self.cols.inserted, self.cols.deleted

    @property
    def cost(self) -> int:
        """挿入・削除のコスト。末尾の行が押し出されるぶんも含む。"""
        return (_GAP + _TAIL) * sum(map(len, self.signature))

    def to_answer(self, row: int, col: int) -> Optional[Tuple[int, int]]:
        r, c = self.rows.to_answer(row), self.cols.to_answer(col)
        return None if r is None or c is None else (r, c)

    def to_template(self, row: int, col: int) -> Optional[Tuple[int, int]]:
        r, c = self.rows.to_template(row), self.cols.to_template(col)
        return None if r is None or c is None else (r, c)


def _same(x: Optional[_Cell], y: Optional[_Cell]) -> bool:
    if x is None or y is None:
        return x is y
    # 行や列がずれると Excel は数式の参照先も書き換えるので、数式どうしは同じとみなす
    return x.key == y.key or (x.is_formula and y.is_formula)


def _match_sheet(a: _Sheet, b: _Sheet, skip: _Skip) -> _Grid:
    """行と列の挿入・削除を考えて、違いが最も少なくなる対応を選ぶ。"""
    fixed = {pos: cell for pos, cell in a.cells.items() if not skip.covers(*pos)}
    last_row = max([0, *(r for r, _ in fixed), *(area[2] for area in skip.inputs)])
    last_col = max([0, *(c for _, c in fixed), *(area[3] for area in skip.inputs)])
    if last_row > _MAX_ROWS:
        return _Grid()

    def leftover(grid: _Grid) -> int:
        """対応を決めたあとに残る違いと、挿入・削除の量。"""
        total = grid.cost
        seen = set()
        filled = set()  # 挿入された行・列のうち、中身のあるもの
        for (r, c), y in b.cells.items():
            pos = grid.to_template(r, c)
            if pos is None:
                filled.add(("row", r) if grid.rows.to_template(r) is None else ("col", c))
                continue
            if skip.covers(*pos):
                continue
            seen.add(pos)
            if not _same(fixed.get(pos), y):
                total += _CELL
        for pos in fixed:
            if pos not in seen and grid.to_answer(*pos) is not None:
                total += _CELL
        return total + _CELL * len(filled)

    if leftover(_Grid()) <= _GAP + _TAIL:  # 1 行の挿入とみなしても、これより少なくはならない
        return _Grid()

    def edges(merges: Set[Bounds], first: int, last: int) -> Dict[int, Tuple[int, int]]:
        """行（列）の番号 -> そこで始まる結合と終わる結合の数。"""
        counts: Dict[int, Tuple[int, int]] = {}
        for m in merges:
            starts, ends = counts.get(m[first], (0, 0))
            counts[m[first]] = (starts + 1, ends)
            starts, ends = counts.get(m[last], (0, 0))
            counts[m[last]] = (starts, ends + 1)
        return counts

    row_edges = edges(a.merges, 0, 2), edges(b.merges, 0, 2)
    col_edges = edges(a.merges, 1, 3), edges(b.merges, 1, 3)

    def match_rows(cols: _LineMap) -> _LineMap:
        lines_a: _Lines = {}
        lines_b: _Lines = {}
        for (r, c), cell in fixed.items():
            if cols.to_answer(c) is not None:
                lines_a.setdefault(r, {})[c] = cell
        for (r, c), cell in b.cells.items():
            i = cols.to_template(c)
            if i is not None:
                lines_b.setdefault(r, {})[i] = cell
        return _match_lines(lines_a, lines_b, last_row, skip.covers, row_edges)

    def match_cols(rows: _LineMap) -> _LineMap:
        lines_a: _Lines = {}
        lines_b: _Lines = {}
        for (r, c), cell in fixed.items():
            if rows.to_answer(r) is not None:
                lines_a.setdefault(c, {})[r] = cell
        for (r, c), cell in b.cells.items():
            i = rows.to_template(r)
            if i is not None:
                lines_b.setdefault(c, {})[i] = cell
        return _match_lines(lines_a, lines_b, last_col, lambda c, r: skip.covers(r, c), col_edges)

    # 行と列の両方がずれていることもあるので、片方の対応を使ってもう片方を決めることを繰り返す。
    # どちらを先にするとうまくいくかは用紙によるので、両方試す
    candidates = [_Grid()]
    for rows_first in (True, False):
        grid = _Grid()
        for step in range(_ROUNDS):
            if (step % 2 == 0) == rows_first:
                updated = _Grid(match_rows(grid.cols), grid.cols)
            else:
                updated = _Grid(grid.rows, match_cols(grid.rows))
            candidates.append(updated)
            if step > 0 and updated.signature == grid.signature:
                break
            grid = updated
            if leftover(grid) == grid.cost:
                return grid  # 挿入・削除だけで説明がついた
    return min(candidates, key=leftover)


def _match_lines(
    lines_a: _Lines, lines_b: _Lines, last: int, covers: Callable[[int, int], bool],
    edges: Tuple[Dict[int, Tuple[int, int]], Dict[int, Tuple[int, int]]],
) -> _LineMap:
    """行（列）の対応を、幅を限った編集距離で決める。

    last は原本で中身か記入欄のある最後の行（列）。edges は原本と回答の、結合の端がある行（列）。
    """
    edges_a, edges_b = edges
    size = max([last, *(n for n in lines_b if n <= last + _BAND)])

    def cost(i: int, j: int) -> int:
        x, y = lines_a.get(i, {}), lines_b.get(j, {})
        total = 0 if edges_a.get(i) == edges_b.get(j) else _HINT
        for n in x.keys() | y.keys():
            if not _same(x.get(n), y.get(n)) and not covers(i, n):
                total += _CELL
                if total >= _LINE:
                    return _LINE
        return total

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
                gap = _GAP + _CELL if j in lines_b else _TAIL if i == size else _GAP
                options.append((current[j - 1] + gap, INSERT))
            if i > 0 and j in previous:
                tail = j == size and i not in lines_a
                options.append((previous[j] + (_TAIL if tail else _GAP), DELETE))
            # 同点なら対応する行を優先する。挿入の位置が決まらないときは上（左）のほうになり、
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
            if i < size or j in lines_b:  # 末尾の空行は、削除のぶん下が空いただけ
                inserted.append(j)
            j -= 1
        else:
            if j < size or i in lines_a:  # 末尾の空行は、挿入のぶん押し出されただけ
                deleted.append(i)
            i -= 1
    return _LineMap(pairs, tuple(reversed(inserted)), tuple(reversed(deleted)))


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
        except Exception as e:  # 図形などの部品だけが壊れているとき
            raise ConfigError([f"template: 原本 {spec.file} を読めません（{type(e).__name__}: {e}）"]) from None
        errors = [f"template: 原本が form_check に合いません: {reason}" for reason in check_form(config, book)]
        self._skip: Dict[str, _Skip] = {name: _Skip() for name in self._sheets}
        self._fixed: List[Tuple[str, str, Bounds]] = []
        """番地で指定したフィールドの (名前, シート, 範囲)。行や列がずれると別のセルを読む"""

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
        matched: Dict[str, _Grid] = {}
        for name, a in self._sheets.items():
            b = answer.get(name)
            if a is not None and b is not None:  # グラフシートは有無だけを比べる
                matched[name] = _match_sheet(a, b, self._skip[name])
        any_shift = any(grid.shifted for grid in matched.values())
        for name, a in self._sheets.items():
            b = answer.get(name)
            if name not in answer:
                result.changes.append(Change(name, "", "シートの削除"))
            elif a is not None and b is not None:
                result.changes.extend(self._compare_sheet(name, a, b, matched[name], any_shift))
        for name in answer:
            if name not in self._sheets:
                result.changes.append(Change(name, "", "シートの追加"))

        for field_name, sheet, (r1, c1, r2, c2) in self._fixed:
            grid = matched.get(sheet)
            if grid is None:
                continue
            moved = [what for what, line_map, first, last in (("行", grid.rows, r1, r2), ("列", grid.cols, c1, c2))
                     if line_map.moves(first, last)]
            if moved:
                result.shifted[field_name] = (
                    f"シート {sheet!r} の{'と'.join(moved)}が挿入か削除でずれていて、別のセルを読んでいるおそれがあります"
                )
        return result

    def _compare_sheet(self, name: str, a: _Sheet, b: _Sheet, grid: _Grid, any_shift: bool) -> List[Change]:
        skip = self._skip[name]
        found: List[Tuple[Tuple[int, int], Change]] = []
        for what, line_map, label in (("行", grid.rows, str), ("列", grid.cols, get_column_letter)):
            for kind, moved in (("挿入", line_map.inserted), ("削除", line_map.deleted)):
                for first, last in _runs(moved):
                    found.append(((first, 0) if what == "行" else (0, first), Change(
                        name, f"{label(first)}:{label(last)}", f"{what}の{kind}（{last - first + 1} {what}）")))

        # 回答での位置 -> (原本の中身, 回答の中身)
        both: Dict[Tuple[int, int], List[Optional[_Cell]]] = {}
        for (r, c), cell in a.cells.items():
            pos = grid.to_answer(r, c)
            if pos is not None and not skip.covers(r, c):
                both[pos] = [cell, None]
        for (r, c), cell in b.cells.items():
            origin = grid.to_template(r, c)
            if origin is not None and not skip.covers(*origin):
                both.setdefault((r, c), [None, None])[1] = cell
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
            start, end = grid.to_answer(m[0], m[1]), grid.to_answer(m[2], m[3])
            if start is not None and end is not None:
                expected.add((*start, *end))
        for kind, merges in (("結合の解除", expected - b.merges), ("セルの結合", b.merges - expected)):
            for m in merges:
                start, end = grid.to_template(m[0], m[1]), grid.to_template(m[2], m[3])
                if start is None or end is None or skip.ignores((*start, *end)):
                    continue
                found.append(((m[0], m[1]), Change(name, _bounds_name(m), kind)))
        found.extend(_compare_comments(name, a.drawings.comments, b.drawings.comments, grid, skip))
        found.extend(_compare_shapes(name, a.drawings.shapes, b.drawings.shapes, grid, skip))
        found.sort(key=lambda item: (item[0], item[1].kind))
        return [change for _, change in found]


def _overlaps(a: Bounds, b: Bounds) -> bool:
    return a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]


# ---- drawings ----------------------------------------------------------------------

_Found = List[Tuple[Tuple[int, int], Change]]


def _compare_comments(
    sheet: str, a: Dict[Tuple[int, int], str], b: Dict[Tuple[int, int], str], grid: _Grid, skip: _Skip
) -> _Found:
    """コメントの違い。記入欄に付いたものも対象にする。"""
    expected: Dict[Tuple[int, int], str] = {}
    found: _Found = []
    for pos, text in a.items():
        if skip.ignores((*pos, *pos)):
            continue
        # 行や列ごと消えたコメントは、もとの位置で知らせる
        moved = grid.to_answer(*pos)
        if moved is None:
            found.append((pos, _drawing_change(sheet, cell_name(*pos), "コメントの削除", text, "")))
        else:
            expected[moved] = text
    for pos in expected.keys() | b.keys():
        before, after = expected.get(pos), b.get(pos)
        if before == after:
            continue
        origin = grid.to_template(*pos)
        if origin is not None and skip.ignores((*origin, *origin)):
            continue
        kind = "追加" if before is None else "削除" if after is None else "変更"
        found.append((pos, _drawing_change(sheet, cell_name(*pos), f"コメントの{kind}", before or "", after or "")))
    return found


def _drawing_change(sheet: str, cell: str, kind: str, before: str, after: str) -> Change:
    shown = f"{before!r} → {after!r}" if before and after else repr(before or after) if before or after else ""
    return Change(sheet, cell, kind, before, after, f"{kind}（{shown}）" if shown else kind)


def _compare_shapes(sheet: str, a: List[Shape], b: List[Shape], grid: _Grid, skip: _Skip) -> _Found:
    """図形などの増減・移動と、中の文字の違い。記入欄の上に置かれたものも対象にする。"""

    def places(shape: Shape) -> List[Optional[Tuple[int, int]]]:
        """原本の図形が、手を加えられていなければある位置。

        行や列の挿入につれて動くかどうかは図形の設定によるので、動いた位置と元の位置の両方を認める。
        """
        if shape.start is None:
            return [None]
        return [p for p in (grid.to_answer(*shape.start), shape.start) if p is not None]

    def distance(x: Shape, y: Shape) -> int:
        if x.start is None or y.start is None:
            return 0 if x.start == y.start else _FAR
        row, col = y.start
        return min(max(abs(row - p[0]), abs(col - p[1])) for p in places(x) if p is not None)

    before = [s for s in a if s.start is None or not skip.ignores((*s.start, *s.start))]
    after = []
    for shape in b:
        origin = None if shape.start is None else grid.to_template(*shape.start)
        if origin is None or not skip.ignores((*origin, *origin)):
            after.append(shape)

    # 条件のきついものから順に、同じ図形を組にしていく。Excel 以外で保存すると名前が変わることが
    # あるので、名前が違っても中の文字と位置が同じなら同じ図形とみなす
    pairs: List[Tuple[Shape, Shape]] = []
    for near, key in (
        (True, lambda s: (s.family, s.name, s.text)),
        (True, lambda s: (s.family, s.text)),
        (False, lambda s: (s.family, s.name, s.text)),
        (True, lambda s: (s.family, s.name)),
        (False, lambda s: (s.family, s.text) if s.text else None),
        (False, lambda s: (s.family, s.name) if s.name else None),
    ):
        groups: Dict[Any, List[Shape]] = {}
        for shape in after:
            groups.setdefault(key(shape), []).append(shape)
        rest = []
        for shape in before:
            group = groups.get(key(shape)) if key(shape) is not None else None
            best = min(group, key=lambda y: distance(shape, y)) if group else None
            if best is None or (near and distance(shape, best) > _NEAR):
                rest.append(shape)
                continue
            pairs.append((shape, best))
            group.remove(best)
        before = rest
        after = [shape for group in groups.values() for shape in group]

    found: _Found = []
    for x, y in pairs:
        if x.text != y.text:
            detail = f"{y.family}の変更（{x} → {y}）"
            found.append((y.start or (0, 0), Change(sheet, _area(y), f"{y.family}の変更", str(x), str(y), detail)))
        elif distance(x, y) > _NEAR:
            detail = f"{y.family}の移動（{y}、もとは {_area(x) or '位置なし'}）"
            found.append((y.start or (0, 0), Change(sheet, _area(y), f"{y.family}の移動", _area(x), _area(y), detail)))
    for shape in before:
        found.append((shape.start or (0, 0), Change(
            sheet, _area(shape), f"{shape.family}の削除", str(shape), "", _about(f"{shape.family}の削除", shape))))
    for shape in after:
        found.append((shape.start or (0, 0), Change(
            sheet, _area(shape), f"{shape.family}の追加", "", str(shape), _about(f"{shape.family}の追加", shape))))
    return found


_NEAR = 1
"""置かれたセルがこれ以内の違いなら、動かしていないとみなす。列幅の違いなどで隣のセルになることがある"""
_FAR = 1 << 30


def _about(kind: str, shape: Shape) -> str:
    return kind if str(shape) == shape.family else f"{kind}（{shape}）"


def _area(shape: Shape) -> str:
    if shape.start is None:
        return ""
    if shape.end is None or shape.end == shape.start:
        return cell_name(*shape.start)
    return _bounds_name((*shape.start, *shape.end))
