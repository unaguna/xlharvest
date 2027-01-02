"""Excel ブックを開き、セルの位置を決めて値を読む。"""

from __future__ import annotations

import datetime as dt
import re
import unicodedata
import warnings
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple
from xml.etree.ElementTree import iterparse

import openpyxl
from openpyxl.reader.excel import ExcelReader
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter
from openpyxl.xml.constants import SHEET_MAIN_NS
from openpyxl.worksheet.worksheet import Worksheet

from .config import MAX_COL, MAX_ROW, Bounds, CellSource, Find, SheetSpec, parse_range_ref
from .convert import to_text, with_format
from .errors import HarvestError


def cell_name(row: int, col: int) -> str:
    return f"{get_column_letter(col)}{row}"


class Book:
    def __init__(self, path: Path):
        try:
            with warnings.catch_warnings():
                # データの入力規則などの未対応機能の警告は利用者に関係ないので出さない
                warnings.simplefilter("ignore")
                self.wb = openpyxl.load_workbook(path, data_only=True)
        except Exception as e:  # 壊れたファイル、パスワード付き、xlsx 以外など
            raise HarvestError(f"Excel ファイルとして開けません（{type(e).__name__}: {e}）") from None
        self.path = path
        self._merged: Dict[str, Dict[Tuple[int, int], Bounds]] = {}
        # シート名 -> 計算結果が保存されていない数式セルの (行, 列)。空欄を読んだときに初めて調べる
        self._uncached: Optional[Dict[str, Set[Tuple[int, int]]]] = None

    # ---- sheets ------------------------------------------------------------

    def sheet(self, spec: SheetSpec) -> Worksheet:
        if spec is None:
            # 設定の検証で防いでいる。アクティブシートは回答者次第で変わるので読まない
            raise RuntimeError("読むシートが指定されていません")
        if isinstance(spec, int):
            # Excel のタブの並び（グラフシートも含む）で数える
            names = self.wb.sheetnames
            if spec >= len(names):
                raise HarvestError(f"シート番号 {spec} がありません（シートは {len(names)} 枚）")
            ws = self.wb[names[spec]]
        else:
            if spec not in self.wb.sheetnames:
                raise HarvestError(f"シート {spec!r} がありません（あるシート: {', '.join(self.wb.sheetnames)}）")
            ws = self.wb[spec]
        if not isinstance(ws, Worksheet):
            what = f"シート番号 {spec}（{ws.title!r}）" if isinstance(spec, int) else f"シート {ws.title!r}"
            raise HarvestError(f"{what} はワークシートではありません")
        return ws

    # ---- merged cells --------------------------------------------------------

    def merged_bounds(self, ws: Worksheet, row: int, col: int) -> Optional[Bounds]:
        table = self._merged.get(ws.title)
        if table is None:
            table = {}
            for mr in ws.merged_cells.ranges:
                b = (mr.min_row, mr.min_col, mr.max_row, mr.max_col)
                for r in range(mr.min_row, mr.max_row + 1):
                    for c in range(mr.min_col, mr.max_col + 1):
                        table[(r, c)] = b
            self._merged[ws.title] = table
        return table.get((row, col))

    # ---- reading -----------------------------------------------------------

    def value(self, ws: Worksheet, row: int, col: int) -> Any:
        """1 つのセルの値。結合セルの一部なら、結合範囲の左上の値。

        表示形式で見た目が変わるセルは Displayed を返す。
        """
        merged = self.merged_bounds(ws, row, col)
        if merged is not None:
            row, col = merged[0], merged[1]
        cell = ws.cell(row=row, column=col)
        if cell.value is None:
            self._check_cached(ws, [(row, col)])
            return None
        return _shown(cell)

    def values(self, ws: Worksheet, bounds: Bounds) -> List[Any]:
        """範囲内のセルの値を行優先で並べる（結合セルの左上以外は空になる）。"""
        r1, c1, r2, c2 = bounds
        result: List[Any] = []
        empty: List[Tuple[int, int]] = []
        for r_off, row in enumerate(
            ws.iter_rows(min_row=r1, min_col=c1, max_row=r2, max_col=c2)
        ):
            for c_off, cell in enumerate(row):
                v = _shown(cell)
                if v is None:
                    empty.append((r1 + r_off, c1 + c_off))
                result.append(v)
        if empty:
            self._check_cached(ws, empty)
        return result

    # ---- formula cells without cached values ---------------------------------

    def _check_cached(self, ws: Worksheet, cells: List[Tuple[int, int]]) -> None:
        """空欄として読んだセルが、計算結果の保存されていない数式でないことを確かめる。

        数式セルは Excel が保存した計算結果を読む。Excel で保存されていないファイル
        （スクリプトなどが作ったもの）には計算結果がなく、そのままでは空欄に見えてしまう。
        """
        if self._uncached is None:
            self._uncached = _find_uncached_formulas(self.path)
        uncached = self._uncached.get(ws.title)
        if not uncached:
            return
        hits = [rc for rc in cells if rc in uncached]
        if not hits:
            return
        where = ", ".join(cell_name(r, c) for r, c in hits[:5])
        more = f" ほか（計 {len(hits)} 個）" if len(hits) > 5 else ""
        raise HarvestError(
            f"セル {where}{more} は数式ですが、計算結果が保存されていません。"
            "Excel で開いて保存し直してください"
        )

    # ---- locating ------------------------------------------------------------

    def resolve_name(self, name: str, ws: Worksheet) -> Tuple[Worksheet, Bounds]:
        """名前の定義が指すシートと範囲。"""
        dn = ws.defined_names.get(name) or self.wb.defined_names.get(name)
        if dn is None:
            for other in self.wb.worksheets:
                if name in other.defined_names:
                    dn = other.defined_names[name]
                    break
        if dn is None:
            hint = "（セル番地の書き間違いの可能性もあります）" if _like_cell_ref(name) else ""
            raise HarvestError(f"名前の定義 {name!r} がありません{hint}")
        try:
            destinations = list(dn.destinations)
        except Exception:
            destinations = []
        if not destinations:
            raise HarvestError(f"名前の定義 {name!r} はセルを指していません（{dn.attr_text}）")
        if len(destinations) > 1:
            raise HarvestError(
                f"名前の定義 {name!r} は離れた複数の範囲を指しているので読めません（{dn.attr_text}）"
            )
        sheet_title, ref = destinations[0]
        if sheet_title not in self.wb.sheetnames:
            raise HarvestError(f"名前の定義 {name!r} の参照先シート {sheet_title!r} がありません")
        try:
            bounds = parse_range_ref(ref)
        except ValueError:
            raise HarvestError(f"名前の定義 {name!r} の参照先を読めません（{dn.attr_text}）") from None
        return self.sheet(sheet_title), bounds

    def resolve_cell_name(self, name: str, ws: Worksheet) -> Tuple[Worksheet, int, int]:
        """1 つのセル（か 1 つの結合セル）を指す名前の、シートと左上の位置。"""
        ws, (r1, c1, r2, c2) = self.resolve_name(name, ws)
        if (r1, c1) != (r2, c2):
            merged = self.merged_bounds(ws, r1, c1)
            if merged is None or not _inside(merged, r2, c2):
                raise HarvestError(
                    f"名前の定義 {name!r} は複数のセル（{cell_name(r1, c1)}:{cell_name(r2, c2)}）を指しています。"
                    f"範囲で読むときは {{range: {name}}} と書いてください"
                )
        return ws, r1, c1

    def find(self, ws: Worksheet, find: Find) -> Tuple[Worksheet, int, int]:
        """パターンに一致するセルのシートと位置。within の名前が別のシートを指せば、そのシートを探す。"""
        if isinstance(find.within, str):
            ws, (r1, c1, r2, c2) = self.resolve_name(find.within, ws)
        elif find.within is not None:
            r1, c1, r2, c2 = find.within
        else:
            r1, c1, r2, c2 = ws.min_row, ws.min_column, ws.max_row, ws.max_column
        hits: List[Tuple[int, int]] = []
        for r_off, row in enumerate(
            ws.iter_rows(min_row=r1, min_col=c1, max_row=r2, max_col=c2)
        ):
            for c_off, cell in enumerate(row):
                v = _shown(cell)
                if v is None:
                    continue
                text = to_text(v)
                if text and find.pattern.match(text):
                    hits.append((r1 + r_off, c1 + c_off))
        label = find.pattern.source
        if find.nth is not None:
            if len(hits) < find.nth:
                raise HarvestError(
                    f"{label!r} に一致するセルが {find.nth} 個目までありません（{len(hits)} 個）"
                )
            return (ws, *hits[find.nth - 1])
        if not hits:
            raise HarvestError(f"{label!r} に一致するセルが見つかりません")
        if len(hits) > 1:
            where = ", ".join(cell_name(r, c) for r, c in hits[:5])
            more = " ほか" if len(hits) > 5 else ""
            raise HarvestError(
                f"{label!r} に一致するセルが {len(hits)} 個あります（{where}{more}）。"
                "nth で何番目かを選ぶか、within で範囲を絞ってください"
            )
        return (ws, *hits[0])

    def read(self, src: CellSource, default_sheet: SheetSpec) -> Any:
        """CellSource が指すセルの値を読む。範囲ならリスト。"""
        ws, bounds = self.locate(src, default_sheet)
        if src.is_list:
            return self.values(ws, bounds)
        return self.value(ws, bounds[0], bounds[1])

    def label(self, ws: Worksheet, row: int, col: int, offset: Tuple[int, int]) -> Any:
        """選択肢のセル (row, col) に対応する見出しの値。"""
        r, c = row + offset[0], col + offset[1]
        _check_bounds((r, c, r, c))
        merged = self.merged_bounds(ws, row, col)
        if merged is not None and _inside(merged, r, c):
            # 記入欄と見出しが同じ結合セルだと、記入された「○」などを見出しとして読んでしまう
            raise HarvestError(
                f"見出しの位置 {cell_name(r, c)} が、記入欄 {cell_name(row, col)} と同じ結合セルの内側です。"
                "結合範囲の外まで labels を大きくしてください"
            )
        return self.value(ws, r, c)

    def locate(self, src: CellSource, default_sheet: SheetSpec) -> Tuple[Worksheet, Bounds]:
        """CellSource が指すシートと範囲。1 つのセルなら 1×1 の範囲。"""
        ws = self.sheet(src.sheet if src.sheet is not None else default_sheet)
        dr, dc = src.offset

        if src.range is not None:
            if isinstance(src.range, str):
                ws, (r1, c1, r2, c2) = self.resolve_name(src.range, ws)
            else:
                r1, c1, r2, c2 = src.range
            bounds = (r1 + dr, c1 + dc, r2 + dr, c2 + dc)
            _check_bounds(bounds)
            return ws, bounds

        if isinstance(src.at, str):
            ws, row, col = self.resolve_cell_name(src.at, ws)
        elif src.at is not None:
            row, col = src.at
        elif src.find is not None:
            ws, row, col = self.find(ws, src.find)
        else:
            raise RuntimeError("セルの位置の決め方が実装されていません")

        anchor = self.merged_bounds(ws, row, col) or (row, col, row, col)
        if src.offset_from == "end":
            row, col = anchor[2], anchor[3]
        else:
            row, col = anchor[0], anchor[1]
        row, col = row + dr, col + dc
        if (dr, dc) != (0, 0) and _inside(anchor, row, col):
            # 結合セルの見出しから、同じ結合範囲の内側にずらすと見出し自体を読んでしまう
            r1, c1, r2, c2 = anchor
            hint = "offset_from: end を指定するか、" if src.offset_from == "start" else ""
            raise HarvestError(
                f"ずらした先 {cell_name(row, col)} が、起点の結合セル "
                f"{cell_name(r1, c1)}:{cell_name(r2, c2)} の内側です。"
                f"{hint}結合範囲の外まで offset を大きくしてください"
            )

        rows, cols = src.size if src.size is not None else (1, 1)
        bounds = (row, col, row + rows - 1, col + cols - 1)
        _check_bounds(bounds)
        return ws, bounds


def _shown(cell: Any) -> Any:
    """表示形式を反映したセルの値。"""
    v = cell.value
    if isinstance(v, (int, float, dt.timedelta)):  # 表示形式の参照は遅いので、関係する値だけ
        return with_format(v, cell.number_format)
    return v


def _like_cell_ref(name: str) -> bool:
    """C1O や C13C17、全角の Ｃ３ のように、セル番地を書き間違えたように見える名前か。"""
    return re.fullmatch(r"[A-Za-z]{1,3}[0-9][0-9A-Za-z]*", unicodedata.normalize("NFKC", name)) is not None


def _inside(bounds: Bounds, row: int, col: int) -> bool:
    r1, c1, r2, c2 = bounds
    return r1 <= row <= r2 and c1 <= col <= c2


_C = f"{{{SHEET_MAIN_NS}}}c"
_F = f"{{{SHEET_MAIN_NS}}}f"
_V = f"{{{SHEET_MAIN_NS}}}v"
_ROW = f"{{{SHEET_MAIN_NS}}}row"


def _find_uncached_formulas(path: Path) -> Dict[str, Set[Tuple[int, int]]]:
    """ワークシートごとに、数式があるのに計算結果が保存されていないセルを集める。

    openpyxl は data_only=True でも空文字の計算結果と「結果なし」を区別しないので、
    シートの XML を直接見る。結果が空文字なら Excel は t="str" と空の <v> を書く。
    """
    found: Dict[str, Set[Tuple[int, int]]] = {}
    try:
        reader = ExcelReader(path)
    except Exception:
        return found
    try:
        reader.read_manifest()
        reader.read_workbook()
        for sheet, rel in reader.parser.find_sheets():
            target = rel.target.lstrip("/")
            if target not in reader.valid_files:
                continue
            cells: Set[Tuple[int, int]] = set()
            with reader.archive.open(target) as src:
                row, col = 0, 0
                for event, el in iterparse(src, events=("start", "end")):
                    if el.tag == _ROW:
                        if event == "start":
                            r = el.get("r")
                            row, col = (int(r) if r else row + 1), 0
                        else:
                            el.clear()
                        continue
                    if event != "end" or el.tag != _C:
                        continue
                    ref = el.get("r")
                    if ref:
                        row, col = coordinate_to_tuple(ref)
                    else:
                        col += 1
                    if el.find(_F) is not None and not el.findtext(_V) and el.get("t") != "str":
                        cells.add((row, col))
            if cells:
                found[sheet.name] = cells
    except Exception:
        # 調べられなければ、これまでどおり空欄として扱う
        return found
    finally:
        reader.archive.close()
    return found


def _check_bounds(bounds: Bounds) -> None:
    r1, c1, r2, c2 = bounds
    if r1 < 1 or c1 < 1 or r2 > MAX_ROW or c2 > MAX_COL:
        raise HarvestError("ずらした先がシートの範囲外です")
