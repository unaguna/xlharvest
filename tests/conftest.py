from __future__ import annotations

from pathlib import Path
from typing import Callable, Dict, List, Optional

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from xlharvest.config import parse_config
from xlharvest.harvest import harvest_file
from xlharvest.inputs import InputFile


def build_book(
    path: Path,
    sheets: Dict[str, Dict[str, object]],
    merges: Optional[Dict[str, List[str]]] = None,
    names: Optional[Dict[str, str]] = None,
    active: int = 0,
) -> Path:
    """sheets = {シート名: {セル番地: 値}} からブックを作る。active 番目のシートがアクティブ。"""
    wb = Workbook()
    wb.remove(wb.active)
    for title, cells in sheets.items():
        ws = wb.create_sheet(title)
        for ref, value in cells.items():
            ws[ref] = value
        for rng in (merges or {}).get(title, []):
            ws.merge_cells(rng)
    for name, ref in (names or {}).items():
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    wb.active = active
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


@pytest.fixture
def book(tmp_path: Path) -> Callable[..., Path]:
    def make(sheets, name="form.xlsx", **kw) -> Path:
        return build_book(tmp_path / name, sheets, **kw)

    return make


def run(config_data: dict, path: Path, rel: Optional[str] = None):
    # sheet を省略した設定は通らないので、テストでは既定で先頭のシートを読む
    config = parse_config({"sheet": 0, **config_data})
    return harvest_file(config, InputFile(path, str(path), rel or path.name))


def one(field: dict, path: Path, **top):
    """フィールド 1 つの設定で取り出した値（エラーなら FileResult を返す）。"""
    data = {"source_field": None, "fields": [{"name": "v", **field}], **top}
    result = run(data, path)
    if result.ok:
        return result.record["v"]
    return result
