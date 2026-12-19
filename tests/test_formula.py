"""数式セルの計算結果が保存されていないときの扱い（issue #5）。"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

from conftest import one


def set_cache(path: Path, ref: str, cell_xml: str) -> Path:
    """Excel が保存したように、セル ref の XML を cell_xml に差し替える。"""
    with zipfile.ZipFile(path) as z:
        items = {n: z.read(n) for n in z.namelist()}
    name = "xl/worksheets/sheet1.xml"
    xml = items[name].decode()
    pattern = re.compile(rf'<c r="{ref}"(?:\s[^>]*)?(?:/>|>.*?</c>)', re.DOTALL)
    xml, n = pattern.subn(cell_xml, xml)
    assert n == 1, xml
    items[name] = xml.encode()
    with zipfile.ZipFile(path, "w") as z:
        for n, data in items.items():
            z.writestr(n, data)
    return path


def test_uncached_formula_is_error(book):
    # openpyxl など Excel 以外で作ったファイルには計算結果がない
    p = book({"S": {"A1": 1, "B1": "=A1*2"}})
    r = one({"cell": "B1"}, p)
    assert r.errors == [("v", "セル B1 は数式ですが、計算結果が保存されていません。Excel で開いて保存し直してください")]
    # 省略可の項目でも空欄にはしない
    assert not one({"cell": "B1", "required": False}, p).ok


def test_uncached_formula_in_range_is_error(book):
    p = book({"S": {"A1": "x", "A2": "=A1", "A3": "=A1"}})
    r = one({"cell": {"range": "A1:A3"}}, p)
    assert not r.ok
    assert "A2, A3" in r.errors[0][1]


def test_uncached_formula_through_merge(book):
    p = book({"S": {"A1": "=1+1"}}, merges={"S": ["A1:B1"]})
    r = one({"cell": "B1"}, p)
    assert not r.ok


def test_cached_formula_value_is_read(book):
    p = book({"S": {"A1": 1, "B1": "=A1*2"}})
    set_cache(p, "B1", '<c r="B1"><f>A1*2</f><v>2</v></c>')
    assert one({"cell": "B1"}, p) == "2"


def test_cached_empty_string_result_is_blank(book):
    # =IF(A1="","",A1) のように空文字を返す数式。Excel は t="str" と空の <v> を保存する
    p = book({"S": {"B1": '=IF(A1="","",A1)'}})
    set_cache(p, "B1", '<c r="B1" t="str"><f>IF(A1="","",A1)</f><v></v></c>')
    assert one({"cell": "B1"}, p) in ("", None)


def test_blank_cells_are_still_blank(book):
    p = book({"S": {"A1": "x"}})
    assert one({"cell": "B2"}, p) in ("", None)
    assert one({"cell": {"range": "A1:B2"}}, p) is not None


def test_uncached_formula_outside_read_cells_is_ignored(book):
    p = book({"S": {"A1": "x", "B1": "=A1"}})
    assert one({"cell": "A1"}, p) == "x"
