"""数値の表示形式を string 型などに反映する（issue #9）。"""

from __future__ import annotations

import datetime as dt

import pytest
from openpyxl import load_workbook

from conftest import one
from test_formula import set_cache
from xlharvest.convert import convert
from xlharvest.numfmt import format_elapsed, format_number

ACCOUNTING = '_ "¥"* #,##0_ ;_ "¥"* \\-#,##0_ ;_ "¥"* "-"_ ;_ @_ '
POSTAL = "[<=999]000;[<=9999]000\\-00;000\\-0000"
PHONE = "[<=99999999]####\\-####;\\(00\\)\\ ####\\-####"


@pytest.mark.parametrize("value, fmt, text", [
    # 0 埋め・小数の桁数・四捨五入
    (123, "00000", "00123"),
    (1234567, "00000", "1234567"),
    (2.1, "0.00", "2.10"),
    (1.005, "0.00", "1.01"),
    (2.5, "0", "3"),
    (0.5, "#.00", ".50"),
    (1.5, ".00", "1.50"),
    (3, "0.0#", "3.0"),
    (3.25, "0.0#", "3.25"),
    (3.204, "0.0##", "3.204"),
    # パーセント
    (0.5, "0%", "50%"),
    (0.07, "0.0%", "7.0%"),
    (0.285, "0%", "29%"),
    # 桁区切り・千単位
    (1234567, "#,##0", "1,234,567"),
    (123, "#,##0", "123"),
    (0, "#,##0", "0"),
    (5, "0,000", "0,005"),
    (1234567, '#,##0,"千円"', "1,235千円"),
    (1234.5, "#,##0.00", "1,234.50"),
    # 通貨・単位・記号
    (1234567, '"¥"#,##0', "¥1,234,567"),
    (1234, "[$¥-411]#,##0", "¥1,234"),
    (1234, "$#,##0", "$1,234"),
    (3, '0"名"', "3名"),
    (3, "0円", "3円"),
    (3.5, 'General"点"', "3.5点"),
    (3.5, 'G/標準"点"', "3.5点"),
    (9012345678, "000-0000-0000", "090-1234-5678"),
    # 負の数・ゼロ・色
    (-1234, "#,##0", "-1,234"),
    (-0.4, "0", "0"),
    (-1234, "#,##0;[Red]\\-#,##0", "-1,234"),
    (-1234, '#,##0;"▲"#,##0', "▲1,234"),
    (-5, "0_);(0)", "(5)"),
    (0, '0;-0;"なし"', "なし"),
    (1234, ACCOUNTING, "¥1,234"),
    (-1234, ACCOUNTING, "¥-1,234"),
    (0, ACCOUNTING, "¥-"),
    # 条件付き
    (1600022, POSTAL, "160-0022"),
    (123, POSTAL, "123"),
    (12345678, PHONE, "1234-5678"),
    (312345678, PHONE, "(03) 1234-5678"),
    (1, '[=1]"男";[=2]"女";0', "男"),
    (2, '[=1]"男";[=2]"女";0', "女"),
    (9, '[=1]"男";[=2]"女";0', "9"),
    # 大きな値
    (1e300, "0", "1" + "0" * 300),
])
def test_format_number(value, fmt, text):
    assert format_number(value, fmt) == text


@pytest.mark.parametrize("value, fmt", [
    (5, "General"), (5, "@"),
    (0.5, "# ?/?"), (12345, "0.00E+00"), (5, "[DBNum1]0"),  # 対応していない形式
    (5, ";;;"), (0, "#,###"),  # 何も表示されない
    (5, '0"閉じない'), (5, "[0"),
])
def test_format_number_falls_back(value, fmt):
    assert format_number(value, fmt) is None


@pytest.mark.parametrize("hours, fmt, text", [
    (25.5, "[h]:mm", "25:30"),
    (25.5, "[h]:mm:ss", "25:30:00"),
    (9.5, "[hh]:mm", "09:30"),
    (1.5, "[mm]:ss", "90:00"),
    (25.5, '[h]"時間"mm"分"', "25時間30分"),
    (-1.5, "[h]:mm", "-1:30"),
    (0, "[h]:mm", "0:00"),
    (1.5, "[mm]:ss.0", "1:30:00"),  # 秒の小数には対応していないので既定の形
])
def test_format_elapsed(hours, fmt, text):
    assert format_elapsed(dt.timedelta(hours=hours), fmt) == text


@pytest.fixture
def cell(book):
    """値と表示形式を並べて A1, A2, … に入れたブックを作る。"""
    def make(*cells):
        path = book({"S": {f"A{i}": v for i, (v, _) in enumerate(cells, 1)}})
        wb = load_workbook(path)
        for i, (_, fmt) in enumerate(cells, 1):
            wb["S"][f"A{i}"].number_format = fmt
        wb.save(path)
        return path

    return make


@pytest.mark.parametrize("value, fmt, type_, expected", [
    (123, "00000", "string", "00123"),
    (123, "00000", "integer", 123),
    (0.5, "0%", "string", "50%"),
    (0.5, "0%", "number", 0.5),
    (1, '"第"0"回"', "boolean", True),
    (12345, "0.00E+00", "string", "12345"),
    (dt.timedelta(hours=25, minutes=30), "[h]:mm", "string", "25:30"),
    (dt.datetime(2026, 4, 1), 'yyyy"年"m"月"d"日"', "string", "2026-04-01"),
    (dt.time(9, 30), "h:mm", "string", "09:30:00"),
    ("山田", "00000", "string", "山田"),
])
def test_type(cell, value, fmt, type_, expected):
    assert one({"cell": "A1", "type": type_}, cell((value, fmt))) == expected


def test_error_message_shows_displayed_text(cell):
    r = one({"cell": "A1", "type": "integer"}, cell((0.5, "0%")))
    assert r.errors == [("v", "integer に変換できません: '50%'")]


def test_extract_and_find_use_displayed_text(cell):
    p = cell((123, "00000"), (0.5, "0%"))
    assert one({"cell": "A1", "extract": {"match": r"^(\d{5})$"}}, p) == "00123"
    assert one({"cell": "A2", "extract": {"match": r"(\d+)%"}, "type": "integer"}, p) == 50
    assert one({"cell": {"find": {"match": "^00123$"}, "offset": {"row": 1}}}, p) == "50%"


def test_form_check_uses_displayed_text(cell):
    p = cell((2.1, '"v"0.00'))
    assert one({"cell": "A1"}, p, form_check=[{"cell": "A1", "expect": "v2.10"}]) == "v2.10"


def test_range_and_labels(cell):
    p = cell((1, "000"), (None, "000"), (3, "000"))
    assert one({"cell": {"range": "A1:A3"}}, p) == ["001", "003"]
    assert one({"cell": {"range": "A1:A3"}, "keep_empty": True}, p) == ["001", None, "003"]
    assert one({"cell": {"range": "A1:A1", "labels": {"row": 2}}}, p) == ["003"]


def test_float_error_is_rounded(book):
    # Excel は計算結果を 17 桁で保存する
    p = set_cache(
        book({"S": {"A1": "=0.1+0.2"}}), "A1",
        '<c r="A1"><f>0.1+0.2</f><v>0.30000000000000004</v></c>',
    )
    assert one({"cell": "A1"}, p) == "0.3"
    assert one({"cell": "A1", "type": "number"}, p) == 0.3


def test_integer_ignores_float_error():
    assert convert(2.9999999999999996, "integer") == 3
