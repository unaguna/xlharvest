import datetime as dt

import pytest

from xlharvest.convert import convert, to_text


@pytest.mark.parametrize("value, text", [
    (None, ""), (True, "TRUE"), (3.0, "3"), (3.5, "3.5"), (12345, "12345"),
    (dt.datetime(2026, 4, 1), "2026-04-01"),
    (dt.datetime(2026, 4, 1, 9, 30), "2026-04-01T09:30:00"),
    (dt.date(2026, 4, 1), "2026-04-01"),
])
def test_to_text(value, text):
    assert to_text(value) == text


@pytest.mark.parametrize("type_, value, expected", [
    ("string", 12345.0, "12345"),
    ("integer", 34, 34),
    ("integer", 34.0, 34),
    ("integer", "１,２３４", 1234),
    ("integer", " 42 ", 42),
    ("number", "3.5", 3.5),
    ("number", "10", 10),
    ("number", 2.25, 2.25),
    ("boolean", "はい", True),
    ("boolean", "FALSE", False),
    ("boolean", True, True),
    ("boolean", 1, True),
    ("date", dt.datetime(2026, 4, 1), dt.date(2026, 4, 1)),
    ("date", 46113, dt.date(2026, 4, 1)),
    ("date", "2026/4/1", dt.date(2026, 4, 1)),
    ("date", "2026年4月1日", dt.date(2026, 4, 1)),
    ("date", "20260401", dt.date(2026, 4, 1)),
    ("date", "２０２６－０４－０１", dt.date(2026, 4, 1)),
    ("datetime", "2026-04-01 09:30", dt.datetime(2026, 4, 1, 9, 30)),
    ("datetime", "2026-04-01T09:30:15", dt.datetime(2026, 4, 1, 9, 30, 15)),
    ("datetime", 46113.5, dt.datetime(2026, 4, 1, 12, 0)),
])
def test_convert(type_, value, expected):
    assert convert(value, type_) == expected


@pytest.mark.parametrize("type_, value", [
    ("integer", "二十"), ("integer", 3.5), ("integer", True), ("number", "abc"),
    ("number", "nan"), ("boolean", "たぶん"), ("date", "2026-13-01"), ("date", "来週"),
    ("date", True),
])
def test_convert_error(type_, value):
    with pytest.raises(ValueError, match=f"{type_} に変換できません"):
        convert(value, type_)


@pytest.mark.parametrize("type_, value, expected", [
    ("integer", "1e3", 1000),
    ("integer", "-７", -7),
    ("number", 3, 3),
    ("number", "１,２３４.５", 1234.5),
    ("boolean", 0, False),
    ("date", dt.date(2026, 4, 1), dt.date(2026, 4, 1)),
    ("datetime", dt.date(2026, 4, 1), dt.datetime(2026, 4, 1)),
    ("datetime", "2026.4.1 9:05", dt.datetime(2026, 4, 1, 9, 5)),
    ("string", True, "TRUE"),
    ("string", dt.time(9, 30), "09:30:00"),
])
def test_convert_more(type_, value, expected):
    result = convert(value, type_)
    assert result == expected and type(result) is type(expected)


@pytest.mark.parametrize("type_, value", [
    ("integer", "inf"), ("number", True), ("number", "inf"), ("number", None),
    ("date", 10 ** 9), ("datetime", "2026-04-01 25:00"),
])
def test_convert_error_more(type_, value):
    with pytest.raises(ValueError, match=f"{type_} に変換できません"):
        convert(value, type_)


def test_convert_unknown_type():
    with pytest.raises(ValueError, match="未知の型"):
        convert("x", "money")


def test_custom_boolean_values():
    assert convert("済", "boolean", ["済"], ["未"]) is True
    assert convert("未", "boolean", ["済"], ["未"]) is False
    with pytest.raises(ValueError):
        convert("はい", "boolean", ["済"], ["未"])


@pytest.mark.parametrize("type_, value, expected", [
    ("date", "令和8年4月1日", dt.date(2026, 4, 1)),
    ("date", "令和 8 年 4 月 1 日", dt.date(2026, 4, 1)),
    ("date", "令和元年5月1日", dt.date(2019, 5, 1)),
    ("date", "R8.4.1", dt.date(2026, 4, 1)),
    ("date", "R8/4/1", dt.date(2026, 4, 1)),
    ("date", "r08-04-01", dt.date(2026, 4, 1)),
    ("date", "Ｒ８．４．１", dt.date(2026, 4, 1)),
    ("date", "H31.4.30", dt.date(2019, 4, 30)),
    ("date", "平成31年5月1日", dt.date(2019, 5, 1)),
    ("date", "㍻元年1月8日", dt.date(1989, 1, 8)),
    ("date", "昭和64年1月7日", dt.date(1989, 1, 7)),
    ("date", "S50.10.10", dt.date(1975, 10, 10)),
    ("date", "大正15年12月24日", dt.date(1926, 12, 24)),
    ("date", "明治45年7月29日", dt.date(1912, 7, 29)),
    ("datetime", "令和8年4月1日 9:30", dt.datetime(2026, 4, 1, 9, 30)),
])
def test_convert_wareki(type_, value, expected):
    assert convert(value, type_) == expected


@pytest.mark.parametrize("value", [
    "令和元年4月30日", "平成元年1月7日", "令和0年5月1日", "令和8年13月1日", "X8.4.1", "令和年4月1日",
])
def test_convert_wareki_error(value):
    with pytest.raises(ValueError, match="date に変換できません"):
        convert(value, "date")
