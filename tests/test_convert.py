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
