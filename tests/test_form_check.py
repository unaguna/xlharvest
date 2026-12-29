"""想定外の用紙（別テンプレートや古い版）の検出（issue #17）。"""

import json

import pytest

from conftest import build_book, run
from xlharvest.cli import main
from xlharvest.config import parse_config
from xlharvest.errors import ConfigError

FIELDS = [{"name": "id", "file": "stem"}, {"name": "name", "cell": "B2", "required": True}]


def check(path, *items, **top):
    return run({"source_field": None, "fields": FIELDS, "form_check": list(items), **top}, path)


def test_match_reads_as_usual(book):
    p = book({"S": {"A1": " 調査票 v2 ", "B2": "山田"}})
    r = check(p, {"cell": "A1", "expect": "調査票 v2"})
    assert r.ok and r.record == {"id": "form", "name": "山田"}


@pytest.mark.parametrize("title, actual", [
    ("調査票 v1", "実際の値: '調査票 v1'"),
    ("調査票 v20", "実際の値: '調査票 v20'"),  # そのまま書いた値は部分一致にしない
    (None, "空欄です"),
])
def test_mismatch_is_error_and_cells_are_not_read(book, title, actual):
    p = book({"S": {"A1": title, "B2": "ずれた値"}})
    r = check(p, {"cell": "A1", "expect": "調査票 v2"})
    assert r.errors == [
        (None, f"想定した用紙ではありません: シート 'S' のセル A1 が '調査票 v2' に一致しません（{actual}）")]
    assert r.record == {"id": "form", "name": None}


def test_patterns_and_numbers(book):
    p = book({"S": {"A1": "2026年度 調査票 (v2)", "A2": 2, "B2": "山田"}})
    assert check(p, {"cell": "A1", "expect": {"match": "^2026年度"}}).ok
    assert check(p, {"cell": "A1", "expect": {"text": "(v2)"}}).ok
    assert not check(p, {"cell": "A1", "expect": {"text": "(v2)", "full": True}}).ok
    assert check(p, {"cell": "A2", "expect": 2}).ok
    assert check(p, {"cell": "A2", "expect": "2"}).ok


def test_all_items_must_match(book):
    p = book({"S": {"A1": "調査票", "B2": "山田"}, "別紙": {"A1": "旧"}})
    ok = {"cell": "A1", "expect": "調査票"}
    r = check(p, ok, {"cell": {"sheet": "別紙", "address": "A1"}, "expect": "新"},
              {"cell": {"sheet": "ない", "address": "A1"}, "expect": "x"},
              {"cell": {"find": {"text": "版"}, "offset": {"col": 1}}, "expect": "2"})
    assert len(r.errors) == 3
    assert "シート '別紙' のセル A1 が '新' に一致しません" in r.errors[0][1]
    assert "想定した用紙か確認できません: シート 'ない' がありません" in r.errors[1][1]
    assert "想定した用紙か確認できません: '版' に一致するセルが見つかりません" in r.errors[2][1]


def test_merged_title(book):
    p = book({"S": {"A1": "調査票", "B2": "山田"}}, merges={"S": ["A1:F1"]})
    assert check(p, {"cell": "C1", "expect": "調査票"}).ok


@pytest.mark.parametrize("value, expected", [
    (None, "form_check: 確認項目"),
    ([], "form_check: 確認項目"),
    ({"cell": "A1", "expect": "x"}, "form_check: 確認項目"),
    (["A1"], "form_check[0]: {cell"),
    ([{"cell": "A1"}], "form_check[0]: expect を指定"),
    ([{"expect": "x"}], "form_check[0]: cell を指定"),
    ([{"cell": "A1", "expect": "x", "text": "y"}], "不明な項目 'text'"),
    ([{"cell": "A1", "expect": " "}], "form_check[0].expect: 空でない文字列"),
    ([{"cell": "A1", "expect": 2.10}], "form_check[0].expect: 空でない文字列"),
    ([{"cell": "A1", "expect": True}], "form_check[0].expect: 空でない文字列"),
    ([{"cell": "A1", "expect": {"match": "("}}], "正規表現として読めません"),
    ([{"cell": {"range": "A1:A2"}, "expect": "x"}], "range / size は使えません"),
    ([{"cell": "A", "expect": "x"}], "form_check[0].cell: セル番地"),
])
def test_config_errors(value, expected):
    with pytest.raises(ConfigError) as e:
        parse_config({"sheet": 0, "fields": FIELDS, "form_check": value})
    assert expected in str(e.value)
    assert len(e.value.errors) == 1


def test_config_needs_sheet():
    data = {"fields": [{"name": "a", "file": "stem"}], "form_check": [{"cell": "A1", "expect": "x"}]}
    with pytest.raises(ConfigError, match="読むシートが決まりません"):
        parse_config(data)
    data["form_check"][0]["cell"] = {"address": "A1", "sheet": "S"}
    assert len(parse_config(data).form_check) == 1


def test_cli_skip_keep_and_check(tmp_path, capsys):
    cfg = tmp_path / "form.yaml"
    cfg.write_text(
        "sheet: 0\nform_check:\n  - cell: A1\n    expect: 調査票 v2\n"
        "fields:\n  - {name: name, cell: B2}\n", encoding="utf-8")
    d = tmp_path / "in"
    build_book(d / "1.xlsx", {"S": {"A1": "調査票 v2", "B2": "山田"}})
    build_book(d / "2.xlsx", {"S": {"A1": "調査票 v1", "B2": "ずれた値"}})
    out = tmp_path / "out.json"

    assert main(["-c", str(cfg), "-o", str(out), str(d)]) == 1
    assert [r["name"] for r in json.loads(out.read_text(encoding="utf-8"))] == ["山田"]

    assert main(["-c", str(cfg), "-o", str(out), "--on-error", "keep", str(d)]) == 1
    rows = json.loads(out.read_text(encoding="utf-8"))
    assert [r["name"] for r in rows] == ["山田", None]
    assert "想定した用紙ではありません" in rows[1]["_errors"][0]

    capsys.readouterr()
    assert main(["-c", str(cfg), "--check", str(d)]) == 1
    assert "2.xlsx: 想定した用紙ではありません" in capsys.readouterr().out
