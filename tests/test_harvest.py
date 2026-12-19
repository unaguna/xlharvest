import datetime as dt

from conftest import one, run


def test_address_and_strip(book):
    p = book({"S": {"C3": "  山田  ", "C4": 12}})
    assert one({"cell": "C3"}, p) == "山田"
    assert one({"cell": "C3", "strip": False}, p) == "  山田  "
    assert one({"cell": "C4"}, p) == "12"
    assert one({"cell": "C4", "type": "integer"}, p) == 12


def test_merged_cell_reads_top_left(book):
    p = book({"S": {"C3": "山田"}}, merges={"S": ["C3:E3"]})
    assert one({"cell": "D3"}, p) == "山田"
    assert one({"cell": "E3"}, p) == "山田"


def test_sheet_selection(book):
    p = book({"一枚目": {"A1": "first"}, "別紙": {"A1": "second"}})
    assert one({"cell": "A1"}, p) == "first"
    assert one({"cell": "A1"}, p, sheet="別紙") == "second"
    assert one({"cell": "A1"}, p, sheet=1) == "second"
    assert one({"cell": {"address": "A1", "sheet": "別紙"}}, p, sheet="一枚目") == "second"
    r = one({"cell": "A1"}, p, sheet="ない")
    assert "シート 'ない' がありません" in r.errors[0][1]


def test_defined_name(book):
    p = book({"S": {"B20": "自由記述です", "A1": "見出し", "A4": 100}},
             merges={"S": ["B20:F24"]},
             names={"回答_自由記述": "'S'!$B$20", "合計見出し": "'S'!$A$1:$B$1"})
    assert one({"cell": {"defined_name": "回答_自由記述"}}, p) == "自由記述です"
    assert one({"cell": {"defined_name": "合計見出し", "offset": {"row": 3}}, "type": "integer"}, p) == 100
    r = one({"cell": {"defined_name": "ない"}}, p)
    assert "名前の定義 'ない' がありません" in r.errors[0][1]


def test_range_skips_blanks(book):
    p = book({"S": {"C20": "a", "C22": " b ", "C24": "c"}})
    assert one({"cell": {"range": "C20:C24"}}, p) == ["a", "b", "c"]
    assert one({"cell": {"range": "C20:C24", "offset": {"col": 1}}}, p) == []
    assert one({"cell": {"address": "C20", "size": {"rows": 3}}}, p) == ["a", "b"]


def test_find_with_offset_and_merge(book):
    p = book({"S": {"B3": "所属", "D3": "営業部", "E3": "右端の右"}}, merges={"S": ["B3:C3"]})
    assert one({"cell": {"find": {"match": "^所属"}, "offset": {"col": 2}}}, p) == "営業部"
    assert one({"cell": {"find": {"match": "^所属"}, "offset": {"col": 1}, "offset_from": "end"}}, p) == "営業部"
    assert one({"cell": {"find": {"match": "^所属"}, "offset": {"col": 2}, "offset_from": "end"}}, p) == "右端の右"


def test_offset_target_inside_merge(book):
    p = book({"S": {"A1": "見出し", "B1": "値"}}, merges={"S": ["B1:C2"]})
    assert one({"cell": {"find": {"text": "見出し"}, "offset": {"row": 1, "col": 2}}}, p) == "値"


def test_find_text_full_within_nth(book):
    p = book({"S": {"A1": "入社日(西暦)", "A2": "入社日(西暦)の注意", "B1": "2026/04/01",
                    "A10": "入社日(西暦)", "B10": "x"}})
    assert one({"cell": {"find": {"text": "入社日(西暦)", "full": True, "within": "A1:H5"},
                         "offset": {"col": 1}}, "type": "date"}, p) == dt.date(2026, 4, 1)
    assert one({"cell": {"find": {"text": "入社日(西暦)", "full": True, "nth": 2},
                         "offset": {"col": 1}}}, p) == "x"
    r = one({"cell": {"find": {"text": "入社日(西暦)", "full": True}}}, p)
    assert "2 個あります（A1, A10）" in r.errors[0][1]
    r = one({"cell": {"find": {"text": "退職日"}}}, p)
    assert "見つかりません" in r.errors[0][1]
    r = one({"cell": {"find": {"text": "入社日", "nth": 5}}}, p)
    assert "5 個目までありません（3 個）" in r.errors[0][1]


def test_find_scans_row_major(book):
    p = book({"S": {"B1": "Q", "A2": "Q", "C1": "first", "B2": "second"}})
    assert one({"cell": {"find": {"text": "Q", "full": True, "nth": 1}, "offset": {"col": 1}}}, p) == "first"


def test_offset_out_of_sheet(book):
    p = book({"S": {"A1": "x"}})
    r = one({"cell": {"address": "A1", "offset": {"col": -1}}}, p)
    assert "範囲外" in r.errors[0][1]


def test_file_sources(tmp_path):
    from conftest import build_book
    p = build_book(tmp_path / "collected" / "営業部" / "12345_山田太郎.xlsx", {"S": {}})
    data = {"source_field": "_file", "fields": [
        {"name": "stem", "file": "stem"},
        {"name": "name", "file": "name"},
        {"name": "parent", "file": "parent"},
        {"name": "path", "file": "path"},
        {"name": "id", "file": "stem", "extract": {"match": r"^(\d{5})_"}, "type": "integer"},
        {"name": "person", "file": "stem", "extract": {"match": r"^\d+_(?P<n>.+)$", "group": "n"}},
    ]}
    r = run(data, p, rel="営業部/12345_山田太郎.xlsx")
    assert r.record == {
        "_file": str(p), "stem": "12345_山田太郎", "name": "12345_山田太郎.xlsx",
        "parent": "営業部", "path": "営業部/12345_山田太郎.xlsx", "id": 12345, "person": "山田太郎",
    }


def test_extract(book):
    p = book({"S": {"C4": "営業部(S01)", "C5": "年齢: 34 歳"}})
    assert one({"cell": "C4", "extract": {"match": r"\((\w+)\)"}}, p) == "S01"
    assert one({"cell": "C4", "extract": {"match": r"\(\w+\)"}}, p) == "(S01)"
    assert one({"cell": "C4", "extract": {"match": r"(\w+)\((\w+)\)", "group": 0}}, p) == "営業部(S01)"
    assert one({"cell": "C4", "extract": {"text": "(S01)"}}, p) == "(S01)"
    assert one({"cell": "C4", "extract": {"text": "S01", "full": True}}, p) is None
    assert one({"cell": "C5", "extract": {"match": r"\d+"}, "type": "integer"}, p) == 34
    r = one({"cell": "C4", "extract": {"match": r"\[(\w+)\]"}, "required": True}, p)
    assert r.errors[0] == ("v", "必須項目が空欄です")


def test_required_default_and_empty(book):
    p = book({"S": {"A1": "   "}})
    assert one({"cell": "A1"}, p) is None
    assert one({"cell": "B1"}, p) is None
    assert one({"cell": "A1", "default": "未記入"}, p) == "未記入"
    assert one({"cell": "A1", "type": "integer", "default": 0}, p) == 0
    r = one({"cell": "A1", "required": True}, p)
    assert r.errors == [("v", "必須項目が空欄です")]


def test_boolean(book):
    p = book({"S": {"A1": "○", "A2": "×", "A3": "たぶん"}})
    spec = {"type": "boolean", "true_values": ["はい", "○"], "false_values": ["いいえ", "×", ""]}
    assert one({"cell": "A1", **spec}, p) is True
    assert one({"cell": "A2", **spec}, p) is False
    assert one({"cell": "A9", **spec}, p) is False  # 空欄 → false_values の ""
    assert one({"cell": "A9", "type": "boolean"}, p) is None
    r = one({"cell": "A3", **spec}, p)
    assert "boolean に変換できません: 'たぶん'" in r.errors[0][1]


def test_dates(book):
    p = book({"S": {"A1": dt.datetime(2026, 4, 1), "A2": "2026年4月1日", "A3": dt.datetime(2026, 4, 1, 9, 30)}})
    assert one({"cell": "A1", "type": "date"}, p) == dt.date(2026, 4, 1)
    assert one({"cell": "A2", "type": "date"}, p) == dt.date(2026, 4, 1)
    assert one({"cell": "A3", "type": "datetime"}, p) == dt.datetime(2026, 4, 1, 9, 30)
    assert one({"cell": "A1"}, p) == "2026-04-01"


def test_type_error_message(book):
    p = book({"S": {"C5": "二十"}})
    r = one({"cell": "C5", "type": "integer"}, p)
    assert r.errors == [("v", "integer に変換できません: '二十'")]


def test_collects_all_field_errors(book):
    p = book({"S": {"A1": "x"}})
    data = {"fields": [
        {"name": "a", "cell": "B1", "required": True},
        {"name": "b", "cell": "A1", "type": "integer"},
        {"name": "c", "cell": "A1"},
    ]}
    r = run(data, p)
    assert r.record is None
    assert [e[0] for e in r.errors] == ["a", "b"]


def test_broken_file(tmp_path):
    p = tmp_path / "broken.xlsx"
    p.write_bytes(b"not a zip")
    r = run({"fields": [{"name": "a", "cell": "A1"}]}, p)
    assert r.errors[0][0] is None
    assert "Excel ファイルとして開けません" in r.errors[0][1]
