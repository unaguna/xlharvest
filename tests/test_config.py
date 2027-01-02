import pytest

from xlharvest.config import CellSource, FileSource, load_config, parse_config
from xlharvest.errors import ConfigError


def errors_of(data):
    with pytest.raises(ConfigError) as e:
        parse_config(data)
    return "\n".join(e.value.errors)


def test_minimal():
    c = parse_config({"sheet": 0, "fields": [{"name": "a", "cell": "C3"}]})
    assert c.source_field == "_file"
    assert c.columns == ["_file", "a"]
    f = c.fields[0]
    assert f.source == CellSource(at=(3, 3))
    assert f.type == "string" and f.required is False and f.strip is True


def test_source_field_null():
    c = parse_config({"source_field": None, "fields": [{"name": "a", "file": "stem"}]})
    assert c.columns == ["a"]
    assert c.fields[0].source == FileSource("stem")


def test_cell_mapping():
    c = parse_config({"fields": [{"name": "a", "cell": {
        "find": {"match": "^所属", "within": "A1:H30", "nth": 2},
        "offset": {"col": 2}, "offset_from": "end", "size": {"rows": 3}, "sheet": "別紙",
    }}]})
    src = c.fields[0].source
    assert src.find.within == (1, 1, 30, 8)
    assert src.find.nth == 2
    assert src.offset == (0, 2)
    assert src.offset_from == "end"
    assert src.size == (3, 1)
    assert src.sheet == "別紙"
    assert c.fields[0].is_list


def test_reports_all_errors_at_once():
    msg = errors_of({
        "fields": [
            {"name": "a", "cell": "ZZZZ1"},
            {"name": "a", "file": "stem"},
            {"name": "b"},
            {"name": "c", "cell": "A1", "file": "stem"},
            {"name": "d", "cell": "A1", "type": "int"},
            {"name": "e", "cell": {"find": {"match": "("}}},
            {"name": "f", "cell": {"at": "A1", "range": "A1:A2"}},
            {"name": "g", "cell": "A1", "colour": "red"},
        ]
    })
    assert "fields[0] (a).cell" in msg
    assert "'a' が重複" in msg
    assert "fields[2] (b)" in msg and "取得元" in msg
    assert "fields[3] (c)" in msg
    assert "'int' は使えません" in msg
    assert "正規表現として読めません" in msg
    assert "fields[6] (f).cell" in msg and "位置" in msg
    assert "'colour'" in msg


@pytest.mark.parametrize("data, expected", [
    ({"fields": []}, "fields"),
    ([], "最上位"),
    ({"version": 2, "fields": [{"name": "a", "cell": "A1"}]}, "バージョン"),
    ({"fields": [{"name": "a", "cell": "A1:B2"}]}, "range"),
    ({"fields": [{"name": "a", "file": "dir"}]}, "stem"),
    ({"fields": [{"name": "a", "cell": "A1", "extract": {"match": "x", "text": "y"}}]}, "どちらか一方"),
    ({"fields": [{"name": "a", "cell": "A1", "extract": {"match": "(x)", "group": 2}}]}, "グループ 2"),
    ({"fields": [{"name": "a", "cell": "A1", "extract": {"match": "(x)", "group": "g"}}]}, "'g'"),
    ({"fields": [{"name": "a", "cell": "A1", "true_values": ["y"]}]}, "boolean か cell.labels のときだけ"),
    ({"fields": [{"name": "a", "cell": "A1", "type": "integer", "default": "abc"}]}, "integer に変換できません"),
    ({"fields": [{"name": "a", "cell": "A1", "required": "yes"}]}, "true か false"),
    ({"fields": [{"name": "a", "cell": {"range": "A1:A3", "offset_from": "end"}}]}, "range とは一緒に使えません"),
    ({"fields": [{"name": "a", "cell": {"find": {"text": "x", "nth": 0}}}]}, "nth"),
    ({"fields": [{"name": "a", "cell": {"at": "A1", "size": {"rows": 0}}}]}, "size"),
    ({"source_field": "a", "fields": [{"name": "a", "cell": "A1"}]}, "重複"),
    ({"tables": [], "fields": [{"name": "a", "cell": "A1"}]}, "v1 では未対応"),
])
def test_errors(data, expected):
    assert expected in errors_of(data)


def test_default_is_converted():
    c = parse_config({"sheet": 0, "fields": [{"name": "a", "cell": "A1", "type": "integer", "default": "12"}]})
    assert c.fields[0].default == 12 and c.fields[0].has_default


def test_boolean_values_are_stringified():
    # YAML の yes は True と読まれる
    c = parse_config({"sheet": 0, "fields": [{"name": "a", "cell": "A1", "type": "boolean",
                                  "true_values": [True, 1], "false_values": [""]}]})
    assert c.fields[0].true_values == ["TRUE", "1"]


def test_load_yaml(tmp_path):
    p = tmp_path / "c.yaml"
    p.write_text("version: 1\nsheet: 0\nfields:\n  - name: a\n    cell: C3\n", encoding="utf-8-sig")
    assert load_config(p).fields[0].name == "a"
    p.write_text("fields: [\n", encoding="utf-8")
    with pytest.raises(ConfigError, match="YAML"):
        load_config(p)


def test_sheet_required_for_cell_fields():
    # 最上位の sheet がなければ、セルから読むフィールドごとに cell.sheet が要る（issue #4）
    msg = errors_of({"fields": [
        {"name": "a", "cell": "A1"},
        {"name": "b", "cell": {"at": "回答"}},
        {"name": "c", "cell": {"at": "A1", "sheet": "別紙"}},
        {"name": "d", "file": "stem"},
    ]})
    lines = msg.splitlines()
    assert len(lines) == 2, msg
    assert lines[0].startswith("fields[0] (a).cell: ") and "cell.sheet を指定" in lines[0]
    assert lines[1].startswith("fields[1] (b).cell: ")
    # 全フィールドに cell.sheet があれば、最上位の sheet はなくてよい
    c = parse_config({"fields": [
        {"name": "c", "cell": {"at": "A1", "sheet": 0}},
        {"name": "d", "file": "stem"},
    ]})
    assert c.sheet is None and c.fields[0].source.sheet == 0


def _f(**kw):
    return {"sheet": 0, "fields": [{"name": "a", **kw}]}


@pytest.mark.parametrize("data, where, expected", [
    # 最上位
    ({**_f(cell="A1"), "sheet": True}, "sheet", "シート名（文字列）か 0 始まりの番号"),
    ({**_f(cell="A1"), "sheet": -1}, "sheet", "0 以上"),
    ({**_f(cell="A1"), "sheet": ""}, "sheet", "シート名が空"),
    ({"source_field": "", **_f(cell="A1")}, "source_field", "文字列か null"),
    ({"source_field": 1, **_f(cell="A1")}, "source_field", "文字列か null"),
    ({"list_separator": 1, **_f(cell="A1")}, "list_separator", "文字列を指定"),
    ({"fields": {"name": "a"}}, "fields", "リストで指定"),
    ({"fields": ["a"]}, "fields[0]", "マッピング"),
    ({"fields": [{"cell": "A1"}]}, "fields[0]", "name を文字列で"),
    ({"fields": [{"name": 1, "cell": "A1"}]}, "fields[0]", "name を文字列で"),
    # cell
    (_f(cell=3), "fields[0] (a).cell", "セル番地（例 C3）か"),
    (_f(cell={"offset": {"row": 1}}), "fields[0] (a).cell", "位置"),
    (_f(cell={"at": 3}), "fields[0] (a).cell.at", "文字列で"),
    (_f(cell={"at": "C 3"}), "fields[0] (a).cell.at", "セル番地としても名前としても読めません"),
    (_f(cell={"at": "3C"}), "fields[0] (a).cell.at", "セル番地としても名前としても読めません"),
    (_f(cell={"at": ""}), "fields[0] (a).cell.at", "セル番地としても名前としても読めません"),
    (_f(cell={"at": "A1:A3"}), "fields[0] (a).cell.at", "range を使ってください"),
    (_f(cell="C$"), "fields[0] (a).cell", "セル番地としても名前としても読めません"),
    (_f(cell="A1:A3"), "fields[0] (a).cell", "{range: A1:A3}"),
    (_f(cell={"range": "C13：C17"}), "fields[0] (a).cell.range", "セル番地としても名前としても読めません"),
    (_f(cell={"range": "C13:回答"}), "fields[0] (a).cell.range", "セル番地として読めません"),
    (_f(cell={"range": 3}), "fields[0] (a).cell.range", "文字列で"),
    (_f(cell={"range": "A1:B2:C3"}), "fields[0] (a).cell.range", "セル範囲として読めません"),
    (_f(cell={"at": "A1", "offset": 1}), "fields[0] (a).cell.offset", "{row: 下へ, col: 右へ}"),
    (_f(cell={"at": "A1", "offset": {"row": 1.5}}), "fields[0] (a).cell.offset", "整数"),
    (_f(cell={"at": "A1", "offset": {"row": True}}), "fields[0] (a).cell.offset", "整数"),
    (_f(cell={"at": "A1", "offset": {"down": 1}}), "fields[0] (a).cell.offset", "'down'"),
    (_f(cell={"at": "A1", "offset_from": "middle"}), "fields[0] (a).cell.offset_from", "start か end"),
    (_f(cell={"range": "A1:A2", "size": {"rows": 2}}), "fields[0] (a).cell.size", "range とは一緒に使えません"),
    (_f(cell={"at": "A1", "size": 2}), "fields[0] (a).cell.size", "{rows: 行数, cols: 列数}"),
    (_f(cell={"at": "A1", "size": {"cols": "2"}}), "fields[0] (a).cell.size", "1 以上の整数"),
    (_f(cell={"at": "A1", "sheet": 1.5}), "fields[0] (a).cell.sheet", "シート名（文字列）か"),
    # labels / keep_empty
    (_f(cell={"at": "A1", "labels": {"col": 1}}), "fields[0] (a).cell.labels", "range か size と一緒に"),
    (_f(cell={"range": "B1:B3", "labels": -1}), "fields[0] (a).cell.labels", "{row: 下へ, col: 右へ}"),
    (_f(cell={"range": "B1:B3", "labels": {"col": "1"}}), "fields[0] (a).cell.labels", "整数"),
    (_f(cell={"range": "B1:B3", "labels": {"left": 1}}), "fields[0] (a).cell.labels", "'left'"),
    (_f(cell={"range": "B1:B3", "labels": {}}), "fields[0] (a).cell.labels", "重なっています"),
    (_f(cell={"range": "B1:B3", "labels": {"row": -1}}), "fields[0] (a).cell.labels", "重なっています"),
    (_f(cell={"at": "B1", "size": {"cols": 3}, "labels": {"col": 2}}),
     "fields[0] (a).cell.labels", "重なっています"),
    (_f(cell={"range": "B1:C3", "labels": {"col": -1}}), "fields[0] (a).cell.labels", "1 列か 1 行"),
    (_f(cell={"range": "B1:B3", "labels": {"col": -1}}, type="integer"), "fields[0] (a).type", "string だけ"),
    (_f(cell={"range": "B1:B3", "labels": {"col": -1}}, keep_empty=True),
     "fields[0] (a).keep_empty", "cell.labels とは一緒に使えません"),
    (_f(cell={"range": "B1:B3", "labels": {"col": -1}}, true_values=["○", ""]),
     "fields[0] (a).true_values", '"" を入れられません'),
    (_f(cell={"range": "B1:B3", "labels": {"col": -1}}, true_values=["×"]), "fields[0] (a)", "両方に入っている値"),
    (_f(cell="A1", keep_empty=True), "fields[0] (a).keep_empty", "range / size を使うフィールドにだけ"),
    (_f(file="stem", keep_empty=True), "fields[0] (a).keep_empty", "range / size を使うフィールドにだけ"),
    (_f(cell={"range": "B1:B3"}, keep_empty="yes"), "fields[0] (a).keep_empty", "true か false"),
    # find / パターン
    (_f(cell={"find": "所属"}), "fields[0] (a).cell.find", "{match: 正規表現} か {text: 文字列}"),
    (_f(cell={"find": {"text": "x", "within": 1}}), "fields[0] (a).cell.find.within", "文字列で"),
    (_f(cell={"find": {"text": "x", "within": "A1:"}}), "fields[0] (a).cell.find.within", "読めません"),
    (_f(cell={"find": {"text": "x", "within": "A1 H30"}}), "fields[0] (a).cell.find.within", "名前としても読めません"),
    (_f(cell={"find": {"text": "x", "nth": True}}), "fields[0] (a).cell.find.nth", "1 以上の整数"),
    (_f(cell={"find": {"text": "x", "group": 1}}), "fields[0] (a).cell.find", "'group'"),
    (_f(cell={"find": {"text": ""}}), "fields[0] (a).cell.find.text", "空でない文字列"),
    (_f(cell={"find": {"match": 1}}), "fields[0] (a).cell.find.match", "空でない文字列"),
    (_f(cell={"find": {}}), "fields[0] (a).cell.find", "どちらか一方"),
    (_f(cell="A1", extract={"match": "x", "full": "yes"}), "fields[0] (a).extract.full", "true か false"),
    (_f(cell="A1", extract={"match": "(x)", "group": 1.5}), "fields[0] (a).extract.group", "番号か名前"),
    (_f(cell="A1", extract={"match": "(x)", "group": -1}), "fields[0] (a).extract.group", "グループ -1"),
    (_f(cell="A1", extract={"match": "x", "on_no_match": "skip"}), "fields[0] (a).extract.on_no_match", "empty / error"),
    (_f(cell="A1", extract={"match": "x", "on_no_match": "empty"}, required=True), "fields[0] (a)", "on_no_match: empty"),
    (_f(cell={"find": {"text": "x", "on_no_match": "error"}}), "fields[0] (a).cell.find", "'on_no_match'"),
    # その他の項目
    (_f(cell="A1", strip="no"), "fields[0] (a).strip", "true か false"),
    (_f(cell="A1", type="boolean", true_values="はい"), "fields[0] (a).true_values", "リスト"),
    (_f(cell="A1", type="boolean", false_values=["はい"]), "fields[0] (a)", "両方に入っている値"),
    (_f(cell="A1", default=["x"]), "fields[0] (a).default", "range / size を使うフィールドにだけ"),
    (_f(cell={"range": "A1:A2"}, type="integer", default=[1, "x"]), "fields[0] (a).default", "integer に変換できません"),
    (_f(cell="A1", required=True, default="x"), "fields[0] (a)", "required: true と default は一緒に使えません"),
    (_f(cell="A1", required=True, default=None), "fields[0] (a)", "required: true と default は一緒に使えません"),
    (_f(cell="A1", type="boolean", required=True, false_values=[""]),
     "fields[0] (a)", 'false_values に "" を入れられません'),
    (_f(cell="A1", type="boolean", required=True, true_values=["はい", ""]),
     "fields[0] (a)", 'true_values に "" を入れられません'),
])
def test_error_details(data, where, expected):
    msg = errors_of(data)
    line = next((l for l in msg.splitlines() if l.startswith(where + ": ")), None)
    assert line is not None, msg
    assert expected in line, msg


def test_valid_variants():
    c = parse_config({
        "sheet": 0, "source_field": "file", "list_separator": " / ",
        "fields": [
            {"name": "a", "cell": "$c$3"},
            {"name": "b", "cell": {"range": "B5:A1"}},
            {"name": "c", "cell": {"at": "回答"}, "type": "boolean",
             "true_values": ["はい"], "false_values": ["いいえ", ""], "default": "はい"},
            {"name": "d", "file": "path", "extract": {"match": "(?P<id>\\d+)", "group": "id"}},
            {"name": "e", "cell": "A1", "default": None},
            {"name": "f", "cell": "A1", "required": False, "default": "x"},
            {"name": "g", "cell": "A1", "type": "boolean", "required": True, "true_values": ["はい"]},
        ],
    })
    assert c.sheet == 0 and c.list_separator == " / "
    assert c.columns == ["file", "a", "b", "c", "d", "e", "f", "g"]
    assert c.fields[0].source.at == (3, 3)
    assert c.fields[1].source.range == (1, 1, 5, 2)  # 逆向きでも正規化
    assert c.fields[2].default is True
    assert c.fields[4].has_default and c.fields[4].default is None


def test_load_missing_file(tmp_path):
    with pytest.raises(ConfigError, match="設定ファイルを読めません"):
        load_config(tmp_path / "nothing.yaml")


def test_key():
    fields = [{"name": "a", "cell": "A1"}, {"name": "b", "file": "stem"}]
    c = parse_config({"sheet": 0, "fields": fields})
    assert c.key == [] and c.on_duplicate == "error"
    c = parse_config({"sheet": 0, "key": "a", "fields": fields})
    assert c.key == ["a"] and c.on_duplicate == "error"
    c = parse_config({"sheet": 0, "key": ["b", "a"], "on_duplicate": "warn", "fields": fields})
    assert c.key == ["b", "a"] and c.on_duplicate == "warn"


@pytest.mark.parametrize("top, expected", [
    ({"key": "x"}, "fields にないフィールド 'x'"),
    ({"key": "_file"}, "fields にないフィールド '_file'"),
    ({"key": []}, "フィールド名か、フィールド名のリスト"),
    ({"key": 1}, "フィールド名か、フィールド名のリスト"),
    ({"key": ["a", "a"]}, "2 回以上"),
    ({"key": "l"}, "range / size を使うフィールド 'l'"),
    ({"key": "a", "on_duplicate": "skip"}, "error / warn"),
    ({"on_duplicate": "warn"}, "key と一緒に"),
])
def test_key_errors(top, expected):
    fields = [{"name": "a", "cell": "A1"}, {"name": "l", "cell": {"range": "A1:A3"}}]
    msg = errors_of({"sheet": 0, "fields": fields, **top})
    assert expected in msg, msg


@pytest.mark.parametrize("text, expected", [
    ("C3", (3, 3)), ("$C$3", (3, 3)), ("氏名", "氏名"), ("回答_1.a", "回答_1.a"), ("XFE1", "XFE1"),
])
def test_cell_address_or_name(text, expected):
    # 短縮形でも at でも、番地でなければ名前とみなす
    c = parse_config({"sheet": 0, "fields": [{"name": "a", "cell": text}, {"name": "b", "cell": {"at": text}}]})
    assert [f.source.at for f in c.fields] == [expected, expected]
    assert not c.fields[0].is_list


def test_range_name():
    c = parse_config(_f(cell={"range": "回答欄", "labels": {"col": -1}}))
    assert c.fields[0].source.range == "回答欄" and c.fields[0].is_list
