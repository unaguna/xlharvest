"""配布した原本との比較で、記入欄以外の変更を見つける。"""

import csv
import datetime as dt
import json

import pytest
from openpyxl import load_workbook
from openpyxl.chart import BarChart

from conftest import build_book
from xlharvest.cli import main
from xlharvest.config import load_config, parse_config
from xlharvest.errors import ConfigError
from xlharvest.template import Template

FORM = {
    "用紙": {
        "A1": "調査票", "B3": "氏名", "B4": "年齢", "B6": "部署", "B8": "入社日", "B10": "備考",
        "H3": "合計", "H4": "=SUM(C4,1)", "H5": dt.datetime(2026, 4, 1), "H6": 0.3, "H7": "一行目\n二行目",
    },
    "別紙": {"A1": "希望", "D1": "=用紙!C4"},
}
MERGES = {"用紙": ["C3:E3", "A1:F1"]}
NAMES = {"備考欄": "'用紙'!$C$10", "事務欄": "'用紙'!$J$1:$K$9"}
FIELDS = [
    {"name": "name", "cell": "C3"},
    {"name": "age", "cell": "C4", "type": "integer"},
    {"name": "dept", "cell": {"find": {"text": "部署"}, "offset": {"col": 1}}},
    {"name": "joined", "cell": "C8"},
    {"name": "note", "cell": "備考欄"},
    {"name": "wish", "cell": {"sheet": "別紙", "at": "B1"}},
    {"name": "id", "file": "stem"},
]
ANSWERS = {"用紙": {"C3": "山田", "C4": 30, "C6": "営業", "C8": "2020/4/1", "C10": "なし"}, "別紙": {"B1": "東京"}}


@pytest.fixture
def compare(tmp_path):
    """edit で回答ファイルに手を加え、原本と比べた結果を返す。"""
    original = build_book(tmp_path / "原本.xlsx", FORM, merges=MERGES, names=NAMES)

    def go(edit=None, template=None, fields=FIELDS):
        config = parse_config({"sheet": "用紙", "fields": fields,
                               "template": {"file": str(original), **(template or {})}})
        wb = load_workbook(original)
        for sheet, cells in ANSWERS.items():
            for ref, value in cells.items():
                wb[sheet][ref] = value
        if edit is not None:
            edit(wb, wb["用紙"])
        path = tmp_path / "answer.xlsx"
        wb.save(path)
        return Template(config).compare(path)

    return go


def lines(result):
    return [str(c) for c in result.changes]


def put(**cells):
    def edit(wb, ws):
        for ref, value in cells.items():
            ws[ref] = value
    return edit


def test_filled_inputs_are_not_changes(compare):
    result = compare()
    assert result.changes == [] and result.shifted == {}


@pytest.mark.parametrize("cells, expected", [
    ({"B8": "入社年月日"}, "用紙!B8: '入社日' → '入社年月日'"),
    ({"B8": None}, "用紙!B8: '入社日' → （空欄）"),
    ({"G20": "メモ"}, "用紙!G20: （空欄） → 'メモ'"),
    ({"H4": 31}, "用紙!H4: 数式 =SUM(C4,1) → 31"),
    ({"H4": "=SUM(C4,2)"}, "用紙!H4: 数式 =SUM(C4,1) → 数式 =SUM(C4,2)"),
    ({"H5": dt.datetime(2026, 4, 2)}, "用紙!H5: 2026-04-01 → 2026-04-02"),
    ({"H6": "0.3"}, "用紙!H6: 0.3 → '0.3'"),
    ({"XFD1048576": 1}, "用紙!XFD1048576: （空欄） → 1"),
])
def test_cell_changes(compare, cells, expected):
    result = compare(put(**cells))
    assert lines(result) == [expected]
    assert result.shifted == {}


def test_true_is_not_one(compare):
    assert lines(compare(put(H6=True, G1=1))) == ["用紙!G1: （空欄） → 1", "用紙!H6: 0.3 → TRUE"]


def test_differences_without_meaning_are_ignored(compare):
    def edit(wb, ws):
        ws["H6"] = 0.1 + 0.2
        ws["H7"] = "一行目_x000D_\n二行目"  # Excel のファイルの中での CR LF の書き方
        ws["H5"].number_format = "0"  # 日付でなく数値として読まれる
        ws["G9"] = ""
    assert compare(edit).changes == []


def test_ignore(compare):
    def edit(wb, ws):
        ws["H3"], ws["J5"], ws["A30"] = "x", "x", "x"
        ws.merge_cells("J1:K1")
        wb["別紙"]["A5"] = "x"
    assert len(compare(edit).changes) == 5
    result = compare(edit, {"ignore": ["H3", "事務欄", {"sheet": "別紙", "range": "A5:B6"}]})
    assert lines(result) == ["用紙!A30: （空欄） → 'x'"]


def test_sheets_and_merges(compare):
    def edit(wb, ws):
        ws.unmerge_cells("C3:E3")
        ws.merge_cells("B12:C12")
        wb["別紙"].title = "別紙2"
    assert lines(compare(edit)) == [
        "用紙!C3:E3: 結合の解除", "用紙!B12:C12: セルの結合", "シート '別紙': シートの削除", "シート '別紙2': シートの追加"]


def test_chart_sheet_is_compared_by_name_only(compare):
    def edit(wb, ws):
        wb.create_chartsheet("グラフ").add_chart(BarChart())
    assert lines(compare(edit)) == ["シート 'グラフ': シートの追加"]


def insert(row, amount=1, formula=None):
    """Excel と同じように、結合セルと数式の参照もずらして行を挿入する。"""
    def edit(wb, ws):
        merges = [str(m) for m in ws.merged_cells.ranges]
        for m in merges:
            ws.unmerge_cells(m)
        ws.insert_rows(row, amount)
        for m in merges:
            first, last = m.split(":")
            delta = amount if int(first[1:]) >= row else 0
            ws.merge_cells(f"{first[0]}{int(first[1:]) + delta}:{last[0]}{int(last[1:]) + delta}")
        if formula:
            ws[formula[0]] = formula[1]
            wb["別紙"]["D1"] = formula[2]
    return edit


def test_inserted_row_is_one_change(compare):
    result = compare(insert(4, 1, ("H5", "=SUM(C5,1)", "=用紙!C5")))
    assert lines(result) == ["用紙!4:4: 行の挿入（1 行）"]
    # 番地で指定した欄だけが、別のセルを読むおそれがある
    assert set(result.shifted) == {"age", "joined"}


def test_inserted_rows_above_merge(compare):
    result = compare(insert(2, 2))
    assert lines(result) == ["用紙!2:3: 行の挿入（2 行）"]
    assert set(result.shifted) == {"name", "age", "joined"}


def test_fields_above_the_shift_are_kept(compare):
    assert set(compare(insert(6)).shifted) == {"joined"}


def test_deleted_row_and_other_change(compare):
    def edit(wb, ws):
        ws.delete_rows(4)
        ws["B9"] = "連絡事項"  # もとは B10 の「備考」
    result = compare(edit)
    assert lines(result) == ["用紙!4:4: 行の削除（1 行）", "用紙!B9: '備考' → '連絡事項'"]
    assert set(result.shifted) == {"age", "joined"}


def insert_cols(col, amount=1):
    """Excel と同じように、結合セルもずらして列を挿入する。"""
    def edit(wb, ws):
        merges = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges]
        for r1, c1, r2, c2 in merges:
            ws.unmerge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
        ws.insert_cols(col, amount)
        for r1, c1, r2, c2 in merges:
            ws.merge_cells(start_row=r1, start_column=c1 + amount * (c1 >= col),
                           end_row=r2, end_column=c2 + amount * (c2 >= col))
    return edit


def test_inserted_columns(compare):
    result = compare(insert_cols(2, 2))
    assert lines(result) == ["用紙!B:C: 列の挿入（2 列）"]
    assert set(result.shifted) == {"name", "age", "joined"}
    assert "'用紙' の列が挿入か削除でずれていて" in result.shifted["age"]


def test_column_position_is_narrowed_by_merges(compare):
    """空の列が続く所でも、結合の端（F 列まで）から、記入欄より右の挿入だと分かる。"""
    result = compare(insert_cols(7))
    assert lines(result) == ["用紙!G:G: 列の挿入（1 列）"]
    assert result.shifted == {}
    assert lines(compare(insert_cols(7, 2))) == ["用紙!G:H: 列の挿入（2 列）"]


def test_deleted_column(compare):
    def edit(wb, ws):
        for m in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(m))
        ws.delete_cols(1)
        ws.merge_cells("A1:E1")
        ws.merge_cells("B3:D3")
    result = compare(edit)
    # 結合 A1:F1 の左端ごと削除されたので、残った結合は新しいものに見える
    assert lines(result) == ["用紙!A:A: 列の削除（1 列）", "用紙!A1:E1: セルの結合"]
    assert set(result.shifted) == {"name", "age", "joined"}


@pytest.mark.parametrize("row, col, fields", [
    (8, 2, {"name", "age", "joined"}), (4, 7, {"age", "joined"}), (8, 7, {"joined"})])
def test_rows_and_columns_together(compare, row, col, fields):
    def edit(wb, ws):
        insert_cols(col)(wb, ws)
        insert(row)(wb, ws)
    result = compare(edit)
    letter = "ABCDEFG"[col - 1]
    assert lines(result) == [f"用紙!{letter}:{letter}: 列の挿入（1 列）", f"用紙!{row}:{row}: 行の挿入（1 行）"]
    assert set(result.shifted) == fields


@pytest.mark.parametrize("cells", [
    {"H3": "a", "H4": "b", "H5": "c", "H6": "d", "H7": "e"},  # 1 列まるごとの書き換え
    {"J3": "メモ", "J4": "メモ", "J8": "メモ"},
])
def test_rewritten_column_is_not_a_shift(compare, cells):
    result = compare(put(**cells))
    assert result.shifted == {}
    assert len(result.changes) == len(cells)


def test_insertion_between_unlabeled_inputs_is_suspected(tmp_path):
    """見出しのない欄が続くとどこに挿入されたか決まらないので、欄全体を疑う。"""
    cells = {"A1": "題", "A3": "分野", "A10": "a", "A11": "b", "A12": "c"}
    original = build_book(tmp_path / "t.xlsx", {"S": cells})
    answer = build_book(tmp_path / "a.xlsx", {
        "S": {"A1": "題", "A3": "分野", "B4": "○", "B7": "○", "A11": "a", "A12": "b", "A13": "c"}})
    config = parse_config({"sheet": "S", "template": str(original),
                           "fields": [{"name": "v", "cell": {"range": "B4:B8"}}]})
    assert set(Template(config).compare(answer).shifted) == {"v"}


@pytest.mark.parametrize("cells", [
    {"B3": "a", "H3": "b", "I3": "c", "J3": "d"},  # 1 行まるごとの書き換え
    {"B30": "メモ", "C30": "メモ", "D30": "メモ"},
    {"E9": "メモ", "F9": "メモ", "G9": "メモ"},
])
def test_rewritten_row_is_not_a_shift(compare, cells):
    result = compare(put(**cells))
    assert result.shifted == {}
    assert all(c.kind == "値" for c in result.changes)


def test_long_sheet_is_compared_by_address(tmp_path):
    cells = {f"A{r}": f"項目{r}" for r in (1, 2, 3, 6000)}
    original = build_book(tmp_path / "t.xlsx", {"S": cells})
    answer = build_book(tmp_path / "a.xlsx", {"S": {**cells, "A2": "x"}})
    config = parse_config({"sheet": "S", "template": str(original), "fields": [{"name": "v", "cell": "B1"}]})
    assert lines(Template(config).compare(answer)) == ["S!A2: '項目2' → 'x'"]


# ---- 設定 -------------------------------------------------------------------


def test_config_forms():
    base = {"sheet": "用紙", "fields": FIELDS}
    short = parse_config({**base, "template": "原本.xlsx"}).template
    assert (str(short.file), short.on_change, short.ignore) == ("原本.xlsx", "warn", ())
    full = parse_config({**base, "template": {"file": "a.xlsx", "on_change": "error", "ignore": ["A1:B2", "名前"]}})
    assert full.template.on_change == "error"
    assert [i.range for i in full.template.ignore] == [(1, 1, 2, 2), "名前"]


@pytest.mark.parametrize("value, expected", [
    (None, "template: 原本のファイル名"),
    ({}, "template.file: 原本のファイル名"),
    ({"file": "a.xlsx", "on_change": "skip"}, "template.on_change: warn / error"),
    ({"file": "a.xlsx", "ignore": "A1"}, "template.ignore: 範囲のリスト"),
    ({"file": "a.xlsx", "ignore": [3]}, "template.ignore[0]: 範囲の番地"),
    ({"file": "a.xlsx", "ignore": ["A-"]}, "template.ignore[0]: セル番地"),
    ({"file": "a.xlsx", "ignore": [{"range": "A1", "cell": "A1"}]}, "不明な項目 'cell'"),
    ({"file": "a.xlsx", "x": 1}, "不明な項目 'x'"),
])
def test_config_errors(value, expected):
    with pytest.raises(ConfigError) as e:
        parse_config({"sheet": 0, "fields": FIELDS, "template": value})
    assert len(e.value.errors) == 1 and expected in str(e.value)


def test_ignore_needs_sheet():
    with pytest.raises(ConfigError, match="シートが決まりません"):
        parse_config({"fields": [{"name": "id", "file": "stem"}], "template": {"file": "a.xlsx", "ignore": ["A1"]}})


def test_template_must_fit_config(compare):
    with pytest.raises(ConfigError) as e:
        compare(template={"ignore": ["ない名前", {"sheet": "ない", "range": "A1"}]}, fields=[
            {"name": "v", "cell": {"find": {"text": "ない見出し"}, "offset": {"col": 1}}}])
    assert [m.split(":")[0] for m in e.value.errors] == ["template", "template.ignore[0]", "template.ignore[1]"]
    assert "原本で v の位置が決まりません" in e.value.errors[0]


def test_template_is_relative_to_config(tmp_path):
    (tmp_path / "conf").mkdir()
    cfg = tmp_path / "conf" / "form.yaml"
    cfg.write_text("sheet: 0\ntemplate: 原本.xlsx\nfields:\n  - {name: v, cell: A1}\n", encoding="utf-8")
    assert load_config(cfg).template.file == tmp_path / "conf" / "原本.xlsx"


# ---- コマンド -----------------------------------------------------------------


@pytest.fixture
def cli(tmp_path):
    def go(*args, on_change="warn", extra=""):
        cfg = tmp_path / "form.yaml"
        cfg.write_text(
            f"sheet: 用紙\n{extra}template: {{file: 原本.xlsx, on_change: {on_change}}}\n"
            "fields:\n  - {name: name, cell: B1}\n  - {name: age, cell: B3, type: integer}\n", encoding="utf-8")
        return main(["-c", str(cfg), *args, str(tmp_path / "in")])

    form = {"A1": "氏名", "A3": "年齢", "A5": "備考", "A6": "以上"}
    build_book(tmp_path / "原本.xlsx", {"用紙": form})
    build_book(tmp_path / "in" / "1.xlsx", {"用紙": {**form, "B1": "山田", "B3": 30}})
    build_book(tmp_path / "in" / "2.xlsx", {"用紙": {**form, "B1": "佐藤", "B3": 40, "A3": "学年", "C9": "=1+1"}})
    return go


def add_shifted(tmp_path):
    build_book(tmp_path / "in" / "3.xlsx", {
        "用紙": {"A1": "氏名", "B1": "鈴木", "A4": "年齢", "B4": 50, "A6": "備考", "A7": "以上"}})


def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.reader(f))


def test_cli_warn(cli, tmp_path, capsys):
    out, report = tmp_path / "out.json", tmp_path / "changes.csv"
    assert cli("-o", str(out), "--change-report", str(report)) == 0
    assert [r["age"] for r in json.loads(out.read_text(encoding="utf-8"))] == [30, 40]
    err = capsys.readouterr().err
    assert "2.xlsx: 記入欄以外が 2 か所変わっています\n  - 用紙!A3: '年齢' → '学年'\n" in err
    assert "1.xlsx" not in err
    rows = read_csv(report)
    assert rows[0] == ["file", "sheet", "cell", "kind", "before", "after"]
    assert [r[1:] for r in rows[1:]] == [
        ["用紙", "A3", "値", "年齢", "学年"], ["用紙", "C9", "数式", "", "数式 =1+1"]]


def test_cli_shift_is_error_even_with_warn(cli, tmp_path, capsys):
    add_shifted(tmp_path)
    out = tmp_path / "out.json"
    assert cli("-o", str(out), "--on-error", "keep") == 1
    row = json.loads(out.read_text(encoding="utf-8"))[2]
    assert (row["name"], row["age"]) == ("鈴木", None)
    assert len(row["_errors"]) == 1 and row["_errors"][0].startswith("age: シート '用紙' の行が")
    assert "行の挿入（1 行）" in capsys.readouterr().err


def test_cli_error(cli, tmp_path, capsys):
    out = tmp_path / "out.json"
    assert cli("-o", str(out), on_change="error") == 1
    assert [r["name"] for r in json.loads(out.read_text(encoding="utf-8"))] == ["山田"]
    err = capsys.readouterr().err
    assert "2.xlsx: 記入欄以外の変更: 用紙!A3: '年齢' → '学年'" in err
    assert "警告" not in err


def test_cli_fail_writes_changes_found_so_far(cli, tmp_path):
    report = tmp_path / "changes.csv"
    assert cli("-f", "csv", "--on-error", "fail", "--change-report", str(report), on_change="error") == 1
    assert len(read_csv(report)) == 3


def test_cli_check_lists_up_to_ten(cli, tmp_path, capsys):
    wb = load_workbook(tmp_path / "原本.xlsx")
    for r in range(1, 13):
        wb["用紙"].cell(r, 8, "メモ")
    wb.save(tmp_path / "in" / "3.xlsx")
    report = tmp_path / "changes.csv"
    assert cli("--check", "--change-report", str(report)) == 0
    out = capsys.readouterr().out
    assert "記入欄以外が 12 か所変わっています" in out and "  - ほか 2 か所\n" in out
    assert len(read_csv(report)) == 1 + 2 + 12


def test_cli_wrong_form_is_not_compared(cli, tmp_path, capsys):
    build_book(tmp_path / "in" / "3.xlsx", {"用紙": {"A1": "別の用紙"}})
    assert cli("--check", extra="form_check: [{cell: A1, expect: 氏名}]\n") == 1
    assert "3.xlsx: 記入欄以外" not in capsys.readouterr().out


def test_cli_usage_errors(cli, tmp_path, capsys):
    same = str(tmp_path / "x.csv")
    with pytest.raises(SystemExit):
        cli("-o", same, "--change-report", same)
    (tmp_path / "原本.xlsx").unlink()
    assert cli("--check") == 2
    assert "原本" in capsys.readouterr().err

    cfg = tmp_path / "none.yaml"
    cfg.write_text("sheet: 0\nfields:\n  - {name: v, cell: A1}\n", encoding="utf-8")
    with pytest.raises(SystemExit):
        main(["-c", str(cfg), "--change-report", same, str(tmp_path / "in")])
    assert "template を指定してください" in capsys.readouterr().err
