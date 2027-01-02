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
    assert one({"cell": {"at": "A1", "sheet": "別紙"}}, p, sheet="一枚目") == "second"
    r = one({"cell": "A1"}, p, sheet="ない")
    assert "シート 'ない' がありません" in r.errors[0][1]


def test_active_sheet_is_not_used(book):
    # 回答者が「表紙」を開いたまま保存しても、指定したシートを読む（issue #4）
    p = book({"回答用紙": {"C3": "山田"}, "表紙": {"C3": "記入例"}}, active=1)
    assert one({"cell": "C3"}, p, sheet="回答用紙") == "山田"
    assert one({"cell": "C3"}, p, sheet=0) == "山田"
    assert one({"cell": {"at": "C3", "sheet": "回答用紙"}}, p, sheet=None) == "山田"


def test_defined_name(book):
    p = book({"S": {"B20": "自由記述です", "A1": "見出し", "A4": 100}},
             merges={"S": ["B20:F24"]},
             names={"回答_自由記述": "'S'!$B$20", "合計見出し": "'S'!$A$1",
                    "結合全体": "'S'!$B$20:$F$24"})
    assert one({"cell": {"at": "回答_自由記述"}}, p) == "自由記述です"
    assert one({"cell": {"at": "合計見出し", "offset": {"row": 3}}, "type": "integer"}, p) == 100
    assert one({"cell": "回答_自由記述"}, p) == "自由記述です"
    # 1 つの結合セルを指す名前は、複数セルの参照でも 1 つのセルとして読む
    assert one({"cell": "結合全体"}, p) == "自由記述です"
    r = one({"cell": "ない"}, p)
    assert r.errors == [("v", "名前の定義 'ない' がありません")]
    for typo in ("C1O", "Ｃ３"):
        r = one({"cell": typo}, p)
        assert r.errors == [("v", f"名前の定義 {typo!r} がありません（セル番地の書き間違いの可能性もあります）")]


def test_defined_name_of_range(book):
    p = book({"S": {"C1": "a", "C3": "c", "D1": "x", "D3": "z"}}, merges={"S": ["A1:A2"]},
             names={"回答欄": "'S'!$C$1:$C$3", "飛び": "'S'!$C$1,'S'!$C$3", "一つ": "'S'!$C$1",
                    "結合より広い": "'S'!$A$1:$A$3"})
    assert one({"cell": {"range": "回答欄"}}, p) == ["a", "c"]
    assert one({"cell": {"range": "回答欄"}, "keep_empty": True}, p) == ["a", None, "c"]
    assert one({"cell": {"range": "回答欄", "offset": {"col": 1}}}, p) == ["x", "z"]
    assert one({"cell": {"range": "一つ"}}, p) == ["a"]
    assert one({"cell": {"at": "一つ", "size": {"rows": 3}}}, p) == ["a", "c"]
    # 左上だけを黙って読まない
    r = one({"cell": "回答欄"}, p)
    assert r.errors == [("v", "名前の定義 '回答欄' は複数のセル（C1:C3）を指しています。"
                              "範囲で読むときは {range: 回答欄} と書いてください")]
    assert "複数のセル（A1:A3）" in one({"cell": "結合より広い"}, p).errors[0][1]
    for cell in ("飛び", {"range": "飛び"}):
        assert "離れた複数の範囲" in one({"cell": cell}, p).errors[0][1]


def test_defined_name_of_range_on_another_sheet(book):
    p = book({"S": {"A1": "S"}, "T": {"A1": "t1", "A2": "t2"}}, names={"別": "'T'!$A$1:$A$2"})
    assert one({"cell": {"range": "別"}}, p, sheet="S") == ["t1", "t2"]


def test_range_skips_blanks(book):
    p = book({"S": {"C20": "a", "C22": " b ", "C24": "c"}})
    assert one({"cell": {"range": "C20:C24"}}, p) == ["a", "b", "c"]
    assert one({"cell": {"range": "C20:C24", "offset": {"col": 1}}}, p) == []
    assert one({"cell": {"at": "C20", "size": {"rows": 3}}}, p) == ["a", "b"]


def test_find_within_defined_name(book):
    p = book({"S": {"A1": "氏名", "B1": "欄外", "A3": "氏名", "B3": "山田"}, "T": {"A1": "氏名", "B1": "別シート"}},
             names={"欄": "'S'!$A$3:$B$4", "別": "'T'!$A$1:$B$2", "飛び": "'S'!$A$1,'S'!$A$3"})

    def find(within):
        return one({"cell": {"find": {"text": "氏名", "within": within}, "offset": {"col": 1}}}, p, sheet="S")

    assert find("欄") == find("A3:B4") == "山田"
    # 名前が別のシートを指していれば、探すのも読むのもそのシート
    assert find("別") == "別シート"
    assert "離れた複数の範囲" in find("飛び").errors[0][1]
    assert find("ない").errors == [("v", "名前の定義 'ない' がありません")]


def test_find_with_offset_and_merge(book):
    p = book({"S": {"B3": "所属", "D3": "営業部", "E3": "右端の右"}}, merges={"S": ["B3:C3"]})
    assert one({"cell": {"find": {"match": "^所属"}, "offset": {"col": 2}}}, p) == "営業部"
    assert one({"cell": {"find": {"match": "^所属"}, "offset": {"col": 1}, "offset_from": "end"}}, p) == "営業部"
    assert one({"cell": {"find": {"match": "^所属"}, "offset": {"col": 2}, "offset_from": "end"}}, p) == "右端の右"


def test_offset_target_inside_merge(book):
    p = book({"S": {"A1": "見出し", "B1": "値"}}, merges={"S": ["B1:C2"]})
    assert one({"cell": {"find": {"text": "見出し"}, "offset": {"row": 1, "col": 2}}}, p) == "値"


def test_offset_inside_same_merge_is_error(book):
    # 結合セルの見出しから、同じ結合範囲の内側にずれたら見出しを値にせずエラー（issue #3）
    p = book({"S": {"B6": "メールアドレス", "D6": "a@example.com", "B7": "氏名", "B8": "山田"}},
             merges={"S": ["B6:C6", "B7:B8"]})
    r = one({"cell": {"find": {"match": "^メール"}, "offset": {"col": 1}}}, p)
    assert r.errors == [("v", "ずらした先 C6 が、起点の結合セル B6:C6 の内側です。"
                              "offset_from: end を指定するか、結合範囲の外まで offset を大きくしてください")]
    r = one({"cell": {"at": "B7", "offset": {"row": 1}}}, p)
    assert "ずらした先 B8 が、起点の結合セル B7:B8 の内側です" in r.errors[0][1]
    r = one({"cell": {"at": "C6", "offset": {"col": -1}, "offset_from": "end"}}, p)
    assert "B6:C6 の内側です。結合範囲の外まで" in r.errors[0][1]
    r = one({"cell": {"find": {"match": "^メール"}, "offset": {"col": 1}, "size": {"cols": 2}}}, p)
    assert "B6:C6 の内側です" in r.errors[0][1]
    # 結合範囲の外に出ればよい。offset なしで結合セルを読むのは今まで通り
    assert one({"cell": {"find": {"match": "^メール"}, "offset": {"col": 2}}}, p) == "a@example.com"
    assert one({"cell": {"find": {"match": "^メール"}, "offset": {"col": 1}, "offset_from": "end"}},
               p) == "a@example.com"
    assert one({"cell": {"at": "B7", "offset": {"row": 1}, "offset_from": "end"}}, p) is None
    assert one({"cell": "C6"}, p) == "メールアドレス"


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
    r = one({"cell": {"at": "A1", "offset": {"col": -1}}}, p)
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


def test_extract_no_match(book):
    # issue #6: 値はあるのにパターンに一致しないときは、空欄ではなく専用のエラーにする
    p = book({"S": {"C4": "営業部(S01)"}})
    no_match = ("v", "パターンに一致しません: '営業部(S01)'")
    r = one({"cell": "C4", "extract": {"match": r"\[(\w+)\]"}, "required": True}, p)
    assert r.errors == [no_match]
    assert one({"cell": "C4", "extract": {"match": r"\[(\w+)\]"}}, p) is None
    assert one({"cell": "C4", "extract": {"match": r"\[(\w+)\]", "on_no_match": "empty"}}, p) is None
    assert one({"cell": "C4", "extract": {"match": r"\[(\w+)\]"}, "default": "-"}, p) == "-"
    r = one({"cell": "C4", "extract": {"match": r"\[(\w+)\]", "on_no_match": "error"}}, p)
    assert r.errors == [no_match]
    r = one({"cell": "C4", "extract": {"match": r"\[(\w+)\]", "on_no_match": "error"}, "default": "-"}, p)
    assert r.errors == [no_match]
    # 空欄はパターンにかけないので、これまでどおり空欄として扱う
    assert one({"cell": "C9", "extract": {"match": r"x", "on_no_match": "error"}}, p) is None
    r = one({"cell": "C9", "extract": {"match": r"x"}, "required": True}, p)
    assert r.errors == [("v", "必須項目が空欄です")]


def test_extract_no_match_in_list(book):
    p = book({"S": {"A1": "No.1", "A2": "なし", "A3": "No.3"}})
    assert one({"cell": {"range": "A1:A4"}, "extract": {"match": r"\d+"}}, p) == ["1", "3"]
    r = one({"cell": {"range": "A1:A4"}, "extract": {"match": r"\d+", "on_no_match": "error"}}, p)
    assert r.errors == [("v", "パターンに一致しません: 'なし'")]
    r = one({"cell": {"range": "A1:A4"}, "extract": {"match": r"\d+"}, "required": True}, p)
    assert r.errors == [("v", "パターンに一致しません: 'なし'")]


def test_extract_no_match_in_file_name(tmp_path):
    # issue #6 の再現例
    from conftest import build_book
    p = build_book(tmp_path / "a.xlsx", {"S": {}})
    data = {"fields": [{"name": "id", "file": "stem", "extract": {"match": "^(\\d{5})_"}, "required": True}]}
    r = run(data, p)
    assert r.errors == [("id", "パターンに一致しません: 'a'")]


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
    assert (r.record["a"], r.record["b"], r.record["c"]) == (None, None, "x")  # エラーの項目だけ空欄
    assert [e[0] for e in r.errors] == ["a", "b"]


def test_broken_file(tmp_path):
    p = tmp_path / "broken.xlsx"
    p.write_bytes(b"not a zip")
    r = run({"fields": [{"name": "a", "cell": "A1"}]}, p)
    assert r.errors[0][0] is None
    assert "Excel ファイルとして開けません" in r.errors[0][1]


def _set_cached_value(path, cell_ref, formula, cached):
    """openpyxl は数式の計算結果を保存しないので、Excel が保存したのと同じ形に書き換える。"""
    import re
    import zipfile

    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    name = "xl/worksheets/sheet1.xml"
    xml = files[name].decode("utf-8")
    # openpyxl が書く数式セルの形は環境によって違う（<v></v> / <v /> など）ので、セルごと置き換える
    pattern = re.compile(rf'<c r="{cell_ref}"(?:\s[^>]*)?(?:/>|>.*?</c>)', re.DOTALL)
    xml, n = pattern.subn(f'<c r="{cell_ref}"><f>{formula}</f><v>{cached}</v></c>', xml)
    assert n == 1, xml
    files[name] = xml.encode("utf-8")
    with zipfile.ZipFile(path, "w") as z:
        for n, b in files.items():
            z.writestr(n, b)


def test_formula_reads_cached_value(book):
    p = book({"S": {"A1": 2, "A2": "=A1*3"}})
    _set_cached_value(p, "A2", "A1*3", 6)
    assert one({"cell": "A2", "type": "integer"}, p) == 6


def test_sheet_number_out_of_range(book):
    p = book({"一枚目": {"A1": "x"}})
    r = one({"cell": "A1"}, p, sheet=1)
    assert "シート番号 1 がありません（シートは 1 枚）" in r.errors[0][1]


def test_chartsheet_is_not_a_worksheet(tmp_path):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference

    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = 1
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=1, min_row=1, max_row=1))
    wb.create_chartsheet("グラフ").add_chart(chart)
    wb.active = 1
    p = tmp_path / "chart.xlsx"
    wb.save(p)
    r = one({"cell": "A1"}, p, sheet="グラフ")
    assert "ワークシートではありません" in r.errors[0][1]
    # 番号はタブの並び（グラフシートも含む）で数える
    assert one({"cell": "A1"}, p, sheet=0) == "1"
    r = one({"cell": "A1"}, p, sheet=1)
    assert "シート番号 1（'グラフ'） はワークシートではありません" in r.errors[0][1]


def test_sheet_number_counts_chartsheets_in_tab_order(tmp_path):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference

    wb = Workbook()
    ws = wb.active
    ws.title = "表紙"
    ws["A1"] = "表紙"
    answer = wb.create_sheet("回答")
    answer["A1"] = "回答"
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=1, min_row=1, max_row=1))
    # タブの並び: グラフ, 表紙, 回答
    wb.create_chartsheet("グラフ", 0).add_chart(chart)
    wb.active = 1
    p = tmp_path / "chart_first.xlsx"
    wb.save(p)
    assert one({"cell": "A1"}, p, sheet=1) == "表紙"
    assert one({"cell": "A1"}, p, sheet=2) == "回答"
    r = one({"cell": "A1"}, p, sheet=3)
    assert "シート番号 3 がありません（シートは 3 枚）" in r.errors[0][1]


def test_defined_name_scopes_and_errors(tmp_path):
    from openpyxl import Workbook
    from openpyxl.workbook.defined_name import DefinedName

    wb = Workbook()
    s = wb.active
    s.title = "S"
    t = wb.create_sheet("T")
    s["C3"] = "S のローカル"
    t["B2"] = "T の値"
    s.defined_names["ローカル"] = DefinedName("ローカル", attr_text="'S'!$C$3")
    t.defined_names["Tのローカル"] = DefinedName("Tのローカル", attr_text="'T'!$B$2")
    wb.defined_names["別シート"] = DefinedName("別シート", attr_text="'T'!$B$2")
    wb.defined_names["定数"] = DefinedName("定数", attr_text="42")
    wb.defined_names["消えたシート"] = DefinedName("消えたシート", attr_text="'Nope'!$A$1")
    p = tmp_path / "names.xlsx"
    wb.save(p)

    assert one({"cell": {"at": "ローカル"}}, p) == "S のローカル"
    # ブック全体の名前が別シートを指していれば、そのシートから読む
    assert one({"cell": {"at": "別シート"}}, p) == "T の値"
    # 読んでいるシート以外のシートの名前も見つける
    assert one({"cell": {"at": "Tのローカル"}}, p) == "T の値"
    r = one({"cell": {"at": "定数"}}, p)
    assert "名前の定義 '定数' はセルを指していません（42）" in r.errors[0][1]
    r = one({"cell": {"at": "消えたシート"}}, p)
    assert "参照先シート 'Nope' がありません" in r.errors[0][1]


def test_range_and_size_over_merged_and_multiple_columns(book):
    p = book({"S": {"A1": "結合", "A2": "x", "B2": "y"}}, merges={"S": ["A1:B1"]})
    # 行優先で並び、結合範囲の左上以外は空として除かれる
    assert one({"cell": {"range": "A1:B2"}}, p) == ["結合", "x", "y"]
    assert one({"cell": {"at": "A1", "size": {"rows": 2, "cols": 2}}}, p) == ["結合", "x", "y"]
    r = one({"cell": {"at": "A1", "size": {"rows": 2}, "offset": {"row": -1}}}, p)
    assert "範囲外" in r.errors[0][1]
    r = one({"cell": {"range": "A1:A2", "offset": {"row": -1}}}, p)
    assert "範囲外" in r.errors[0][1]


def test_list_type_default_and_required(book):
    p = book({"S": {"A1": "1", "A2": "２", "B1": "x"}})
    assert one({"cell": {"range": "A1:A3"}, "type": "integer"}, p) == [1, 2]
    assert one({"cell": {"range": "C1:C3"}, "type": "integer", "default": [1, "2"]}, p) == [1, 2]
    assert one({"cell": {"range": "C1:C3"}, "default": "なし"}, p) == ["なし"]
    assert one({"cell": {"range": "C1:C3"}, "default": None}, p) is None
    r = one({"cell": {"range": "C1:C3"}, "required": True}, p)
    assert r.errors == [("v", "必須項目が空欄です")]
    r = one({"cell": {"range": "A1:B1"}, "type": "integer"}, p)
    assert r.errors == [("v", "integer に変換できません: 'x'")]


def test_extract_result_is_stripped(book):
    p = book({"S": {"A1": "氏名: 山田 ／"}})
    assert one({"cell": "A1", "extract": {"match": r":(.*)／"}}, p) == "山田"
    assert one({"cell": "A1", "extract": {"match": r":(.*)／"}, "strip": False}, p) == " 山田 "


# ---- labels（issue #8） ------------------------------------------------------

CHOICES = {"B1": "1. 営業", "B2": "2. 分析", "B3": "3. 英語", "B4": "4. 発表"}


def _labels(p, cell=None, **extra):
    return one({"cell": {"range": "C1:C4", "labels": {"col": -1}, **(cell or {})}, **extra}, p)


def test_labels_of_marked_cells(book):
    p = book({"S": {**CHOICES, "C1": "×", "C2": "○", "C4": " ✓ "}})
    assert _labels(p) == ["2. 分析", "4. 発表"]
    assert _labels(p, extract={"match": r"^\d+\.\s*(.+)"}) == ["分析", "発表"]


def test_labels_in_a_row_and_with_size_and_offset(book):
    p = book({"S": {"A1": "分野", "B1": "営業", "C1": "分析", "D1": "英語", "B2": "○", "D2": "○"}})
    assert one({"cell": {"range": "B2:D2", "labels": {"row": -1}}}, p) == ["営業", "英語"]
    assert one({"cell": {"range": "B1:D1", "offset": {"row": 1}, "labels": {"row": -1}}}, p) == ["営業", "英語"]
    cell = {"find": {"text": "分野"}, "offset": {"row": 1, "col": 1}, "size": {"cols": 3}, "labels": {"row": -1}}
    assert one({"cell": cell}, p) == ["営業", "英語"]


def test_labels_custom_values(book):
    p = book({"S": {**CHOICES, "C1": "済", "C2": "未"}})
    assert _labels(p, true_values=["済"], false_values=["未", ""]) == ["1. 営業"]


def test_labels_nothing_selected(book):
    p = book({"S": {**CHOICES, "C1": "×"}})
    assert _labels(p) == []
    assert _labels(p, default="なし") == ["なし"]
    assert _labels(p, required=True).errors == [("v", "必須項目が空欄です")]


def test_labels_errors(book):
    r = _labels(book({"S": {**CHOICES, "C2": "△"}}))
    assert r.errors == [("v", "セル C2 の記入が選択か非選択か判定できません: '△'")]
    # 見出しが空でも、選択されていなければ構わない
    p = book({"S": {"B1": "営業", "C1": "○"}})
    assert _labels(p) == ["営業"]
    r = _labels(book({"S": {"B1": "営業", "C2": "○"}}))
    assert r.errors == [("v", "選択されたセル C2 の見出しが空です")]
    r = _labels(book({"S": {**CHOICES, "C2": "○"}}), extract={"match": "^X"})
    assert r.errors == [("v", "選択されたセル C2 の見出しが空です")]
    r = _labels(book({"S": {"C1": "○"}}), cell={"labels": {"col": -3}})
    assert "範囲外" in r.errors[0][1]


def test_labels_with_merged_cells(book):
    p = book({"S": {"A1": "営業", "C1": "○"}}, merges={"S": ["A1:B1"]})
    assert _labels(p) == ["営業"]
    # 記入欄自体が結合されていて、見出しの位置がその内側になる
    p = book({"S": {"C1": "○", "E1": "営業"}}, merges={"S": ["C1:D1"]})
    r = _labels(p, cell={"labels": {"col": 1}})
    assert "同じ結合セルの内側" in r.errors[0][1]
    assert _labels(p, cell={"labels": {"col": 2}}) == ["営業"]


def test_labels_with_defined_name(book):
    p = book({"S": {**CHOICES, "C2": "○"}},
             names={"欄": "'S'!$C$1:$C$4", "表": "'S'!$C$1:$D$4"})
    assert _labels(p, cell={"range": "欄"}) == ["2. 分析"]
    # 名前の範囲の大きさは、ブックを読むときに確かめる
    r = _labels(p, cell={"range": "表"})
    assert r.errors == [("v", "labels は使えません: 1 列か 1 行の範囲でだけ使えます（範囲 C1:D4）")]
    r = _labels(p, cell={"range": "欄", "labels": {"row": 1}})
    assert "重なっています" in r.errors[0][1]


# ---- keep_empty（issue #8） --------------------------------------------------


def test_keep_empty(book):
    p = book({"S": {"A1": 5, "A3": 3, "B2": " "}})
    assert one({"cell": {"range": "A1:A3"}, "type": "integer"}, p) == [5, 3]
    assert one({"cell": {"range": "A1:A3"}, "type": "integer", "keep_empty": True}, p) == [5, None, 3]
    assert one({"cell": {"at": "A1", "size": {"rows": 3}}, "keep_empty": True}, p) == ["5", None, "3"]
    # 複数列は行優先の 1 列。空白だけのセルも空欄
    assert one({"cell": {"range": "A1:B3"}, "keep_empty": True}, p) == ["5", None, None, None, "3", None]
    assert one({"cell": {"range": "A1:A3"}, "keep_empty": True, "extract": {"match": "5"}}, p) == ["5", None, None]


def test_keep_empty_all_blank(book):
    p = book({"S": {"A1": 5}})
    f = {"cell": {"range": "C1:C3"}, "keep_empty": True}
    assert one(f, p) == [None, None, None]
    assert one({**f, "default": "なし"}, p) == ["なし"]
    assert one({**f, "required": True}, p).errors == [("v", "必須項目が空欄です")]


def test_keep_empty_boolean(book):
    p = book({"S": {"A1": "○", "A3": "×"}})
    f = {"cell": {"range": "A1:A3"}, "type": "boolean", "keep_empty": True}
    assert one(f, p) == [True, None, False]
    assert one({**f, "false_values": ["×", ""]}, p) == [True, False, False]
    assert one({**f, "cell": {"range": "C1:C2"}, "false_values": [""]}, p) == [False, False]
