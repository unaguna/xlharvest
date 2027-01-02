"""図形・画像・グラフ・フォーム部品・コメントの、原本との違いを見つける。"""

import zipfile

import pytest

from conftest import build_book
from xlharvest.cli import main
from xlharvest.config import parse_config
from xlharvest.drawings import read_drawings
from xlharvest.errors import ConfigError
from xlharvest.template import Template

CELLS = {"S": {f"A{r}": f"項目{r}" for r in range(1, 21)}}

NS = ('xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" '
      'xmlns:xdr14="http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing"')
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def anchor(body, row, col, rows=1, cols=1):
    def marker(name, r, c):
        return (f"<xdr:{name}><xdr:col>{c - 1}</xdr:col><xdr:colOff>0</xdr:colOff>"
                f"<xdr:row>{r - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{name}>")
    return (f"<xdr:twoCellAnchor>{marker('from', row, col)}{marker('to', row + rows, col + cols)}"
            f"{body}<xdr:clientData/></xdr:twoCellAnchor>")


def sp(text="", name="図形 1", box=False, geometry="rect", number=2):
    paragraphs = "".join(f"<a:p><a:r><a:t>{t}</a:t></a:r></a:p>" for t in text.split("\n"))
    return (f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{number}" name="{name}"/>'
            f'<xdr:cNvSpPr{" txBox=" + chr(34) + "1" + chr(34) if box else ""}/></xdr:nvSpPr>'
            f'<xdr:spPr><a:prstGeom prst="{geometry}"><a:avLst/></a:prstGeom></xdr:spPr>'
            f'<xdr:txBody><a:bodyPr/>{paragraphs}</xdr:txBody></xdr:sp>')


def frame(uri):
    return (f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="9" name="枠"/><xdr:cNvGraphicFramePr/>'
            f'</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
            f'<a:graphic><a:graphicData uri="{uri}"/></a:graphic></xdr:graphicFrame>')


PIC = '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="5" name="図 4"/><xdr:cNvPicPr/></xdr:nvPicPr></xdr:pic>'


def control(kind, text, number, row, col):
    """Excel の書く VML。<br> が閉じられていないので、XML としては読めない。"""
    return (f'<v:shape id="Check_x0020_Box_x0020_1" o:spid="_x0000_s{number}" type="#_x0000_t201" style=\'x\'>'
            f"<v:textbox style='x'><div><font face=\"x\">{text}</font></div></v:textbox>"
            f'<x:ClientData ObjectType="{kind}">\n <x:Anchor>\n  {col - 1}, 15, {row - 1}, 2, {col}, 3, {row}, 4</x:Anchor>'
            f"</x:ClientData></v:shape>")


@pytest.fixture
def make(tmp_path):
    """シートに部品の XML を足したブックを作る。"""
    def go(name, shapes=(), vml=None, threaded=None, comments=None, cells=CELLS):
        plain = build_book(tmp_path / "plain.xlsx", cells)
        path = tmp_path / name
        path.parent.mkdir(exist_ok=True)
        parts = {}
        if shapes:
            parts["drawing", "xl/drawings/drawing1.xml"] = f"<xdr:wsDr {NS}>{''.join(shapes)}</xdr:wsDr>"
        if vml is not None:
            parts["vmlDrawing", "xl/drawings/vmlDrawing1.vml"] = f"<xml>{vml}</xml>"
        if comments is not None:
            items = "".join(f'<comment ref="{ref}" authorId="0"><text>{text}</text></comment>'
                            for ref, text in comments.items())
            parts["comments", "xl/comments1.xml"] = (
                '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f"<authors><author>x</author></authors><commentList>{items}</commentList></comments>")
        if threaded is not None:
            items = "".join(f'<threadedComment ref="{ref}"><text>{text}</text></threadedComment>'
                            for ref, text in threaded)
            parts["threadedComment", "xl/threadedComments/threadedComment1.xml"] = (
                '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
                f"{items}</ThreadedComments>")
        rels = "".join(f'<Relationship Id="r{i}" Type="{REL}/{kind}" Target="/{part}"/>'
                       for i, (kind, part) in enumerate(parts))
        with zipfile.ZipFile(plain) as src, zipfile.ZipFile(path, "w") as dst:
            for item in src.namelist():
                dst.writestr(item, src.read(item))
            for (_, part), xml in parts.items():
                dst.writestr(part, xml)
            dst.writestr("xl/worksheets/_rels/sheet1.xml.rels",
                         '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                         f"{rels}</Relationships>")
        return path
    return go


@pytest.fixture
def compare(make):
    def go(before, after, **template):
        config = parse_config({
            "sheet": "S", "fields": [{"name": "v", "cell": "B2"}],
            "template": {"file": str(make("原本.xlsx", **before)), **template}})
        return [str(c) for c in Template(config).compare(make("a.xlsx", **after)).changes]
    return go


NOTE = anchor(sp("注意", "テキスト ボックス 1", box=True), 3, 3, 2, 2)


def test_same_shapes(compare):
    assert compare({"shapes": [NOTE]}, {"shapes": [NOTE]}) == []


@pytest.mark.parametrize("shape, expected", [
    (sp("○", "楕円 3", geometry="ellipse"), "図形の追加（楕円「○」）"),
    (sp("一\n二", box=True), "図形の追加（テキストボックス「一 二」）"),
    (sp(geometry="heart"), "図形の追加"),
    (PIC, "画像の追加"),
    (frame("http://schemas.openxmlformats.org/drawingml/2006/chart"), "グラフの追加"),
    (frame("http://schemas.openxmlformats.org/drawingml/2006/diagram"), "図形の追加（SmartArt）"),
    (f"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id='7' name='g'/></xdr:nvGrpSpPr>{sp('a')}{sp('b')}</xdr:grpSp>",
     "図形の追加（図形のグループ「a b」）"),
    ("<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id='7' name='c'/></xdr:nvCxnSpPr></xdr:cxnSp>", "図形の追加（線）"),
])
def test_added_even_over_inputs(compare, shape, expected):
    assert compare({"shapes": [NOTE]}, {"shapes": [NOTE, anchor(shape, 2, 2)]}) == [f"S!B2:C3: {expected}"]


def test_handwriting_is_read_from_the_newer_form(compare):
    ink = ('<mc:AlternateContent><mc:Choice Requires="xdr14"><xdr:contentPart/></mc:Choice>'
           f"<mc:Fallback>{PIC}</mc:Fallback></mc:AlternateContent>")
    assert compare({}, {"shapes": [anchor(ink, 2, 2)]}) == ["S!B2:C3: 図形の追加（手書き）"]


def test_shape_without_cell(compare):
    shape = f"<xdr:absoluteAnchor>{sp('x')}<xdr:clientData/></xdr:absoluteAnchor>"
    assert compare({}, {"shapes": [shape]}) == ["シート 'S': 図形の追加（四角形「x」）"]
    assert compare({"shapes": [shape]}, {"shapes": [shape]}) == []


def test_removed_changed_and_moved(compare):
    def box(text, row, name="箱 1"):
        return anchor(sp(text, name, box=True), row, 3)
    assert compare({"shapes": [NOTE]}, {}) == ["S!C3:E5: 図形の削除（テキストボックス「注意」）"]
    assert compare({"shapes": [box("前", 3)]}, {"shapes": [box("後", 3)]}) == [
        "S!C3:D4: 図形の変更（テキストボックス「前」 → テキストボックス「後」）"]
    assert compare({"shapes": [box("前", 3)]}, {"shapes": [box("前", 9)]}) == [
        "S!C9:D10: 図形の移動（テキストボックス「前」、もとは C3:D4）"]
    assert compare({"shapes": [box("前", 3)]}, {"shapes": [box("前", 4)]}) == []  # 隣のセルまでは動きとみなさない


def test_renamed_or_renumbered_shape_is_the_same(compare):
    """Excel 以外で保存し直すと、名前や番号が変わることがある。"""
    assert compare({"shapes": [anchor(sp("a", "四角形 1", number=2), 3, 3), anchor(sp("b", "四角形 2"), 9, 3)]},
                   {"shapes": [anchor(sp("b", "x"), 9, 3), anchor(sp("a", "y", number=0), 3, 3)]}) == []


def test_one_of_identical_shapes_removed(compare):
    boxes = [anchor(sp("□", "四角 1"), r, 3) for r in (3, 8, 13)]
    assert compare({"shapes": boxes}, {"shapes": [boxes[0], boxes[2]]}) == ["S!C8:D9: 図形の削除（四角形「□」）"]


def test_shapes_follow_inserted_rows(compare):
    cells = {"S": {f"A{r if r < 3 else r + 4}": f"項目{r}" for r in range(1, 21)}}
    before = {"shapes": [NOTE], "comments": {"A5": "<t>注</t>"}}
    moved = anchor(sp("注意", "テキスト ボックス 1", box=True), 7, 3, 2, 2)
    expected = ["S!3:6: 行の挿入（4 行）"]
    assert compare(before, {"shapes": [moved], "comments": {"A9": "<t>注</t>"}, "cells": cells}) == expected
    # 「セルに合わせて移動しない」図形は、もとの位置に残る
    assert compare(before, {"shapes": [NOTE], "comments": {"A9": "<t>注</t>"}, "cells": cells}) == expected


def test_comment_on_deleted_row(compare):
    cells = {"S": {f"A{r if r < 5 else r - 1}": f"項目{r}" for r in range(1, 21) if r != 5}}
    assert compare({"comments": {"A5": "<t>注</t>"}}, {"cells": cells}) == [
        "S!5:5: 行の削除（1 行）", "S!A5: コメントの削除（'注'）"]


def test_controls(compare):
    check = control("Checkbox", "はい", 1025, 4, 3)
    # Excel は同じ部品を drawing にも書く
    twin = ('<mc:AlternateContent><mc:Choice Requires="a14">' + anchor(sp("はい", "Check Box 1", number=1025), 4, 3)
            + "</mc:Choice><mc:Fallback/></mc:AlternateContent>")
    original = {"shapes": [twin], "vml": check}
    assert compare(original, original) == []
    assert compare(original, {"vml": check}) == []
    assert compare(original, {}) == ["S!C4:D5: フォーム部品の削除（チェックボックス「はい」）"]
    added = check + control("Button", "送信<br>する", 1026, 9, 3) + control("Pict", "", 1027, 12, 3)
    assert compare(original, {"shapes": [twin], "vml": added}) == [
        "S!C9:D10: フォーム部品の追加（ボタン「送信 する」）", "S!C12:D13: オブジェクトの追加"]
    assert compare({}, {"vml": control("Note", "x", 1028, 3, 3)}) == []


def test_comments(compare):
    rich = "<r><t>記入</t></r><r><t>例</t></r><rPh sb='0' eb='1'><t>キニュウ</t></rPh>"
    before = {"comments": {"B2": rich, "A3": "<t>x</t>"}}
    assert compare(before, {"comments": {"B2": "<t>記入例</t>", "A3": "<t>x</t>"}}) == []
    assert compare(before, {"comments": {"B2": "<t>記入</t>", "C4": "<t>質問</t>"}}) == [
        "S!B2: コメントの変更（'記入例' → '記入'）", "S!A3: コメントの削除（'x'）", "S!C4: コメントの追加（'質問'）"]


def test_threaded_comment_text(compare):
    after = {"comments": {"B2": "<t>[スレッド化されたコメント] 古い Excel では…</t>"},
             "threaded": [("B2", "質問"), ("B2", "返信")]}
    assert compare({}, after) == ["S!B2: コメントの追加（'質問\\n返信'）"]


def test_ignore(compare):
    after = {"shapes": [NOTE, anchor(sp("印"), 9, 9)], "comments": {"I9": "<t>x</t>"}}
    assert len(compare({"shapes": [NOTE]}, after)) == 2
    assert compare({"shapes": [NOTE]}, after, ignore=["I9:J10"]) == []
    assert compare(after, {"shapes": [NOTE]}, ignore=["I9:J10"]) == []


def test_sheet_without_drawings(tmp_path):
    path = build_book(tmp_path / "a.xlsx", {"S": {"A1": 1}, "T": {}})
    drawings = read_drawings(path)
    assert set(drawings) == {"S", "T"}
    assert drawings["S"].shapes == [] and drawings["S"].comments == {}


def test_cli(make, tmp_path, capsys):
    make("原本.xlsx", shapes=[NOTE])
    make("in/1.xlsx", shapes=[NOTE, anchor(sp("○", geometry="ellipse"), 2, 2)])
    cfg = tmp_path / "form.yaml"
    cfg.write_text("sheet: S\ntemplate: 原本.xlsx\nfields:\n  - {name: v, cell: B2}\n", encoding="utf-8")
    report = tmp_path / "changes.csv"
    assert main(["-c", str(cfg), "--check", "--change-report", str(report), str(tmp_path / "in")]) == 0
    assert "  - S!B2:C3: 図形の追加（楕円「○」）" in capsys.readouterr().out
    assert report.read_text(encoding="utf-8-sig").splitlines()[1].endswith(",S,B2:C3,図形の追加,,楕円「○」")


def test_broken_parts(make, tmp_path):
    broken, good = make("broken.xlsx", comments={"A1": "<t>"}), make("good.xlsx")
    data = {"sheet": "S", "fields": [{"name": "v", "cell": "B2"}]}
    with pytest.raises(ConfigError, match="を読めません"):
        Template(parse_config({**data, "template": str(broken)}))
    from xlharvest.harvest import harvest_file
    from xlharvest.inputs import InputFile
    config = parse_config({**data, "template": str(good)})
    result = harvest_file(config, InputFile(broken, "broken.xlsx", "broken.xlsx"), Template(config))
    assert not result.ok
