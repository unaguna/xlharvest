"""シートに置かれた図形・画像・グラフ・フォーム部品とコメントを読む。

openpyxl は図形を読み捨てるので、ブックの中の XML を直接読む。Excel は世代によって
別の名前空間を使うので、要素は名前空間を除いた名前で探す。
"""

from __future__ import annotations

import html
import posixpath
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Iterator, List, Optional, Tuple
from xml.etree.ElementTree import Element, fromstring
from zipfile import ZipFile

from openpyxl.reader.excel import ExcelReader

Cell = Tuple[int, int]


@dataclass(frozen=True)
class Shape:
    family: str
    """図形 / 画像 / グラフ / フォーム部品 / オブジェクト。対応付けはこの中で行う"""
    label: str
    """表示用の細かい種類（テキストボックス、チェックボックスなど）"""
    name: str = ""
    text: str = ""
    start: Optional[Cell] = None
    """左上のあるセル。セルに結び付いていなければ None"""
    end: Optional[Cell] = None

    def __str__(self) -> str:
        return f"{self.label}「{self.text}」" if self.text else self.label


@dataclass
class Drawings:
    shapes: List[Shape] = field(default_factory=list)
    comments: Dict[Cell, str] = field(default_factory=dict)


_GEOMETRIES = {
    "ellipse": "楕円", "rect": "四角形", "roundRect": "角丸四角形", "line": "直線", "donut": "円（中抜き）",
}
_CONTROLS = {
    "Checkbox": "チェックボックス", "Radio": "オプションボタン", "Button": "ボタン", "Drop": "ドロップダウン",
    "List": "リストボックス", "Spin": "スピンボタン", "Scroll": "スクロールバー", "GBox": "グループボックス",
    "Label": "ラベル", "Edit": "テキスト入力欄",
}


def read_drawings(path: Path) -> Dict[str, Drawings]:
    """ワークシート名 -> 図形とコメント。"""
    reader = ExcelReader(path)
    try:
        reader.read_manifest()
        reader.read_workbook()
        result: Dict[str, Drawings] = {}
        for sheet, rel in reader.parser.find_sheets():
            part = rel.target.lstrip("/")
            if rel.Type.endswith("/worksheet"):
                result[sheet.name] = _read_sheet(reader.archive, part)
        return result
    finally:
        reader.archive.close()


def _read_sheet(archive: ZipFile, part: str) -> Drawings:
    result = Drawings()
    threaded: Dict[Cell, str] = {}
    vml: List[str] = []
    drawings: List[str] = []
    for kind, target in _relations(archive, part):
        if kind == "drawing":
            drawings.append(target)
        elif kind == "vmlDrawing":
            vml.append(target)
        elif kind == "comments":
            result.comments.update(_read_comments(archive, target))
        elif kind == "threadedComment":
            threaded.update(_read_threaded_comments(archive, target))
    # 新しい形式のコメントは、古い Excel 向けの説明文を付けたものが comments にも入っている
    result.comments.update(threaded)

    controls: Dict[str, Shape] = {}
    for target in vml:
        controls.update(_read_controls(archive.read(target).decode("utf-8", "replace")))
    for target in drawings:
        result.shapes.extend(_read_shapes(fromstring(archive.read(target)), controls))
    result.shapes.extend(controls.values())
    return result


def _relations(archive: ZipFile, part: str) -> Iterator[Tuple[str, str]]:
    """part が参照する部品の (種類, 場所)。"""
    folder, name = posixpath.split(part)
    names = set(archive.namelist())
    rels = f"{folder}/_rels/{name}.rels"
    if rels not in names:
        return
    for rel in fromstring(archive.read(rels)):
        target = rel.get("Target", "")
        target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
        if rel.get("TargetMode") != "External" and target in names:
            yield rel.get("Type", "").rsplit("/", 1)[-1], target


# ---- XML ---------------------------------------------------------------------


def _tag(el: Element) -> str:
    return el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""


def _all(el: Element, name: str) -> Iterator[Element]:
    return (e for e in el.iter() if _tag(e) == name)


def _child(el: Element, name: str) -> Optional[Element]:
    return next((e for e in el if _tag(e) == name), None)


def _clean(text: str) -> str:
    return text.replace("_x000D_", "").replace("\r\n", "\n").strip()


# ---- drawing (図形・画像・グラフ) ------------------------------------------------


def _read_shapes(root: Element, controls: Dict[str, Shape]) -> Iterator[Shape]:
    for anchor in _unwrap(root):
        if not _tag(anchor).endswith("Anchor"):
            continue
        start, end = _marker(anchor, "from"), _marker(anchor, "to")
        for el in _unwrap(anchor):
            shape = _shape(el, start, end)
            if shape is None:
                continue
            # フォーム部品は VML と両方に書かれるので、VML のほうだけを使う
            props = next(_all(el, "cNvPr"), None)
            if props is not None and f"_x0000_s{props.get('id')}" in controls:
                continue
            yield shape


def _unwrap(parent: Element) -> Iterator[Element]:
    """子要素。新旧の書き方が併記されていれば（AlternateContent）、新しいほうだけを返す。"""
    for el in parent:
        if _tag(el) != "AlternateContent":
            yield el
            continue
        chosen = _child(el, "Choice")
        if chosen is None:
            chosen = _child(el, "Fallback")
        if chosen is not None:
            yield from _unwrap(chosen)


def _marker(anchor: Element, name: str) -> Optional[Cell]:
    el = _child(anchor, name)
    if el is None:
        return None
    row, col = _child(el, "row"), _child(el, "col")
    if row is None or col is None:
        return None
    return int(row.text or 0) + 1, int(col.text or 0) + 1


def _shape(el: Element, start: Optional[Cell], end: Optional[Cell]) -> Optional[Shape]:
    tag = _tag(el)
    if tag == "sp":
        family, label = "図形", "図形"
        box = next(_all(el, "cNvSpPr"), None)
        geometry = next(_all(el, "prstGeom"), None)
        if box is not None and box.get("txBox") in ("1", "true"):
            label = "テキストボックス"
        elif geometry is not None:
            label = _GEOMETRIES.get(geometry.get("prst", ""), "図形")
    elif tag == "cxnSp":
        family, label = "図形", "線"
    elif tag == "grpSp":
        family, label = "図形", "図形のグループ"
    elif tag == "contentPart":
        family, label = "図形", "手書き"
    elif tag == "pic":
        family = label = "画像"
    elif tag == "graphicFrame":
        data = next(_all(el, "graphicData"), None)
        uri = data.get("uri", "") if data is not None else ""
        if "chart" in uri:
            family = label = "グラフ"
        elif "diagram" in uri:
            family, label = "図形", "SmartArt"
        else:
            family = label = "オブジェクト"
    else:
        return None
    props = next(_all(el, "cNvPr"), None)
    name = props.get("name", "") if props is not None else ""
    paragraphs = [
        "".join(t.text or "" for t in _all(p, "t")) for body in _all(el, "txBody") for p in _all(body, "p")
    ]
    return Shape(family, label, name, _clean("\n".join(paragraphs)), start, end)


# ---- VML (フォーム部品) ----------------------------------------------------------

_VML_SHAPE = re.compile(r"<v:(shape|rect|oval)\b([^>]*)>(.*?)</v:\1>", re.S)
_VML_DATA = re.compile(r'<x:ClientData\b[^>]*\bObjectType="(\w+)"[^>]*>(.*?)</x:ClientData>', re.S)
_VML_TEXT = re.compile(r"<v:textbox\b[^>]*>(.*?)</v:textbox>", re.S)
_VML_ANCHOR = re.compile(r"<x:Anchor>([^<]*)</x:Anchor>")
_VML_ID = re.compile(r'\b(?:o:spid|id)="(_x0000_s\d+)"')


def _read_controls(vml: str) -> Dict[str, Shape]:
    """図形の番号 -> フォーム部品。

    Excel の書く VML は閉じていない <br> などを含み、XML として読めないことがあるので、正規表現で読む。
    """
    result: Dict[str, Shape] = {}
    for m in _VML_SHAPE.finditer(vml):
        data = _VML_DATA.search(m[3])
        if data is None or data[1] == "Note":  # Note はコメントの吹き出し
            continue
        # Pict は ActiveX の部品か、埋め込まれた文書など
        family = "オブジェクト" if data[1] == "Pict" else "フォーム部品"
        text = _VML_TEXT.search(m[3])
        content = re.sub(r"<[^>]*>", "", re.sub(r"<br\b[^>]*>", "\n", text[1])) if text else ""
        anchor = _VML_ANCHOR.search(data[2])
        start = end = None
        if anchor is not None:
            # 左の列, ずれ, 上の行, ずれ, 右の列, ずれ, 下の行, ずれ
            n = [int(v) for v in anchor[1].split(",")]
            start, end = (n[2] + 1, n[0] + 1), (n[6] + 1, n[4] + 1)
        number = _VML_ID.search(m[2])
        key = number[1] if number is not None else f"#{len(result)}"
        result[key] = Shape(
            family, _CONTROLS.get(data[1], family), "", _clean(html.unescape(content)), start, end)
    return result


# ---- コメント ------------------------------------------------------------------------


def _position(ref: str) -> Optional[Cell]:
    m = re.fullmatch(r"([A-Z]+)([0-9]+)", ref)
    if m is None:
        return None
    col = 0
    for ch in m[1]:
        col = col * 26 + ord(ch) - ord("A") + 1
    return int(m[2]), col


def _read_comments(archive: ZipFile, part: str) -> Dict[Cell, str]:
    result = {}
    for el in _all(fromstring(archive.read(part)), "comment"):
        pos, text = _position(el.get("ref", "")), _child(el, "text")
        if pos is not None:
            # rPh はふりがな
            parts = [t.text or "" for run in ([] if text is None else text) if _tag(run) != "rPh"
                     for t in _all(run, "t")]
            result[pos] = _clean("".join(parts))
    return result


def _read_threaded_comments(archive: ZipFile, part: str) -> Dict[Cell, str]:
    threads: Dict[Cell, List[str]] = {}
    for el in _all(fromstring(archive.read(part)), "threadedComment"):
        pos, text = _position(el.get("ref", "")), _child(el, "text")
        if pos is not None:
            threads.setdefault(pos, []).append("" if text is None else text.text or "")
    return {pos: _clean("\n".join(texts)) for pos, texts in threads.items()}
