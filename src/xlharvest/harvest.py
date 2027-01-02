"""1 つのファイルから 1 レコードを取り出す。"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any, Dict, List, Optional, Tuple

from . import convert as conv
from .book import Book, cell_name
from .config import CellSource, Config, FieldDef, FileSource, labels_problem
from .errors import HarvestError
from .inputs import InputFile

if TYPE_CHECKING:
    from .template import Change, Template


@dataclass
class FileResult:
    input: InputFile
    record: Optional[Dict[str, Any]]
    """エラーのあったフィールドは空欄。ファイルそのものがないときだけ None"""
    errors: List[Tuple[Optional[str], str]] = field(default_factory=list)
    """(フィールド名 or None, 理由)"""
    changes: List[Change] = field(default_factory=list)
    """原本から変わっていた、記入欄以外の箇所"""

    @property
    def ok(self) -> bool:
        return not self.errors


def harvest_file(config: Config, inp: InputFile, template: Optional[Template] = None) -> FileResult:
    errors: List[Tuple[Optional[str], str]] = []
    if inp.missing:
        return FileResult(inp, None, [(None, inp.error or "ファイルが見つかりません")])
    book: Optional[Book] = None
    if inp.error is not None:
        errors.append((None, inp.error))
    else:
        try:
            book = Book(inp.path)
        except HarvestError as e:
            errors.append((None, str(e)))
    if book is not None:
        mismatches = check_form(config, book)
        if mismatches:
            errors.extend((None, reason) for reason in mismatches)
            book = None  # 別の用紙から読んだ値は当てにならないので、セルは読まない

    record: Dict[str, Any] = {}
    if config.source_field is not None:
        record[config.source_field] = inp.display
    for f in config.fields:
        record[f.name] = [] if f.is_list else None
        if book is None and isinstance(f.source, CellSource):
            continue  # 開けない・用紙が違うときも、ファイル名などから取れるフィールドは埋める
        try:
            if isinstance(f.source, CellSource) and f.source.labels is not None:
                assert book is not None
                record[f.name] = selected_labels(f, f.source, book, config)
            else:
                record[f.name] = finalize(f, acquire(f, book, inp, config))
        except HarvestError as e:
            errors.append((f.name, str(e)))
    result = FileResult(inp, record, errors)
    if book is not None and template is not None:
        _compare(config, result, template)
    return result


def _compare(config: Config, result: FileResult, template: Template) -> None:
    """原本と比べ、変更と、行のずれで値が当てにならないフィールドを result に加える。"""
    from .template import change_lines

    try:
        comparison = template.compare(result.input.path)
    except HarvestError as e:
        result.errors.append((None, str(e)))
        return
    result.changes = comparison.changes
    shifted = comparison.shifted
    if shifted:
        assert result.record is not None
        for f in config.fields:
            if f.name in shifted:
                result.record[f.name] = [] if f.is_list else None
        # ずれた先のセルを読んで起きたエラーは、原因のほうだけを知らせる
        result.errors = [(name, reason) for name, reason in result.errors if name not in shifted]
        result.errors.extend(shifted.items())
    if result.changes and config.template is not None and config.template.on_change == "error":
        result.errors.extend((None, f"記入欄以外の変更: {line}") for line in change_lines(result.changes))


def check_form(config: Config, book: Book) -> List[str]:
    """form_check に合わない理由を並べる。想定した用紙なら空。"""
    reasons: List[str] = []
    for check in config.form_check:
        try:
            ws, (row, col, _, _) = book.locate(check.source, config.sheet)
            text = conv.to_text(book.value(ws, row, col)).strip()
        except HarvestError as e:
            reasons.append(f"想定した用紙か確認できません: {e}")
            continue
        if check.expect.match(text) is None:
            actual = f"実際の値: {text!r}" if text else "空欄です"
            reasons.append(
                f"想定した用紙ではありません: シート {ws.title!r} のセル {cell_name(row, col)} が "
                f"{check.expect.source!r} に一致しません（{actual}）"
            )
    return reasons


def acquire(f: FieldDef, book: Optional[Book], inp: InputFile, config: Config) -> Any:
    src = f.source
    if isinstance(src, CellSource):
        assert book is not None
        return book.read(src, config.sheet)
    if isinstance(src, FileSource):
        if src.part == "stem":
            return inp.path.stem
        if src.part == "name":
            return inp.path.name
        if src.part == "parent":
            return inp.path.absolute().parent.name
        if src.part == "path":
            return inp.rel
        raise RuntimeError(f"file: {src.part!r} の取得が実装されていません")
    raise RuntimeError(f"取得元 {type(src).__name__} の取得が実装されていません")


def _prepare(f: FieldDef, value: Any) -> Any:
    if f.strip and isinstance(value, str):
        value = value.strip()
    if f.extract is not None and not conv.is_empty(value):
        text = conv.to_text(value)
        value = f.extract.extract(text)
        if value is None and (f.required or f.on_no_match == "error"):
            raise HarvestError(f"パターンに一致しません: {text!r}")
        if f.strip and isinstance(value, str):
            value = value.strip()
    return value


def _convert(f: FieldDef, value: Any) -> Any:
    try:
        return conv.convert(value, f.type, f.true_values, f.false_values)
    except ValueError as e:
        raise HarvestError(str(e)) from None


def _when_empty(f: FieldDef) -> Any:
    if f.type == "boolean" and ("" in f.true_values or "" in f.false_values):
        return "" in f.true_values
    if f.has_default:
        return f.default
    if f.required:
        raise HarvestError("必須項目が空欄です")
    return [] if f.is_list else None


def selected_labels(f: FieldDef, src: CellSource, book: Book, config: Config) -> Any:
    """範囲のうち選択の印があるセルの見出しを、範囲の順に並べる。"""
    assert src.labels is not None
    ws, bounds = book.locate(src, config.sheet)
    r1, c1, r2, c2 = bounds
    width = c2 - c1 + 1
    # 番地の範囲は設定の読み込み時に確かめてある。名前の範囲はブックを読むまで大きさが分からない
    problem = labels_problem(src.labels, r2 - r1 + 1, width)
    if problem is not None:
        raise HarvestError(f"labels は使えません: {problem}（範囲 {cell_name(r1, c1)}:{cell_name(r2, c2)}）")
    labels: List[Any] = []
    for i, mark in enumerate(book.values(ws, bounds)):
        if f.strip and isinstance(mark, str):
            mark = mark.strip()
        if conv.is_empty(mark):
            continue
        row, col = r1 + i // width, c1 + i % width
        try:
            selected = conv.convert(mark, "boolean", f.true_values, f.false_values)
        except ValueError:
            raise HarvestError(
                f"セル {cell_name(row, col)} の記入が選択か非選択か判定できません: {conv.to_text(mark)!r}"
            ) from None
        if not selected:
            continue
        label = _prepare(f, book.label(ws, row, col, src.labels))
        if conv.is_empty(label):
            raise HarvestError(f"選択されたセル {cell_name(row, col)} の見出しが空です")
        labels.append(_convert(f, label))
    return labels if labels else _when_empty(f)


def _finalize_keeping_empty(f: FieldDef, items: List[Any]) -> Any:
    """空欄を None（boolean で "" を判定に使うならその値）として残し、位置を保つ。"""
    blank_is_value = f.type == "boolean" and ("" in f.true_values or "" in f.false_values)
    if not blank_is_value and all(conv.is_empty(v) for v in items) and (f.has_default or f.required):
        return _when_empty(f)
    blank = "" in f.true_values if blank_is_value else None
    return [blank if conv.is_empty(v) else _convert(f, v) for v in items]


def finalize(f: FieldDef, raw: Any) -> Any:
    """取得した値に extract・型変換・空欄の扱いを適用する。"""
    if isinstance(raw, list):
        items = [_prepare(f, v) for v in raw]
        if f.keep_empty:
            return _finalize_keeping_empty(f, items)
        items = [v for v in items if not conv.is_empty(v)]
        if not items:
            return _when_empty(f)
        return [_convert(f, v) for v in items]
    value = _prepare(f, raw)
    if conv.is_empty(value):
        return _when_empty(f)
    return _convert(f, value)


@dataclass
class Duplicate:
    key: str
    """表示用のキー（例: "employee_id=12345"）"""
    results: List[FileResult]


def _key_text(names: List[str], values: Tuple[Any, ...]) -> str:
    return ", ".join(f"{n}={conv.to_text(v)}" for n, v in zip(names, values))


def find_duplicates(
    config: Config, results: List[FileResult], *, include_errors: bool = False
) -> List[Duplicate]:
    """キーが同じ値になったレコードの組を、最初に現れた順に返す。

    エラーのあるレコードは、出力に残すとき（include_errors）だけ調べる。
    キーのどれかが空欄のレコードは、回答者を特定できないので調べない。
    """
    if not config.key:
        return []
    groups: Dict[Tuple[Any, ...], List[FileResult]] = {}
    for r in results:
        if r.record is None or not (r.ok or include_errors):
            continue
        values = tuple(r.record.get(n) for n in config.key)
        if any(v is None for v in values):
            continue
        groups.setdefault(values, []).append(r)
    return [Duplicate(_key_text(config.key, k), rs) for k, rs in groups.items() if len(rs) > 1]


def mark_duplicates(duplicates: List[Duplicate]) -> None:
    """重複したファイルをすべてエラーにする（どれが正しいかは決められないため）。"""
    for dup in duplicates:
        for r in dup.results:
            others = ", ".join(o.input.display for o in dup.results if o is not r)
            r.errors.append((None, f"キー {dup.key} が他のファイルと重複しています（{others}）"))
