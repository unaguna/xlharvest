"""1 つのファイルから 1 レコードを取り出す。"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

from . import convert as conv
from .book import Book
from .config import CellSource, Config, FieldDef, FileSource
from .errors import HarvestError
from .inputs import InputFile


@dataclass
class FileResult:
    input: InputFile
    record: Optional[Dict[str, Any]]
    errors: List[Tuple[Optional[str], str]] = field(default_factory=list)
    """(フィールド名 or None, 理由)"""

    @property
    def ok(self) -> bool:
        return not self.errors


def harvest_file(config: Config, inp: InputFile) -> FileResult:
    if inp.error is not None:
        return FileResult(inp, None, [(None, inp.error)])
    try:
        book = Book(inp.path)
    except HarvestError as e:
        return FileResult(inp, None, [(None, str(e))])

    record: Dict[str, Any] = {}
    if config.source_field is not None:
        record[config.source_field] = inp.display
    errors: List[Tuple[Optional[str], str]] = []
    for f in config.fields:
        try:
            record[f.name] = finalize(f, acquire(f, book, inp, config))
        except HarvestError as e:
            errors.append((f.name, str(e)))
    return FileResult(inp, None if errors else record, errors)


def acquire(f: FieldDef, book: Book, inp: InputFile, config: Config) -> Any:
    src = f.source
    if isinstance(src, CellSource):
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


def finalize(f: FieldDef, raw: Any) -> Any:
    """取得した値に extract・型変換・空欄の扱いを適用する。"""
    if isinstance(raw, list):
        items = [_prepare(f, v) for v in raw]
        items = [v for v in items if not conv.is_empty(v)]
        if not items:
            return _when_empty(f)
        return [_convert(f, v) for v in items]
    value = _prepare(f, raw)
    if conv.is_empty(value):
        return _when_empty(f)
    return _convert(f, value)
