"""設定ファイル（YAML）の読み込みと検証。"""

from __future__ import annotations

import re
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import yaml
from openpyxl.utils.cell import column_index_from_string

from . import convert as conv
from .errors import ConfigError

FILE_PARTS = ("stem", "name", "parent", "path")
SOURCE_KEYS = ("cell", "file")
ON_NO_MATCH = ("empty", "error")
ON_DUPLICATE = ("error", "warn")
ON_CHANGE = ("warn", "error")
LOCATOR_KEYS = ("at", "find", "range")

MAX_ROW = 1048576
MAX_COL = 16384

# (min_row, min_col, max_row, max_col)
Bounds = Tuple[int, int, int, int]
SheetSpec = Union[str, int, None]

_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")
# 名前の定義に使えない文字。使えるかどうかが確かでない文字は通し、ブックを読むときに確かめる
_NOT_NAME_RE = re.compile(r"""^[0-9.?]|[\s!"#$%&'()*+,\-/:;<=>@\[\]^`{|}~：]""")


def parse_cell_ref(text: str) -> Tuple[int, int]:
    """'C3' や '$C$3' を (row, col) にする。"""
    m = _CELL_RE.match(text.strip())
    if not m:
        raise ValueError(f"セル番地として読めません: {text!r}")
    col = column_index_from_string(m.group(1).upper())
    row = int(m.group(2))
    if col > MAX_COL or row > MAX_ROW:
        raise ValueError(f"シートの範囲外のセル番地です: {text!r}")
    return row, col


def parse_range_ref(text: str) -> Bounds:
    """'A1:H30' を (min_row, min_col, max_row, max_col) にする。'C3' だけも可。"""
    parts = text.split(":")
    if len(parts) == 1:
        r, c = parse_cell_ref(parts[0])
        return r, c, r, c
    if len(parts) == 2:
        r1, c1 = parse_cell_ref(parts[0])
        r2, c2 = parse_cell_ref(parts[1])
        return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)
    raise ValueError(f"セル範囲として読めません: {text!r}")


def parse_cell_or_name(text: str) -> Union[Tuple[int, int], str]:
    """セル番地なら (row, col)、それ以外は名前の定義とみなして名前を返す。

    番地の形をした名前は Excel で付けられないので、両者は文字列だけで区別できる。
    """
    try:
        return parse_cell_ref(text)
    except ValueError:
        return _parse_name(text)


def parse_range_or_name(text: str) -> Union[Bounds, str]:
    """範囲の番地なら Bounds、それ以外は名前の定義とみなして名前を返す。"""
    try:
        return parse_range_ref(text)
    except ValueError:
        if ":" in text:
            raise
        return _parse_name(text)


def _parse_name(text: str) -> str:
    name = text.strip()
    if not name or _NOT_NAME_RE.search(name):
        raise ValueError(f"セル番地としても名前としても読めません: {text!r}")
    return name


def labels_problem(offset: Tuple[int, int], rows: int, cols: int) -> Optional[str]:
    """rows×cols の範囲に labels を使えない理由。使えるなら None。"""
    if rows > 1 and cols > 1:
        return "1 列か 1 行の範囲でだけ使えます"
    if abs(offset[0]) < rows and abs(offset[1]) < cols:
        return "見出しの位置が、読み取る範囲と重なっています"
    return None


@dataclass(frozen=True)
class Pattern:
    regex: "re.Pattern[str]"
    source: str
    full: bool = False
    group: Union[int, str, None] = None

    def match(self, text: str) -> "Optional[re.Match[str]]":
        return self.regex.fullmatch(text) if self.full else self.regex.search(text)

    def extract(self, text: str) -> Optional[str]:
        m = self.match(text)
        if m is None:
            return None
        group = self.group
        if group is None:
            group = 1 if self.regex.groups else 0
        return m.group(group)


@dataclass(frozen=True)
class Find:
    pattern: Pattern
    within: Union[Bounds, str, None] = None
    """検索範囲か、名前の定義の名前。"""
    nth: Optional[int] = None


@dataclass(frozen=True)
class CellSource:
    sheet: SheetSpec = None
    at: Union[Tuple[int, int], str, None] = None
    """セルの (row, col) か、名前の定義の名前。"""
    find: Optional[Find] = None
    range: Union[Bounds, str, None] = None
    """範囲か、名前の定義の名前。"""
    offset: Tuple[int, int] = (0, 0)
    offset_from: str = "start"
    size: Optional[Tuple[int, int]] = None
    labels: Optional[Tuple[int, int]] = None
    """範囲の各セルから、選択肢の見出しへのずらし量。"""

    @property
    def is_list(self) -> bool:
        return self.range is not None or self.size is not None


@dataclass(frozen=True)
class FileSource:
    part: str


@dataclass
class FieldDef:
    name: str
    source: Union[CellSource, FileSource]
    extract: Optional[Pattern] = None
    on_no_match: str = "empty"
    type: str = "string"
    required: bool = False
    default: Any = None
    has_default: bool = False
    strip: bool = True
    keep_empty: bool = False
    true_values: List[str] = field(default_factory=lambda: list(conv.DEFAULT_TRUE_VALUES))
    false_values: List[str] = field(default_factory=lambda: list(conv.DEFAULT_FALSE_VALUES))

    @property
    def is_list(self) -> bool:
        return isinstance(self.source, CellSource) and self.source.is_list


@dataclass(frozen=True)
class FormCheck:
    """想定した用紙かどうかの確認項目。セルの値が expect に一致すること。"""

    source: CellSource
    expect: Pattern


@dataclass(frozen=True)
class IgnoreRange:
    """原本と違っていても報告しない範囲。"""

    range: Union[Bounds, str]
    """範囲か、名前の定義の名前。"""
    sheet: SheetSpec = None


@dataclass(frozen=True)
class TemplateSpec:
    """配布した原本と比べるための指定。"""

    file: Path
    on_change: str = "warn"
    ignore: Tuple[IgnoreRange, ...] = ()


@dataclass
class Config:
    fields: List[FieldDef]
    sheet: SheetSpec = None
    source_field: Optional[str] = "_file"
    list_separator: str = "; "
    key: List[str] = field(default_factory=list)
    """回答者を識別するフィールド名（複合キーなら複数）。空なら重複を調べない。"""
    on_duplicate: str = "error"
    form_check: List[FormCheck] = field(default_factory=list)
    template: Optional[TemplateSpec] = None

    @property
    def columns(self) -> List[str]:
        cols = [f.name for f in self.fields]
        if self.source_field is not None:
            cols.insert(0, self.source_field)
        return cols


def load_config(path: Union[str, Path]) -> Config:
    path = Path(path)
    try:
        text = path.read_text(encoding="utf-8-sig")
    except OSError as e:
        raise ConfigError([f"設定ファイルを読めません: {e}"]) from None
    try:
        data = yaml.safe_load(text)
    except yaml.YAMLError as e:
        raise ConfigError([f"YAML として読めません: {e}"]) from None
    config = parse_config(data)
    if config.template is not None:
        # 原本の場所は、コマンドを実行した場所でなく設定ファイルから数える
        config.template = replace(config.template, file=path.parent / config.template.file)
    return config


def parse_config(data: Any) -> Config:
    parser = _Parser()
    config = parser.parse(data)
    if parser.errors:
        raise ConfigError(parser.errors)
    assert config is not None
    return config


class _Parser:
    def __init__(self) -> None:
        self.errors: List[str] = []

    def err(self, where: str, message: str) -> None:
        self.errors.append(f"{where}: {message}" if where else message)

    def check_keys(self, where: str, data: Dict[str, Any], allowed: Tuple[str, ...]) -> None:
        for key in data:
            if key not in allowed:
                self.err(where, f"不明な項目 {key!r} があります（使える項目: {', '.join(allowed)}）")

    # ---- top level -------------------------------------------------------

    def parse(self, data: Any) -> Optional[Config]:
        if not isinstance(data, dict):
            self.err("", "設定ファイルの最上位はマッピング（キー: 値）にしてください")
            return None
        if "tables" in data:
            self.err("tables", "明細表（tables）は v1 では未対応です")
        self.check_keys(
            "", {k: v for k, v in data.items() if k != "tables"},
            ("version", "sheet", "source_field", "list_separator", "key", "on_duplicate", "form_check", "template", "fields"),
        )

        version = data.get("version", 1)
        if version != 1:
            self.err("version", f"対応していないバージョンです: {version!r}（1 のみ対応）")

        sheet = self.parse_sheet("sheet", data.get("sheet"))

        source_field = data.get("source_field", "_file")
        if source_field is not None and (not isinstance(source_field, str) or not source_field):
            self.err("source_field", "文字列か null を指定してください")
            source_field = None

        list_separator = data.get("list_separator", "; ")
        if not isinstance(list_separator, str):
            self.err("list_separator", "文字列を指定してください")
            list_separator = "; "

        fields: List[FieldDef] = []
        raw_fields = data.get("fields")
        if not isinstance(raw_fields, list) or not raw_fields:
            self.err("fields", "フィールドを 1 つ以上、リストで指定してください")
        else:
            seen = set()
            if isinstance(source_field, str):
                seen.add(source_field)
            for i, raw in enumerate(raw_fields):
                name = raw.get("name") if isinstance(raw, dict) else None
                if isinstance(name, str) and name:
                    if name in seen:
                        self.err(f"fields[{i}] ({name})", f"name {name!r} が重複しています")
                    seen.add(name)
                f = self.parse_field(i, raw)
                if f is not None:
                    fields.append(f)
                    if data.get("sheet") is None and isinstance(f.source, CellSource) and f.source.sheet is None:
                        # 省略時にアクティブシートを読むと、回答者が最後に開いていたタブで結果が変わる
                        self.err(
                            f"fields[{i}] ({f.name}).cell",
                            "読むシートが決まりません。最上位の sheet か、このフィールドの cell.sheet を指定してください",
                        )

        form_check = self.parse_form_check(data["form_check"], data.get("sheet")) if "form_check" in data else []

        template = self.parse_template(data["template"], data.get("sheet")) if "template" in data else None

        key = self.parse_key(data.get("key"), fields)
        on_duplicate = data.get("on_duplicate", "error")
        if on_duplicate not in ON_DUPLICATE:
            self.err("on_duplicate", f"{' / '.join(ON_DUPLICATE)} のどれかを指定してください")
            on_duplicate = "error"
        elif "on_duplicate" in data and not key:
            self.err("on_duplicate", "key と一緒に指定してください")

        return Config(
            fields=fields, sheet=sheet, source_field=source_field, list_separator=list_separator,
            key=key, on_duplicate=on_duplicate, form_check=form_check, template=template,
        )

    def parse_form_check(self, value: Any, default_sheet: Any) -> List[FormCheck]:
        if not isinstance(value, list) or not value:
            self.err("form_check", "確認項目（cell と expect）を 1 つ以上、リストで指定してください")
            return []
        checks: List[FormCheck] = []
        for i, raw in enumerate(value):
            where = f"form_check[{i}]"
            if not isinstance(raw, dict):
                self.err(where, "{cell: セル, expect: 期待する値} の形で指定してください")
                continue
            self.check_keys(where, raw, ("cell", "expect"))
            missing = [k for k in ("cell", "expect") if k not in raw]
            if missing:
                self.err(where, f"{' と '.join(missing)} を指定してください")
            source = self.parse_cell(f"{where}.cell", raw["cell"]) if "cell" in raw else None
            expect = self.parse_expect(f"{where}.expect", raw["expect"]) if "expect" in raw else None
            if source is not None and source.is_list:
                self.err(f"{where}.cell", "range / size は使えません。セルを 1 つ指定してください")
                continue
            if source is not None and source.sheet is None and default_sheet is None:
                self.err(
                    f"{where}.cell",
                    "読むシートが決まりません。最上位の sheet か、この項目の cell.sheet を指定してください",
                )
                continue
            if source is not None and expect is not None:
                checks.append(FormCheck(source, expect))
        return checks

    def parse_template(self, value: Any, default_sheet: Any) -> Optional[TemplateSpec]:
        data = {"file": value} if isinstance(value, str) else value
        if not isinstance(data, dict):
            self.err("template", "原本のファイル名か、file を含むマッピングを指定してください")
            return None
        self.check_keys("template", data, ("file", "on_change", "ignore"))
        file = data.get("file")
        if not isinstance(file, str) or not file.strip():
            self.err("template.file", "原本のファイル名を文字列で指定してください")
            file = None
        on_change = data.get("on_change", "warn")
        if on_change not in ON_CHANGE:
            self.err("template.on_change", f"{' / '.join(ON_CHANGE)} のどれかを指定してください")
            on_change = "warn"
        items = data.get("ignore", [])
        if not isinstance(items, list):
            self.err("template.ignore", "範囲のリストを指定してください")
            items = []
        ignore: List[IgnoreRange] = []
        for i, item in enumerate(items):
            parsed = self.parse_ignore(f"template.ignore[{i}]", item, default_sheet)
            if parsed is not None:
                ignore.append(parsed)
        if file is None:
            return None
        return TemplateSpec(file=Path(file), on_change=on_change, ignore=tuple(ignore))

    def parse_ignore(self, where: str, value: Any, default_sheet: Any) -> Optional[IgnoreRange]:
        data = {"range": value} if isinstance(value, str) else value
        if not isinstance(data, dict) or not isinstance(data.get("range"), str):
            self.err(where, "範囲の番地（例 H1:J3）か名前、または {sheet: シート, range: 範囲} を指定してください")
            return None
        self.check_keys(where, data, ("sheet", "range"))
        sheet = self.parse_sheet(f"{where}.sheet", data.get("sheet"))
        try:
            range_ = parse_range_or_name(data["range"])
        except ValueError as e:
            self.err(where, str(e))
            return None
        if data.get("sheet") is None and default_sheet is None and not isinstance(range_, str):
            self.err(where, "シートが決まりません。最上位の sheet か、この項目の sheet を指定してください")
            return None
        return IgnoreRange(range_, sheet)

    def parse_expect(self, where: str, value: Any) -> Optional[Pattern]:
        """値をそのまま書けば全体一致、マッピングなら find などと同じパターン。"""
        if isinstance(value, dict):
            return self.parse_pattern(where, value, allow_group=False)
        # 2.10 や日付は YAML が読んだ時点で書いたとおりの文字列に戻せないので、引用符を求める
        text = str(value) if _is_int(value) else value
        if not isinstance(text, str) or not text.strip():
            self.err(where, "空でない文字列（引用符で囲む）か、{match: 正規表現} / {text: 文字列} を指定してください")
            return None
        text = text.strip()  # セルの値も前後の空白を除いて比べる
        return Pattern(regex=re.compile(re.escape(text)), source=text, full=True)

    def parse_key(self, value: Any, fields: List[FieldDef]) -> List[str]:
        if value is None:
            return []
        names = [value] if isinstance(value, str) else value
        if not isinstance(names, list) or not names or not all(isinstance(n, str) and n for n in names):
            self.err("key", "フィールド名か、フィールド名のリストを指定してください")
            return []
        if len(set(names)) != len(names):
            self.err("key", "同じフィールド名が 2 回以上あります")
            return []
        by_name = {f.name: f for f in fields}
        ok = True
        for name in names:
            f = by_name.get(name)
            if f is None:
                self.err("key", f"fields にないフィールド {name!r} は指定できません")
                ok = False
            elif f.is_list:
                self.err("key", f"range / size を使うフィールド {name!r} はキーにできません")
                ok = False
        return names if ok else []

    def parse_sheet(self, where: str, value: Any) -> SheetSpec:
        if value is None:
            return None
        if isinstance(value, bool) or not isinstance(value, (str, int)):
            self.err(where, "シート名（文字列）か 0 始まりの番号を指定してください")
            return None
        if isinstance(value, int) and value < 0:
            self.err(where, "シート番号は 0 以上にしてください")
            return None
        if isinstance(value, str) and not value:
            self.err(where, "シート名が空です")
            return None
        return value

    # ---- fields ----------------------------------------------------------

    def parse_field(self, index: int, raw: Any) -> Optional[FieldDef]:
        where = f"fields[{index}]"
        if not isinstance(raw, dict):
            self.err(where, "フィールドはマッピング（name: ... など）で書いてください")
            return None
        name = raw.get("name")
        if not isinstance(name, str) or not name:
            self.err(where, "name を文字列で指定してください")
            name = None
        else:
            where = f"fields[{index}] ({name})"
        self.check_keys(
            where, raw,
            ("name", "cell", "file", "extract", "type", "required", "default", "strip",
             "keep_empty", "true_values", "false_values"),
        )

        sources = [k for k in SOURCE_KEYS if k in raw]
        source: Union[CellSource, FileSource, None] = None
        if len(sources) != 1:
            self.err(where, f"取得元（{' / '.join(SOURCE_KEYS)}）をどれか 1 つだけ指定してください")
        elif sources[0] == "cell":
            source = self.parse_cell(f"{where}.cell", raw["cell"])
        elif sources[0] == "file":
            source = self.parse_file(f"{where}.file", raw["file"])
        else:
            raise RuntimeError(f"取得元 {sources[0]!r} の読み込みが実装されていません")

        extract = None
        on_no_match = "empty"
        if "extract" in raw:
            extract = self.parse_pattern(
                f"{where}.extract", raw["extract"], allow_group=True, extra_keys=("on_no_match",)
            )
            if isinstance(raw["extract"], dict) and "on_no_match" in raw["extract"]:
                value = raw["extract"]["on_no_match"]
                if value in ON_NO_MATCH:
                    on_no_match = value
                else:
                    self.err(f"{where}.extract.on_no_match", f"{' / '.join(ON_NO_MATCH)} のどれかを指定してください")

        type_ = raw.get("type", "string")
        if type_ not in conv.TYPES:
            self.err(f"{where}.type", f"{type_!r} は使えません（{' / '.join(conv.TYPES)}）")
            type_ = "string"

        required = self.parse_bool(f"{where}.required", raw.get("required", False))
        strip = self.parse_bool(f"{where}.strip", raw.get("strip", True))

        has_labels = isinstance(raw.get("cell"), dict) and "labels" in raw["cell"]
        if has_labels and type_ != "string":
            self.err(f"{where}.type", "cell.labels を使うフィールドでは string だけを指定できます")

        keep_empty = self.parse_bool(f"{where}.keep_empty", raw.get("keep_empty", False))
        if keep_empty:
            if has_labels:
                self.err(f"{where}.keep_empty", "cell.labels とは一緒に使えません")
            elif source is not None and not (isinstance(source, CellSource) and source.is_list):
                self.err(f"{where}.keep_empty", "range / size を使うフィールドにだけ指定できます")

        true_values = list(conv.DEFAULT_TRUE_VALUES)
        false_values = list(conv.DEFAULT_FALSE_VALUES)
        for key in ("true_values", "false_values"):
            if key not in raw:
                continue
            if type_ != "boolean" and not has_labels:
                self.err(f"{where}.{key}", "type: boolean か cell.labels のときだけ指定できます")
                continue
            values = raw[key]
            if not isinstance(values, list):
                self.err(f"{where}.{key}", "値のリストを指定してください")
                continue
            # YAML では yes / 1 なども文字列以外として読まれるので、セルと同じ規則で文字列化する
            texts = [conv.to_text(v) for v in values]
            if key == "true_values":
                true_values = texts
            else:
                false_values = texts
        overlap = set(true_values) & set(false_values)
        if (type_ == "boolean" or has_labels) and overlap:
            self.err(where, f"true_values と false_values の両方に入っている値があります: {sorted(overlap)}")
        if has_labels and "" in true_values:
            self.err(f"{where}.true_values", "cell.labels を使うフィールドでは \"\" を入れられません（空欄は非選択です）")

        # 空欄は default や "" の true_values / false_values が先に埋めるので、required が効かなくなる
        if required:
            if "default" in raw:
                self.err(where, "required: true と default は一緒に使えません")
            if on_no_match == "empty" and isinstance(raw.get("extract"), dict) and "on_no_match" in raw["extract"]:
                self.err(where, "required: true と extract.on_no_match: empty は一緒に使えません")
            blank_keys = [k for k, v in (("true_values", true_values), ("false_values", false_values)) if "" in v]
            if type_ == "boolean" and blank_keys:
                self.err(
                    where,
                    f"required: true のときは {' / '.join(blank_keys)} に \"\" を入れられません",
                )

        if name is None or source is None:
            return None

        f = FieldDef(
            name=name, source=source, extract=extract, on_no_match=on_no_match, type=type_, required=required,
            strip=strip, keep_empty=keep_empty, true_values=true_values, false_values=false_values,
        )
        if "default" in raw:
            f.has_default = True
            f.default = self.convert_default(f"{where}.default", f, raw["default"])
        return f

    def convert_default(self, where: str, f: FieldDef, value: Any) -> Any:
        if value is None:
            return None
        try:
            if isinstance(value, list):
                if not f.is_list:
                    raise ValueError("リストは range / size を使うフィールドにだけ指定できます")
                return [conv.convert(v, f.type, f.true_values, f.false_values) for v in value]
            converted = conv.convert(value, f.type, f.true_values, f.false_values)
            return [converted] if f.is_list else converted
        except ValueError as e:
            self.err(where, str(e))
            return None

    def parse_bool(self, where: str, value: Any) -> bool:
        if not isinstance(value, bool):
            self.err(where, "true か false を指定してください")
            return False
        return value

    # ---- sources -----------------------------------------------------------

    def parse_file(self, where: str, value: Any) -> Optional[FileSource]:
        if value not in FILE_PARTS:
            self.err(where, f"{' / '.join(FILE_PARTS)} のどれかを指定してください")
            return None
        return FileSource(value)

    def parse_cell(self, where: str, value: Any) -> Optional[CellSource]:
        if isinstance(value, str):
            if ":" in value:
                self.err(where, "範囲を取るときは {range: " + value + "} と書いてください")
                return None
            try:
                return CellSource(at=parse_cell_or_name(value))
            except ValueError as e:
                self.err(where, str(e))
                return None
        if not isinstance(value, dict):
            self.err(where, "セル番地（例 C3）か名前、または at / find / range を含むマッピングを指定してください")
            return None

        self.check_keys(where, value, LOCATOR_KEYS + ("offset", "offset_from", "size", "labels", "sheet"))
        locators = [k for k in LOCATOR_KEYS if k in value]
        if len(locators) != 1:
            self.err(where, f"位置（{' / '.join(LOCATOR_KEYS)}）をどれか 1 つだけ指定してください")
            return None
        kind = locators[0]
        ok = True
        kwargs: Dict[str, Any] = {}

        if kind == "at":
            at = value["at"]
            try:
                if not isinstance(at, str):
                    raise ValueError("セル番地か名前を文字列で指定してください（例 C3）")
                if ":" in at:
                    raise ValueError("セルを 1 つ指定してください。範囲を取るときは at の代わりに range を使ってください")
                kwargs["at"] = parse_cell_or_name(at)
            except ValueError as e:
                self.err(f"{where}.at", str(e))
                ok = False
        elif kind == "range":
            try:
                if not isinstance(value["range"], str):
                    raise ValueError("範囲の番地か名前を文字列で指定してください（例 C20:C24）")
                kwargs["range"] = parse_range_or_name(value["range"])
            except ValueError as e:
                self.err(f"{where}.range", str(e))
                ok = False
        else:
            find = self.parse_find(f"{where}.find", value["find"])
            if find is None:
                ok = False
            kwargs["find"] = find

        if "offset" in value:
            off = value["offset"]
            if not isinstance(off, dict):
                self.err(f"{where}.offset", "{row: 下へ, col: 右へ} の形で指定してください")
                ok = False
            else:
                self.check_keys(f"{where}.offset", off, ("row", "col"))
                row, col = off.get("row", 0), off.get("col", 0)
                if not _is_int(row) or not _is_int(col):
                    self.err(f"{where}.offset", "row / col は整数で指定してください")
                    ok = False
                else:
                    kwargs["offset"] = (row, col)

        if "offset_from" in value:
            if kind == "range":
                self.err(f"{where}.offset_from", "range とは一緒に使えません")
                ok = False
            elif value["offset_from"] not in ("start", "end"):
                self.err(f"{where}.offset_from", "start か end を指定してください")
                ok = False
            else:
                kwargs["offset_from"] = value["offset_from"]

        if "size" in value:
            size = value["size"]
            if kind == "range":
                self.err(f"{where}.size", "range とは一緒に使えません")
                ok = False
            elif not isinstance(size, dict):
                self.err(f"{where}.size", "{rows: 行数, cols: 列数} の形で指定してください")
                ok = False
            else:
                self.check_keys(f"{where}.size", size, ("rows", "cols"))
                rows, cols = size.get("rows", 1), size.get("cols", 1)
                if not _is_int(rows) or not _is_int(cols) or rows < 1 or cols < 1:
                    self.err(f"{where}.size", "rows / cols は 1 以上の整数で指定してください")
                    ok = False
                else:
                    kwargs["size"] = (rows, cols)

        if "labels" in value:
            if kind != "range" and "size" not in value:
                self.err(f"{where}.labels", "range か size と一緒に指定してください")
                ok = False
            else:
                labels = self.parse_labels(f"{where}.labels", value["labels"], kwargs.get("range"), kwargs.get("size"))
                if labels is None:
                    ok = False
                kwargs["labels"] = labels

        if "sheet" in value:
            kwargs["sheet"] = self.parse_sheet(f"{where}.sheet", value["sheet"])
            if value["sheet"] is not None and kwargs["sheet"] is None:
                ok = False

        return CellSource(**kwargs) if ok else None

    def parse_labels(
        self, where: str, value: Any, range_: Union[Bounds, str, None], size: Optional[Tuple[int, int]]
    ) -> Optional[Tuple[int, int]]:
        if not isinstance(value, dict):
            self.err(where, "{row: 下へ, col: 右へ} の形で指定してください")
            return None
        self.check_keys(where, value, ("row", "col"))
        row, col = value.get("row", 0), value.get("col", 0)
        if not _is_int(row) or not _is_int(col):
            self.err(where, "row / col は整数で指定してください")
            return None
        if isinstance(range_, str):
            return row, col  # 大きさはブックごとに決まるので、読むときに確かめる
        if range_ is not None:
            rows, cols = range_[2] - range_[0] + 1, range_[3] - range_[1] + 1
        elif size is not None:
            rows, cols = size
        else:
            return None  # range / size の誤りは報告済み
        problem = labels_problem((row, col), rows, cols)
        if problem is not None:
            self.err(where, problem)
            return None
        return row, col

    def parse_find(self, where: str, value: Any) -> Optional[Find]:
        pattern = self.parse_pattern(where, value, allow_group=False, extra_keys=("within", "nth"))
        if pattern is None:
            return None
        within = None
        nth = None
        ok = True
        if "within" in value:
            try:
                if not isinstance(value["within"], str):
                    raise ValueError("範囲の番地か名前を文字列で指定してください（例 A1:H30）")
                within = parse_range_or_name(value["within"])
            except ValueError as e:
                self.err(f"{where}.within", str(e))
                ok = False
        if "nth" in value:
            nth = value["nth"]
            if not _is_int(nth) or nth < 1:
                self.err(f"{where}.nth", "1 以上の整数で指定してください")
                ok = False
        return Find(pattern=pattern, within=within, nth=nth) if ok else None

    def parse_pattern(
        self, where: str, value: Any, *, allow_group: bool, extra_keys: Tuple[str, ...] = ()
    ) -> Optional[Pattern]:
        if not isinstance(value, dict):
            self.err(where, "{match: 正規表現} か {text: 文字列} の形で指定してください")
            return None
        allowed = ("match", "text", "full") + (("group",) if allow_group else ()) + extra_keys
        self.check_keys(where, value, allowed)
        keys = [k for k in ("match", "text") if k in value]
        if len(keys) != 1:
            self.err(where, "match と text はどちらか一方だけを指定してください")
            return None
        source = value[keys[0]]
        if not isinstance(source, str) or not source:
            self.err(f"{where}.{keys[0]}", "空でない文字列を指定してください")
            return None
        try:
            regex = re.compile(source if keys[0] == "match" else re.escape(source))
        except re.error as e:
            self.err(f"{where}.match", f"正規表現として読めません: {e}")
            return None
        full = value.get("full", False)
        if not isinstance(full, bool):
            self.err(f"{where}.full", "true か false を指定してください")
            return None
        group = value.get("group")
        if group is not None:
            if _is_int(group):
                if group < 0 or group > regex.groups:
                    self.err(f"{where}.group", f"グループ {group} はパターンにありません（グループ数 {regex.groups}）")
                    return None
            elif isinstance(group, str):
                if group not in regex.groupindex:
                    self.err(f"{where}.group", f"名前付きグループ {group!r} はパターンにありません")
                    return None
            else:
                self.err(f"{where}.group", "グループの番号か名前を指定してください")
                return None
        return Pattern(regex=regex, source=source, full=full, group=group)


def _is_int(value: Any) -> bool:
    return isinstance(value, int) and not isinstance(value, bool)
