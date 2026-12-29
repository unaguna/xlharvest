"""コマンドラインで指定された入力（ファイル・ディレクトリ・ワイルドカード）を展開する。"""

from __future__ import annotations

import glob
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional

SUFFIXES = (".xlsx", ".xlsm")


@dataclass(frozen=True)
class InputFile:
    path: Path
    """実際に開くパス"""
    display: str
    """メッセージや source_field に使う表記（指定されたとおりの書き方を元にする）"""
    rel: str
    """入力として指定した位置からの相対パス（/ 区切り）"""
    error: Optional[str] = None
    missing: bool = False
    """指定された場所にファイルがない（提出されたファイルではないので、レコードを作らない）"""


IGNORED_PREFIXES = ("~$", "._")
"""除外するファイル名の先頭（Excel の一時ファイル、Mac のリソースフォーク）"""
IGNORED_DIRS = ("__MACOSX",)
"""除外するフォルダ名（Mac で作った zip を展開するとできる）"""


def _is_target(path: Path, parts: Optional[tuple] = None) -> bool:
    """ディレクトリ走査やワイルドカード展開で拾ったファイルを対象にするか。

    parts には除外フォルダを探す範囲のパス要素を渡す（省略時は path 全体）。
    """
    if parts is None:
        parts = path.parts
    return (
        path.suffix.lower() in SUFFIXES
        and not path.name.startswith(IGNORED_PREFIXES)
        and not any(part in IGNORED_DIRS for part in parts[:-1])
    )


def _from_file(path: Path, display: str) -> InputFile:
    if path.suffix.lower() not in SUFFIXES:
        return InputFile(path, display, path.name, error=f"対応していない形式です（{', '.join(SUFFIXES)} のみ）")
    return InputFile(path, display, path.name)


def _is_hidden(parts: tuple) -> bool:
    return any(part.startswith(".") for part in parts)


def _from_dir(root: Path, include_hidden: bool) -> List[InputFile]:
    found = []
    for p in root.rglob("*"):
        # root 自体は利用者が指定したものなので、`.` で始まっていても除外しない
        parts = p.relative_to(root).parts
        if not include_hidden and _is_hidden(parts):
            continue
        if p.is_file() and _is_target(p, parts):
            found.append(p)
    found.sort(key=lambda p: p.relative_to(root).as_posix())
    return [InputFile(p, str(p), p.relative_to(root).as_posix()) for p in found]


def _glob(pattern: str, include_hidden: bool) -> List[str]:
    """ワイルドカードを展開する。

    include_hidden が False でも、`.*.xlsx` のように `.` を明記した部分は `.` 始まりに一致する（glob の仕様）。
    """
    if not include_hidden:
        return glob.glob(pattern, recursive=True)
    if sys.version_info >= (3, 11):
        return glob.glob(pattern, recursive=True, include_hidden=True)
    # Python 3.10 の glob には include_hidden がないので、隠しファイルの判定を差し替えて同じ動作にする
    original = glob._ishidden
    glob._ishidden = lambda _: False
    try:
        return glob.glob(pattern, recursive=True)
    finally:
        glob._ishidden = original


def collect_inputs(args: List[str], include_hidden: bool = False) -> List[InputFile]:
    """入力の指定を展開する。

    include_hidden は、ディレクトリ走査とワイルドカード展開で `.` 始まりのファイル・フォルダも対象にするか。
    名前を直接指定したファイルは、これに関係なく対象にする。
    """
    result: List[InputFile] = []
    seen = set()

    def add(item: InputFile) -> None:
        key = item.path.resolve() if item.error is None else ("error", item.display)
        if key in seen:
            return
        seen.add(key)
        result.append(item)

    for arg in args:
        path = Path(arg)
        if path.is_dir():
            for item in _from_dir(path, include_hidden):
                add(item)
        elif path.is_file():
            add(_from_file(path, arg))
        elif any(ch in arg for ch in "*?["):
            # Windows のコマンドプロンプトはワイルドカードを展開しないので、ここで展開する
            matches = sorted(_glob(arg, include_hidden))
            files = [Path(m) for m in matches if Path(m).is_file() and _is_target(Path(m))]
            if not files:
                add(InputFile(path, arg, path.name, error="一致するファイルがありません", missing=True))
            for p in files:
                add(InputFile(p, str(p), p.name))
        else:
            add(InputFile(path, arg, path.name, error="ファイルが見つかりません", missing=True))
    return result
