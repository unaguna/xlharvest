"""コマンドラインで指定された入力（ファイル・ディレクトリ・ワイルドカード）を展開する。"""

from __future__ import annotations

import glob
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


def _from_dir(root: Path) -> List[InputFile]:
    found = [p for p in root.rglob("*") if p.is_file() and _is_target(p, p.relative_to(root).parts)]
    found.sort(key=lambda p: p.relative_to(root).as_posix())
    return [InputFile(p, str(p), p.relative_to(root).as_posix()) for p in found]


def collect_inputs(args: List[str]) -> List[InputFile]:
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
            for item in _from_dir(path):
                add(item)
        elif path.is_file():
            add(_from_file(path, arg))
        elif any(ch in arg for ch in "*?["):
            # Windows のコマンドプロンプトはワイルドカードを展開しないので、ここで展開する
            matches = sorted(glob.glob(arg, recursive=True))
            files = [Path(m) for m in matches if Path(m).is_file() and _is_target(Path(m))]
            if not files:
                add(InputFile(path, arg, path.name, error="一致するファイルがありません", missing=True))
            for p in files:
                add(InputFile(p, str(p), p.name))
        else:
            add(InputFile(path, arg, path.name, error="ファイルが見つかりません", missing=True))
    return result
