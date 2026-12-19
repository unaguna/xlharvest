from __future__ import annotations

from typing import Iterable


class ConfigError(Exception):
    """設定ファイルの誤り。見つかった誤りをすべて持つ。"""

    def __init__(self, errors: Iterable[str]):
        self.errors = list(errors)
        super().__init__("\n".join(self.errors))


class HarvestError(Exception):
    """1 つのファイルを処理する中で起きたエラー（そのファイルだけをエラーにする）。"""
