"""コマンドラインの入口。"""

from __future__ import annotations

import argparse
import codecs
import os
import stat
import sys
from pathlib import Path
from typing import List, Optional, Sequence

from . import __version__
from .config import load_config
from .errors import ConfigError
from .harvest import FileResult, find_duplicates, harvest_file, reject_duplicates
from .inputs import collect_inputs
from .output import to_csv, to_json

EXIT_OK = 0
EXIT_FILE_ERRORS = 1
EXIT_USAGE = 2

FORMATS = {".csv": "csv", ".json": "json"}


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="xlharvest",
        description="Excel ファイルから設定ファイルで指定したセルの値を抽出し、CSV / JSON にまとめます。",
    )
    p.add_argument("inputs", nargs="+", metavar="INPUT",
                   help="入力ファイルまたはディレクトリ（ディレクトリは中の .xlsx / .xlsm をサブフォルダも含めて対象にする）")
    p.add_argument("-c", "--config", required=True, help="設定ファイル（YAML）")
    p.add_argument("-o", "--output", help="出力先。省略時は標準出力")
    p.add_argument("-f", "--format", choices=["csv", "json"],
                   help="出力形式。省略時は出力ファイルの拡張子から判定（標準出力なら csv）")
    p.add_argument("--on-error", choices=["skip", "fail"], default="skip",
                   help="skip: 問題のあるファイルを飛ばして続行（既定） / fail: 最初のエラーで停止")
    p.add_argument("--on-duplicate", choices=["error", "warn"],
                   help="設定ファイルの key が同じ値のファイルが複数あったときの扱い。"
                        "error: 該当ファイルをすべてエラーにする / warn: 警告だけ出してすべて出力する。"
                        "省略時は設定ファイルの on_duplicate（既定 error）")
    p.add_argument("--check", action="store_true",
                   help="出力せずに、各ファイルの検証結果だけを表示する")
    p.add_argument("--encoding",
                   help="出力の文字コード。既定は CSV をファイルに出す（-o または > でのリダイレクト）なら"
                        " utf-8-sig（BOM 付き）、それ以外は utf-8")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def _err(message: str) -> None:
    print(message, file=sys.stderr)


def _describe(result: FileResult) -> List[str]:
    lines = []
    for field, reason in result.errors:
        if field is None:
            lines.append(f"{result.input.display}: {reason}")
        else:
            lines.append(f"{result.input.display}: {field}: {reason}")
    return lines


def _stdout_is_file() -> bool:
    """標準出力が通常ファイルにリダイレクトされているか（`> out.csv` など）。

    パイプや端末には BOM を付けたくないので、通常ファイルのときだけ True を返す。
    """
    try:
        fd = sys.stdout.fileno()
        return stat.S_ISREG(os.fstat(fd).st_mode)
    except (AttributeError, OSError, ValueError):
        return False


def _write(data: str, output: Optional[str], encoding: str) -> None:
    raw = data.encode(encoding)
    if output is None:
        buffer = getattr(sys.stdout, "buffer", None)
        if buffer is not None:
            sys.stdout.flush()
            buffer.write(raw)
            buffer.flush()
        else:
            sys.stdout.write(data)
        return
    Path(output).write_bytes(raw)


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    fmt = args.format
    if fmt is None:
        if args.output is None:
            fmt = "csv"
        else:
            fmt = FORMATS.get(Path(args.output).suffix.lower())
            if fmt is None:
                parser.error("出力ファイルの拡張子から形式を判定できません。-f csv か -f json を指定してください")

    encoding = args.encoding
    if encoding is None:
        to_file = args.output is not None or _stdout_is_file()
        encoding = "utf-8-sig" if (fmt == "csv" and to_file) else "utf-8"
    try:
        codecs.lookup(encoding)
    except LookupError:
        parser.error(f"不明な文字コードです: {encoding}")

    try:
        config = load_config(args.config)
    except ConfigError as e:
        _err(f"設定ファイル {args.config} に誤りがあります:")
        for line in e.errors:
            _err(f"  - {line}")
        return EXIT_USAGE

    inputs = collect_inputs(args.inputs)
    if not inputs:
        _err("対象のファイルがありません")
        return EXIT_FILE_ERRORS

    if args.on_duplicate is not None:
        if not config.key:
            parser.error("--on-duplicate を使うには、設定ファイルに key を指定してください")
        config.on_duplicate = args.on_duplicate

    if args.check:
        return _check(config, inputs)

    results = []
    for inp in inputs:
        result = harvest_file(config, inp)
        results.append(result)
        if not result.ok:
            for line in _describe(result):
                _err(f"エラー: {line}")
            if args.on_error == "fail":
                _err("エラーがあったため中断しました（何も出力していません）")
                return EXIT_FILE_ERRORS

    duplicates = find_duplicates(config, results)
    if config.on_duplicate == "warn":
        for dup in duplicates:
            _err(f"警告: {_duplicate_line(dup)}")
    elif duplicates:
        for dup in duplicates:
            _err(f"エラー: {_duplicate_line(dup)}")
        if args.on_error == "fail":
            _err("エラーがあったため中断しました（何も出力していません）")
            return EXIT_FILE_ERRORS
        reject_duplicates(duplicates)

    records = [r.record for r in results if r.ok]
    failed = len(results) - len(records)

    if fmt == "json":
        data = to_json(records, config.columns)
    else:
        data = to_csv(records, config.columns, config.list_separator)
    try:
        _write(data, args.output, encoding)
    except UnicodeEncodeError as e:
        _err(f"文字コード {encoding} で表せない文字があります: {e.object[e.start:e.end]!r}")
        return EXIT_USAGE
    except OSError as e:
        _err(f"出力ファイルに書き込めません: {e}")
        return EXIT_USAGE

    if args.output is not None:
        _err(f"{len(records)} 件を {args.output} に出力しました")
    if failed:
        _err(f"{len(inputs)} 件中 {failed} 件のファイルにエラーがあったため、出力から除外しました")
        return EXIT_FILE_ERRORS
    return EXIT_OK


def _duplicate_line(dup) -> str:
    files = ", ".join(r.input.display for r in dup.results)
    return f"キー {dup.key} が {len(dup.results)} 件のファイルで重複しています: {files}"


def _check(config, inputs) -> int:
    results = [harvest_file(config, inp) for inp in inputs]
    duplicates = find_duplicates(config, results)
    warn = config.on_duplicate == "warn"
    if not warn:
        reject_duplicates(duplicates)

    failed = 0
    for result in results:
        if result.ok:
            print(f"OK  {result.input.display}")
        else:
            failed += 1
            for line in _describe(result):
                print(f"NG  {line}")
    if warn:
        for dup in duplicates:
            print(f"警告: {_duplicate_line(dup)}")
    print(f"{len(inputs)} 件中 OK {len(inputs) - failed} 件、エラー {failed} 件")
    return EXIT_FILE_ERRORS if failed else EXIT_OK
