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
from .config import Config, load_config
from .errors import ConfigError
from .harvest import FileResult, find_duplicates, harvest_file, mark_duplicates
from .inputs import collect_inputs
from .output import to_change_csv, to_csv, to_error_csv, to_json
from .template import Template, change_lines

EXIT_OK = 0
EXIT_FILE_ERRORS = 1
EXIT_USAGE = 2

ERRORS_COLUMN = "_errors"
"""--on-error keep のときにエラーの理由を入れる列"""

FORMATS = {".csv": "csv", ".json": "json"}


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="xlharvest",
        description="Excel ファイルから設定ファイルで指定したセルの値を抽出し、CSV / JSON にまとめます。",
    )
    p.add_argument("inputs", nargs="+", metavar="INPUT",
                   help="入力ファイルまたはディレクトリ（ディレクトリは中の .xlsx / .xlsm をサブフォルダも含めて対象にする）")
    p.add_argument("--include-hidden", action="store_true",
                   help="ディレクトリとワイルドカードの指定で、名前が . で始まるファイル・フォルダも対象にする（既定では除外）")
    p.add_argument("-c", "--config", required=True, help="設定ファイル（YAML）")
    p.add_argument("-o", "--output", help="出力先。省略時は標準出力")
    p.add_argument("-f", "--format", choices=["csv", "json"],
                   help="出力形式。省略時は出力ファイルの拡張子から判定（標準出力なら csv）")
    p.add_argument("--on-error", choices=["skip", "keep", "fail"], default="skip",
                   help="skip: 問題のあるファイルを飛ばして続行（既定） / "
                        f"keep: エラーのあった項目を空欄にして出力し、理由を {ERRORS_COLUMN} 列に入れる / "
                        "fail: 最初のエラーで停止")
    p.add_argument("--error-report", metavar="CSV",
                   help="エラーの一覧（ファイル・フィールド・理由）を書き出す CSV ファイル。--check でも使える")
    p.add_argument("--change-report", metavar="CSV",
                   help="記入欄以外の変更の一覧を書き出す CSV ファイル（設定ファイルの template が必要）。--check でも使える")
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


def _reasons(result: FileResult) -> List[str]:
    return [reason if field is None else f"{field}: {reason}" for field, reason in result.errors]


def _describe(result: FileResult) -> List[str]:
    return [f"{result.input.display}: {reason}" for reason in _reasons(result)]


def _print_errors(results: List[FileResult]) -> None:
    failed = [r for r in results if not r.ok]
    if not failed:
        return
    _err(f"エラー一覧（{len(failed)} 件のファイル）:")
    for result in failed:
        for line in _describe(result):
            _err(f"  - {line}")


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


def _try_write(data: str, output: Optional[str], encoding: str) -> bool:
    try:
        _write(data, output, encoding)
    except UnicodeEncodeError as e:
        _err(f"文字コード {encoding} で表せない文字があります: {e.object[e.start:e.end]!r}")
        return False
    except OSError as e:
        _err(f"出力ファイルに書き込めません: {e}")
        return False
    return True


def _change_warnings(config: Config, results: List[FileResult]) -> List[str]:
    """記入欄以外の変更の警告。on_change: error ならエラーとして知らせるので出さない。"""
    if config.template is None or config.template.on_change != "warn":
        return []
    lines: List[str] = []
    for r in results:
        if r.changes:
            lines.append(f"警告: {r.input.display}: 記入欄以外が {len(r.changes)} か所変わっています")
            lines.extend(f"  - {line}" for line in change_lines(r.changes))
    return lines


def _write_reports(results: List[FileResult], args: argparse.Namespace) -> bool:
    return _write_report(results, args) and _write_change_report(results, args)


def _write_change_report(results: List[FileResult], args: argparse.Namespace) -> bool:
    if args.change_report is None:
        return True
    rows = [(r.input.display, c) for r in results for c in r.changes]
    if not _try_write(to_change_csv(rows), args.change_report, args.encoding or "utf-8-sig"):
        return False
    _err(f"記入欄以外の変更の一覧 {len(rows)} 件を {args.change_report} に出力しました")
    return True


def _write_report(results: List[FileResult], args: argparse.Namespace) -> bool:
    """--error-report の CSV を書く。エラーがなくても、前回の内容が残らないよう見出しだけ書く。"""
    if args.error_report is None:
        return True
    rows = [(r.input.display, field, reason) for r in results for field, reason in r.errors]
    if not _try_write(to_error_csv(rows), args.error_report, args.encoding or "utf-8-sig"):
        return False
    _err(f"エラーの一覧 {len(rows)} 件を {args.error_report} に出力しました")
    return True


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

    outputs = [(name, value) for name, value in (
        ("--error-report", args.error_report), ("--change-report", args.change_report), ("-o", args.output),
    ) if value is not None]
    for i, (name, value) in enumerate(outputs):
        for other, other_value in outputs[i + 1:]:
            if Path(value).resolve() == Path(other_value).resolve():
                parser.error(f"{name} と {other} に同じファイルは指定できません")

    try:
        config = load_config(args.config)
        template = Template(config) if config.template is not None else None
    except ConfigError as e:
        _err(f"設定ファイル {args.config} に誤りがあります:")
        for line in e.errors:
            _err(f"  - {line}")
        return EXIT_USAGE

    if args.change_report is not None and template is None:
        parser.error("--change-report を使うには、設定ファイルに template を指定してください")

    inputs = collect_inputs(args.inputs, include_hidden=args.include_hidden)
    if not inputs:
        _err("対象のファイルがありません")
        return EXIT_FILE_ERRORS

    if args.on_duplicate is not None:
        if not config.key:
            parser.error("--on-duplicate を使うには、設定ファイルに key を指定してください")
        config.on_duplicate = args.on_duplicate

    keep = args.on_error == "keep"
    if keep and ERRORS_COLUMN in config.columns:
        parser.error(f"--on-error keep では {ERRORS_COLUMN} 列を追加するので、"
                     f"設定ファイルで {ERRORS_COLUMN} という名前は使えません")

    if args.check:
        return _check(config, inputs, args, template)

    results: List[FileResult] = []
    for inp in inputs:
        result = harvest_file(config, inp, template)
        results.append(result)
        if not result.ok and args.on_error == "fail":
            return _abort(config, results, args)

    duplicates = find_duplicates(config, results, include_errors=keep)
    if config.on_duplicate == "warn":
        for dup in duplicates:
            _err(f"警告: {_duplicate_line(dup)}")
    elif duplicates:
        mark_duplicates(duplicates)
        if args.on_error == "fail":
            return _abort(config, results, args)

    for line in _change_warnings(config, results):
        _err(line)
    # 出力に失敗してもエラーの内容は分かるよう、先に表示する
    _print_errors(results)
    if not _write_reports(results, args):
        return EXIT_USAGE

    columns = config.columns
    if keep:
        columns = columns + [ERRORS_COLUMN]
        records = [{**r.record, ERRORS_COLUMN: _reasons(r)} for r in results if r.record is not None]
    else:
        records = [r.record for r in results if r.ok and r.record is not None]

    if fmt == "json":
        data = to_json(records, columns)
    else:
        data = to_csv(records, columns, config.list_separator)
    if not _try_write(data, args.output, encoding):
        return EXIT_USAGE

    if args.output is not None:
        _err(f"{len(records)} 件を {args.output} に出力しました")
    failed = sum(not r.ok for r in results)
    if not failed:
        return EXIT_OK
    excluded = len(results) - len(records)
    message = f"{len(inputs)} 件中 {failed} 件にエラーがありました"
    if failed > excluded:
        message += f"。{failed - excluded} 件はエラーの項目を空欄にして出力し、理由を {ERRORS_COLUMN} 列に入れました"
    if excluded:
        message += f"。{excluded} 件は出力から除外しました"
    _err(message)
    return EXIT_FILE_ERRORS


def _abort(config: Config, results: List[FileResult], args: argparse.Namespace) -> int:
    for line in _change_warnings(config, results):
        _err(line)
    _print_errors(results)
    written = _write_reports(results, args)
    _err("エラーがあったため中断しました（回答は出力していません）")
    return EXIT_FILE_ERRORS if written else EXIT_USAGE


def _duplicate_line(dup) -> str:
    files = ", ".join(r.input.display for r in dup.results)
    return f"キー {dup.key} が {len(dup.results)} 件のファイルで重複しています: {files}"


def _check(config, inputs, args, template) -> int:
    results = [harvest_file(config, inp, template) for inp in inputs]
    duplicates = find_duplicates(config, results, include_errors=args.on_error == "keep")
    warn = config.on_duplicate == "warn"
    if not warn:
        mark_duplicates(duplicates)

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
    for line in _change_warnings(config, results):
        print(line)
    print(f"{len(inputs)} 件中 OK {len(inputs) - failed} 件、エラー {failed} 件")
    if not _write_reports(results, args):
        return EXIT_USAGE
    return EXIT_FILE_ERRORS if failed else EXIT_OK
