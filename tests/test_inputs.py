import glob
import os

import pytest

from xlharvest.cli import build_parser
from xlharvest.inputs import collect_inputs


@pytest.fixture
def root(tmp_path, monkeypatch):
    for name in [
        "1.xlsx", ".2.xlsx", "sub/3.xlsx", "sub/.4.xlsx", ".hid/5.xlsx", ".hid/.6.xlsx", "sub/.deep/7.xlsx",
        # オプションに関係なく除外するもの
        "~$1.xlsx", "._1.xlsx", "__MACOSX/8.xlsx", "__MACOSX/._1.xlsx", ".hid/~$5.xlsx", ".hid/._5.xlsx",
        ".hid/__MACOSX/9.xlsx", ".hid/memo.txt",
    ]:
        path = tmp_path / "in" / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(b"")
    monkeypatch.chdir(tmp_path)
    return tmp_path / "in"


def collect(arg, **kwargs):
    items = collect_inputs([arg], **kwargs)
    assert [i.error for i in items] == [None] * len(items)
    return sorted(os.path.relpath(i.path, "in").replace(os.sep, "/") for i in items)


VISIBLE = ["1.xlsx", "sub/3.xlsx"]
ALL = sorted(VISIBLE + [".2.xlsx", "sub/.4.xlsx", ".hid/5.xlsx", ".hid/.6.xlsx", "sub/.deep/7.xlsx"])


@pytest.mark.parametrize("arg", ["in", "in/**/*.xlsx", "in/**"])
def test_hidden_excluded_by_default_and_included_by_option(root, arg):
    # ディレクトリ指定とワイルドカードで結果がそろう
    assert collect(arg) == VISIBLE
    assert collect(arg, include_hidden=True) == ALL


@pytest.mark.parametrize("arg, default, included", [
    ("in/*.xlsx", ["1.xlsx"], [".2.xlsx", "1.xlsx"]),
    ("in/*/*.xlsx", ["sub/3.xlsx"], [".hid/.6.xlsx", ".hid/5.xlsx", "sub/.4.xlsx", "sub/3.xlsx"]),
    ("in/?hid/*.xlsx", None, [".hid/.6.xlsx", ".hid/5.xlsx"]),
])
def test_wildcard(root, arg, default, included):
    if default is None:
        assert [i.missing for i in collect_inputs([arg])] == [True]
    else:
        assert collect(arg) == default
    assert collect(arg, include_hidden=True) == included


def test_explicitly_named_hidden_is_included_by_default(root):
    assert collect("in/.2.xlsx") == [".2.xlsx"]
    assert collect("in/.hid") == [".hid/5.xlsx"]
    assert collect("in/.*.xlsx") == [".2.xlsx"]
    assert collect("in/.hid/*.xlsx") == [".hid/5.xlsx"]


def test_current_and_parent_directory_are_not_hidden(root, monkeypatch):
    monkeypatch.chdir(root / "sub")
    assert [i.rel for i in collect_inputs(["."])] == ["3.xlsx"]
    assert [i.rel for i in collect_inputs([".."])] == VISIBLE
    assert [i.path.name for i in collect_inputs(["../*.xlsx"])] == ["1.xlsx"]


def test_include_hidden_does_not_affect_later_glob(root):
    collect("in/*.xlsx", include_hidden=True)
    assert [os.path.basename(p) for p in glob.glob("in/*.xlsx") if "/." in p.replace(os.sep, "/")] == []


def test_cli_option():
    parser = build_parser()
    assert parser.parse_args(["-c", "f", "in"]).include_hidden is False
    assert parser.parse_args(["-c", "f", "--include-hidden", "in"]).include_hidden is True
