import csv
import io
import json
import shutil
from pathlib import Path

import pytest

from conftest import build_book
from xlharvest.cli import main

EXAMPLES = Path(__file__).resolve().parent.parent / "examples"

CONFIG = """\
version: 1
sheet: 0
fields:
  - name: name
    cell: A1
    required: true
  - name: age
    cell: A2
    type: integer
  - name: tags
    cell: {range: "B1:B3"}
"""


@pytest.fixture
def setup(tmp_path):
    cfg = tmp_path / "form.yaml"
    cfg.write_text(CONFIG, encoding="utf-8")
    d = tmp_path / "collected"
    build_book(d / "a" / "1.xlsx", {"S": {"A1": "山田", "A2": 30, "B1": "x", "B3": "y"}})
    build_book(d / "b" / "2.xlsx", {"S": {"A1": "佐藤", "A2": "40"}})
    build_book(d / "3.xlsm", {"S": {"A1": "鈴木"}})
    (d / "~$1.xlsx").write_bytes(b"lock file")
    (d / "._3.xlsm").write_bytes(b"resource fork")
    (d / "__MACOSX" / "a").mkdir(parents=True)
    (d / "__MACOSX" / "a" / "._1.xlsx").write_bytes(b"resource fork")
    build_book(d / "__MACOSX" / "copy.xlsx", {"S": {"A1": "MAC"}})
    (d / "memo.txt").write_text("ignore me")
    return tmp_path, cfg, d


def test_csv_to_file_has_bom(setup, capsys):
    tmp, cfg, d = setup
    out = tmp / "answers.csv"
    assert main(["-c", str(cfg), "-o", str(out), str(d)]) == 0
    raw = out.read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf")
    lines = raw.decode("utf-8-sig").splitlines()
    assert lines[0] == "_file,name,age,tags"
    # ディレクトリ内は相対パス順（3.xlsm, a/1.xlsx, b/2.xlsx）
    assert lines[1].endswith(",鈴木,,")
    assert lines[2].endswith(",山田,30,x; y")
    assert lines[3].endswith(",佐藤,40,")
    assert "3 件を" in capsys.readouterr().err


def test_csv_without_bom(setup):
    tmp, cfg, d = setup
    out = tmp / "answers.csv"
    assert main(["-c", str(cfg), "-o", str(out), "--encoding", "utf-8", str(d)]) == 0
    assert out.read_bytes().startswith(b"_file")


def test_json_by_extension(setup):
    tmp, cfg, d = setup
    out = tmp / "answers.json"
    assert main(["-c", str(cfg), "-o", str(out), str(d / "a" / "1.xlsx")]) == 0
    data = json.loads(out.read_text(encoding="utf-8"))
    assert data == [{"_file": str(d / "a" / "1.xlsx"), "name": "山田", "age": 30, "tags": ["x", "y"]}]
    assert "山田" in out.read_text(encoding="utf-8")  # ensure_ascii=False


def test_stdout_defaults_to_csv(setup, capsysbinary):
    tmp, cfg, d = setup
    assert main(["-c", str(cfg), str(d / "a")]) == 0
    out = capsysbinary.readouterr().out.decode("utf-8")
    assert out.splitlines()[0] == "_file,name,age,tags"


def test_unknown_extension_needs_format(setup, capsys):
    tmp, cfg, d = setup
    with pytest.raises(SystemExit) as e:
        main(["-c", str(cfg), "-o", str(tmp / "out.txt"), str(d)])
    assert e.value.code == 2
    assert main(["-c", str(cfg), "-o", str(tmp / "out.txt"), "-f", "json", str(d)]) == 0


def test_skip_reports_and_continues(setup, capsys):
    tmp, cfg, d = setup
    build_book(d / "c" / "4.xlsx", {"S": {"A2": "二十"}})
    out = tmp / "answers.json"
    assert main(["-c", str(cfg), "-o", str(out), str(d)]) == 1
    err = capsys.readouterr().err
    assert "4.xlsx: name: 必須項目が空欄です" in err
    assert "4.xlsx: age: integer に変換できません: '二十'" in err
    assert "4 件中 1 件" in err
    assert len(json.loads(out.read_text(encoding="utf-8"))) == 3


def test_fail_stops_without_output(setup, capsys):
    tmp, cfg, d = setup
    build_book(d / "0.xlsx", {"S": {}})
    out = tmp / "answers.json"
    assert main(["-c", str(cfg), "-o", str(out), "--on-error", "fail", str(d)]) == 1
    assert not out.exists()
    assert "中断しました" in capsys.readouterr().err


def test_check(setup, capsys):
    tmp, cfg, d = setup
    build_book(d / "0.xlsx", {"S": {}})
    assert main(["-c", str(cfg), "--check", str(d)]) == 1
    out = capsys.readouterr().out
    assert "NG  " in out and "0.xlsx: name: 必須項目が空欄です" in out
    assert "OK  " in out
    assert "4 件中 OK 3 件、エラー 1 件" in out
    assert not list(tmp.glob("*.csv"))


def test_config_error_exit_2(setup, capsys):
    tmp, cfg, d = setup
    cfg.write_text("fields:\n  - name: a\n    cell: Q\n", encoding="utf-8")
    assert main(["-c", str(cfg), str(d)]) == 2
    err = capsys.readouterr().err
    assert "誤りがあります" in err and "fields[0] (a).cell" in err


def test_missing_and_unsupported_inputs(setup, capsys):
    tmp, cfg, d = setup
    old = tmp / "old.xls"
    old.write_bytes(b"")
    out = tmp / "a.csv"
    assert main(["-c", str(cfg), "-o", str(out), str(tmp / "nothing.xlsx"), str(old), str(d / "3.xlsm")]) == 1
    err = capsys.readouterr().err
    assert "nothing.xlsx: ファイルが見つかりません" in err
    assert "old.xls: 対応していない形式です" in err


def test_wildcard_expanded_internally(setup):
    tmp, cfg, d = setup
    out = tmp / "a.json"
    assert main(["-c", str(cfg), "-o", str(out), str(d / "*" / "*.xlsx")]) == 0
    assert [r["name"] for r in json.loads(out.read_text(encoding="utf-8"))] == ["山田", "佐藤"]


def test_duplicates_removed(setup):
    tmp, cfg, d = setup
    out = tmp / "a.json"
    assert main(["-c", str(cfg), "-o", str(out), str(d / "a"), str(d / "a" / "1.xlsx")]) == 0
    assert len(json.loads(out.read_text(encoding="utf-8"))) == 1


def test_examples(tmp_path):
    out = tmp_path / "answers.json"
    shutil.copytree(EXAMPLES / "collected", tmp_path / "collected")
    assert main(["-c", str(EXAMPLES / "form.yaml"), "-o", str(out), str(tmp_path / "collected")]) == 0
    data = json.loads(out.read_text(encoding="utf-8"))
    assert [r["employee_id"] for r in data] == ["12345", "23456", "34567"]
    yamada = data[0]
    assert yamada["team"] == "営業部"
    assert yamada["name"] == "山田 太郎"
    assert yamada["dept_code"] == "S01"
    assert yamada["email"] == "yamada@example.com"
    assert yamada["joined_on"] == "2015-04-01"
    assert yamada["agree"] is True
    assert yamada["interests"] == ["データ分析", "プレゼン"]
    assert yamada["location"] == "東京"
    assert data[2]["agree"] is False and data[2]["interests"] == []


def test_unknown_encoding(setup, capsys):
    tmp, cfg, d = setup
    with pytest.raises(SystemExit) as e:
        main(["-c", str(cfg), "--encoding", "no-such-codec", str(d)])
    assert e.value.code == 2
    assert "不明な文字コード" in capsys.readouterr().err


def test_unencodable_character(setup, capsys):
    tmp, cfg, d = setup
    build_book(d / "4.xlsx", {"S": {"A1": "髙橋😀"}})
    out = tmp / "a.csv"
    assert main(["-c", str(cfg), "-o", str(out), "--encoding", "cp932", str(d / "4.xlsx")]) == 2
    assert "文字コード cp932 で表せない文字があります" in capsys.readouterr().err
    assert not out.exists()


def test_cp932_output(setup):
    tmp, cfg, d = setup
    out = tmp / "a.csv"
    assert main(["-c", str(cfg), "-o", str(out), "--encoding", "cp932", str(d / "a")]) == 0
    assert "山田" in out.read_bytes().decode("cp932")


def test_unwritable_output(setup, capsys):
    tmp, cfg, d = setup
    assert main(["-c", str(cfg), "-o", str(tmp / "no_dir" / "a.csv"), str(d)]) == 2
    assert "出力ファイルに書き込めません" in capsys.readouterr().err


def test_missing_config_file(setup, capsys):
    tmp, cfg, d = setup
    assert main(["-c", str(tmp / "nothing.yaml"), str(d)]) == 2
    assert "設定ファイルを読めません" in capsys.readouterr().err


def test_no_target_files(setup, capsys):
    tmp, cfg, d = setup
    empty = tmp / "empty"
    empty.mkdir()
    (empty / "~$lock.xlsx").write_bytes(b"")
    (empty / "._a.xlsx").write_bytes(b"")
    (empty / "__MACOSX").mkdir()
    (empty / "__MACOSX" / "b.xlsx").write_bytes(b"")
    assert main(["-c", str(cfg), str(empty)]) == 1
    assert "対象のファイルがありません" in capsys.readouterr().err


def test_wildcard_without_match(setup, capsys):
    tmp, cfg, d = setup
    out = tmp / "a.json"
    assert main(["-c", str(cfg), "-o", str(out), str(d / "*.nothing"), str(d / "a")]) == 1
    assert "*.nothing: 一致するファイルがありません" in capsys.readouterr().err
    assert len(json.loads(out.read_text(encoding="utf-8"))) == 1


def test_wildcard_excludes_lock_files(setup):
    tmp, cfg, d = setup
    out = tmp / "a.json"
    assert main(["-c", str(cfg), "-o", str(out), str(d / "*")]) == 0
    assert [r["name"] for r in json.loads(out.read_text(encoding="utf-8"))] == ["鈴木"]


def test_wildcard_excludes_macosx_files(setup):
    tmp, cfg, d = setup
    out = tmp / "a.json"
    assert main(["-c", str(cfg), "-o", str(out), str(d / "**" / "*.xlsx")]) == 0
    assert sorted(r["name"] for r in json.loads(out.read_text(encoding="utf-8"))) == ["佐藤", "山田"]


def test_explicit_format_overrides_extension(setup):
    tmp, cfg, d = setup
    out = tmp / "answers.csv"
    assert main(["-c", str(cfg), "-o", str(out), "-f", "json", str(d / "a")]) == 0
    # BOM なしの JSON になる
    assert json.loads(out.read_text(encoding="utf-8"))[0]["name"] == "山田"


def test_json_to_stdout(setup, capsysbinary):
    tmp, cfg, d = setup
    assert main(["-c", str(cfg), "-f", "json", str(d / "a")]) == 0
    out = capsysbinary.readouterr().out
    assert not out.startswith(b"\xef\xbb\xbf")
    assert json.loads(out.decode("utf-8"))[0]["tags"] == ["x", "y"]


def test_custom_list_separator(setup):
    tmp, cfg, d = setup
    cfg.write_text(CONFIG.replace("version: 1\n", "version: 1\nlist_separator: \" / \"\n"), encoding="utf-8")
    out = tmp / "a.csv"
    assert main(["-c", str(cfg), "-o", str(out), str(d / "a")]) == 0
    assert out.read_text(encoding="utf-8-sig").splitlines()[1].endswith(",x / y")


def test_check_all_ok(setup, capsys):
    tmp, cfg, d = setup
    assert main(["-c", str(cfg), "--check", str(d)]) == 0
    assert "3 件中 OK 3 件、エラー 0 件" in capsys.readouterr().out


def test_run_as_module():
    import subprocess
    import sys

    r = subprocess.run([sys.executable, "-m", "xlharvest", "--version"], capture_output=True, text=True)
    assert r.returncode == 0
    assert r.stdout.startswith("xlharvest ")


def _run_cli(args, stdout):
    import subprocess
    import sys

    return subprocess.run([sys.executable, "-m", "xlharvest", *args], stdout=stdout, stderr=subprocess.PIPE)


def test_stdout_redirected_to_file_has_bom(setup):
    tmp, cfg, d = setup
    out = tmp / "redirected.csv"
    with out.open("wb") as f:
        r = _run_cli(["-c", str(cfg), str(d / "a")], f)
    assert r.returncode == 0, r.stderr.decode()
    raw = out.read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf")
    assert "山田" in raw.decode("utf-8-sig")


def test_stdout_redirected_json_has_no_bom(setup):
    tmp, cfg, d = setup
    out = tmp / "redirected.json"
    with out.open("wb") as f:
        r = _run_cli(["-c", str(cfg), "-f", "json", str(d / "a")], f)
    assert r.returncode == 0, r.stderr.decode()
    assert not out.read_bytes().startswith(b"\xef\xbb\xbf")


def test_stdout_pipe_has_no_bom(setup):
    import subprocess

    tmp, cfg, d = setup
    r = _run_cli(["-c", str(cfg), str(d / "a")], subprocess.PIPE)
    assert r.returncode == 0, r.stderr.decode()
    assert r.stdout.startswith(b"_file,name,age,tags")


def test_stdout_redirected_with_explicit_encoding(setup):
    tmp, cfg, d = setup
    out = tmp / "redirected.csv"
    with out.open("wb") as f:
        r = _run_cli(["-c", str(cfg), "--encoding", "utf-8", str(d / "a")], f)
    assert r.returncode == 0, r.stderr.decode()
    assert out.read_bytes().startswith(b"_file,")


DUP_CONFIG = """\
version: 1
sheet: 0
key: emp
fields:
  - name: emp
    cell: A1
  - name: name
    cell: A2
"""


@pytest.fixture
def dup_setup(tmp_path):
    cfg = tmp_path / "form.yaml"
    cfg.write_text(DUP_CONFIG, encoding="utf-8")
    d = tmp_path / "collected"
    build_book(d / "1.xlsx", {"S": {"A1": "12345", "A2": "山田"}})
    build_book(d / "2.xlsx", {"S": {"A1": "23456", "A2": "佐藤"}})
    build_book(d / "3.xlsx", {"S": {"A1": "12345", "A2": "山田（再提出）"}})
    build_book(d / "4.xlsx", {"S": {"A2": "番号なし"}})
    build_book(d / "5.xlsx", {"S": {"A2": "番号なし 2"}})
    return tmp_path, cfg, d


def _names(path):
    return [r["name"] for r in json.loads(path.read_text(encoding="utf-8"))]


def test_duplicate_key_is_error_by_default(dup_setup, capsys):
    tmp, cfg, d = dup_setup
    out = tmp / "answers.json"
    assert main(["-c", str(cfg), "-o", str(out), str(d)]) == 1
    # 重複したファイルはどちらも除外。キーが空欄のファイルは調べない
    assert _names(out) == ["佐藤", "番号なし", "番号なし 2"]
    err = capsys.readouterr().err
    assert "エラー一覧（2 件のファイル）" in err
    assert "キー emp=12345 が他のファイルと重複しています" in err
    assert "1.xlsx" in err and "3.xlsx" in err
    assert "5 件中 2 件" in err


def test_duplicate_key_fail_stops(dup_setup, capsys):
    tmp, cfg, d = dup_setup
    out = tmp / "answers.json"
    assert main(["-c", str(cfg), "-o", str(out), "--on-error", "fail", str(d)]) == 1
    assert not out.exists()
    assert "中断しました" in capsys.readouterr().err


def test_duplicate_key_warn(dup_setup, capsys):
    tmp, cfg, d = dup_setup
    out = tmp / "answers.json"
    assert main(["-c", str(cfg), "-o", str(out), "--on-duplicate", "warn", str(d)]) == 0
    assert len(_names(out)) == 5
    assert "警告: キー emp=12345 が 2 件" in capsys.readouterr().err


def test_duplicate_key_warn_in_config(dup_setup, capsys):
    tmp, cfg, d = dup_setup
    cfg.write_text(DUP_CONFIG + "on_duplicate: warn\n", encoding="utf-8")
    out = tmp / "answers.json"
    assert main(["-c", str(cfg), "-o", str(out), str(d)]) == 0
    assert len(_names(out)) == 5
    # コマンドラインの指定が設定ファイルより優先
    assert main(["-c", str(cfg), "-o", str(out), "--on-duplicate", "error", str(d)]) == 1
    assert len(_names(out)) == 3


def test_composite_key(dup_setup):
    tmp, cfg, d = dup_setup
    cfg.write_text(DUP_CONFIG.replace("key: emp", "key: [emp, name]"), encoding="utf-8")
    out = tmp / "answers.json"
    assert main(["-c", str(cfg), "-o", str(out), str(d)]) == 0
    assert len(_names(out)) == 5


def test_duplicate_key_check(dup_setup, capsys):
    tmp, cfg, d = dup_setup
    assert main(["-c", str(cfg), "--check", str(d)]) == 1
    out = capsys.readouterr().out
    assert "NG  " in out and "キー emp=12345 が他のファイルと重複しています" in out
    assert "5 件中 OK 3 件、エラー 2 件" in out

    assert main(["-c", str(cfg), "--check", "--on-duplicate", "warn", str(d)]) == 0
    out = capsys.readouterr().out
    assert "警告: キー emp=12345 が 2 件" in out
    assert "5 件中 OK 5 件" in out


def test_on_duplicate_needs_key(setup, capsys):
    tmp, cfg, d = setup
    with pytest.raises(SystemExit) as e:
        main(["-c", str(cfg), "--on-duplicate", "warn", str(d)])
    assert e.value.code == 2
    assert "key を指定" in capsys.readouterr().err


def _records(path):
    return json.loads(path.read_text(encoding="utf-8"))


def _report(path):
    return list(csv.reader(io.StringIO(path.read_bytes().decode("utf-8-sig"), newline="")))


def test_keep_outputs_blank_and_reasons(setup, capsys):
    # issue #11: エラーのあるファイルも、読めた項目は出力に残す
    tmp, cfg, d = setup
    build_book(d / "c" / "4.xlsx", {"S": {"A1": "田中", "A2": "二十", "B1": "x"}})
    out = tmp / "answers.json"
    assert main(["-c", str(cfg), "-o", str(out), "--on-error", "keep", str(d)]) == 1
    data = _records(out)
    assert len(data) == 4
    assert list(data[0]) == ["_file", "name", "age", "tags", "_errors"]
    assert [r["_errors"] for r in data[:3]] == [[], [], []]
    assert data[3] == {"_file": str(d / "c" / "4.xlsx"), "name": "田中", "age": None, "tags": ["x"],
                       "_errors": ["age: integer に変換できません: '二十'"]}
    err = capsys.readouterr().err
    assert "4 件中 1 件にエラーがありました。1 件はエラーの項目を空欄にして出力し" in err
    assert "除外" not in err


def test_keep_csv(setup):
    tmp, cfg, d = setup
    build_book(d / "a" / "2.xlsx", {"S": {"A2": "二十"}})
    out = tmp / "answers.csv"
    assert main(["-c", str(cfg), "-o", str(out), "--on-error", "keep", str(d / "a")]) == 1
    rows = _report(out)
    assert rows[0] == ["_file", "name", "age", "tags", "_errors"]
    assert rows[1][1:] == ["山田", "30", "x; y", ""]
    assert rows[2][1:] == ["", "", "", "name: 必須項目が空欄です; age: integer に変換できません: '二十'"]


def test_keep_without_errors_exits_0(setup):
    tmp, cfg, d = setup
    out = tmp / "answers.json"
    assert main(["-c", str(cfg), "-o", str(out), "--on-error", "keep", str(d)]) == 0
    assert all(r["_errors"] == [] for r in _records(out))


def test_keep_unreadable_and_missing_files(setup, capsys):
    tmp, cfg, d = setup
    cfg.write_text(CONFIG + "  - name: stem\n    file: stem\n", encoding="utf-8")
    broken, old = tmp / "broken.xlsx", tmp / "old.xls"
    broken.write_bytes(b"not a zip")
    old.write_bytes(b"")
    out, report = tmp / "answers.json", tmp / "errors.csv"
    assert main(["-c", str(cfg), "-o", str(out), "--on-error", "keep", "--error-report", str(report),
                 str(broken), str(old), str(tmp / "nothing.xlsx"), str(tmp / "no*.xlsx")]) == 1
    data = _records(out)
    # 開けないファイルは残し、存在しないファイルは行にしない
    assert [(r["stem"], r["name"], r["tags"]) for r in data] == [("broken", None, []), ("old", None, [])]
    assert len(data[0]["_errors"]) == 1 and "開けません" in data[0]["_errors"][0]
    assert "対応していない形式です" in data[1]["_errors"][0]
    assert [Path(r[0]).name for r in _report(report)[1:]] == ["broken.xlsx", "old.xls", "nothing.xlsx", "no*.xlsx"]
    assert "2 件は出力から除外しました" in capsys.readouterr().err


@pytest.mark.parametrize("text", [
    CONFIG + "  - name: _errors\n    cell: A3\n",
    CONFIG + "source_field: _errors\n",
])
def test_keep_rejects_errors_name(setup, capsys, text):
    tmp, cfg, d = setup
    cfg.write_text(text, encoding="utf-8")
    with pytest.raises(SystemExit) as e:
        main(["-c", str(cfg), "--on-error", "keep", str(d)])
    assert e.value.code == 2
    assert "_errors という名前は使えません" in capsys.readouterr().err
    assert main(["-c", str(cfg), str(d)]) == 0


def test_keep_duplicates(dup_setup, capsys):
    tmp, cfg, d = dup_setup
    out = tmp / "answers.json"
    assert main(["-c", str(cfg), "-o", str(out), "--on-error", "keep", str(d)]) == 1
    data = _records(out)
    assert [r["name"] for r in data] == ["山田", "佐藤", "山田（再提出）", "番号なし", "番号なし 2"]
    assert [len(r["_errors"]) for r in data] == [1, 0, 1, 0, 0]
    assert "3.xlsx" in data[0]["_errors"][0] and "1.xlsx" in data[2]["_errors"][0]


def test_duplicates_with_other_errors(dup_setup, capsys):
    # 記入漏れのあるファイルとの重複は、両方とも出力される keep でだけ調べる
    tmp, cfg, d = dup_setup
    cfg.write_text(DUP_CONFIG + "    required: true\n", encoding="utf-8")
    build_book(d / "3.xlsx", {"S": {"A1": "12345"}})
    out = tmp / "answers.json"
    args = ["-c", str(cfg), "-o", str(out), str(d)]
    assert main(args) == 1
    assert _names(out) == ["山田", "佐藤", "番号なし", "番号なし 2"]
    assert "重複" not in capsys.readouterr().err

    assert main([*args, "--on-error", "keep"]) == 1
    assert [len(r["_errors"]) for r in _records(out)] == [1, 0, 2, 0, 0]

    assert main([*args, "--on-error", "keep", "--on-duplicate", "warn"]) == 1
    assert [len(r["_errors"]) for r in _records(out)] == [0, 0, 1, 0, 0]
    assert "警告: キー emp=12345 が 2 件" in capsys.readouterr().err

    assert main(["-c", str(cfg), "--check", str(d)]) == 1
    assert "エラー 1 件" in capsys.readouterr().out
    assert main(["-c", str(cfg), "--check", "--on-error", "keep", str(d)]) == 1
    assert "エラー 2 件" in capsys.readouterr().out


def test_errors_listed_together_at_end(setup, capsys):
    # issue #12
    tmp, cfg, d = setup
    build_book(d / "0.xlsx", {"S": {}})
    build_book(d / "c" / "4.xlsx", {"S": {"A2": "二十"}})
    assert main(["-c", str(cfg), "-o", str(tmp / "a.csv"), str(d)]) == 1
    lines = capsys.readouterr().err.splitlines()
    assert lines[0] == "エラー一覧（2 件のファイル）:"
    assert lines[1:4] == [
        f"  - {d / '0.xlsx'}: name: 必須項目が空欄です",
        f"  - {d / 'c' / '4.xlsx'}: name: 必須項目が空欄です",
        f"  - {d / 'c' / '4.xlsx'}: age: integer に変換できません: '二十'",
    ]
    assert lines[-1] == "5 件中 2 件にエラーがありました。2 件は出力から除外しました"


@pytest.mark.parametrize("extra", [[], ["--check"], ["--on-error", "keep"], ["--on-error", "fail"]])
def test_error_report(setup, extra):
    tmp, cfg, d = setup
    build_book(d / "c" / "4.xlsx", {"S": {"A2": "二十"}})
    report = tmp / "errors.csv"
    assert main(["-c", str(cfg), "--error-report", str(report), *extra, str(d)]) == 1
    assert report.read_bytes().startswith(b"\xef\xbb\xbf")
    path = str(d / "c" / "4.xlsx")
    assert _report(report) == [
        ["file", "field", "reason"],
        [path, "name", "必須項目が空欄です"],
        [path, "age", "integer に変換できません: '二十'"],
    ]


def test_error_report_duplicates(dup_setup):
    tmp, cfg, d = dup_setup
    report = tmp / "errors.csv"
    for extra in ([], ["--on-error", "fail"]):
        assert main(["-c", str(cfg), "--error-report", str(report), *extra, str(d)]) == 1
        rows = _report(report)[1:]
        assert [(Path(r[0]).name, r[1]) for r in rows] == [("1.xlsx", ""), ("3.xlsx", "")]


def test_error_report_without_errors_overwrites(setup):
    tmp, cfg, d = setup
    report = tmp / "errors.csv"
    report.write_text("前回の内容", encoding="utf-8")
    assert main(["-c", str(cfg), "--error-report", str(report), str(d)]) == 0
    assert _report(report) == [["file", "field", "reason"]]


def test_error_report_encoding(setup):
    tmp, cfg, d = setup
    build_book(d / "0.xlsx", {"S": {}})
    report = tmp / "errors.csv"
    assert main(["-c", str(cfg), "--error-report", str(report), "--encoding", "cp932", "--check", str(d)]) == 1
    assert "必須項目が空欄です" in report.read_bytes().decode("cp932")


def test_error_report_unwritable_or_same_as_output(setup, capsys):
    tmp, cfg, d = setup
    bad = str(tmp / "no_dir" / "errors.csv")
    out = tmp / "a.csv"
    assert main(["-c", str(cfg), "-o", str(out), "--error-report", bad, str(d)]) == 2
    assert main(["-c", str(cfg), "--check", "--error-report", bad, str(d)]) == 2
    assert "出力ファイルに書き込めません" in capsys.readouterr().err
    with pytest.raises(SystemExit) as e:
        main(["-c", str(cfg), "-o", str(out), "--error-report", str(out), str(d)])
    assert e.value.code == 2


def test_include_hidden(setup):
    tmp, cfg, d = setup
    build_book(d / ".hidden" / "4.xlsx", {"S": {"A1": "隠し"}})
    out = tmp / "a.json"

    def names(*options):
        assert main(["-c", str(cfg), "-o", str(out), *options, str(d)]) == 0
        return {r["name"] for r in json.loads(out.read_text(encoding="utf-8"))}

    assert names() == {"鈴木", "山田", "佐藤"}
    assert names("--include-hidden") == {"鈴木", "山田", "佐藤", "隠し"}
