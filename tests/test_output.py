import datetime as dt
import json

from xlharvest.output import to_csv, to_json

COLUMNS = ["_file", "s", "n", "b", "d", "t", "l", "x"]
RECORDS = [
    {"_file": "a.xlsx", "s": "山田, \"太郎\"\n2行目", "n": 1.5, "b": False,
     "d": dt.date(2026, 4, 1), "t": dt.datetime(2026, 4, 1, 9, 30), "l": [1, True, dt.date(2026, 4, 2)],
     "x": None},
    {"_file": "b.xlsx", "s": "", "n": 3, "b": True, "d": None, "t": None, "l": [], "x": None},
]


def test_json():
    data = json.loads(to_json(RECORDS, COLUMNS))
    assert data[0] == {
        "_file": "a.xlsx", "s": "山田, \"太郎\"\n2行目", "n": 1.5, "b": False,
        "d": "2026-04-01", "t": "2026-04-01T09:30:00", "l": [1, True, "2026-04-02"], "x": None,
    }
    assert data[1]["b"] is True and data[1]["d"] is None and data[1]["l"] == []
    assert list(data[0]) == COLUMNS


def test_json_empty():
    assert json.loads(to_json([], COLUMNS)) == []


def test_csv():
    text = to_csv(RECORDS, COLUMNS, " | ")
    assert text.startswith("_file,s,n,b,d,t,l,x\r\n")
    # 改行やカンマ、ダブルクォートを含む値はクォートされる
    assert '"山田, ""太郎""\n2行目"' in text
    assert text.endswith(
        ",1.5,false,2026-04-01,2026-04-01T09:30:00,1 | true | 2026-04-02,\r\n"
        "b.xlsx,,3,true,,,,\r\n"
    )


def test_csv_empty():
    assert to_csv([], COLUMNS, "; ") == "_file,s,n,b,d,t,l,x\r\n"


def test_list_with_blanks():
    records = [{"s": [5, None, 3]}]
    assert to_csv(records, ["s"], "; ") == "s\r\n5; ; 3\r\n"
    assert json.loads(to_json(records, ["s"])) == [{"s": [5, None, 3]}]
