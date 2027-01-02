"""examples/ の原本と、collected/ のサンプル回答用紙を作り直すスクリプト。

    python examples/make_samples.py
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

HERE = Path(__file__).resolve().parent

RESPONDENTS = [
    {
        "path": "営業部/12345_山田太郎.xlsx",
        "name": "山田 太郎",
        "dept": "営業部(S01)",
        "age": 34,
        "email": "yamada@example.com",
        "joined": dt.datetime(2015, 4, 1),
        "agree": "はい",
        "interests": ["データ分析", None, "プレゼン", None, None],
        "comment": "研修の機会を増やしてほしいです。",
        "location": "東京",
        "available": "2026/12/24",
    },
    {
        "path": "開発部/23456_佐藤花子.xlsx",
        "name": "佐藤 花子",
        "dept": "開発部(D02)",
        "age": "29",
        "email": "sato@example.com",
        "joined": "2020年10月1日",
        "agree": "○",
        "interests": ["プログラミング", "データ分析", None, None, "英語"],
        "comment": None,
        "location": "大阪",
        "available": "20270105",
    },
    {
        "path": "開発部/34567_鈴木一郎.xlsx",
        "name": "  鈴木 一郎  ",
        "dept": "開発部(D02)",
        "age": 41,
        "email": None,
        "joined": dt.datetime(2008, 4, 1),
        "agree": "×",
        "interests": [None, None, None, None, None],
        "comment": "特になし",
        "location": "福岡",
        "available": None,
    },
]


BLANK = {
    "name": None,
    "dept": None,
    "age": None,
    "email": None,
    "joined": None,
    "agree": None,
    "interests": [None] * 5,
    "comment": None,
    "location": None,
    "available": None,
}


def make_form(r: dict) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "回答用紙"
    ws["A1"] = "社員アンケート 回答用紙"
    ws.merge_cells("A1:F1")

    ws["B3"] = "氏名"
    ws["C3"] = r["name"]
    ws.merge_cells("C3:E3")
    ws["B4"] = "所属"
    ws["C4"] = r["dept"]
    ws["B5"] = "年齢"
    ws["C5"] = r["age"]
    ws["B6"] = "メールアドレス"
    ws.merge_cells("B6:C6")
    ws["D6"] = r["email"]
    ws["B8"] = "入社日"
    ws["C8"] = r["joined"]
    if isinstance(r["joined"], dt.datetime):
        ws["C8"].number_format = "yyyy/mm/dd"

    ws["B10"] = "個人情報の取り扱いに同意しますか"
    ws["E10"] = r["agree"]

    ws["B12"] = "Q5 興味のある分野（複数選択可）"
    for i, v in enumerate(r["interests"]):
        ws.cell(row=13 + i, column=3, value=v)

    ws["B19"] = "自由記述"
    ws["B20"] = r["comment"]
    ws.merge_cells("B20:F24")
    wb.defined_names["回答_自由記述"] = DefinedName("回答_自由記述", attr_text="'回答用紙'!$B$20")

    extra = wb.create_sheet("別紙")
    extra["A1"] = "希望勤務地"
    extra["B1"] = r["location"]
    extra["A2"] = "面談可能日"
    extra["B2"] = r["available"]

    wb.active = 0
    return wb


def main() -> None:
    make_form(BLANK).save(HERE / "原本.xlsx")
    print("原本.xlsx")
    for r in RESPONDENTS:
        path = HERE / "collected" / r["path"]
        path.parent.mkdir(parents=True, exist_ok=True)
        make_form(r).save(path)
        print(path.relative_to(HERE))


if __name__ == "__main__":
    main()
