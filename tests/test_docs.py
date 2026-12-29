"""ドキュメントに載せた設定例が、設定ファイルとして正しいこと。"""

import re
from pathlib import Path

import pytest
import yaml

from xlharvest.config import load_config

ROOT = Path(__file__).resolve().parent.parent
PAGES = [ROOT / "README.md", *sorted((ROOT / "docs").glob("*.md"))]


def examples():
    for page in PAGES:
        text = page.read_text(encoding="utf-8")
        for m in re.finditer(r"^```yaml\n(.*?)^```", text, re.M | re.S):
            line = text.count("\n", 0, m.start()) + 1
            yield pytest.param(m[1], id=f"{page.name}:{line}")


@pytest.mark.parametrize("source", list(examples()))
def test_yaml_example_is_valid(source, tmp_path):
    data = yaml.safe_load(source)
    if isinstance(data, list):  # fields の一部だけの例
        data = {"fields": data}
    data = {"version": 1, "sheet": "回答用紙", "fields": [{"name": "employee_id", "file": "stem"}], **data}
    path = tmp_path / "form.yaml"
    path.write_text(yaml.safe_dump(data, allow_unicode=True), encoding="utf-8")
    load_config(path)
