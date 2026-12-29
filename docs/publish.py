"""Add one built version of the documentation to a checkout of gh-pages.

    python docs/publish.py BUILT_HTML VERSION SITE

VERSION is a release tag ("v0.2.0") or "dev".  Only that version's folder is
replaced; the other versions stay as they were built.  The newest release is
also copied to "stable", and switcher.json (the version menu) and index.html
(a redirect) are rewritten from the folders in SITE.
"""

import json
import re
import shutil
import sys
from pathlib import Path

BASE_URL = "https://unaguna.github.io/xlharvest"
TAG = re.compile(r"v(\d+)\.(\d+)\.(\d+)(?:-([0-9A-Za-z.-]+))?")


def sort_key(tag):
    """Semantic version order: v0.2.0-rc.2 < v0.2.0-rc.10 < v0.2.0."""
    *numbers, pre = TAG.fullmatch(tag).groups()
    identifiers = [
        (0, int(part), "") if part.isdigit() else (1, 0, part)
        for part in (pre or "").split(".")
    ]
    return [int(n) for n in numbers], pre is None, identifiers


def is_prerelease(tag):
    return TAG.fullmatch(tag)[4] is not None


def replace_dir(source, target):
    if target.exists():
        shutil.rmtree(target)
    shutil.copytree(source, target, ignore=shutil.ignore_patterns(".doctrees", ".buildinfo"))


def publish(built, version, site):
    if version != "dev" and not TAG.fullmatch(version):
        sys.exit(f"publish.py: not a version: {version}")
    replace_dir(built, site / version)

    tags = [p.name for p in site.iterdir() if p.is_dir() and TAG.fullmatch(p.name)]
    tags.sort(key=sort_key, reverse=True)
    stable = next((t for t in tags if not is_prerelease(t)), None)
    if stable == version:
        replace_dir(built, site / "stable")

    menu = []
    if (site / "dev").is_dir():
        menu.append({"name": "開発版", "version": "dev", "url": f"{BASE_URL}/dev/"})
    for tag in tags:
        if tag == stable:
            menu.append(
                {
                    "name": f"{tag}（最新）",
                    "version": tag,
                    "url": f"{BASE_URL}/stable/",
                    "preferred": True,
                }
            )
        else:
            menu.append({"version": tag, "url": f"{BASE_URL}/{tag}/"})
    (site / "switcher.json").write_text(
        json.dumps(menu, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )

    home = "stable" if stable else "dev" if (site / "dev").is_dir() else version
    (site / "index.html").write_text(
        "<!DOCTYPE html>\n"
        '<html lang="ja">\n'
        '<meta charset="utf-8">\n'
        "<title>xlharvest</title>\n"
        f'<meta http-equiv="refresh" content="0; url={home}/">\n'
        f'<a href="{home}/">xlharvest のドキュメント</a>\n'
        "</html>\n",
        encoding="utf-8",
    )
    # Without this, GitHub Pages drops folders starting with "_" (_static).
    (site / ".nojekyll").touch()


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    publish(Path(sys.argv[1]), sys.argv[2], Path(sys.argv[3]))
