import os

# The folder this build is published to: a release tag such as "v0.2.0", or
# "dev" for the develop branch.  Set by .github/workflows/docs.yml.
docs_version = os.environ.get("DOCS_VERSION", "dev")

project = "xlharvest"
author = "unaguna"
version = release = docs_version
language = "ja"

extensions = ["myst_parser"]
exclude_patterns = ["_build", ".venv", "requirements.txt"]
myst_heading_anchors = 3

html_theme = "pydata_sphinx_theme"
html_title = "xlharvest"
html_show_copyright = False
html_show_sourcelink = False
# All pages are at the top level and listed in the header, so the left
# sidebar would be empty.
html_sidebars = {"**": []}
html_theme_options = {
    "switcher": {
        # Every version reads this one file, so old versions also list new ones.
        # It is written by docs/publish.py.
        "json_url": "https://unaguna.github.io/xlharvest/switcher.json",
        "version_match": docs_version,
    },
    # The file does not exist until the site has been published once.
    "check_switcher": False,
    "show_version_warning_banner": True,
    "navbar_start": ["navbar-logo", "version-switcher"],
    "header_links_before_dropdown": 4,
    "github_url": "https://github.com/unaguna/xlharvest",
}
