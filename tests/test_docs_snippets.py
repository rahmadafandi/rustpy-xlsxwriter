"""Run the ```python blocks of README.md and the docs pages, cumulatively per
page, so a broken example fails the suite."""

import re
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
PAGES = ["README.md", *sorted(str(p.relative_to(ROOT)) for p in (ROOT / "docs").rglob("*.md"))]
BLOCK = re.compile(r"^( *)```python\n(.*?)^\1```", re.S | re.M)
# Blocks that need a file the repo does not ship.
NEEDS_FILES = ("logo.png", "vbaProject.bin")


def _blocks(page):
    for indent, body in BLOCK.findall((ROOT / page).read_text()):
        code = "\n".join(line[len(indent) :] for line in body.splitlines())
        if "--8<--" not in code and not any(name in code for name in NEEDS_FILES):
            yield code


@pytest.mark.filterwarnings("ignore::UserWarning")  # pages that demonstrate a warning
@pytest.mark.parametrize("page", [p for p in PAGES if any(_blocks(p))])
def test_page_snippets_run(page, tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    ns = {"__name__": "__docs__"}
    for i, code in enumerate(_blocks(page)):
        exec(compile(code, f"{page} block {i}", "exec"), ns)
