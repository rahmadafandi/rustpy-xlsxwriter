"""Run the ```python blocks of README.md and the docs pages, cumulatively per
page, so a broken example fails the suite."""

import re
import warnings
from pathlib import Path

import pytest
from test_notes_images import _png

ROOT = Path(__file__).resolve().parent.parent
PAGES = ["README.md", *sorted(str(p.relative_to(ROOT)) for p in (ROOT / "docs").rglob("*.md"))]
BLOCK = re.compile(r"^( *)```python\n(.*?)^\1```", re.S | re.M)
# Blocks that need a file the repo does not ship.
NEEDS_FILES = ("vbaProject.bin",)
# Pages that demonstrate a UserWarning; a warning anywhere else fails.
WARNS = {"docs/guide/csv.md", "docs/guide/data-integrity.md"}


def _blocks(page):
    for indent, body in BLOCK.findall((ROOT / page).read_text(encoding="utf-8")):
        code = "\n".join(line[len(indent) :] for line in body.splitlines())
        if "--8<--" not in code and not any(name in code for name in NEEDS_FILES):
            yield code


@pytest.mark.parametrize("page", [p for p in PAGES if any(_blocks(p))])
def test_page_snippets_run(page, tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    (tmp_path / "logo.png").write_bytes(_png())
    ns = {"__name__": "__docs__"}
    with warnings.catch_warnings():
        warnings.simplefilter("ignore" if Path(page).as_posix() in WARNS else "error", UserWarning)
        for i, code in enumerate(_blocks(page)):
            exec(compile(code, f"{page} block {i}", "exec"), ns)


def test_the_warning_pages_still_warn(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    for page in sorted(WARNS):
        ns = {"__name__": "__docs__"}
        with pytest.warns(UserWarning):
            for code in _blocks(page):
                exec(compile(code, page, "exec"), ns)
