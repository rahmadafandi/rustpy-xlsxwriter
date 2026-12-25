# Contributing to RustPy-XlsxWriter

Thanks for your interest in contributing. Bug reports, fixes, docs and examples
are all welcome.

## Setup

You need Python 3.10+ and a Rust toolchain at least as new as the
`rust-version` in `Cargo.toml`.

```bash
git clone https://github.com/rahmadafandi/rustpy-xlsxwriter.git
cd rustpy-xlsxwriter
python -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"   # builds the extension, plus test, lint (ruff, mypy) and docs tools
```

After changing Rust code, rebuild the extension with `make develop` (debug,
fast to compile) or `make develop-release` (optimised, needed for timing
anything).

## Everyday commands

| Command | What it runs |
|---|---|
| `make test` | `pytest tests/` |
| `make lint` | `ruff check`, `ruff format --check`, `mypy --strict` on the package and `tests/typecheck/usage.py`, `cargo fmt --check`, `cargo clippy -D warnings` |
| `make format` | ruff and rustfmt, fixing what they can |
| `make docs` | `mkdocs serve`, the docs site on `localhost:8000` |
| `make bench` | the regression benchmarks in `benchmarks/test_benchmark.py` |
| `make bench-save` / `make bench-compare` | save a baseline, then compare against it; fails on a 10% slower median |
| `make bench-xlsxwriter` | `benchmarks/benchmark.py`, the rustpy vs xlsxwriter numbers in the README |

CI runs `make test` (on Linux, Windows and free-threaded 3.15t), everything
in `make lint`, and every script in `examples/` on each pull request, and
builds the docs with `mkdocs build --strict`, so run them before you push. The tests in
`test_formula_recalc.py` need LibreOffice (`soffice`); CI installs it, locally
they are skipped without it.

## Layout

```
src/                    Rust extension (PyO3 + rust_xlsxwriter)
  lib.rs                module entry point: the Python-visible functions
  worksheet.rs          the write path for one sheet, Excel side (records)
  dataframe.rs          the per-column DataFrame path
  arrow_*.rs            DataFrames through the Arrow C Data Interface
  csv_writer.rs         CSV and TSV
  value_cascade.rs      per-value type detection for records
  excel_write.rs        typed cell writers and headers
  format.rs             cell formats
  datetime.rs, errors.rs, workbook_io.rs, ...  shared helpers by concern
  <option>.rs           one file per sheet option: charts.rs, table.rs, ...
rustpy_xlsxwriter/      Python package
  __init__.py           FastExcel builder and the public API
  rustpy_xlsxwriter.pyi type stubs for the extension
tests/                  pytest suite, one file per feature
benchmarks/             regression benchmarks and the README comparison
examples/               runnable scripts, see examples/README.md
docs/                   mkdocs site
```

## Guidelines

**Rust**
- Propagate errors with `.map_err(xlsx_err)?`; never drop a `Result` with `let _ =`.
- Check `PyBool` before `PyInt`, because a Python `bool` is an `int`.
- Count string length with `chars().count()`, not `len()`.

**Python**
- `ruff` decides the formatting.
- Update `rustpy_xlsxwriter.pyi` and the docstrings in `__init__.py` when the
  API changes; the API reference page is generated from them.

**Tests**
- Read the written file back with `openpyxl` and assert on cell values and
  formats, not just that a file exists.
- Use the `tmp_path` fixture for output files.

## Issues and pull requests

- Open a [bug report](https://github.com/rahmadafandi/rustpy-xlsxwriter/issues/new?template=bug_report.yml)
  with your Python version, OS and a minimal reproduction, or a
  [feature request](https://github.com/rahmadafandi/rustpy-xlsxwriter/issues/new?template=feature_request.yml)
  describing the use case.
- For a pull request, branch from `master`, add tests for the change, and
  describe what it does and why in the PR body.

## Releasing (maintainers)

1. Bump `version` in `Cargo.toml` (the package version is read from it) and
   run `cargo check` so `Cargo.lock` follows.
2. Merge a "Release x.y.z" pull request.
3. Tag the merge commit `x.y.z` and push the tag. CI builds every wheel and
   publishes to PyPI once all of them pass, then creates the GitHub release
   with notes generated from the merged pull requests, grouped by label
   (`.github/release.yml`). Give each pull request one label before merging:
   `feature`, `fix`, `performance` or `documentation`; an unlabelled one is
   listed under Maintenance.
4. If the release run partly fails, use **Re-run failed jobs**, never
   **Re-run all jobs**. Re-running only the failed jobs keeps the wheels
   already built, so a retried publish skips the files PyPI already has. A
   rebuilt wheel is not byte-identical, and PyPI rejects a different file
   under a name it has already published.
