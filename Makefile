.PHONY: develop develop-release test lint format docs bench bench-save bench-compare bench-xlsxwriter clean

develop:
	maturin develop

develop-release:
	maturin develop --release

test:
	pytest tests/ -ra

lint:
	ruff check .
	ruff format --check .
	mypy --strict rustpy_xlsxwriter tests/typecheck/usage.py
	cargo fmt --check
	cargo clippy --all-targets -- -D warnings

format:
	ruff check --fix .
	ruff format .
	cargo fmt

docs:
	mkdocs serve

bench:
	pytest benchmarks/

bench-save:
	pytest benchmarks/ --benchmark-autosave --benchmark-min-rounds=10

bench-compare:
	pytest benchmarks/ --benchmark-compare --benchmark-compare-fail=median:10% --benchmark-min-rounds=10

bench-xlsxwriter:
	python benchmarks/benchmark.py

clean:
	rm -rf target site dist prof cov.profdata lcov.info examples/output .pytest_cache .ruff_cache .mypy_cache
