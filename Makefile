.PHONY: develop release test lint format docs bench clean

develop:
	maturin develop

release:
	maturin develop --release

test:
	pytest tests/ -ra

lint:
	ruff check .
	ruff format --check .
	cargo fmt --check
	cargo clippy --all-targets -- -D warnings

format:
	ruff check --fix .
	ruff format .
	cargo fmt

docs:
	mkdocs serve

bench:
	python benchmarks/benchmark.py

clean:
	rm -rf target site .pytest_cache .ruff_cache
