# Contributing

## Local setup

```bash
uv sync --extra dev
```

## Checks before opening a pull request

```bash
uv run ruff check .
uv run ruff format --check .
uv run mypy src/sheetlens
uv run pytest
uv build
```

## Guidelines

- Keep the deterministic core free of web frameworks, databases, queues, and LLM provider SDKs (`tests/test_import_boundaries.py` enforces this).
- Use only synthetic, fictional workbooks in demos and tests; never commit real customer or business data.
- LLM tests must use local fake/scripted clients with no network access or API keys.
- Update tests and both `README.md` and `README.zh-CN.md` when changing public behavior.
