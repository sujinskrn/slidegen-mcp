# Contributing to slidegen-mcp

Thank you for your interest in contributing!

## Development Setup

```bash
git clone https://github.com/sujinskrn/slidegen-mcp.git
cd slidegen-mcp
uv sync --extra dev
```

## Running Checks

Before opening a pull request, please make sure linting, formatting, and tests pass:

```bash
uv run ruff check .
uv run ruff format --check .
uv run pytest -v
```

To auto-format your changes:

```bash
uv run ruff format .
```

## Pull Request Guidelines

- Keep changes focused and well-scoped.
- Add or update tests under `tests/` for new features or bug fixes.
- Ensure pure-OOXML compatibility across macOS, Windows, and Linux (no required Office dependency).
- Update `README.md` if you add or change tools, configuration, or environment variables.
