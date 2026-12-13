# Contributing

Thanks for looking. Sheetlight is a small local tool: the point is speed on large
spreadsheets and keeping the file intact, so changes are judged by those two things.

## Ground rules

- Local first. No telemetry, no accounts, no network calls except the optional Ask panel.
- A change to the data path (parsing, filtering, saving) needs a test. A change to
  `app/xlsx_patch.py` needs a roundtrip test that reopens the saved file.
- Numbers in the README are measured, not estimated. If your change affects speed,
  re-run `scripts/bench.py` and update them.

## Setup

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install -e ".[dev]" -c constraints.txt
python -m pytest
```

`constraints.txt` pins the versions the release was built with. Install against it so
your local results match CI.

## Checks before a pull request

```bash
python -m ruff check app tests scripts
python -m mypy app
python -m pytest
node --check app/web/app.js
```

The same four run in CI on macOS and Windows.

For end-to-end behaviour there are three scripts:

```bash
python scripts/verify.py --big file.xlsx      # 31 HTTP checks against a real server
python scripts/soak.py --file file.xlsx --ops 200
python scripts/bench.py --file file.xlsx
```

## Where things live

- `app/store.py` — document model: loading, patches, undo, formula evaluation, saving.
- `app/query.py` — filters, sorting, visible columns, Arrow kernels.
- `app/formulas.py` — lexer, parser and the function table.
- `app/xlsx_patch.py` — in-place sheet XML rewriting that keeps formatting.
- `app/server.py` — the local HTTP API and the request handlers.
- `app/web/` — the UI: plain JS, no framework, no build step.
- `packaging/` — PyInstaller spec, DMG script, Inno Setup script.

## Style

- Line length 110, enforced by ruff; the rule set lives in `pyproject.toml`.
- Type hints where they help; `mypy` must stay green.
- Russian strings in the UI are fine, code and comments are better in English.

## Pull requests

One topic per PR, with a test and, for user-visible changes, a line in `CHANGELOG.md`.
If the PR changes behaviour on purpose, say what the old behaviour was and why it was
wrong.
