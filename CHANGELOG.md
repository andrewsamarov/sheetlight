# Changelog

## 0.1.4 — 2026-12-18

### Fixed

- Search skipped numeric and date columns: a price, a barcode stored as a number
  or a date typed as `10.11.2026` returned nothing. Search now covers every column
  type, accepts `2026-11-10`, `10.11.2026` and `10.11`, and ignores case for
  Cyrillic (Arrow's `ignore_case` folds ASCII only, so it is lowered manually).
- A column filter could only list distinct values; substring search across a whole
  column is now available in the filter panel («содержит», Enter).

### Added

- Rename a column header: double-click the header or use its context menu; the new
  name is written into the header cell on save and keeps the cell's style. The same
  menu copies the column name and sets sorting.

## 0.1.3 — 2026-12-14

### Fixed

- A workbook whose first sheet is a two-row title page ("Общая информация") stayed on
  that sheet after the full load; the app now switches to the sheet with the data.
- The window opened only after the first file had been read. On macOS that meant a
  frozen app whenever the system was waiting for folder permission. HTTP now starts
  first, the file loads in the background, and after 90 seconds the app says it is
  waiting for access instead of hanging.
- A file passed on the command line (double click, "open with") was ignored when it
  lived in Desktop, Documents or Downloads; only the silent reopen of the last file is
  skipped now.
- "Open with Sheetlight" and setting it as the default app failed with "cannot open
  files in the Office Open XML spreadsheet format": the bundle declared no document
  types, and the open request went to a delegate the Apple Event handler never saw.
  The bundle now declares xlsx/xlsm/xls/csv/tsv, and files arrive through
  `application:openFiles:` with a proper reply.

## 0.1.2 — 2026-12-13

### Fixed

- macOS no longer asks for access to Desktop, Documents or Downloads on launch: the app
  stops reopening a file from those folders by itself and no longer shows a file dialog
  at startup. It asks for a folder only when you open a file from it.

### Added

- Right-click a column header or a row number to insert or delete rows and columns.

### Changed

- CSV reading and writing moved to Arrow: a 190 MB, 1,000,000 × 30 file now loads in
  0.8 s instead of 28 s and saves in 1.3 s instead of 28 s. Excel formula injection
  protection still applies on export.

## 0.1.1 — 2026-12-13

### Added

- Formula engine with 42 functions: math (ROUNDUP, ROUNDDOWN, INT, MOD, POWER, SQRT,
  SIGN, PRODUCT, CEILING, FLOOR), text (LEN, LEFT, RIGHT, MID, TRIM, UPPER, LOWER,
  CONCAT, SUBSTITUTE, FIND, VALUE), conditional aggregates (COUNTIF, SUMIF, AVERAGEIF
  with `>`/`<`/`<>` and `*`/`?` criteria), VLOOKUP, IFERROR, ISBLANK, ISNUMBER, ISTEXT.
- DMG installer for macOS and Inno Setup installer for Windows, published to the
  release by CI on every tag.

### Fixed

- Formula references now use Excel coordinates. The first data row is row 2, so a
  formula saved from the app computes the same range when reopened in Excel.
- Rows shifted by rescued header rows are written back to the right place.
- Windows build hung forever on a Unicode encode error in the console; the self test
  now ends with `os._exit` and CI kills it after three minutes.
- `--version` reported `0.0.0-dev` because it asked for a distribution that no longer
  exists.

### Security

- Requests with a non-loopback `Host` are rejected, which closes DNS rebinding.
- JSON bodies capped at 64 MB; uploads written with 0600 permissions into a 0700
  directory; `nosniff` and a same-origin Content Security Policy on responses.
- CSV export neutralises values starting with `=`, `+`, `@` or a non-numeric `-`, so
  data from untrusted files cannot turn into formulas in Excel.
- Files that unpack past 4 GB or compress more than 200:1 are refused before parsing.

### Tooling

- `constraints.txt` pins the exact versions the release was built and tested with;
  CI installs against it.
- mypy runs in CI over `app/` and passes with `check_untyped_defs`.
- CI checks `app/web/app.js` with `node --check`.
- Python 3.12 is now the supported version; the CI matrix and metadata say so.
- Bandit, gitleaks and pip-audit are clean.

## 0.1.0 — 2026-12-11

First cut: preview-first opening of large xlsx/csv files, Arrow-backed filters and
sorting, in-place patching that keeps formatting, undo, find and replace, optional
Ask panel.