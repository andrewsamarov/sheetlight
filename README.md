# Sheetlight

[![CI](https://github.com/andrewsamarov/sheetlight/actions/workflows/ci.yml/badge.svg)](https://github.com/andrewsamarov/sheetlight/actions/workflows/ci.yml)
[![License: Apache-2.0](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](LICENSE)
[![Python 3.12+](https://img.shields.io/badge/python-3.12%2B-blue.svg)](pyproject.toml)
[![Platforms](https://img.shields.io/badge/platform-macOS%20%7C%20Windows-lightgrey.svg)](#install)

Sheetlight opens big xlsx and csv files, lets you filter and edit them, and saves the
result without touching the formatting. It runs on your machine, talks to 127.0.0.1
only, and has no accounts, no ads and no telemetry.

![Sheetlight](docs/screenshot.png)

[Русская версия](README.ru.md)

## Why it exists

My weekly report is a single file: 143,219 rows, 88 columns, about 80 MB. Numbers
refuses files that size. LibreOffice opens them and then thinks for a
second on every filter click. Excel would do the job, but I wanted something local and
quick that would not fight me over a single sum.

So the app is a local web UI on top of Arrow tables. Parsing is done by calamine,
filtering and sorting by Arrow's C++ kernels, and the window is a webview. Python only
glues the parts together.

## What it does

It opens xlsx, xlsm and csv, with sheets as tabs. For csv it guesses the separator and
handles a decimal comma, which most Russian exports use.

Filtering works by value with checkboxes and counts, or by numeric range. Sorting goes
from the filter panel or with a Shift-click on a header, and you can stack several
columns with priority marks.

Editing: type a value, paste a TSV block, fill down or right with ⌘D and ⌘R, insert and
delete rows or columns, find and replace across the sheet. Undo reverts one operation
at a time, including a replace that touched thousands of cells.

Row numbers and cell addresses follow Excel: the first data row under the header is
row 2, so a formula means the same thing in the app and after saving.

Saving patches the xlsx in place. The file is copied and only the cells you changed are
rewritten in the sheet XML, so styles, column widths, merged cells and charts survive.
Formulas are written with a cached value and `fullCalcOnLoad`, which keeps Excel from
showing zeros after reopening.

Formulas: SUM, AVERAGE, COUNT, COUNTA, MIN, MAX, ABS, PRODUCT, ROUND, ROUNDUP,
ROUNDDOWN, INT, MOD, POWER, SQRT, SIGN, CEILING, FLOOR, IF, IFERROR, AND, OR, NOT,
COUNTIF, SUMIF, AVERAGEIF, VLOOKUP, LEN, LEFT, RIGHT, MID, TRIM, UPPER, LOWER,
CONCAT, CONCATENATE, SUBSTITUTE, FIND, VALUE, ISBLANK, ISNUMBER, ISTEXT. Criteria in
COUNTIF and SUMIF accept numbers, text, `>`/`<`/`<>` and `*`/`?` wildcards. Cell
references and `'Sheet'!A1` work everywhere.

There is an optional Ask panel that sends a question to an OpenAI-compatible API and
shows the filter conditions it suggests. It stays hidden until you configure a key, and
it only ever sends the column schema, never the data.

## Numbers

Measured on an M3 Pro with a 143,219 × 88 export, 80 MB:

| What | Time |
|---|---|
| First rows on screen | 0.7 s |
| Full load | 3.7 s |
| Filter, warm | 5–6 ms |
| Sort, warm | 6 ms |
| Save with formatting kept | 4.2 s (7.3 s with number formats) |
| Memory after load | 375 MB |
| Memory after six different sorts | 391 MB |

For comparison, pandas with openpyxl reads the same file in 62 s and takes 874 MB.

## Install

Grab an installer from [Releases](https://github.com/andrewsamarov/sheetlight/releases):
`Sheetlight.dmg` for macOS, `Sheetlight-Setup.exe` for Windows. On macOS drag the app
to Applications. The builds are not signed with an Apple or Microsoft certificate yet,
so the first launch needs a detour:

- macOS: right click the app, choose Open, then Open again. If macOS says the app is
  damaged, run `xattr -dr com.apple.quarantine /Applications/Sheetlight.app`.
- Windows: SmartScreen shows "Windows protected your PC". Click "More info" and then
  "Run anyway".

From source, if you prefer:

Python 3.12 is required: the pinned dependencies (numpy 2.5, pandas 3.1) do not build
on older interpreters.

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install -e ".[desktop]" -c constraints.txt
```

Drop `[desktop]` if you only want the local server and a browser tab.

## Run

```bash
sheetlight report.xlsx        # or .csv; no argument opens an empty sheet
python3 -m app.launch report.xlsx
```

A demo file is included: `demo/demo.xlsx`, 200 rows with formulas and a money format.
Regenerate it with `python3 scripts/make_demo.py demo/demo.xlsx`.

Inside the window: ⌘O opens a file, ⌘S saves, ⇧⌘S saves a copy, ⌘H opens find and
replace, ⌘K opens the Ask panel, ⌘/ lists the shortcuts. On Windows the same keys use
Ctrl.

## Security

The server listens on 127.0.0.1 only and answers requests whose `Host` is a loopback
name, so a page on another site cannot reach the open spreadsheet through DNS
rebinding. JSON bodies are capped at 64 MB, uploads at 512 MB, uploaded files are
written with 0600 permissions into a 0700 directory. Responses carry `nosniff` and a
`Content-Security-Policy` that allows only same-origin scripts.

CSV export neutralises cells that start with `=`, `+`, `@` or a non-numeric `-`, so a
value from someone else's file cannot become a formula in your Excel. Opening a file
first checks how much it unpacks: more than 4 GB or a compression ratio above 200:1 is
refused as a zip bomb.

There is no telemetry. The only outbound request is the optional Ask panel, which
sends the column schema and your question to the API you configure. Data is never
evaluated as code; the single subprocess is the optional `hermes` CLI for that panel.

## macOS permissions

The first time you open a file inside Desktop, Documents or Downloads, macOS asks for
access to that folder. Allow it once: without that the app cannot read the file. It
never touches those folders on its own, so no dialog appears at launch.

## What it does not do

Inserting or deleting rows and columns makes the app rewrite the whole sheet on save,
because a patch cannot describe a row shift. Formatting, merged cells and charts can be
lost that way. The UI warns you before the edit and keeps a `.bak` file.

The Windows build is prepared in CI but I have not run it on real Windows myself. If you
do, expect the usual first-run issues: DPI scaling and file associations.

Very large replacements are capped. More than 20,000 cells asks for confirmation, more
than 100,000 is refused, since edits live in memory and in the undo stack.

## Build

PyInstaller does not cross-compile, so `.app` is built on macOS and `.exe` on Windows.
`.github/workflows/package.yml` does both on GitHub runners.

```bash
python -m pip install -e ".[desktop]" pyinstaller
python -m PyInstaller packaging/sheetlight.spec --noconfirm
```

Build in a clean virtualenv. Building from an Anaconda base pulls torch, scipy and
sklearn into the bundle, and the app grows from 210 MB to 1.3 GB.

Headless check of a build: `Sheetlight.app/Contents/MacOS/Sheetlight --selftest`
(`Sheetlight.exe --selftest` on Windows). It starts the server on a temporary file and
verifies `/api/meta` and `/api/rows`. Exit code 0 means the bundle works.

Tests: `python -m pytest`. End-to-end checks: `python scripts/verify.py --big file.xlsx`
and `python scripts/soak.py --file file.xlsx --ops 200`.

## License

Apache-2.0. Third-party licenses are listed in `NOTICE`.

How to build, test and send a patch: [CONTRIBUTING.md](CONTRIBUTING.md). Security
reports: [SECURITY.md](SECURITY.md).
