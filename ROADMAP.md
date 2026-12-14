# Roadmap

## How releases work

A release is a batch, not a commit. Work lands in `main` continuously; a version is
tagged when it carries something worth reinstalling: a blocking fix or a few related
features. Installers are built only on tags, CI runs on every push.

- Patch releases (`0.1.x`) — fixes that change behaviour people already rely on.
- Minor releases (`0.2.0`) — a handful of related features.
- Every release gets a short note in `CHANGELOG.md`, written the same day.

## 0.2.0 — planned

- **Search and replace across the whole workbook**, not only the active sheet. Today a
  replace touches one sheet; a report with several sheets makes that obvious.
- **Keyboard-first row and column operations.** The context menu landed in 0.1.2; the
  same actions need shortcuts (insert and delete rows and columns without the mouse).
- **Version in the interface.** `--version` works, Finder lies on old builds, so put the
  version in the menu where a person can see it.
- **Keep filters and sorting between sessions.** Column widths and number formats are
  remembered already, filters are not.
- **Faster xlsx saving.** A million rows take 14 seconds, most of it zlib compression.
  A lower compression level would cut that to roughly a third at the cost of a larger
  file; worth making configurable rather than fixed.

## Later, if anyone asks

- Reading `.ods` and `.numbers`.
- Charts: keep, edit, create.
- A proper diff between two versions of the same workbook.
- Russian and English UI switch (the interface is Russian only today).

## Not planned

- Cloud sync, accounts, telemetry. The tool is local by design.
- Being a BI tool: pivots, dashboards, scheduled refreshes belong elsewhere.
- Editing files in place over a network share without downloading them first.
