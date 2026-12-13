# Security

## Supported versions

Only the latest release gets fixes. Right now that is `0.1.x`.

## Reporting a vulnerability

Open a private security advisory on GitHub: **Security → Advisories → Report a
vulnerability**. Please do not open a public issue first.

Include what you did, what happened, and the smallest file that reproduces it. If the
file contains real data, describe its structure instead of attaching it.

I answer on a best-effort basis, usually within a few days.

## What counts

- The local HTTP server: bypassing the loopback `Host` check, reading or writing files
  the app was not asked to touch, cross-origin access to an open document.
- Parsing: a file that crashes, hangs or exhausts memory in a way the size limits do
  not prevent.
- Saving: corrupting a workbook, losing data, writing formulas that compute something
  different from what the app displayed.
- CSV export: producing a file that runs code when opened in Excel.
- The formula engine: evaluating something outside the spreadsheet.

## What does not count

- Warnings from Gatekeeper or SmartScreen. The builds are not signed; that is known
  and documented in the README.
- Losing merged cells, charts or drawings after inserting or deleting rows or columns.
  A patch cannot express a row shift, so the sheet is rewritten; the app warns before
  the edit and keeps a `.bak`.
- Anything that requires physical access to an unlocked machine, or running a modified
  copy of the app.
