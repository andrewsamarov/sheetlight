## What changed

<!-- One or two sentences. If it changes behaviour, say what it was before. -->

## Why

<!-- The bug, the measurement, or the user problem behind it. -->

## Checks

- [ ] `python -m pytest`
- [ ] `python -m ruff check app tests scripts`
- [ ] `python -m mypy app`
- [ ] test added for the data path, if the change touches parsing, filtering or saving
- [ ] `CHANGELOG.md` updated, if the change is user-visible
- [ ] numbers in `README.md` still true, if the change affects speed
