# Contributing

## Setup

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -e ".[dev]"
pre-commit install   # optional: runs ruff on every commit
```

## Adding a tool

A tool is three small pieces. Copy an existing one (`split` is the shortest) and rename.

1. **Logic**: `src/xlknife/core/<tool>.py`, with no Qt imports. One entry function that takes
   paths, a frozen `<Tool>Options` dataclass and a `progress` callback, and returns a result
   with `summary_lines()` and `outputs`. Raise `XlknifeError` for anything the user can fix.
   Read files with `io.read_table` / `io.iter_rows` and write cells with `excel.write_cell`
   so values are never altered, and call `io.check_output` so an input is never overwritten.
2. **Tests**: `tests/test_<tool>.py` against the entry function. Real files from other
   software go in `tests/fixtures/<source>/` with a README and, where possible, the script
   that made them.
3. **Page**: `src/xlknife/ui/pages/<tool>_page.py`, a `ToolPage` subclass with `title`,
   `subtitle`, `run_label`, `build_form()` (add `Card`s to `self.body`) and `make_job()`
   (validate the form, return `lambda progress: <entry function>(..., progress)`).
   Append the class to `PAGES` in `src/xlknife/ui/pages/__init__.py`.

The sidebar entry, `Ctrl+N` shortcut, background thread, progress bar, Cancel button, error
display and "Open result" buttons all come for free. Cancel works by raising from the
`progress` callback, so call it regularly in long loops, and don't swallow `XlknifeError`
in a per-file `except`. `tests/test_ui.py` checks every registered page.

## Workflow

1. Branch from `main`: `feat/<short-name>`, `fix/<short-name>`, `docs/...`, `chore/...`.
2. Keep logic in `src/xlknife/core` (no Qt imports there) and add tests in `tests/`.
3. Add a line under `## [Unreleased]` in `CHANGELOG.md` for any user-visible change.
4. Make sure `pytest`, `ruff check .`, `ruff format --check .` and `mypy` pass. CI runs the
   same checks on Windows, macOS and Linux.
5. Open a pull request.

### Commit messages

[Conventional Commits](https://www.conventionalcommits.org/):

```
feat(match): add token-set scorer
fix(merge): keep leading zeros when cleaning is off
docs: add screenshots to README
```

## Releasing

Versions follow [SemVer](https://semver.org/): breaking changes bump MAJOR (MINOR while
below 1.0), features bump MINOR, fixes bump PATCH.

1. Set `__version__` in `src/xlknife/__init__.py` (the single source of truth; the package
   metadata reads it).
2. Rename `## [Unreleased]` in `CHANGELOG.md` to `## [x.y.z] - YYYY-MM-DD`, add a fresh
   empty `Unreleased` section and update the compare links at the bottom.
3. Commit as `chore(release): vX.Y.Z`, then tag: `git tag -a vX.Y.Z -m "vX.Y.Z"`.
4. Push the tag. The release workflow builds the wheel and attaches it to a GitHub release.
