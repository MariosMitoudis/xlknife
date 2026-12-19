# Contributing

## Setup

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -e ".[dev]"
pre-commit install   # optional: runs ruff on every commit
```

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
