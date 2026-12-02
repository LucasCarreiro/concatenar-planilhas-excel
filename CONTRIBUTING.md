# Contributing

Thanks for your interest in improving excel-merge! Bug reports, ideas and pull
requests are all welcome.

## Reporting a bug

Open an [issue](https://github.com/LucasCarreiro/excel-merge/issues) with:

- the command you ran and the full output,
- your operating system, Python version (`python --version`) and excel-merge
  version (`excel-merge --version`),
- if possible, a small spreadsheet that reproduces the problem. Please remove
  any personal or confidential data first.

## Development setup

```bash
git clone https://github.com/LucasCarreiro/excel-merge.git
cd excel-merge
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -e ".[dev]"
pre-commit install
```

## Checks

Every pull request runs these in CI; run them locally before pushing:

```bash
ruff check .          # lint
ruff format .         # format
mypy                  # type check (strict)
pytest --cov          # tests, coverage must stay at or above 90%
```

## Pull requests

1. Create a branch from `main`.
2. Keep each pull request focused on one change.
3. Add or update tests for any behaviour you change.
4. Add a line to the `[Unreleased]` section of [CHANGELOG.md](CHANGELOG.md).
5. Write commit messages in the imperative mood ("Add CSV output", not "Added CSV output").

## Releasing

1. Move the `[Unreleased]` entries in `CHANGELOG.md` under a new version heading.
2. Update `__version__` in `src/excel_merge/__init__.py`.
3. Tag the commit (`git tag v1.2.0 && git push --tags`) and create a GitHub release.
