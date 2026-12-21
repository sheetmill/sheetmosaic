# Contributing

## Issues and bug reports

Bug reports are welcome. The most useful report includes a small workbook that shows the
problem, along with what Excel shows (a screenshot helps), what sheetmosaic shows, and your Excel
version and platform.

## Pull requests

Pull requests aren't being accepted. If you have a change in mind, please open an issue
describing it.

When pull requests open, these rules will apply:

- AI-assisted contributions must be disclosed in the pull request description.
- The contributor must understand every line of the change and be able to explain it when asked.
- Undisclosed or unexplained AI-generated pull requests may be closed without review.

## Setting up

Python 3.11 or later. Either route installs the package in editable mode with the development
and documentation tools:

```bash
uv sync --group docs
```

```bash
python -m venv .venv && source .venv/bin/activate
pip install -e ".[rich]" --group dev --group docs      # needs pip 25.1 or later
```

`uv.lock` pins the versions CI tests with, and `uv sync` installs exactly those versions.
pip and other tools ignore it and resolve the latest versions the dependency groups in
`pyproject.toml` allow, which is normally fine but is not what CI runs.

## Regenerating the bundled face

`src/sheetmosaic/fonts/` and `src/sheetmosaic/_bundled_font.py` hold Sheetmosaic Sans, the face the
HTML backend draws Calibri and the faces viewers lack in: Carlito 1.104 (SIL Open Font License 1.1)
renamed, converted to WOFF2 and cut into slices. They are written from Carlito's four TrueType
files as Google Fonts distributes them (`src/sheetmosaic/fonts/NOTICE` names the commit and each
file's SHA-256, which the tool checks); the TrueType files are never committed:

```bash
uv run --group fonts python tools/bundled_font.py DIR   # DIR holds Carlito-Regular.ttf and the rest
```

## Checks to run before proposing a change

All of these must pass. CI runs the same set on Python 3.11 to 3.14, plus a run without the
optional `rich` extra and a run against the newest release of openpyxl (which builds the test workbooks). Prefix each with `uv run`
on the uv route.

```bash
pytest -n auto --dist loadscope          # unit tests and the doc examples, on every core
ruff check .
ruff format --check .
mypy
sphinx-build -n -W docs docs/_build/html # the strict documentation build
```

The examples in `README.md` and `docs/*.md` run as doctests, so a change of behavior shows up
there too.

## Expected outputs

Where a behavior is Excel's layout (how far text spills, when a value shows `####`, what a merge
shows), the expected output is captured from Excel for Mac or for Windows by the scripts in
`capture/`, never written from memory; `CAPTURING.md` describes the methods. Captured files are never edited by
hand. A capture that changes any expected output is reviewed as a change of evidence.

## Commit messages

A commit made with the help of an AI tool ends with the trailer

```
Assisted-by: <tool>:<model ID>
```

as its last line, after a blank line, naming the tool and the exact model, for example
`Assisted-by: Claude Code:claude-opus-5-5`. One trailer per tool and model used.

## How this project's own commits are made

Most of the code is written with Claude Code, reviewed before each commit and tested against
expected values captured from real Excel. Every such commit carries the git trailer
`Assisted-by: Claude Code:<model ID>`, so the history records which model took part.
