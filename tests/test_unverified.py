"""Every "unverified" label outside the design document is listed, so that none drifts.

A rule a committed capture pins is cited by its suite, not called unverified; a rule no capture
covers keeps the label. A new label needs an entry below, and a removed one fails until its entry
goes, so each change of the kind is deliberate. Entries are keyed by file and the line's text,
stripped, not by line number. ``ARCHITECTURE.md`` and ``CHANGELOG.md`` are left out: the first
marks unverified rules where it states them, the second records history.
"""

import re
import subprocess
from collections import Counter
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
WORD = re.compile("unverified|provisional", re.IGNORECASE)
LEFT_OUT = {"ARCHITECTURE.md", "CHANGELOG.md", "tests/test_unverified.py"}
DATA = (".tsv", ".tsv.gz", ".xlsx")

LABELS: dict[str, tuple[str, ...]] = {
    "docs/usage.md": (
        "Excel draws the glyphs in that face is unverified, with no capture in this repository "
        "yet). One",
    ),
    "src/sheetmosaic/_notices.py": (
        "97; that Excel draws the glyphs in that face is unverified). A substituted notice is for",
    ),
    "src/sheetmosaic/_fit.py": (
        "# metrics from the faces' hhea tables as macOS ships them (unverified on Windows' "
        "browsers, which",
    ),
    "src/sheetmosaic/_conditional_model.py": (
        "either end scaled with the size: both unverified (no capture in this repository yet).",
        "vertical alignment (``justify`` and ``distributed`` as ``top``, unverified: no capture "
        "in this",
    ),
    "capture/cf_rules.py": (
        "unverified (no capture in this repository yet of a file Excel saved with them).",
    ),
    "tests/test_recalc.py": (
        "# cell unverified, no capture yet). D1's cached error is the computed one and",
    ),
    "tests/test_windows_captures.py": (
        'SMALL_PPEM = "xlformat\'s Windows widths below 11 ppem (8 pt) are unverified"',
    ),
    "capture/extensions.py": (
        "are matched ignoring case until captured (unverified), and ``_detect._URIS_ANY_CASE`` "
        "follows",
        "timelines need pivot or table caches; their URIs stay unverified.",
    ),
    "capture/package_more.py": (
        '"Numbers no column, row or font can have", unverified; this suite asks them in the same '
        "way.",
    ),
    "README.md": ("Rows at font sizes above 72 points are unverified.",),
    "docs/html.md": ("comes from Excel's print layout and is unverified on screen.",),
    "tests/test_suite_diagonals.py": (
        "quarter of it; provisional until the capture's spread is known. "
        "The thickness is the darkness",
    ),
    "tests/test_suite_gradients.py": (
        '"""Levels of 255 a sample may differ by in any channel, '
        "provisional until the capture's spread",
    ),
    "src/sheetmosaic/_census.py": ("unverified, so any side counts.",),
    "src/sheetmosaic/_pass_notes.py": (
        "note look (unverified, no capture in this repository yet); a line Excel is told not to "
        "draw",
    ),
    "src/sheetmosaic/_timeline_draw.py": (
        "Its months are named as ``settings`` abbreviate them (outside en-US unverified: no "
        "capture in",
    ),
    "src/sheetmosaic/_read_controls.py": (
        "(unverified: no capture in this repository yet).",
        "A wider range's other columns are not items (unverified: no capture in this repository",
        "A number as General shows a whole one (unverified: no capture in this repository yet).",
    ),
    "src/sheetmosaic/_pass_pictures.py": (
        "# (unverified: no capture in this repository yet).",
        "unverified (no capture in this repository yet).",
    ),
    "src/sheetmosaic/_detect.py": (
        "# are matched ignoring case (unverified), so that none is missed: the suite extensions "
        "settles",
        "# two disagree is unverified (no capture in this repository yet).",
    ),
    "src/sheetmosaic/_excel.py": (
        "in whole pixels at 8, 9 and 11 pt); rich text by :func:`_upright_height` (unverified).",
        "# and 90 degrees; an empty stacked cell counts, unverified)",
        "if spans:  # rich text fits the lines drawn (unverified: no capture of its fit)",
        "# three rows leave them 15 pt; its superscript and subscript likewise, unverified).",
        "else:  # bottom; justify as bottom (unverified); a box taller than the row (captured)",
        "# An accounting underline runs under the text's width, turned with it (unverified).",
        "also leaves out other cells' runs (unverified).",
    ),
    "src/sheetmosaic/_layout.py": (
        "Normal font's (unverified, no capture in this repository yet).",
    ),
    "src/sheetmosaic/_read.py": (
        "(unverified, no capture in this repository yet: Excel writes every run of a note it",
        "``windows/font_faces``, ``windows/font_aptos``; Excel's own test is unverified, as the",
        "# draws in is unverified: no capture in this repository yet).",
    ),
    "src/sheetmosaic/_rows.py": (
        "20 px and 15.7 pt, 20.93 px, is 21; 32 pt is 42 px). The exact ``c`` is unverified, "
        "bounded by",
        "(reported ``font.no_metrics``; unverified). A size past xlformat's Windows rows, which",
        "pixels, its line inset the bottom offset, as at every tabled size (unverified above 72",
        "group ``fonts``: single and double rows of 23 px; other sizes unverified).",
        '5.5 points): Calibri 11\'s 3 (unverified)."""',
        "drawn size's ascent (unverified). A subscript's line grows by ``g = l + B(d) - B(s)`` on",
        "the raise plus the drawn size's ascent (unverified).",
        "if font.size > _LARGEST:  # 72's scaled with the size (unverified; 409 caps at "
        "TALLEST_ROW)",
        "measures it as Calibri. Past 72 points, 72's height scaled with the size (unverified), at",
    ),
    "src/sheetmosaic/_style/font.py": ("taken alike (unverified).",),
    "src/sheetmosaic/_text_styles.py": (
        "(reported ``font.no_metrics``; unverified).",
        '(unverified). Under upright text it spans the cell less its font\'s insets (§3.6)."""',
        "# drawn size, 1 point thick (unverified).",
        "40; other faces unverified).",
    ),
    "src/sheetmosaic/backends/html/_notes.py": (
        "spans in their fonts, wrapped by the browser inside Excel's default inset (unverified, "
        "no capture",
        'unverified, no capture in this repository measures it)."""',
    ),
    "src/sheetmosaic/backends/html/_headings.py": (
        "# segment's (unverified).",
        "# digit. At other sizes the digit term scales with the size (unverified).",
    ),
    "src/sheetmosaic/backends/html/_text.py": (
        "gap apart (unverified past zoom 100). The rule of an angled run turns with it, about",
    ),
    "src/sheetmosaic/backends/html/_workbook.py": ('unverified)."""',),
    "tests/test_theme.py": (
        "# the line through the two nearest (unverified), positive at every size Excel accepts.",
    ),
}
"""The lines that say "unverified" (any case), by file, each line's text stripped."""


def tracked() -> list[str]:
    """The tracked files the guard reads, relative to the repository; skipped outside git."""
    try:
        listed = subprocess.run(
            ["git", "ls-files"], cwd=ROOT, capture_output=True, text=True, check=True
        ).stdout.splitlines()
    except (OSError, subprocess.CalledProcessError):
        pytest.skip("not a git checkout: the guard reads the tracked files")
    return sorted(
        name
        for name in listed
        if name not in LEFT_OUT and not name.endswith(DATA) and (ROOT / name).is_file()
    )


def labels() -> dict[str, Counter[str]]:
    """Every line of a tracked text file that says "unverified", by file."""
    found: dict[str, Counter[str]] = {}
    for name in tracked():
        try:
            text = (ROOT / name).read_text(encoding="utf-8")
        except UnicodeDecodeError:
            continue  # a binary file
        lines = [line.strip() for line in text.splitlines() if WORD.search(line)]
        if lines:
            found[name] = Counter(lines)
    return found


def test_every_unverified_label_is_listed():
    found = labels()
    listed = {name: Counter(lines) for name, lines in LABELS.items()}
    new = [
        f"{name}: {line}"
        for name, lines in found.items()
        for line in lines - listed.get(name, Counter())
    ]
    gone = [
        f"{name}: {line}"
        for name, lines in listed.items()
        for line in lines - found.get(name, Counter())
    ]
    assert new == [], "a new unverified label: cite its capture, or list it here"
    assert gone == [], "a listed label is gone: take its entry out"


def test_each_listed_line_says_unverified():
    for name, lines in LABELS.items():
        assert all(WORD.search(line) for line in lines), name
        assert name not in LEFT_OUT, name
