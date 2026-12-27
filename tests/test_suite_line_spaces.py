"""The capture suite ``line_spaces`` (the space at a break, in the lines Excel draws,
ARCHITECTURE.md §4.7), without Excel: ``tests/captures/line_spaces.tsv`` (Excel for Mac) and
``tests/captures/windows/line_spaces.tsv`` (Excel for Windows)."""

import pytest
import xlformat

import sheetmosaic
from sheetmosaic import CellRange
from tests.capture_report import REPORT

openpyxl = pytest.importorskip("openpyxl")

from capture import line_spaces as suite  # noqa: E402

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "line_spaces.tsv",
}
NAMES = {"mac": "Excel for Mac", "windows": "Excel for Windows"}


def _ink_end(run, platform):
    """Where a run's last word ends: its box holds the spaces a text ends with, too."""
    spaces = len(run.text) - len(run.text.rstrip(" "))
    font = xlformat.Font("Calibri", 11)
    return run.x + run.width - spaces * xlformat.text_width(" ", font, platform=platform)


@pytest.fixture(scope="module")
def workbook(tmp_path_factory):
    wb = openpyxl.Workbook()
    suite.fill(wb.active)
    path = tmp_path_factory.mktemp("line_spaces") / "line_spaces.xlsx"
    wb.save(path)
    return path


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_line_takes_the_words_excel_draws_on_it(workbook, platform):
    lines = CAPTURES[platform].read_text(encoding="utf-8").splitlines()
    head, *rows = [x.split("\t") for x in lines if not x.startswith("# ")]
    found = {r[1]: dict(zip(head, r, strict=True)) for r in rows}
    cases = suite.cases()
    assert list(found) == [c.name for c in cases]
    laid = sheetmosaic.read(workbook, platform=platform).layout("excel")
    lefts = {c.index: c.x_pt for c in laid.columns}
    runs = {}
    for row in laid.rows:
        for run in row.runs:
            runs.setdefault(run.source, []).append((round(run.y - row.y_pt, 2), run))
    errors = []
    for case in cases:
        row = found[case.name]
        area = CellRange.parse(case.cell)
        drawn = runs[area.min_row, area.min_col]
        # an "i"'s dot is a band of its own on Windows
        bands = [b for b in row["line_tops"].split() if float(b.split("+")[1]) > 2.25]
        assert len({y for y, _ in drawn}) == len(bands), case.name
        start = min(r.x for _, r in drawn) - lefts[area.min_col]
        end = max(_ink_end(r, platform) for _, r in drawn) - lefts[area.min_col]
        errors += [abs(start - float(row["ink_left"]))]
        errors += [abs(end - float(row["cell_width"]) - float(row["ink_right"]))]
    errors.sort()  # side bearings, read at whole pixels
    assert errors[len(errors) * 9 // 10] <= 0.75
    assert errors[-1] <= 2.0  # a line of one word, which distributed text centers
    REPORT[f"line_spaces ({platform})"] = (
        f"line_spaces, {NAMES[platform]}: {len(cases)} of {len(cases)} cells in Excel's lines"
    )


COUNTS = {
    "mac": {"after_hebrew", "holds_hebrew"},
    "windows": {"after_hebrew", "after_order", "holds_hebrew", "holds_order"},
}
"""The sessions in which Excel counts the space at a break: right-to-left text was drawn, and on
Windows a cell read right to left is enough."""


def _records(path):
    lines = path.read_text(encoding="utf-8").splitlines()
    head, *rows = [x.split("\t") for x in lines if not x.startswith("# ")]
    return {r[1]: dict(zip(head, r, strict=True)) for r in rows}


def _drawn(row):
    """How many lines a case shows."""
    return sum(float(b.split("+")[1]) > 2.25 for b in row["line_tops"].split())


def _counting(text, room, platform):
    """How many lines hold ``text`` where the space at a break takes room."""

    def width(part):
        return xlformat.text_width(part, xlformat.Font("Calibri", 11), platform=platform)

    lines, line = 1, ""
    words = text.split(" ")
    for k, word in enumerate(words):
        after = " " if k < len(words) - 1 else ""
        if line and width(f"{line} {word}{after}") > room:
            lines, line = lines + 1, word
        else:
            line = f"{line} {word}" if line else word
        while width(line) > room:  # a word wider than the room is broken
            cut = max(n for n in range(1, len(line)) if width(line[:n]) <= room)
            lines, line = lines + 1, line[cut:]
    return lines


@pytest.mark.excel
@pytest.mark.parametrize("session", suite.SESSIONS)
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_right_to_left_text_makes_excel_count_the_space(tmp_path, platform, session):
    plain = _records(CAPTURES[platform])
    found = _records(CAPTURES[platform].with_name(f"line_spaces_{session}.tsv"))
    assert list(found) == list(plain)
    look = ("line_tops", "line_inks", "ink_left", "ink_right", "ink_top", "ink_bottom")
    if session not in COUNTS[platform]:
        for name, row in found.items():
            assert [row[k] for k in look] == [plain[name][k] for k in look], name
        return
    more = {name for name, row in found.items() if _drawn(row) != _drawn(plain[name])}
    unit = 0.75 if platform == "windows" else 1.0  # a pixel, or a point
    for case in suite.cases():
        row, variant = found[case.name], case.name.split()[1]
        indents = suite.wrap_spaces.VARIANTS[variant][1] * (6 if platform == "mac" else 9)
        room = float(row["cell_width"]) - (5 + indents) * unit
        assert _drawn(row) == _counting(row["text"], room, platform), case.name
    assert more
    if not session.startswith("holds_"):
        return
    # A known deviation: sheetmosaic draws such a workbook as one without right-to-left text.
    wb = openpyxl.Workbook()
    suite.fill_session(wb.active, session)
    path = tmp_path / "holds.xlsx"
    wb.save(path)
    ours = {}
    for row in sheetmosaic.read(path, platform=platform).layout("excel").rows:
        for run in row.runs:
            ours.setdefault(run.source, set()).add(round(run.y, 2))
    areas = {c.name: CellRange.parse(c.cell) for c in suite.cases()}
    unlike = {n for n, a in areas.items() if len(ours[a.min_row, a.min_col]) != _drawn(found[n])}
    assert unlike == more
    REPORT[f"line_spaces_{session} ({platform})"] = (
        f"line_spaces_{session}, {NAMES[platform]}: {len(unlike)} of {len(found)} cells break "
        "elsewhere, a known deviation (the sheet holds right-to-left text)"
    )
