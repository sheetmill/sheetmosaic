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
