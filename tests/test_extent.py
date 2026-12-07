"""A sheet's extent: the bounds of the cells that draw something (ARCHITECTURE.md §3.2).

Excel draws nothing for an empty cell styled only with an alignment, a number format or a font
(captured, ``empty_styles`` and ``windows/empty_styles``); the used range leaves such cells out
unless a table or a conditional format that draws on a blank covers them.
"""

import csv
from pathlib import Path

import openpyxl
import pytest
from capture import empty_styles as suite
from openpyxl.formatting.rule import DataBarRule, Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.worksheet.table import Table, TableStyleInfo

import sheetmosaic
from sheetmosaic._model import CellRange
from tests.watchdog import GIB, bounded
from tests.workbooks import SHEET1, replace_sheet_data, rewrite, save

CAPTURES = Path(__file__).parent / "captures"
YELLOW = PatternFill("solid", fgColor="FFFFFF00")


def _capture(path):
    with open(path, encoding="utf-8") as f:
        lines = [line for line in f if not line.startswith("#")]
    return list(csv.DictReader(lines, delimiter="\t"))


@pytest.mark.parametrize(
    "path", [CAPTURES / "empty_styles.tsv", CAPTURES / "windows" / "empty_styles.tsv"]
)
def test_the_extent_holds_what_excel_draws_and_nothing_else(tmp_path, path):
    records = _capture(path)
    drawing = [r["cell"] for r in records if r["differs_px"] not in ("", "0")]
    blank = [r["cell"] for r in records if r["differs_px"] == "0"]
    assert drawing
    assert blank
    book = tmp_path / "empty_styles.xlsx"
    suite.build(book)
    used = sheetmosaic.read(book).used_range
    # The bounds of the drawing cells; every case that draws nothing lies outside them.
    rows = [_rc(c)[0] for c in drawing]
    columns = [_rc(c)[1] for c in drawing]
    assert used == CellRange(min(rows), min(columns), max(rows), max(columns))
    assert not any(used.intersects(CellRange.parse(cell)) for cell in blank)


@pytest.mark.parametrize(("platform", "path"), [("mac", "empty_styles.tsv"),
                                            ("windows", "windows/empty_styles.tsv")])  # fmt: skip
def test_an_empty_cell_still_fits_its_row_inside_the_extent(tmp_path, platform, path):
    # Row 22, without a height, grows for C22's 36 pt font (captured on both platforms).
    (record,) = [r for r in _capture(CAPTURES / path) if r["case"] == "font_size_36"]
    book = tmp_path / "empty_styles.xlsx"
    suite.build(book)
    rows = sheetmosaic.read(book, platform=platform, ref="A1:K26").layout("excel").rows
    assert {r.index: r.height_pt for r in rows}[22] == float(record["height_pt"])


def _rc(cell):
    found = CellRange.parse(cell)
    return found.min_row, found.min_col


def _book(tmp_path, build):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    build(ws)
    path = tmp_path / "book.xlsx"
    wb.save(path)
    return sheetmosaic.read(path).used_range


@pytest.mark.parametrize(
    "style",
    [
        {"alignment": Alignment(wrap_text=True, vertical="top")},
        {"number_format": "0.00"},
        {"font": Font(size=36, underline="double", color="FFFF0000")},
    ],
)
def test_a_styled_empty_cell_draws_nothing(tmp_path, style):
    def build(ws):
        for key, value in style.items():
            setattr(ws["D9"], key, value)

    assert _book(tmp_path, build) == CellRange.parse("A1")


@pytest.mark.parametrize(
    "style",
    [
        {"fill": YELLOW},
        {"border": Border(right=Side("thin"))},
        {"border": Border(diagonal=Side("thin"), diagonalDown=True)},
    ],
)
def test_a_fill_a_side_or_a_diagonal_draws(tmp_path, style):
    def build(ws):
        for key, value in style.items():
            setattr(ws["D9"], key, value)

    assert _book(tmp_path, build) == CellRange.parse("A1:D9")


def test_a_diagonal_without_a_direction_draws_nothing(tmp_path):
    def build(ws):
        ws["D9"].border = Border(diagonal=Side("thin"))

    assert _book(tmp_path, build) == CellRange.parse("A1")


def test_a_formula_returning_the_empty_string_counts(tmp_path):
    def build(ws):
        ws["D9"] = '=""'

    assert _book(tmp_path, build) == CellRange.parse("A1:D9")


def _rule(ws, kind, dxf):
    formula = {"containsBlanks": ["LEN(TRIM(C5))=0"], "expression": ["TRUE"]}[kind]
    ws.conditional_formatting.add("C5:F12", Rule(type=kind, dxf=dxf, formula=formula))


@pytest.mark.parametrize("kind", ["containsBlanks", "expression"])
def test_a_rule_that_fills_a_blank_counts_the_styled_cells_it_covers(tmp_path, kind):
    def build(ws):
        ws["D9"].alignment = Alignment(wrap_text=True)
        ws["H20"].alignment = Alignment(wrap_text=True)  # outside the rule: not counted
        _rule(ws, kind, DifferentialStyle(fill=PatternFill(bgColor="FFFFFF00")))

    # Only cells with an element count; the rule's range alone does not.
    assert _book(tmp_path, build) == CellRange.parse("A1:D9")


def test_a_rule_that_sets_only_the_font_counts_nothing(tmp_path):
    # captured: cf_blanks_font draws nothing on both platforms
    def build(ws):
        ws["D9"].alignment = Alignment(wrap_text=True)
        _rule(ws, "containsBlanks", DifferentialStyle(font=Font(color="FFFF0000")))

    assert _book(tmp_path, build) == CellRange.parse("A1")


def test_a_data_bar_counts_nothing_on_blanks(tmp_path):
    def build(ws):
        ws["D9"].alignment = Alignment(wrap_text=True)
        rule = DataBarRule(start_type="min", end_type="max", color="FF638EC6")
        ws.conditional_formatting.add("C5:F12", rule)

    assert _book(tmp_path, build) == CellRange.parse("A1")


def test_a_table_counts_the_styled_cells_it_covers(tmp_path):
    def build(ws):
        ws["B3"], ws["C3"] = "a", "b"
        ws["C8"].alignment = Alignment(wrap_text=True)
        ws["F20"].alignment = Alignment(wrap_text=True)
        table = Table(displayName="T", ref="B3:C10")
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(table)

    assert _book(tmp_path, build) == CellRange.parse("A1:C8")


def test_a_merge_of_empty_cells_counts(tmp_path):
    def build(ws):
        ws.merge_cells("D9:E10")

    assert _book(tmp_path, build) == CellRange.parse("A1:E10")


def test_a_sheet_of_styled_empty_cells_is_empty(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["C3"].alignment = Alignment(wrap_text=True)
    path = tmp_path / "book.xlsx"
    wb.save(path)
    sheet = sheetmosaic.read(path)
    assert (sheet.used_range, sheet.ref, sheet.cells) == (None, None, ())


def test_a_given_range_still_shows_the_styled_cells_in_it(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    wb.active["C3"].font = Font(size=36)
    path = tmp_path / "book.xlsx"
    wb.save(path)
    sheet = sheetmosaic.read(path, ref="A1:C3")
    assert sheet.used_range == CellRange.parse("A1")
    assert sheet.cell(3, 3).style.font.size == 36


# --- memory: styled empty cells to a far corner


def _far_corner(path):
    """Values in A1:J20, and styled empty cells (wrap, top, a number format) down column A to
    row 65,514 and across row 65,514 to column IS: a used range of 16.6 million cells before
    the extent counted only what draws."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["A1"].alignment = Alignment(wrap_text=True, vertical="top")
    ws["A1"].number_format = "0.00"
    save(wb, path)
    values = "".join(
        f'<row r="{r}">' + "".join(f'<c r="{c}{r}"><v>{r}</v></c>' for c in "ABCDEFGHIJ") + "</row>"
        for r in range(1, 21)
    )
    empty = "".join(f'<row r="{r}"><c r="A{r}" s="1"/></row>' for r in range(21, 65514))
    last = "".join(
        f'<c r="{openpyxl.utils.get_column_letter(c)}65514" s="1"/>' for c in range(1, 254)
    )
    body = f'<sheetData>{values}{empty}<row r="65514">{last}</row></sheetData>'
    rewrite(path, SHEET1, replace_sheet_data(body))


def _read_far_corner(folder):
    path = Path(folder) / "far.xlsx"
    _far_corner(path)
    sheet = sheetmosaic.read(path)
    assert sheet.used_range == CellRange.parse("A1:J20")
    sheetmosaic.notices(sheet, "html")
    return str(sheet.used_range)


@bounded(limit=GIB)
def test_styled_empty_cells_to_a_far_corner_are_not_laid_out(tmp_path):
    assert _read_far_corner(str(tmp_path)) == "A1:J20"
