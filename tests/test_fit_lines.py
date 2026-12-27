"""Row fitting's second wrap (``_excel._fitted_lines``, ARCHITECTURE.md §4.7), without Excel.

xlformat's ``wrap_lines`` counts the lines. Here: the column it is given, the sizes it answers
none for, and the sizes whose widths it estimates, each with its notice.
"""

import openpyxl
import pytest
import xlformat
from openpyxl.styles import Alignment, Font

import sheetmosaic
from sheetmosaic import _platform
from sheetmosaic._excel import _dialog_units, _fitted_lines
from sheetmosaic._wrap import wrap

CALIBRI = xlformat.Font("Calibri", 11)


def test_a_line_in_the_band_is_fitted_as_two():
    # A 64 px column on Windows draws "bbbb cccc" (59 px) whole and fits it as two lines:
    # 59 + 7 > 64 (captured, windows/text_style group align, wrap_band).
    with _platform.measuring(_platform.resolve("windows")):
        assert _fitted_lines("bbbb cccc", 48.0, CALIBRI, CALIBRI) == 2
        assert _fitted_lines("bbbb ccc", 48.0, CALIBRI, CALIBRI) == 1


@pytest.mark.parametrize("name", ["mac", "windows"])
@pytest.mark.parametrize("normal", [("Calibri", 11), ("Arial", 10), ("Aptos Narrow", 12)])
def test_a_width_in_points_is_the_same_width_in_dialog_units(name, normal):
    platform, font = _platform.resolve(name), xlformat.Font(*normal)
    unit = 0.75 if name == "windows" else 1.0
    for k in range(1, 700):
        width = _dialog_units(k * unit, font, platform)
        back = xlformat.column_metrics(width, font, platform=platform).points
        assert back == pytest.approx(k * unit, abs=1e-9)


@pytest.mark.parametrize("name", ["mac", "windows"])
def test_indents_that_take_the_whole_column_leave_a_line_a_character(name):
    with _platform.measuring(_platform.resolve(name)):
        assert _fitted_lines("ab c", -20.0, CALIBRI, CALIBRI) == 3


def _sheet(tmp_path, cells, platform="windows", width=12.71):
    """Wrapped texts, one a row in column A: ``(text, face, size)``."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.column_dimensions["A"].width = width
    for row, (value, face, size) in enumerate(cells, 1):
        ws.cell(row, 1, value).font = Font(name=face, size=size)
        ws.cell(row, 1).alignment = Alignment(wrap_text=isinstance(value, str))
    path = tmp_path / "wrapped.xlsx"
    wb.save(path)
    return sheetmosaic.read(path, platform=platform)


def _sized(rendered):
    return {
        (n.context["font"], n.context["function"], n.context["size"]): n.message
        for n in rendered.notices
        if n.code == "font.no_metrics" and "size" in n.context
    }


def test_a_size_without_captured_rows_fits_the_lines_drawn_and_says_so(tmp_path):
    cells = [("ab cd ef", "Arial", 80), ("ab cd ef", "Courier", 30), ("ab cd ef", "Arial", 72)]
    rendered = _sheet(tmp_path, cells, width=20).layout("excel")
    for row in rendered.rows[:2]:
        lines = len({run.y for run in row.runs})
        assert lines > 1
        (pitch,) = {round(b.y - a.y, 6) for a, b in zip(row.runs, row.runs[1:], strict=False)}
        assert row.height_pt >= lines * pitch
    found = _sized(rendered)
    assert {k for k in found if k[1] == "wrap_lines"} == {
        ("Arial", "wrap_lines", 80.0),
        ("Courier", "wrap_lines", 30.0),
    }
    message = found["Arial", "wrap_lines", 80.0]
    assert message.startswith("font 'Arial' at 80 points has no captured row fit in xlformat")
    assert "hold the lines drawn" in message
    on_mac = _sheet(tmp_path, cells, "mac", width=20).layout("excel")
    assert not _sized(on_mac)  # every size has rows there


def test_an_estimated_size_is_reported_once_a_size(tmp_path):
    cells = [
        ("one two", "Arial", 32),
        ("three", "ARIAL", 32),
        (5, "Arial", 44),
        ("a", "Arial", 28),  # a size of Excel's list
        ("a", "Calibri", 32),  # a face whose proportions give its widths
        ("a", "Arial", 24),
        ("a", "Arial", 11),
    ]
    sheet = _sheet(tmp_path, cells)
    found = _sized(sheet.layout("excel"))
    assert set(found) == {("Arial", "text_width", 32.0), ("Arial", "text_width", 44.0)}
    assert found["Arial", "text_width", 32.0].startswith(
        "font 'Arial' at 32 points has its widths estimated"
    )
    # the text view measures its numbers alone
    assert set(_sized(sheet.layout("characters"))) == {("Arial", "text_width", 44.0)}
    assert not _sized(_sheet(tmp_path, cells, "mac").layout("excel"))


def test_a_substituted_face_is_asked_by_the_face_measured():
    windows = _platform.resolve("windows")
    sizes = xlformat.measured_fonts(platform="windows")["MS Sans Serif"]["regular"]
    for size in (26.0, 28.0, 30.0, 32.0):
        assert _platform.estimated("Helv", size, False, False, windows) == (size not in sizes)


def test_a_line_that_fits_is_not_measured_again_character_by_character():
    # Only a word wider than the budget is broken between characters; a paragraph of short words
    # costs about one measurement a word, not one for every character of its line after each.
    text = " ".join(["word"] * 300)
    calls = []

    def width(a, b):
        calls.append((a, b))
        return 5.0 * (b - a)

    lines = wrap(text, 400.0, width)
    assert [b - a for a, b in lines[:-1]] == [79] * (len(lines) - 1)
    assert len(calls) < 3 * 300
    long = wrap("x" * 250, 400.0, width)  # one word wider than the budget, broken at 80
    assert [b - a for a, b in long] == [80, 80, 80, 10]
