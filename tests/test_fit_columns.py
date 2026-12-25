"""The text view shows a number where Excel shows it (ARCHITECTURE.md §2.2)."""

import dataclasses
import datetime as dt

import openpyxl
import pytest
import xlformat
from openpyxl.styles import Alignment, Font

import sheetmosaic
from sheetmosaic.backends import _support

DE = xlformat.RegionalSettings("de-DE")
PLATFORMS = ("windows", "mac")


def _serial(*day):
    return (dt.date(*day) - dt.date(1899, 12, 30)).days


def _book(tmp_path, cells, widths=None, change=None):
    """A workbook of ``{coordinate: (value, format, size, alignment)}``, the last two optional."""
    wb = openpyxl.Workbook()
    ws = wb.active
    for at, (value, code, *more) in cells.items():
        ws[at] = value
        ws[at].number_format = code
        if more and more[0]:
            ws[at].font = Font(name="Calibri", size=more[0])
        if len(more) > 1:
            ws[at].alignment = Alignment(**more[1])
    for letter, width in (widths or {}).items():
        ws.column_dimensions[letter].width = width
    if change:
        change(ws)
    path = tmp_path / "fit.xlsx"
    wb.save(path)
    return path


def _shown(rendered, row=1, column=1):
    """The characters one cell draws, and whether they are a run of ``#``."""
    cell = rendered.cell(row, column)
    assert cell.overflow == (set("".join(cell.lines).strip()) == {"#"})
    return cell.lines[0]


CASES = [
    # value, format, size, file width, settings, then the text by platform (None: hidden)
    (1234567, "#,##0", 11, 9.140625, None, "1,234,567", "1,234,567"),
    (1234567, "#,##0", 11, 9.140625, DE, "1.234.567", "1.234.567"),
    (_serial(2026, 12, 24), "mm-dd-yy", 11, 10.140625, DE, "24.12.2026", "24.12.26"),
    (_serial(2026, 12, 24), "mm-dd-yy", 11, 10.7109375, None, "12/24/2026", "12/24/26"),
    (1234567, "0", 20, 9.14, None, None, None),
    (1234567, "0", 20, 9.14, DE, None, None),
    (1234.56789, "General", 11, 8.43, None, "1234.57", "1234.57"),
    (1234.56789, "General", 11, 8.43, DE, "1234,57", "1234,57"),
    (0.123456789, "0.00%", 11, 6.5, None, None, None),
    (0.123456789, "0.00%", 11, 6.5, DE, None, None),
    (_serial(2026, 3, 5), "dddd, mmmm d, yyyy", 11, 22, None) + ("Thursday, March 5, 2026",) * 2,
    (-1234567, "#,##0", 11, 9.85546875, None, "-1,234,567", "-1,234,567"),
    (-1234567, "#,##0", 11, 9.85546875, DE, "-1.234.567", "-1.234.567"),
    ("#N/A", "General", 8, 4.2, None, "#N/A", "#N/A"),
    ("#N/A", "General", 8, 4.2, DE, "#N/A", "#N/A"),
    (False, "General", 20, 8.43, None, None, None),
    (0.75, "h:mm:ss AM/PM", 11, 10.5, None, "6:00:00 PM", "6:00:00 PM"),
]


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize(
    ("value", "code", "size", "width", "settings", "windows", "mac"), CASES, ids=str
)
def test_a_number_is_shown_where_excel_shows_it(
    tmp_path, platform, value, code, size, width, settings, windows, mac
):
    path = _book(tmp_path, {"A1": (value, code, size)}, {"A": width})
    sheet = sheetmosaic.read(path, platform=platform, regional_settings=settings)
    text, excel = sheet.layout("characters"), sheet.layout("excel").cell(1, 1)
    expected = {"windows": windows, "mac": mac}[platform]
    assert excel.overflow == (expected is None)
    if expected is None:
        assert _shown(text) == "#" * text.columns[0].width
    else:
        assert excel.text == expected == _shown(text).strip()


def test_a_column_takes_what_its_numbers_need_and_nothing_else_widens_it(tmp_path):
    long = "a text longer than any number here"
    cells = {"A1": (1234567, "#,##0"), "A2": (12, "0"), "A3": (long, "General"), "B3": (1, "0")}
    cells["A4"] = (123456789012, "#,##0")  # hidden, so it widens nothing
    path = _book(tmp_path, cells, {"A": 9.140625, "B": 9.140625})
    rendered = sheetmosaic.read(path).layout("characters")
    assert [c.width for c in rendered.columns] == [9, 8]
    assert [_shown(rendered, row) for row in (1, 2, 4)] == ["1,234,567", " " * 7 + "12", "#" * 9]
    assert rendered.cell(3, 1).lines == (long[:9],)  # clipped by the final width
    part = sheetmosaic.read(path, ref="A2:B3").layout("characters")
    assert [c.width for c in part.columns] == [8, 8]


def test_max_width_wins(tmp_path):
    path = _book(tmp_path, {"A1": (1234567, "#,##0"), "A2": (1234, "#,##0")}, {"A": 9.140625})
    sheet = sheetmosaic.read(path)
    for most, shown in ((9, "1,234,567"), (8, "#" * 8), (5, "#" * 5), (4, "#" * 4)):
        rendered = sheet.layout("characters", max_width=most)
        assert rendered.columns[0].width == most
        assert _shown(rendered) == shown
        assert _shown(rendered, 2).strip() == ("1,234" if most > 4 else "####")


def test_under_a_scale_a_count_of_characters_decides(tmp_path):
    path = _book(tmp_path, {"A1": (1234567, "#,##0"), "A2": (1234567, "0", 20)}, {"A": 9.140625})
    sheet = sheetmosaic.read(path)
    for scale, width, first, second in (
        (1.01, 9, "1,234,567", "  1234567"),
        (0.99, 8, "#" * 8, " 1234567"),
    ):
        rendered = sheet.layout("characters", scale=scale)
        assert rendered.columns[0].width == width
        assert (_shown(rendered), _shown(rendered, 2)) == (first, second)


def test_a_merge_shares_what_it_lacks_after_its_columns_own_numbers(tmp_path):
    code = '#,##0.00" in all"'
    cells = {"A1": (123456789, code), "A2": (1234567, "#,##0"), "A3": (12345678901, "0")}
    path = _book(
        tmp_path,
        cells,
        {"A": 9.140625, "B": 9.140625, "C": 9.140625},
        lambda ws: [ws.merge_cells("A1:B1"), ws.merge_cells("A3:C3")],
    )
    sheet = sheetmosaic.read(path)
    assert not sheet.layout("excel").cell(1, 1).overflow
    rendered = sheet.layout("characters")
    text = "123,456,789.00 in all"  # 21 characters: 9 for A2, 8, the gap, and 3 more
    assert [c.width for c in rendered.columns] == [11, 9, 8]
    row = rendered.rows[0]
    assert row.cells[0].lines[0] + row.gaps[0].lines[0] + row.cells[1].lines[0] == text
    capped = sheet.layout("characters", max_width=9)
    assert [c.width for c in capped.columns] == [9, 9, 8]
    assert capped.cell(1, 1).text == "#" * 19


def test_a_fill_takes_the_final_width_and_needs_none(tmp_path):
    accounting = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'
    cells = {
        "A1": (1234.5, accounting),
        "A2": (-1234.5, accounting),
        "A3": (1234567, "#,##0.00"),
        "A4": (0.5, "*-0.0"),
        "A5": (1234.56789, "$* General"),
        "A6": (1234.56789, "General*."),
    }
    rendered = sheetmosaic.read(_book(tmp_path, cells, {"A": 11.7})).layout("characters")
    assert [c.width for c in rendered.columns] == [12]
    assert [_shown(rendered, row) for row in range(1, 7)] == [
        " $ 1,234.50 ",
        " $(1,234.50)",
        "1,234,567.00",
        "---------0.5",
        "$ 1234.56789",
        "1234.56789..",
    ]
    narrow = sheetmosaic.read(_book(tmp_path, {"A1": cells["A5"], "A2": cells["A6"]}, {"A": 8.8}))
    excel = narrow.layout("excel")
    for row in (1, 2):  # a General Excel shortens keeps its digits
        digits = excel.cell(row, 1).text.replace(" ", "").rstrip(".")
        assert digits != ("$1234.56789", "1234.56789")[row - 1]
        assert _shown(narrow.layout("characters"), row).replace(" ", "").rstrip(".") == digits


def test_a_fill_after_a_shortened_general_widens_nothing(tmp_path):
    path = _book(tmp_path, {"A1": (1234.56789, "General*.")}, {"A": 8.96})
    sheet = sheetmosaic.read(path)
    assert sheet.layout("excel").cell(1, 1).text == "1234.568."  # nine characters, a dot narrow
    rendered = sheet.layout("characters")
    assert (_shown(rendered), rendered.columns[0].width) == ("1234.568", 8)


def test_the_narrower_block_widens_its_columns_first(tmp_path):
    def number(characters):
        return 1, "0" + "".join(f'"{c}"' for c in "." * (characters - 1))

    path = _book(
        tmp_path,
        {"A1": number(29), "A2": number(19)},
        dict.fromkeys("ABC", 9.140625),
        lambda ws: [ws.merge_cells("A1:C1"), ws.merge_cells("A2:B2")],
    )
    rendered = sheetmosaic.read(path).layout("characters")
    assert [c.width for c in rendered.columns] == [10, 9, 8]


def test_an_angled_or_shrunk_number_is_shown_whole(tmp_path):
    cells = {
        "A1": (123456789, "#,##0", None, {"text_rotation": 45}),
        "B1": (123456789, "#,##0", None, {"shrink_to_fit": True}),
        "C1": (123456789, "#,##0", None, {"wrap_text": True}),
        "D1": (-5, "m/d/yyyy", None, {"shrink_to_fit": True}),
        "E1": (-5, "m/d/yyyy", None, {"text_rotation": 45}),
    }
    path = _book(tmp_path, cells, dict.fromkeys("ABCDE", 5))
    sheet = sheetmosaic.read(path)
    rendered = sheet.layout("characters")
    assert [_shown(rendered, 1, c) for c in range(1, 6)] == ["123,456,789"] * 2 + ["####"] * 3
    assert [sheet.layout("excel").cell(1, c).overflow for c in (1, 2, 3)] == [False, False, True]


def test_an_indent_is_room_a_number_needs_and_never_cuts_a_digit(tmp_path):
    right = {"horizontal": "right", "indent": 2}
    path = _book(tmp_path, {"A1": (1234567, "#,##0", None, right)}, {"A": 9.140625})
    sheet = sheetmosaic.read(path)
    assert _shown(sheet.layout("characters")) == "1,234,567  "
    assert _shown(sheet.layout("characters", max_width=10)) == "1,234,567 "
    assert _shown(sheet.layout("characters", max_width=8)) == "#" * 8


def test_a_number_centered_across_a_selection_widens_its_columns(tmp_path):
    across = {"horizontal": "centerContinuous"}
    cells = {
        "A1": (123456789, '#,##0.00" in all"', None, across),
        "B1": (None, "General", None, across),
        "C1": (1, "0"),
    }
    rendered = sheetmosaic.read(_book(tmp_path, cells, dict.fromkeys("AB", 9.140625))).layout()
    assert [c.width for c in rendered.columns] == [10, 10, 8]
    assert not rendered.cell(1, 1).overflow


def test_a_text_is_hidden_only_where_its_fill_has_no_room(tmp_path):
    cells = {
        "A1": ("iiiiiiiiiiii", "@*."),  # narrow letters: Excel shows them
        "A2": ("WWWWWWWW", "@*."),
        "A3": ("ab", "@*."),
        "A4": (1234567, "#,##0"),
        "B1": (1, "0"),
        "B2": (1, "0"),
    }
    sheet = sheetmosaic.read(_book(tmp_path, cells, {"A": 9.140625}))
    excel, rendered = sheet.layout("excel"), sheet.layout("characters")
    assert [excel.cell(row, 1).overflow for row in (1, 2, 3)] == [False, True, False]
    assert [rendered.cell(row, 1).lines[0] for row in (1, 2, 3)] == ["i" * 9, "#" * 9, "ab......."]


def test_a_hidden_column_shown_is_decided_by_the_width_the_file_keeps(tmp_path):
    def hide(ws):
        ws.column_dimensions["A"].hidden = True

    path = _book(tmp_path, {"A1": (1234567, "#,##0"), "B1": (1, "0")}, {"A": 9.140625}, hide)
    sheet = sheetmosaic.read(path)
    assert len(sheet.layout("characters").columns) == 1
    assert _shown(sheet.layout("characters", show_hidden=True)) == "1,234,567"
    bare = dataclasses.replace(sheet, columns=(sheetmosaic.Column(1, 0.0, True), sheet.columns[1]))
    rendered = bare.layout("characters", show_hidden=True)
    assert (_shown(rendered), rendered.columns[0].width) == ("#", 1)


def test_the_notices_say_what_was_done(tmp_path):
    cells = {"A1": (1234567, "#,##0"), "B1": (1, "0"), "C1": (1234567, "#,##0"), "D1": ("x", "@")}

    def fonts(ws):
        ws["B1"].font = Font(name="No Such Face", size=11)
        ws["D1"].font = Font(name="Another Such Face", size=11)

    path = _book(tmp_path, cells, {"A": 9.140625}, fonts)
    sheet = sheetmosaic.read(path)
    rendered = sheet.layout("characters")
    # A by its width in the file; C, of the default width, because it was widened
    assert [c.width for c in rendered.columns] == [9, 8, 9, 8]
    (widths,) = [n for n in sheetmosaic.notices(rendered, "text") if n.code == "column.width"]
    assert (widths.count, widths.outcome) == (2, "approximated")
    assert "whole characters, wider where a number Excel shows needs it" in widths.message
    scaled = sheetmosaic.notices(sheet.layout("characters", scale=1.5), "text")
    (widths,) = [n for n in scaled if n.code == "column.width"]
    assert (widths.count, "wider" in widths.message) == (1, False)
    # a number's font is measured, a text's is not, and no row or inset is
    found = [n for n in rendered.notices if n.code.startswith("font.")]
    assert [n.context["font"] for n in found] == ["No Such Face"]
    excel = {(n.code, n.message) for n in sheet.layout("excel").notices}
    assert {(n.code, n.message) for n in found} <= excel
    assert not sheet.layout("characters", scale=1.5).notices


def test_a_numbers_font_is_reported_for_its_widths_alone(tmp_path):
    def underlined(ws):
        ws["A1"].font = Font(name="Cambria", size=11, underline="single")

    sheet = sheetmosaic.read(_book(tmp_path, {"A1": (1, "0")}, change=underlined))
    functions = {n.context["function"] for n in sheet.layout("excel").notices}
    assert functions
    assert "text_width" not in functions
    assert not sheet.layout("characters").notices  # it draws no line, row or inset in points


def test_the_outputs_support_names_what_shrink_to_fit_loses():
    for output in (_support.text(headings=True), _support.rich(headings=True)):
        assert "a text too long clipped" in repr(output["text.shrink"])


def test_other_outputs_show_every_value(tmp_path):
    sheet = sheetmosaic.read(_book(tmp_path, {"A1": (1234567, "0", 20)}, {"A": 9.14}))
    for output in ("markdown", "csv", "tsv"):
        assert "1234567" in sheetmosaic.render(sheet, output, on_notice="ignore")
