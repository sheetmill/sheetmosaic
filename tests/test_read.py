"""Reading cells, styles and geometry into a Sheet."""

import re
import zipfile
from pathlib import Path

import openpyxl
import pytest
import xlformat
import xlrecalc
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.styles.colors import Color
from openpyxl.utils.datetime import CALENDAR_MAC_1904

import sheetmosaic
import sheetmosaic._read
from sheetmosaic import CellRange
from tests.workbooks import (
    NS,
    SHEET1,
    link_shared_strings,
    raw_sheet,
    replace_once,
    replace_part,
    replace_sheet_data,
    rewrite,
    rich_errors,
    save,
    set_cached,
)

# A double whose hh:mm:ss display changes after openpyxl's millisecond date conversion
# (ARCHITECTURE.md §5.3): 09:04:32 from the serial, 09:04:33 from the datetime.
CLOCK_SERIAL = 28139.378153931324


@pytest.fixture
def dated(tmp_path):
    """Date-formatted cells whose stored numbers are exact serials."""
    wb = openpyxl.Workbook()
    ws = wb.active
    for row, fmt in enumerate(["yyyy-mm-dd", "hh:mm:ss", "[h]:mm:ss", "General"], 1):
        ws.cell(row, 1, 0).number_format = fmt
    path = save(wb, tmp_path / "dated.xlsx")
    for row, serial in enumerate(["60", repr(CLOCK_SERIAL), "1.5", "60"], 1):
        set_cached(path, f"A{row}", serial)
    return path


def test_dates_stay_serials(dated):
    sheet = sheetmosaic.read(dated, platform="mac")
    assert [sheet.cell(r, 1).value for r in range(1, 5)] == [60, CLOCK_SERIAL, 1.5, 60]
    assert {sheet.cell(r, 1).kind for r in range(1, 5)} == {"number"}
    assert sheet.warnings == ()


def zip_text(path, part):
    with zipfile.ZipFile(path) as archive:
        return archive.read(part).decode()


def test_built_in_date_format_14_is_excels(tmp_path):
    # Id 14 is what Excel writes for a typed short date; Excel for Mac shows it as m/d/yy
    # (xlformat's captured table), where openpyxl's table gave mm-dd-yy.
    wb = openpyxl.Workbook()
    wb.active["A1"] = 45293  # 2024-01-02
    wb.active["A1"].number_format = "mm-dd-yy"  # openpyxl writes it as numFmtId 14
    path = save(wb, tmp_path / "date14.xlsx")
    assert 'numFmtId="14"' in zip_text(path, "xl/styles.xml")
    sheet = sheetmosaic.read(path, platform="mac")
    assert sheet.cell(1, 1).style.number_format == "m/d/yy"
    assert sheetmosaic.render(sheet, "text").strip() == "1/2/24"


@pytest.mark.parametrize(
    ("number_format_id", "code"),
    [
        (0, "General"),
        (44, '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'),
        (47, "mm:ss.0"),
        (50, "m/d/yy"),  # past openpyxl's table, which read it as General
        (164, "General"),  # a custom id the file does not define
        (99999, "General"),
    ],
)
def test_built_in_format_ids(tmp_path, number_format_id, code):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.active["A1"].number_format = "0.000"
    path = save(wb, tmp_path / "ids.xlsx")
    rewrite(
        path,
        "xl/styles.xml",
        lambda t: re.sub(
            r'numFmtId="16\d"',
            f'numFmtId="{number_format_id}"',
            re.sub(r"<numFmts.*?</numFmts>", "", t),
        ),
    )
    assert sheetmosaic.read(path, platform="mac").cell(1, 1).style.number_format == code


def test_value_kinds(tmp_path):
    path = raw_sheet(
        tmp_path / "kinds.xlsx",
        "<sheetData><row r='1'>"
        "<c r='A1'><v>42</v></c>"
        "<c r='B1'><v>0.5</v></c>"
        "<c r='C1' t='b'><v>1</v></c>"
        "<c r='D1' t='e'><f>1/0</f><v>#DIV/0!</v></c>"
        "<c r='E1' t='inlineStr'><is><t>inline</t></is></c>"
        "<c r='F1' t='str'><f>\"a\"&amp;\"b\"</f><v>ab</v></c>"
        "<c r='G1' t='d'><v>2023-01-01T06:00:00</v></c>"
        "<c r='H1'/>"
        "<c r='I1' t='e'><v>#N/A</v></c>"
        "<c r='J1' t='str'><f>\"\"</f><v></v></c>"
        "</row></sheetData>",
    )
    cells = sheetmosaic.read(path, platform="mac").cells[0]
    assert [(c.value, c.kind) for c in cells] == [
        (42, "number"),
        (0.5, "number"),
        (True, "bool"),
        (xlformat.ExcelError.DIV0, "error"),
        ("inline", "text"),
        ("ab", "text"),
        (44927.25, "number"),
        (None, "empty"),
        (xlformat.ExcelError.NA, "error"),
        ("", "text"),  # a formula returning "": openpyxl says empty, Excel treats it as text
    ]
    assert cells[3].value == xlformat.ExcelError.DIV0
    assert isinstance(cells[3].value, xlformat.ExcelError)
    assert type(cells[5].value) is str


def test_error_values(tmp_path):
    path = raw_sheet(
        tmp_path / "errors.xlsx",
        "<sheetData><row r='1'>"
        "<c r='A1' t='e'><v>#N/A</v></c>"
        "<c r='B1' t='e'><v>#BUSY!</v></c>"
        "</row></sheetData>",
    )
    cells = sheetmosaic.read(path, platform="mac").cells[0]
    # A plain #BUSY! has ERROR.TYPE 0, where a CSV field's #BUSY! gives 16 (xlio's capture
    # error_kinds, ERROR_KINDS below).
    assert [(c.value, c.kind) for c in cells] == [
        (xlformat.ExcelError.NA, "error"),
        (xlformat.ExcelError("#BUSY!", 0), "error"),
    ]
    assert all(isinstance(c.value, xlformat.ExcelError) for c in cells)


ERROR_KINDS = (
    "https://github.com/sheetmill/xlio/blob/9d78dcef6964a4d1c24ca922bbc81bfd12cf0c4e/"
    "tests/captures/error_kinds.tsv"
)
"""xlio's capture of what Excel shows for each rich-value error (``errorType``, ``subType``) and
the ``ERROR.TYPE`` it gives, identical on Excel for Mac and for Windows."""


@pytest.mark.parametrize(
    ("rich", "text", "error_type"),
    [
        (("0", "0"), "#VALUE!", 1),
        (("2", "0"), "#VALUE!", 3),
        (("9", "0"), "#CONNECT!", 10),
        (("13", "0"), "#CALC!", 14),
        (("14", "0"), "#CALC!", 15),
        (("16", "0"), "#VALUE!", 17),
        (("18", "0"), "#UNKNOWN!", 19),
        (("18", "1"), "#PYTHON!", 19),
    ],
)
def test_a_rich_error_keeps_the_error_type_excel_gives_it(tmp_path, rich, text, error_type):
    # ERROR_KINDS: one text can stand for two errors (#CALC! 14 and 15) and one number for two
    # texts (19); the pair is the error.
    path = raw_sheet(
        tmp_path / "rich.xlsx",
        "<sheetData><row r='1'><c r='A1' t='e' vm='1'><v>#VALUE!</v></c></row></sheetData>",
    )
    cell = sheetmosaic.read(rich_errors(path, [rich])).cell(1, 1)
    assert cell.kind == "error"
    assert (cell.value.text, cell.value.error_type) == (text, error_type)
    assert cell.value == xlformat.ExcelError(text, error_type)
    assert str(cell.value) == text


def test_an_error_is_not_its_text(tmp_path):
    path = raw_sheet(
        tmp_path / "errors.xlsx",
        "<sheetData><row r='1'><c r='A1' t='e'><v>#N/A</v></c>"
        "<c r='B1' t='inlineStr'><is><t>#N/A</t></is></c></row></sheetData>",
    )
    error, text = sheetmosaic.read(path).cells[0]
    assert (error.kind, text.kind) == ("error", "text")
    assert error.value != text.value
    assert error.value != "#N/A"
    assert len({error.value, text.value}) == 2
    assert str(error.value) == text.value
    assert isinstance(error.value, xlformat.ExcelError)
    assert not isinstance(error.value, str)


@pytest.mark.parametrize("text", ["#SPILL!", "#NEWCODE!", "oops"])
def test_an_error_excel_does_not_read_as_text_refuses_the_file(tmp_path, text):
    # Excel reads nine codes written as text and refuses any other (xlio's capture errors);
    # #SPILL! and the newer codes come through a rich value instead.
    path = raw_sheet(
        tmp_path / "errors.xlsx",
        f"<sheetData><row r='1'><c r='A1' t='e'><v>{text}</v></c></row></sheetData>",
    )
    with pytest.raises(sheetmosaic.PackageError, match="an error Excel refuses"):
        sheetmosaic.read(path, platform="mac")


@pytest.mark.parametrize(
    ("dimension", "label"),
    [
        ("", "missing"),
        ('<dimension ref="A1"/>', "too small"),
        ('<dimension ref="A1:Z99"/>', "too large"),
    ],
)
def test_used_range_ignores_dimension(tmp_path, dimension, label):
    path = raw_sheet(
        tmp_path / f"{label}.xlsx",
        f"{dimension}<sheetData>"
        "<row r='2'><c r='B2'><v>1</v></c></row>"
        "<row r='5'><c r='D5'><v>2</v></c></row>"
        "</sheetData>",
    )
    sheet = sheetmosaic.read(path, platform="mac")
    assert sheet.used_range == sheet.ref == CellRange.parse("B2:D5")
    assert len(sheet.cells) == 4
    assert {len(row) for row in sheet.cells} == {3}
    assert sheet.cell(2, 2).value == 1
    assert sheet.cell(5, 4).value == 2


def test_ref_beyond_the_data(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["B2"] = "x"
    sheet = sheetmosaic.read(save(wb, tmp_path / "s.xlsx"), ref="A1:D6", platform="mac")
    assert (len(sheet.cells), len(sheet.cells[0])) == (6, 4)
    assert sheet.cell(2, 2).value == "x"
    assert sheet.cell(6, 4).kind == "empty"
    assert sheet.cells[0][0].style.number_format == "General"
    with pytest.raises(IndexError):
        sheet.cell(7, 1)


def test_empty_sheet(tmp_path):
    sheet = sheetmosaic.read(save(openpyxl.Workbook(), tmp_path / "empty.xlsx"), platform="mac")
    assert sheet.ref is None
    assert sheet.used_range is None
    assert sheet.cells == ()
    assert sheet.columns == ()
    assert sheet.rows == ()


def test_geometry(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws["E6"] = 2
    ws.merge_cells("A2:C3")
    ws.merge_cells("H1:H2")  # outside the range read below
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["D"].hidden = True
    ws.row_dimensions[3].height = 30
    ws.row_dimensions[5].hidden = True
    sheet = sheetmosaic.read(save(wb, tmp_path / "g.xlsx"), ref="A1:E6", platform="mac")
    assert sheet.merges == (CellRange.parse("A2:C3"),)
    assert [(c.letter, c.width, c.hidden) for c in sheet.columns] == [
        ("A", None, False),
        ("B", 20.0, False),
        ("C", None, False),
        ("D", 13.0, True),  # openpyxl writes a width with every hidden column
        ("E", None, False),
    ]
    assert [(r.height, r.hidden) for r in sheet.rows] == [
        (None, False),
        (None, False),
        (30.0, False),
        (None, False),
        (None, True),
        (None, False),
    ]
    assert sheet.base_column_width == 8
    assert sheet.default_row_height == 15


def test_styles(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "styled"
    ws["A1"].font = Font(name="Arial", size=14, bold=True, italic=True, underline="double",
                         strike=True, color="FF00FF00")  # fmt: skip
    ws["A1"].fill = PatternFill("solid", fgColor="FFFFFF00")
    ws["A1"].alignment = Alignment(horizontal="centerContinuous", vertical="top", wrap_text=True,
                                   indent=2)  # fmt: skip
    ws["B1"] = "theme"
    ws["B1"].font = Font(color=Color(theme=4, tint=0.4))  # no name or size: inherits Normal
    ws["C1"] = "indexed"
    ws["C1"].font = Font(color=Color(indexed=10))
    ws["D1"] = "plain"
    ws["E1"] = 1234.5
    ws["E1"].number_format = "#,##0.00"
    sheet = sheetmosaic.read(save(wb, tmp_path / "styles.xlsx"), platform="mac")
    a1, b1, c1, d1, e1 = sheet.cells[0]
    assert a1.font == sheetmosaic.Font("Arial", 14.0, True, True, "double", True, "00FF00")
    assert a1.fill == "FFFF00"
    assert (a1.style.h_align, a1.style.v_align, a1.style.wrap, a1.style.indent) == (
        "center_across",
        "top",
        True,
        2,
    )
    assert (b1.font.name, b1.font.size, b1.font.color) == ("Calibri", 11.0, "95B3D7")
    assert c1.font.color == "FF0000"
    # The default font's color is theme 1 ("Text 1"), the theme's dark 1: black here.
    assert (d1.font.color, d1.font.theme_color) == ("000000", 1)
    assert (d1.fill, d1.style.h_align, d1.style.v_align) == (None, "general", "bottom")
    assert e1.number_format == "#,##0.00"
    # openpyxl's Normal font is the theme's body font, Calibri (§4.14), of family class 2.
    assert sheet.normal_font == sheetmosaic.Font(
        "Calibri", 11.0, color="000000", scheme="minor", theme_color=1, family=2
    )


def test_styles_are_shared(tmp_path):
    wb = openpyxl.Workbook()
    for row in range(1, 4):
        wb.active.cell(row, 1, row).font = Font(bold=True)
    sheet = sheetmosaic.read(save(wb, tmp_path / "shared.xlsx"), platform="mac")
    assert len({id(row[0].style) for row in sheet.cells}) == 1


def test_normal_font_from_the_workbook(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    path = save(wb, tmp_path / "arial.xlsx")
    rewrite(path, "xl/styles.xml", replace_once('<name val="Calibri"', '<name val="Arial"'))
    rewrite(path, "xl/styles.xml", replace_once('<sz val="11"', '<sz val="10"'))
    # Without its scheme: a theme font would be drawn in the theme's typeface (§4.14).
    rewrite(path, "xl/styles.xml", replace_once('<scheme val="minor" />', ""))
    sheet = sheetmosaic.read(path, platform="mac")
    assert sheet.normal_font == sheetmosaic.Font(
        "Arial", 10.0, color="000000", theme_color=1, family=2
    )
    assert sheet.cell(1, 1).font.name == "Arial"


def test_hyperlinks_reach_cells(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "site"
    ws["A1"].hyperlink = "https://example.com/"
    ws["B1"] = "plain"
    sheet = sheetmosaic.read(save(wb, tmp_path / "links.xlsx"), platform="mac")
    assert sheet.cell(1, 1).hyperlink == sheetmosaic.Hyperlink("https://example.com/")
    assert sheet.cell(1, 2).hyperlink is None


def test_uncached_formulas_are_computed(tmp_path):
    # In every mode: xlrecalc computes a formula without a cached value.
    wb = openpyxl.Workbook()
    wb.active["A1"] = "=1+1"
    path = save(wb, tmp_path / "formula.xlsx")
    for mode in ("excel", "full", "off"):
        sheet = sheetmosaic.read(path, recalc_on_load=mode, platform="mac")
        assert (sheet.cell(1, 1).value, sheet.cell(1, 1).kind) == (2, "number")
        assert sheet.notices == ()


def test_uncached_formulas_warn_when_xlrecalc_cannot_load(tmp_path, monkeypatch):
    def refuse(*args, **kwargs):
        raise xlrecalc.PackageError("refused")

    monkeypatch.setattr(xlrecalc, "Loader", refuse)
    wb = openpyxl.Workbook()
    wb.active["A1"] = "=1+1"
    sheet = sheetmosaic.read(save(wb, tmp_path / "formula.xlsx"), platform="mac")
    assert sheet.cell(1, 1).kind == "empty"
    assert len(sheet.warnings) == 1
    assert "1 formula cell(s) have no cached value" in sheet.warnings[0]
    assert "first: A1" in sheet.warnings[0]
    (notice,) = [n for n in sheet.notices if n.code == "value.not_computed"]
    assert "xlrecalc could not read the workbook: refused" in notice.message
    assert [str(r) for r in notice.cells] == ["A1"]


def test_sheet_selection(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = "Hidden"
    wb.active.sheet_state = "hidden"
    wb.create_sheet("Shown")["A1"] = "here"
    wb.create_sheet("Secret").sheet_state = "veryHidden"
    path = save(wb, tmp_path / "sheets.xlsx")
    with sheetmosaic.open(path, platform="mac") as book:
        assert book.sheet_names == ["Hidden", "Shown", "Secret"]
        assert book.sheet().name == "Shown"  # the active sheet is hidden
        assert book.sheet("Hidden").state == "hidden"
        assert book.sheet("Secret").state == "very_hidden"
        with pytest.raises(KeyError, match="no sheet named 'Missing'"):
            book.sheet("Missing")
        # Without case, as Excel compares sheet names; the sheet keeps the file's spelling.
        assert book.sheet("shown").name == "Shown"
        assert book.sheet("SECRET").state == "very_hidden"
    assert sheetmosaic.read(path, "hIDDEN", platform="mac").name == "Hidden"


def test_file_object_and_1904(tmp_path):
    wb = openpyxl.Workbook()
    wb.epoch = CALENDAR_MAC_1904
    wb.active["A1"] = 0
    wb.active["A1"].number_format = "yyyy-mm-dd"
    path = save(wb, tmp_path / "mac.xlsx")
    with path.open("rb") as handle:
        sheet = sheetmosaic.read(handle, platform="mac")
    assert sheet.date1904 is True
    assert sheet.cell(1, 1).value == 0


def test_sheet_data_replacement_helper(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    path = save(wb, tmp_path / "h.xlsx")
    rewrite(
        path,
        SHEET1,
        replace_sheet_data("<sheetData><row r='3'><c r='C3'><v>7</v></c></row></sheetData>"),
    )
    assert sheetmosaic.read(path, platform="mac").cell(3, 3).value == 7


def test_a_workbook_saved_by_excel():
    # Saved by Excel 16.114 for Mac from formulas (capture/excel_saved.py), so every value is
    # Excel's own cached result and the XML is Excel's own.
    path = Path(__file__).with_name("files") / "excel_formulas.xlsx"
    sheet = sheetmosaic.read(path, platform="mac")
    column = [(c.value, c.kind) for c in (row[0] for row in sheet.cells)]
    assert column == [
        ("", "text"),  # ="" is written <c t="str"><f>""</f><v/></c>
        (2, "number"),
        ("ab", "text"),
        (xlformat.ExcelError.DIV0, "error"),
        (0, "number"),
        (True, "bool"),
        (" ", "text"),
        (xlformat.ExcelError.NA, "error"),
        (60, "number"),  # =DATE(1900,2,29), the serial openpyxl would turn into 1900-02-28
    ]
    assert sheet.warnings == ()
    assert sheet.layout("none").cell(9, 1).text == "1900-02-29"


@pytest.mark.parametrize(
    ("text", "value"),
    [
        ("a_x000D_b", "a\rb"),
        ("a_x000d_b", "a\rb"),
        ("_x0041__x0042_", "AB"),
        ("_x005F_x0041_", "_x0041_"),
        ("_x041_", "_x041_"),
        ("_xZZZZ_", "_xZZZZ_"),
        ("no escape", "no escape"),
        ("_xD83D__xDE00_", "\U0001f600"),
        ("a_xD800_b", "a\ufffdb"),
    ],
)
def test_inline_text_is_decoded(tmp_path, text, value):
    path = save(openpyxl.Workbook(), tmp_path / "text.xlsx")
    cell = f'<c r="A1" t="inlineStr"><is><t>{text}</t></is></c>'
    rewrite(path, SHEET1, replace_sheet_data(f'<sheetData><row r="1">{cell}</row></sheetData>'))
    assert sheetmosaic.read(path, platform="mac").cell(1, 1).value == value


def test_a_cached_text_result_is_decoded(tmp_path):
    path = save(openpyxl.Workbook(), tmp_path / "text.xlsx")
    cell = '<c r="A1" t="str"><f>1</f><v>a_x000D_b</v></c>'
    rewrite(path, SHEET1, replace_sheet_data(f'<sheetData><row r="1">{cell}</row></sheetData>'))
    # A cached value Excel keeps (recalc_on_load="off"; under "excel" this file recalculates).
    assert sheetmosaic.read(path, recalc_on_load="off", platform="mac").cell(1, 1).value == "a\rb"


def test_a_shared_string_is_decoded(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    path = save(wb, tmp_path / "text.xlsx")
    link_shared_strings(path)
    replace_part(
        path, "xl/sharedStrings.xml", f"<sst {NS}><si><t>a_x000D_b</t></si></sst>".encode()
    )
    cell = '<c r="A1" t="s"><v>0</v></c>'
    rewrite(path, SHEET1, replace_sheet_data(f'<sheetData><row r="1">{cell}</row></sheetData>'))
    assert sheetmosaic.read(path, platform="mac").cell(1, 1).value == "a\rb"


@pytest.mark.parametrize("to", ["text", "rich", "html", "markdown", "csv", "tsv"])
def test_control_characters_reach_no_output(tmp_path, to):
    if to == "rich":
        pytest.importorskip("rich")
    path = save(openpyxl.Workbook(), tmp_path / "text.xlsx")
    cell = '<c r="A1" t="inlineStr"><is><t>a_x001B_[31m_xD800__x0007__x009B_b</t></is></c>'
    rewrite(path, SHEET1, replace_sheet_data(f'<sheetData><row r="1">{cell}</row></sheetData>'))
    sheet = sheetmosaic.read(path, platform="mac")
    assert "\x1b" in sheet.cell(1, 1).value  # the model keeps what the file says
    output = sheetmosaic.render(sheet, to)
    assert "[31m" in output
    assert not re.search("[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]", output)
    output.encode("utf-8")


@pytest.mark.parametrize("flag", ["b", "i", "strike"])
def test_a_fonts_flags_are_true_or_false_whatever_the_file_says(tmp_path, flag):
    # xlio reads a flag the file turns off (<b val="0"/>) apart from one it does not give (None);
    # the model's Font, which reaches xlformat's, holds True or False either way.
    wb = openpyxl.Workbook()
    for row, size in enumerate((11, 12, 13), 1):
        wb.active.cell(row, 1, "x").font = Font(sz=size)
    path = save(wb, tmp_path / "flags.xlsx")
    rewrite(path, "xl/styles.xml", replace_once('<sz val="12"', f'<{flag}/><sz val="12"'))
    rewrite(path, "xl/styles.xml", replace_once('<sz val="13"', f'<{flag} val="0"/><sz val="13"'))
    sheet = sheetmosaic.read(path)
    name = {"b": "bold", "i": "italic", "strike": "strike"}[flag]
    found = [getattr(sheet.cell(row, 1).font, name) for row in (1, 2, 3)]
    assert found == [False, True, False]
    assert all(type(value) is bool for value in found)
