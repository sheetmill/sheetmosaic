"""The HTML backend: static markup drawn from excel mode's geometry (ARCHITECTURE.md §7.3)."""

import re

import openpyxl
import pytest
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Font, PatternFill

import sheetmosaic
from sheetmosaic.backends import HTMLBackend
from tests.workbooks import save

LONG = "a long text value that spills"


def page(tmp_path, build, ref=None, **options):
    wb = openpyxl.Workbook()
    wb.active.title = "S & P"
    build(wb.active)
    sheet = sheetmosaic.read(save(wb, tmp_path / "book.xlsx"), ref=ref, platform="mac")
    return sheetmosaic.render(sheet, HTMLBackend(**options))


def tds(text, row=0):
    """The <td> elements of one body row."""
    rows = re.findall(r"<tr style[^>]*>(.*?)</tr>", text)
    return re.findall(r"<td.*?</td>", rows[row])


def test_page_and_fragment(tmp_path):
    whole = page(tmp_path, lambda ws: ws.cell(1, 1, 1))
    assert whole.startswith("<!doctype html>\n")
    assert "<title>S &amp; P</title>" in whole
    assert whole.endswith("</body>\n</html>\n")
    assert "<script" not in whole
    part = page(tmp_path, lambda ws: ws.cell(1, 1, 1), fragment=True)
    assert part.startswith("<style>\n.sheetmosaic {")
    assert '<div class="sheetmosaic" data-color-scheme="light">' in part
    assert "<html" not in part


def test_geometry_in_whole_pixels(tmp_path):
    # Positions are rounded from points (x 4/3) and sizes are their differences: 53 pt columns
    # are 71, 70 and 71 px, so nothing accumulates (ARCHITECTURE.md §7.3).
    text = page(tmp_path, lambda ws: ws.cell(1, 1, 1), ref="A1:C2")
    assert re.findall(r'<col style="width:(\d+)px">', text) == ["71", "70", "71"]
    assert "style=\"width:213px;font:11pt 'sheetmosaic-sans', sans-serif\"" in text
    assert re.findall(r'<tr style="height:(\d+)px">', text) == ["20", "20"]


def test_spill_fills_and_gridlines(tmp_path):
    def build(ws):
        ws["A1"] = LONG
        ws["B1"].fill = PatternFill("solid", fgColor="FFFFFF00")

    cells = tds(page(tmp_path, build, ref="A1:D2"))
    # B is crossed by A's text and filled: its fill covers its own and C's left gridline.
    assert (
        cells[1] == '<td class="sm-crossed" style="background:#FFFF00;border-color:#FFFF00"></td>'
    )
    assert cells[2].startswith('<td class="sm-crossed" style="border-left-color:#FFFF00">')
    assert cells[3] == "<td></td>"
    below = tds(page(tmp_path, build, ref="A1:D2"), row=1)
    assert below[1] == '<td style="border-top-color:#FFFF00"></td>'
    # The text is a run inside A at A's left inset (3 pt, 4 px). It lies inside its clip window
    # over B and C, so it needs no clip span; the baseline is 12 pt (16 px) down, less
    # Calibri's 0.8418 em.
    assert cells[0].startswith('<td><span class="sm-run" style="left:4px;top:3.654px')


def test_anchors(tmp_path):
    def build(ws):
        ws["A1"] = 7  # right-aligned, inside its window: anchored by its end from the page's edge
        ws["B1"] = "c"
        ws["B1"].alignment = Alignment(horizontal="center")
        ws["A2"] = 1
        ws["B2"] = LONG  # right-aligned and blocked by A2: clipped, anchored by its end
        ws["B2"].alignment = Alignment(horizontal="right")
        ws["A3"] = "x"
        ws["A3"].font = Font(name="Arial")  # drawn in Arial, fitted: inside, so not clipped
        ws["A4"] = "x\u6f22"  # a character the bundled face lacks: unfitted, always clipped

    text = page(tmp_path, build, ref="A1:B4")
    a, b = tds(text)
    # The page is 142 px wide; the 7 ends 2 pt (to 68 px) before B's gridline: 142 - 68 = 74.
    assert a.startswith('<td><span class="sm-run" style="right:74px;')
    assert 'class="sm-run sm-center" style="left:' in b
    blocked = tds(text, 1)[1]
    assert '<span class="sm-clip" style="left:72px;top:21px;width:69px;height:19px">' in blocked
    # 2 pt before the next gridline: 141 px less the rounded end, 139 px
    assert 'class="sm-run" style="right:2px;' in blocked
    assert '<span class="sm-clip"' not in tds(text, 2)[0]
    assert "font:11pt/1 'Arial', 'Liberation Sans'" in tds(text, 2)[0]
    assert '<span class="sm-clip"' in tds(text, 3)[0]


def test_runs_are_scaled_to_excels_width(tmp_path):
    # Excel for Mac draws a Calibri 11 digit 6 pt wide; the bundled face's advance is Calibri's,
    # 1038/2048 em, 5.575 pt, so eight digits are scaled by 48 / 44.60 (§7.3). Arial draws in
    # itself, fitted to Excel's width for it; text outside printable ASCII is fitted too.
    def build(ws):
        ws["A1"] = "00000000"
        ws["A2"] = "00000000"
        ws["A2"].font = Font(name="Arial")
        ws["A3"] = "<é&>"
        ws["A4"] = "\u6f22\u5b57"  # characters the bundled face lacks: drawn unfitted

    text = page(tmp_path, build, ref="A1:A4")
    assert 'transform:scaleX(1.0762)">' in tds(text)[0]  # the class gives the origin, 0 0
    assert "letter-spacing" not in text
    arial = tds(text, 1)[0]
    assert "font:11pt/1 'Arial', 'Liberation Sans', Arimo, Helvetica, sans-serif" in arial
    assert "scaleX(" in arial
    third = tds(text, 2)[0]
    assert "scaleX(" in third
    assert "&lt;é&amp;&gt;</span>" in third
    assert "scaleX(" not in tds(text, 3)[0]


def test_a_run_past_the_limits_is_made_smaller_or_left_short(tmp_path):
    from sheetmosaic import _fit

    squeezed = _fit.fit(50.0, 100.0, 11.0)  # half the width: 0.88, then a smaller size
    assert (squeezed.scale, squeezed.width) == (_fit.SQUEEZE, 50.0)
    assert squeezed.size == pytest.approx(11.0 * 0.5 / _fit.SQUEEZE)
    stretched = _fit.fit(100.0, 50.0, 11.0)  # twice the width: 1.12, and left short
    assert (stretched.scale, stretched.size, stretched.width) == (
        _fit.STRETCH,
        11.0,
        56.00000000000001,
    )
    within = _fit.fit(95.0, 100.0, 11.0)
    assert (within.scale, within.size, within.width) == (0.95, 11.0, 95.0)
    assert not _fit.fit(50.0, None, 11.0).exact


def test_merges_span(tmp_path):
    def build(ws):
        ws["A1"] = "merged"
        ws.merge_cells("A1:B2")

    text = page(tmp_path, build, ref="A1:C2")
    first, second = tds(text), tds(text, 1)
    assert first[0].startswith('<td colspan="2" rowspan="2">')
    assert len(first) == 2
    assert len(second) == 1  # A2 and B2 are covered


def test_headings_and_color_scheme(tmp_path):
    text = page(
        tmp_path,
        lambda ws: ws.cell(1, 1, 1),
        ref="A1:B1",
        column_headings=True,
        row_headings=True,
        color_scheme="dark",
    )
    assert 'data-color-scheme="dark"' in text
    assert '<th class="sm-corner"></th><th class="sm-colhead" scope="col">A</th>' in text
    assert '<th class="sm-rowhead" scope="row">1</th>' in text
    assert "#ffffff" in text  # the paper stays white
    with pytest.raises(ValueError, match="color_scheme"):
        HTMLBackend(color_scheme="auto")  # type: ignore[arg-type]


def test_hidden_gridlines(tmp_path):
    def build(ws):
        ws["A1"] = 1
        ws.sheet_view.showGridLines = False

    assert '<div class="sheetmosaic sm-nogrid"' in page(tmp_path, build)


def test_needs_excel_mode(tmp_path):
    sheet = sheetmosaic.read(save(openpyxl.Workbook(), tmp_path / "e.xlsx"), platform="mac")
    with pytest.raises(ValueError, match="excel mode"):
        HTMLBackend().render(sheet.layout("characters"), __import__("io").StringIO())
    assert sheetmosaic.render(sheet.layout("characters"), "html").startswith("<!doctype html>")


def test_right_aligned_runs_are_anchored_by_their_end(tmp_path):
    # Another font than Calibri changes where right-aligned text starts, never where it ends:
    # every right-aligned run is placed with right:, clipped or not.
    def build(ws):
        for row in range(1, 6):
            ws.cell(row, 2, 10 ** (row + 3))  # numbers of 5 to 9 digits
        ws["A6"] = 1
        ws["B6"] = LONG
        ws["B6"].alignment = Alignment(horizontal="right")  # blocked by A6: clipped

    text = page(tmp_path, build, ref="A1:C6")
    styles = re.findall(r'<span class="sm-run" style="([^"]*)"', text)
    assert len(styles) == 7
    assert all(style.startswith("right:") for style in styles[:5] + styles[6:])


def test_the_bundled_face_is_embedded_by_slice_linked_or_left_out(tmp_path):
    # Each page embeds only the slices and styles its text uses; "link" links the same slices
    # under font_url; "none" writes no rule and names the workbook's own face (§7.3).
    def build(ws):
        ws["A1"] = "plain"
        ws["A2"] = "\u03a9"  # Greek
        ws["A2"].font = Font(bold=True)

    text = page(tmp_path, build)
    faces = re.findall(r"@font-face \{[^}]*\}", text)
    assert len(faces) == 2
    assert all(
        'font-family: "sheetmosaic-sans"; src: url("data:font/woff2;base64,' in f for f in faces
    )
    assert "font-weight: 400; font-style: normal;" in faces[1]
    assert "U+20-7E" in faces[1]
    assert "font-weight: 700" in faces[0]
    assert "U+1F00" in faces[0]
    linked = page(tmp_path, build, fonts="link", font_url="fonts/")
    assert 'src: url("fonts/sheetmosaic-sans-bold-greek.woff2") format("woff2")' in linked
    assert 'src: url("fonts/sheetmosaic-sans-regular-latin.woff2") format("woff2")' in linked
    assert linked.count("unicode-range") == 2
    assert "base64" not in linked
    none = page(tmp_path, build, fonts="none")
    assert "@font-face" not in none
    assert "font:11pt 'Calibri', sans-serif" in none
    assert "scaleX(" not in none


def test_font_files_hold_each_style_and_the_license():
    from sheetmosaic.backends.html import font_files

    files = font_files()
    from sheetmosaic import _bundled_font

    styles = ("regular", "bold", "italic", "bold_italic")
    slices = [f"sheetmosaic-sans-{s}-{k}.woff2" for s in styles for k in _bundled_font.SLICES]
    assert sorted(files) == sorted(["NOTICE", "OFL.txt", *slices])
    assert all(files[n][:4] == b"wOF2" for n in files if n.endswith(".woff2"))
    assert b'Reserved Font Name "Carlito"' in files["OFL.txt"]
    assert b"Sheetmosaic Sans" in files["NOTICE"]


def test_a_font_url_is_escaped_in_the_style_sheet_as_a_mapped_file_is():
    from sheetmosaic.backends.html._css import font_faces, mapped_font_faces

    given = 'a"b\\c/'
    (rule,) = font_faces([("regular", "latin")], "link", given).splitlines()
    assert 'url("a\\"b\\\\c/sheetmosaic-sans-regular-latin.woff2")' in rule
    assert 'url("a\\"b\\\\c/f.woff2")' in mapped_font_faces({"Calibri": given + "f.woff2"})


def test_a_font_url_cannot_end_the_style_sheet():
    from sheetmosaic.backends.html._css import font_faces, mapped_font_faces

    given = "a</style><script>x</script>\n/"
    for css in (
        font_faces([("regular", "latin")], "link", given),
        mapped_font_faces({"Calibri": given + "f.woff2"}),
    ):
        assert "<" not in css
        assert "\\3c /style>\\3c script>x\\3c /script>\\a /" in css
        assert css.count("\n") == 1  # the rule's own end


def test_a_mapped_face_is_named_as_the_caller_says_and_drawn_unfitted(tmp_path):
    def build(ws):
        ws["A1"] = "mapped"
        ws["A2"] = "file"
        ws["A2"].font = Font(name="Aptos")

    text = page(tmp_path, build, font_faces={"Calibri": "Inter, sans-serif", "Aptos": "f/a.woff2"})
    assert "font:11pt Inter, sans-serif" in text
    assert re.search(
        r'@font-face \{ font-family: "sheetmosaic-map-[0-9a-f]{10}"; src: url\("f/a.woff2"\); \}',
        text,
    )
    assert "scaleX(" not in text


OLD = "s" + "p-"  # spelled so that the guard in tests/test_docs.py does not find it here
FORMER_PREFIX = re.compile(
    rf"""(?:class="[^"]*(?<![\w-]){OLD}|id="{OLD}|href="#{OLD}|[.#]{OLD}[\w{{-]|\[(?:id|class)[\^|*]?="{OLD})"""
)
"""A class, id, link or selector under the prefix the HTML hooks had up to 0.9.0 (now ``sm-``)."""


def test_no_class_or_id_carries_the_former_prefix(tmp_path):
    # The class names and ids are assembled at run time (``sm-f-a-``, ``sm-<n>-<cell>``), which a
    # scan of the source cannot see: render a page that draws most of them and read the output.
    from openpyxl.comments import Comment
    from openpyxl.formatting.rule import DataBarRule
    from openpyxl.styles import Border, Side
    from openpyxl.worksheet.hyperlink import Hyperlink

    wb = openpyxl.Workbook()
    first = wb.active
    first.title = "Summary"
    first.sheet_properties.tabColor = "4472C4"
    first["A1"] = "See the detail"
    first["A1"].hyperlink = Hyperlink(ref="A1", location="Detail!B2")
    first["A1"].font = Font(underline="double", strike=True)
    first["B2"] = LONG
    first["B2"].hyperlink = Hyperlink(ref="B2", location="C3")  # a cell on the same page
    first["B3"] = 3
    first["B3"].fill = PatternFill("darkGray", fgColor="FF0000")
    first["C3"] = 4
    first["C3"].border = Border(left=Side("thick"), bottom=Side("dashed"))
    first["C4"] = "note"
    first["C4"].comment = Comment("a note", "author")
    first.conditional_formatting.add("B3:C3", DataBarRule("min", None, "max", None, color="638EC6"))
    first.auto_filter.ref = "B2:C3"
    first.row_dimensions.group(5, 6, outline_level=1)
    first.freeze_panes = "B2"
    first.sheet_view.showGridLines = False
    detail = wb.create_sheet("Detail")
    detail["B2"] = 42
    wb.create_sheet("Hidden").sheet_state = "hidden"
    path = save(wb, tmp_path / "book.xlsx")
    pages = [
        sheetmosaic.render_workbook(
            path,
            hidden_sheets=True,
            notes="all",
            on_notice="ignore",
            column_headings=True,
            row_headings=True,
            notices=True,
        ),
        sheetmosaic.render(path, HTMLBackend(notices=True), on_notice="ignore"),
    ]
    for text in pages:
        assert text is not None
        assert 'class="sheetmosaic' in text
        assert re.search(r'(?:class|id)="sm-', text)
        assert FORMER_PREFIX.findall(text) == []
    # The pattern finds each form it is meant to.
    for stray in (
        f'<i class="x {OLD}rule">',
        f'id="{OLD}2-B2"',
        f'href="#{OLD}1"',
        f".{OLD}area {{",
        f"#{OLD}1 ",
    ):
        assert FORMER_PREFIX.search(stray), stray
    assert not FORMER_PREFIX.search(f'class="sm-rule w{OLD}x"')


def test_a_runs_font_keeps_the_line_height_its_baseline_is_placed_by(tmp_path):
    # The font shorthand resets line-height to normal, which would move the baseline off the 1 em
    # line box the run's top is computed from (by 0.11 em in the bundled face): a run sets 1,
    # a rich-text span 0, inside the shorthand itself.
    def build(ws):
        ws["A1"] = "bold"
        ws["A1"].font = Font(bold=True)
        ws["A2"] = CellRichText(["plain ", TextBlock(InlineFont(b=True, sz=14), "big")])

    text = page(tmp_path, build)
    assert "font:bold 11pt/1 'sheetmosaic-sans', sans-serif" in text
    assert "font:bold 14pt/0 'sheetmosaic-sans'" in text or "font:11pt/0 " in text
    assert not re.search(r"<span[^>]*font:[^;\"]*\d+pt '", text)  # every run's font sets one
