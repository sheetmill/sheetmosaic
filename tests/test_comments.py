"""Notes and threaded comments in the read model (``Sheet.comments``, ARCHITECTURE.md §4.23)."""

import pytest

import sheetmosaic

openpyxl = pytest.importorskip("openpyxl")

from capture.notes import Note, Run, Thread, add_notes  # noqa: E402

from tests.workbooks import rewrite, save  # noqa: E402


def _book(tmp_path, *notes, cells=("A1",)):
    wb = openpyxl.Workbook()
    for cell in cells:
        wb.active[cell] = 1
    path = save(wb, tmp_path / f"notes{len(list(tmp_path.iterdir()))}.xlsx")
    add_notes(path, list(notes))
    return path


def test_a_note_reads_with_its_runs_and_its_box(tmp_path):
    path = _book(tmp_path, Note("C3", (Run("Ann:", bold=True), Run("\ntext", font="Arial",
                                                                   size=12, color="C00000")),
                                visible=True, anchor=(3, 15, 1, 10, 5, 15, 5, 4)))  # fmt: skip
    [note] = sheetmosaic.read(path).comments
    assert (note.ref, note.author, note.author_id, note.visible) == ("C3", "Ann", 0, True)
    assert note.anchor == (3, 15, 1, 10, 5, 15, 5, 4)
    assert [(s.text, s.font.name, s.font.size, s.font.bold) for s in note.text] == [
        ("Ann:", "Tahoma", 9.0, True), ("\ntext", "Arial", 12.0, False)]  # fmt: skip
    assert note.text[1].font.color == "C00000"
    assert note.attributes["fillcolor"] == "#ffffe1"
    assert note.shadow == {"on": "t", "color": "black", "obscured": "t"}
    assert note.stroke is None


def test_a_note_without_an_anchor_or_a_box(tmp_path):
    path = _book(tmp_path, Note("B2", (Run("x"),), shadow=False))
    [note] = sheetmosaic.read(path).comments
    assert (note.anchor, note.visible, note.shadow) == (None, False, None)
    assert note.style.startswith("position:absolute;margin-left:59.25pt")
    # a note whose VML shape is missing reads with no box
    button = 'ObjectType="Button"'
    rewrite(path, "xl/drawings/vmlDrawing1.vml", lambda t: t.replace('ObjectType="Note"', button))
    [bare] = sheetmosaic.read(path).comments
    assert (bare.anchor, bare.style, bare.attributes) == (None, None, {})


def test_a_run_without_properties_takes_the_normal_font(tmp_path):
    path = _book(tmp_path, Note("B2", (Run("plain"),)))
    rewrite(path, "xl/comments1.xml",
            lambda t: t.replace(t[t.index("<r>"):t.index("<t ")], "<r>"))  # fmt: skip
    sheet = sheetmosaic.read(path)
    [span] = sheet.comments[0].text
    assert (span.text, span.font) == ("plain", sheet.normal_font)


def test_a_thread_reads_in_order_beside_its_placeholder_note(tmp_path):
    path = _book(tmp_path, Note("C3", thread=Thread((("Ann", "first"), ("Bob", "reply")),
                                                    done=True)))  # fmt: skip
    sheet = sheetmosaic.read(path)
    [placeholder] = sheet.comments
    first, reply = sheet.threaded_comments
    assert placeholder.author == f"tc={first.id}" == f"tc={placeholder.uid}"
    assert (first.text, first.person.display_name, first.done, first.parent_id) == (
        "first", "Ann", True, None)  # fmt: skip
    assert (reply.text, reply.person.display_name, reply.parent_id) == ("reply", "Bob", first.id)


def test_a_sheet_without_notes_has_none(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    sheet = sheetmosaic.read(save(wb, tmp_path / "plain.xlsx"))
    assert (sheet.comments, sheet.threaded_comments) == ((), ())


def test_a_note_on_a_reference_that_is_no_cell_reads_without_a_box(tmp_path):
    path = _book(tmp_path, Note("B2", (Run("x"),)))
    rewrite(path, "xl/comments1.xml", lambda t: t.replace('ref="B2"', 'ref="B2:C3"'))
    [note] = sheetmosaic.read(path).comments
    assert (note.ref, note.anchor, note.attributes) == ("B2:C3", None, {})


def _laid_out(tmp_path, option, platform="mac"):
    path = _book(tmp_path,
                 Note("B2", (Run("shown"),), visible=True, anchor=(2, 15, 0, 10, 4, 15, 4, 4)),
                 Note("D2", (Run("hidden"),), anchor=(4, 15, 0, 10, 6, 15, 4, 4)),
                 Note("F2", thread=Thread((("Ann", "a thread"),))), cells=("A1", "H9"))  # fmt: skip
    return sheetmosaic.read(path, platform=platform).layout("excel", notes=option)


def test_the_notes_option_chooses_what_is_laid_out(tmp_path):
    assert _laid_out(tmp_path, "off").notes == ()
    shown = {(d.row, d.column): d for d in _laid_out(tmp_path, "shown").notes}
    assert [(k, d.mark, d.box is not None, d.shown) for k, d in shown.items()] == [
        ((2, 2), "note", True, True), ((2, 4), "note", False, False),
        ((2, 6), "thread", False, False)]  # fmt: skip
    hover = {(d.row, d.column): d for d in _laid_out(tmp_path, "hover").notes}
    assert (hover[2, 4].box is not None, hover[2, 4].shown) == (True, False)
    every = _laid_out(tmp_path, "all").notes
    assert [d.shown for d in every if d.comment is not None] == [True, True]
    thread = shown[2, 6]
    assert [c.text for c in thread.thread] == ["a thread"]
    assert thread.comment is None  # its placeholder note draws nothing


def test_a_note_lays_out_in_the_platforms_sizes(tmp_path):
    mac = _laid_out(tmp_path, "shown", "mac").notes[0]
    windows = _laid_out(tmp_path, "shown", "windows").notes[0]
    assert (mac.mark_size, windows.mark_size) == (6.0, 4.5)
    # the anchor's 15 and 10 pixels: points on the Mac, three quarters of one on Windows
    assert mac.box[:2] == (2 * 53 + 15, 0 + 10)
    assert windows.box[:2] == (2 * 48 + 11.25, 0 + 7.5)
    assert mac.line == (2 * 53, 15.0, mac.box[0], mac.box[1])  # from B2's top-right corner


def test_an_unknown_notes_option_is_refused(tmp_path):
    with pytest.raises(ValueError, match="unknown notes"):
        _laid_out(tmp_path, "some")


def test_a_style_length_past_a_float_is_left_out(tmp_path):
    # 1e400 pt is infinite as a float: the box would have no pixels, so the note has none
    path = _book(tmp_path, Note("B2", (Run("x"),), visible=True,
                                style="margin-left:1e400pt;margin-top:1pt;width:9pt;height:9pt"),
                 cells=("A1", "C3"))  # fmt: skip
    rendered = sheetmosaic.read(path).layout("excel", notes="shown")
    assert rendered.notes[0].box == (0.0, 1.0, 9.0, 9.0)  # the margin left out: 0
    sheetmosaic.render(rendered, "html", on_notice="ignore")


def _codes(rendered, backend="html"):
    from sheetmosaic.backends import get_backend

    return {n.code: n for n in sheetmosaic.notices(rendered, get_backend(backend))}


def test_notes_are_reported_by_the_option_that_leaves_them_out(tmp_path):
    off = _codes(_laid_out(tmp_path, "off"))["comment.off"]
    assert (off.outcome, off.reason, off.count) == ("omitted", "option", 3)  # 2 notes, 1 thread
    shown = _codes(_laid_out(tmp_path, "shown"))
    assert (shown["comment"].count, shown["comment.threaded"].count) == (2, 1)
    assert "comment.off" not in shown
    text = _codes(sheetmosaic.read(tmp_path / "notes0.xlsx").layout("characters", notes="all"),
                  "text")  # fmt: skip
    assert (text["comment"].outcome, text["comment"].count) == ("approximated", 2)  # listed


def test_notes_past_the_used_range_extend_it_under_the_option(tmp_path):
    # As in note_marks: notes on empty cells away from the data
    path = _book(tmp_path, Note("B2", (Run("x"),)), Note("J20", (Run("y"),)),
                 Note("L3", thread=Thread((("Ann", "z"),))), cells=("D4", "E5"))  # fmt: skip
    data = tmp_path / "data.xlsx"  # the same notes on a sheet whose data runs A1 to Z30
    data.write_bytes(_book(tmp_path, Note("B2", (Run("x"),)), Note("J20", (Run("y"),)),
                           cells=("A1", "D4", "E5", "Z30")).read_bytes())  # fmt: skip
    sheet = sheetmosaic.read(path)
    assert _codes(sheet.layout("excel"))["comment.off"].count == 3  # every note of the sheet
    rendered = sheet.layout("excel", notes="shown")
    assert [(d.row, d.column) for d in rendered.notes] == [(2, 2), (20, 10), (3, 12)]
    assert (rendered.rows[0].index, rendered.rows[-1].index) == (2, 20)
    assert (rendered.columns[0].index, rendered.columns[-1].index) == (2, 12)
    asked = sheetmosaic.read(data, ref="D4:E5")  # a range cutting through the data leaves them out
    assert asked.layout("excel", notes="shown").notes == ()


def test_html_draws_marks_and_boxes_and_hides_the_others_until_hover(tmp_path):
    import base64
    import re

    page = sheetmosaic.render(_laid_out(tmp_path, "hover"), "html", on_notice="ignore")
    marks = re.findall(r'<img class="sp-mark" alt="" src="data:image/svg\+xml;base64,([^"]+)" '
                       r'style="[^"]*width:(\d+)px;height:(\d+)px">', page)  # fmt: skip
    svgs = [base64.b64decode(m[0]).decode() for m in marks]
    # a note's triangle and a thread's flag, 6 and 8 pt on the Mac: 8 and 11 px
    assert [(m[1], 'fill="#FF0000"' in s) for m, s in zip(marks, svgs, strict=True)] == [
        ("8", True), ("8", True), ("11", False)]  # fmt: skip
    assert 'fill="#6B67DA"' in svgs[2]
    assert all('shape-rendering="crispEdges"' in s for s in svgs)
    assert page.count('class="sp-note-box"') == 2
    assert page.count('<div class="sp-hover">') == 1  # D2's box, which the file does not show
    assert "a thread" not in page  # a thread's comments are not drawn
    off = sheetmosaic.render(_laid_out(tmp_path, "off"), "html", on_notice="ignore")
    assert "sp-mark" not in off.split("</style>", 1)[1]


def test_text_outputs_list_the_notes_after_the_table(tmp_path):
    path = _book(tmp_path, Note("B2", (Run("Ann:", bold=True), Run("\nfirst line\nsecond"),)),
                 Note("C3", thread=Thread((("Ann", "a thread"), ("Bob", "a reply")), done=True)),
                 cells=("A1", "D4"))  # fmt: skip
    sheet = sheetmosaic.read(path)
    text = sheetmosaic.render(sheet.layout("characters", notes="shown"), "text", on_notice="ignore")
    assert text.splitlines()[-2:] == [
        "B2  Ann: first line second", "C3  Ann: a thread | Bob: a reply (resolved)"]  # fmt: skip
    markdown = sheetmosaic.render(sheet.layout("characters", notes="all"), "markdown",
                                on_notice="ignore")  # fmt: skip
    listed = markdown.splitlines()[-2:]
    assert listed[0] == "- B2: Ann: first line second"
    assert listed[1].startswith("- C3: Ann: a thread ")
    assert listed[1].endswith("(resolved)")
    off = sheetmosaic.render(sheet.layout("characters"), "text", on_notice="ignore")
    assert "first line" not in off
    found = _codes(sheet.layout("characters", notes="shown"), "text")
    assert (found["comment"].outcome, found["comment.threaded"].count) == ("approximated", 1)
    csv = _codes(sheet.layout("none", notes="shown"), "csv")
    assert csv["comment"].reason == "not_representable"
    pytest.importorskip("rich")
    shown = sheetmosaic.render(
        sheet.layout("characters", notes="shown"), "rich", on_notice="ignore"
    )
    assert "B2  Ann: first line second" in shown


def _cuts(rendered):
    return [(n.outcome, n.cells) for n in rendered.notices if n.code == "comment.cut"]


def test_a_box_without_an_anchor_is_placed_from_the_sheets_corner_in_any_range(tmp_path):
    # openpyxl's box: no anchor, its style's margins from the sheet's corner (note_boxes)
    style = "margin-left:150pt;margin-top:40pt;width:108pt;height:59.25pt"
    wb = openpyxl.Workbook()
    for cell in ("A1", "H20"):
        wb.active[cell] = 1
    wb.active.column_dimensions["A"].width = 20  # the columns and rows before the range at
    wb.active.row_dimensions[1].height = 30  # their own sizes, not the default's
    wb.active.column_dimensions["B"].hidden = True
    path = save(wb, tmp_path / "sized.xlsx")
    add_notes(
        path,
        [
            Note("D3", (Run("x"),), visible=True, style=style),
            Note("E4", (Run("y"),), visible=True, anchor=(0, 10, 0, 5, 5, 0, 6, 0)),
        ],
    )
    whole = sheetmosaic.read(path, platform="mac").layout("excel", notes="shown")
    part = sheetmosaic.read(path, ref="C2:H20", platform="mac").layout("excel", notes="shown")
    x = next(c.x_pt for c in whole.columns if c.index == 3)
    y = next(r.y_pt for r in whole.rows if r.index == 2)  # C2 on the whole sheet
    a = next(c.width_pt for c in whole.columns if c.index == 1)
    assert (x, y) == (a, 30.0)  # A at its own width, B hidden: no default sizes
    assert a > 53
    assert whole.notes[0].box == (150.0, 40.0, 108.0, 59.25)
    assert part.notes[0].box == (150.0 - x, 40.0 - y, 108.0, 59.25)
    # an anchor on A1, before the range: placed on the whole sheet, drawn as far as C2's edge
    assert whole.notes[1].box[:2] == (10.0, 5.0)
    assert part.notes[1].box[:2] == (10.0 - x, 5.0 - y)
    assert [str(c) for _, cells in _cuts(part) for c in cells] == ["E4"]
    page = sheetmosaic.render(part, "html", on_notice="ignore")
    assert 'class="sp-note-box"' in page


def test_a_box_the_range_cuts_is_drawn_cut_and_reported(tmp_path):
    cut = Note("D4", (Run("cut"),), visible=True, anchor=(4, 15, 2, 10, 9, 15, 6, 4))
    outside = Note("E5", (Run("out"),), visible=True, anchor=(9, 0, 9, 0, 11, 0, 12, 0))
    styled = Note("D5", (Run("style"),), visible=True,
                  style="margin-left:0pt;margin-top:0pt;width:20pt;height:10pt")  # fmt: skip
    path = _book(tmp_path, cut, outside, styled, cells=("A1", "Z30"))
    rendered = sheetmosaic.read(path, ref="C3:F8").layout("excel", notes="shown")
    draws = {(d.row, d.column): d for d in rendered.notes}
    assert draws[4, 4].box is not None  # reaches past column F: drawn as far as the edge
    assert draws[5, 5].box is None  # wholly outside: the mark alone
    assert draws[5, 5].mark == "note"
    assert draws[5, 4].box is None  # above and left of C3, from the sheet's corner
    assert [(o, [str(c) for c in cells]) for o, cells in _cuts(rendered)] == [
        ("approximated", ["D4"]), ("omitted", ["D5:E5"])]  # fmt: skip
    # a note on a cell the range leaves out is left out with its cell: no notice
    narrow = sheetmosaic.read(path, ref="D4:D4").layout("excel", notes="shown")
    assert [(d.row, d.column) for d in narrow.notes] == [(4, 4)]
