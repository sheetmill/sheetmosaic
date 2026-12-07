"""The capture suites ``note_marks`` and ``note_boxes`` (ARCHITECTURE.md §4.23), without Excel:
the workbooks read back through xlio as built."""

from pathlib import Path

import pytest

pytest.importorskip("openpyxl")

import xlio
from capture import note_boxes, note_marks


@pytest.fixture(scope="module", params=[note_marks, note_boxes], ids=lambda m: m.__name__)
def read(request, tmp_path_factory):
    suite = request.param
    path = tmp_path_factory.mktemp(suite.__name__.rsplit(".", 1)[1]) / "notes.xlsx"
    suite.build(path)
    with xlio.open(path) as book:
        sheet = book.sheets[0] if hasattr(book, "sheets") else book.sheet(book.sheet_names[0])
        yield suite, sheet.comments, sheet.threaded_comments, sheet.legacy_drawing


def test_every_note_and_thread_reads_back(read):
    suite, comments, threads, vml = read
    notes = [case.note for case in suite.CASES]
    assert [c.ref for c in comments] == [n.ref for n in notes]
    threaded = [n for n in notes if n.thread is not None]
    assert [t.ref for t in threads] == [n.ref for n in threaded for _ in n.thread.comments]
    # a thread's placeholder note is by tc={id}, its uid the thread's first comment's id
    by_ref = {c.ref: c for c in comments}
    for thread in (t for t in threads if t.parent_id is None):
        assert by_ref[thread.ref].author == f"tc={thread.id}"
        assert by_ref[thread.ref].uid == thread.id
    replies = [t for t in threads if t.parent_id is not None]
    assert all(t.person is not None for t in threads)
    assert len(replies) == sum(len(n.thread.comments) - 1 for n in threaded)
    assert len(vml.shapes) == len(notes)


def test_each_shown_note_is_visible_and_anchored_as_written(read):
    suite, _, _, vml = read
    for case, shape in zip(suite.CASES, vml.shapes, strict=True):
        assert shape.visible == case.note.visible, case.name
        anchor = case.note.anchor
        assert (tuple(shape.anchor) if shape.anchor else None) == anchor, case.name


# --- the captures (tests/captures/note_marks.tsv, note_boxes.tsv and their Windows twins)

COLUMN_PT = {"mac": 53.0, "windows": 48.0}
"""A default column on each platform (rows are 15 pt on both)."""
ANCHOR_PIXEL = {"mac": 1.0, "windows": 0.75}
"""Points in an ``x:Anchor`` pixel: captured, the boxes on each platform."""
MARK = {"mac": (6.0, 8.0), "windows": (4.5, 6.0)}
"""A note's triangle and a thread's mark, in points across (captured, ``note_marks``)."""


def _rows(name, platform):
    folder = Path(__file__).parent / "captures" / ("windows" if platform == "windows" else "")
    lines = [
        line.split("\t")
        for line in (folder / f"{name}.tsv").read_text(encoding="utf-8").splitlines()
        if not line.startswith("#")
    ]
    return [dict(zip(lines[0], line, strict=True)) for line in lines[1:]]


def _found(rows, case, ink, zoom=None):
    for row in rows:
        if row["case"] == case and row["ink"] == ink and zoom in (None, row.get("zoom")):
            return row if int(row["pixels"]) else None
    raise KeyError((case, ink))


def _edges(row):
    return tuple(float(row[e]) for e in ("left", "top", "right", "bottom"))


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_notes_mark_sits_in_its_cells_top_right_corner_and_zooms(platform):
    rows = _rows("note_marks", platform)
    note, thread = MARK[platform]
    width = COLUMN_PT[platform]
    for zoom in ("100", "200"):
        cases = (("plain", 3, 30), ("over a fill", 5, 30), ("over right-aligned text", 7, 30),
                 ("in a 30 pt row", 3, 75))  # fmt: skip
        for case, cell, row_top in cases:
            left, top, right, bottom = _edges(_found(rows, case, "FF0000", zoom))
            # against the right edge; in a filled cell, which hides its gridline, a device pixel
            # short of it on Windows (0.67 pt), less on the Mac (0.39)
            assert abs(right - cell * width) <= 0.75, (zoom, case)
            assert abs(right - left - note) <= 0.6, (zoom, case)
            assert abs(bottom - top - note) <= 0.6, (zoom, case)
            assert 0 <= top - row_top <= 1, (zoom, case)  # under the top gridline
        for case, cell, color in (("open", 5, None), ("resolved", 7, "797472"),
                                  ("with a reply", 9, None)):  # fmt: skip
            found = _found(rows, case, color or "ink", zoom)
            left, top, right, bottom = _edges(found)
            assert abs(right - cell * width) <= 0.5, (zoom, case)
            assert abs(right - left - thread) <= 0.6, (zoom, case)
            assert _found(rows, case, "FF0000", zoom) is None, (zoom, case)  # not a note's
    # an open thread's mark: purple on the Mac, a pinker purple on Windows
    open_ink = _found(rows, "open", "ink", "100")["median"]
    assert open_ink == {"mac": "6B67DA", "windows": "BD67C9"}[platform]


def _anchor_box(ref, platform, hidden=22):
    """A note's box per the suite's anchor, an anchor pixel at the platform's points."""
    letters = ref.rstrip("0123456789")
    column, row = ord(letters) - 65, int(ref[len(letters) :]) - 1
    width, pixel = COLUMN_PT[platform], ANCHOR_PIXEL[platform]

    def y(index):  # the top of 0-based row ``index``, row 22 hidden
        return index * 15 - (15 if index >= hidden else 0)

    return ((column + 1) * width + 15 * pixel, y(max(row - 1, 0)) + 10 * pixel,
            (column + 3) * width + 15 * pixel, y(row + 3) + 4 * pixel)  # fmt: skip


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_shown_notes_box_follows_its_anchor_in_the_platforms_pixels(platform):
    rows = _rows("note_boxes", platform)
    # The fill lies inside the line, which straddles the box's edge: within 1 pt of the anchor's
    # place under Excel's 0.75 pt line (0.93 at most), within 1 pt plus half the line under the
    # custom look's 2 pt (1.6 at most).
    for case, ref, fill, slack in (("default look", "C3", "FFFFE1", 1.0),
                                   ("custom look", "K3", "CCFFCC", 2.0),
                                   ("style against anchor", "C12", "FFFFE1", 1.0),  # anchor wins
                                   ("over a hidden row", "C21", "FFFFE1", 1.0)):  # fmt: skip
        box = _edges(_found(rows, case, fill))
        expected = _anchor_box(ref, platform)
        assert max(abs(a - b) for a, b in zip(box, expected, strict=True)) <= slack, case
    # the other platform's pixel would put it 2.5 pt or more off
    other = {"mac": 0.75, "windows": 1.0}[platform]
    left = _edges(_found(rows, "default look", "FFFFE1"))[0]
    assert abs(left - (3 * COLUMN_PT[platform] + 15 * other)) > 2.5


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_what_a_shown_note_draws(platform):
    rows = _rows("note_boxes", platform)
    # without an anchor, the style places the box from the sheet's corner
    left, top, right, bottom = _edges(_found(rows, "no anchor", "FFFFE1"))
    assert abs(left - 600) <= 1
    assert abs(top - 300) <= 1
    assert abs(right - left - 108) <= 2
    assert abs(bottom - top - 59.25) <= 2
    # a line from the cell runs to the box: black ink from the cell's right edge
    black = _edges(_found(rows, "default look", "000000"))
    assert abs(black[0] - 3 * COLUMN_PT[platform]) <= 1
    # Excel's look has a shadow past the line's right edge; the custom look's blue line, none
    fill = _edges(_found(rows, "default look", "FFFFE1"))
    assert black[2] - fill[2] >= 1.5
    assert _found(rows, "custom look", "0000FF") is not None
    assert _found(rows, "custom look", "C00000") is not None  # its run's color
    # a thread's placeholder shows no box for its x:Visible, only the thread's mark
    assert _found(rows, "visible thread placeholder", "FFFFE1") is None


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_layout_puts_each_mark_and_box_where_excel_draws_them(tmp_path, platform):
    import sheetmosaic

    found = {}
    for suite, ref, name in ((note_marks, "A1:J12", "note_marks"),
                             (note_boxes, "A1:R36", "note_boxes")):  # fmt: skip
        path = tmp_path / f"{name}.xlsx"
        suite.build(path)
        rendered = sheetmosaic.read(path, ref=ref, platform=platform).layout("excel", notes="shown")
        draws = {(d.row, d.column): d for d in rendered.notes}
        rows = _rows(name, platform)
        for case in suite.CASES:
            ref_ = case.note.ref
            column, row = ord(ref_[0]) - 64, int(ref_[1:])
            draw = draws[row, column]
            # Windows' open thread purple is not one of the suite's colors: its mark is the ink
            color = {"note": "FF0000", "thread": "6B67DA" if platform == "mac" else "ink",
                     "resolved": "797472"}[draw.mark]  # fmt: skip
            zoom = "100" if name == "note_marks" else None
            row_found = _found(rows, case.name, color, zoom) if name == "note_marks" else None
            if row_found is not None:
                left, top, _right, _bottom = _edges(row_found)
                if case.name == "inside borders":
                    # The thick borders cover the triangle's widest rows and its right edge, so
                    # what shows lies inside the layout's triangle, right of its tip.
                    assert draw.mark_left <= left, case.name
                    assert draw.mark_top <= top, case.name
                    continue
                # within a device pixel; a filled cell's mark a pixel short of the edge
                assert abs(left - draw.mark_left) <= 0.75, (name, case.name)
                assert abs(top - draw.mark_top) <= 0.75, (name, case.name)
            if case.note.visible and case.note.thread is None:
                box = _edges(_found(rows, case.name, "CCFFCC" if "custom" in case.name
                                    else "FFFFE1"))  # fmt: skip
                x, y, w, h = draw.box
                # the fill inside the line: half the custom look's 2 pt line, and a device pixel
                # more for the box the style places (1.15 pt at most)
                slack = {"custom look": 2.0, "no anchor": 1.25}.get(case.name, 1.0)
                assert max(abs(a - b) for a, b in zip(box, (x, y, x + w, y + h),
                                                      strict=True)) <= slack, case.name  # fmt: skip
                found[case.name] = draw
            elif case.note.thread is not None:
                assert draw.box is None, case.name
                assert draw.mark in ("thread", "resolved"), case.name
    assert found["custom look"].fill == "CCFFCC"
    assert (found["custom look"].stroke, found["custom look"].stroke_width) == ("0000FF", 2.0)
    assert not found["custom look"].shadow
    assert found["default look"].shadow
