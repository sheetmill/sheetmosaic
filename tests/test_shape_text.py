"""Text in shapes (§4.22): read with its fonts resolved, broken with the cells' routine, placed,
drawn in HTML; where xlformat has no measurement, approximated and reported (``shape.text``)."""

import math

import pytest
import xlformat

import sheetmosaic
from sheetmosaic._wrap import wrap
from tests.watchdog import bounded

openpyxl = pytest.importorskip("openpyxl")

from capture.drawing import Shape, add_pictures  # noqa: E402


def _run(text, size=1100, face="Calibri", extra=""):
    return (
        f'<a:r><a:rPr lang="en-US" sz="{size}"{extra}><a:solidFill><a:srgbClr val="1F4E79"/>'
        f'</a:solidFill><a:latin typeface="{face}"/></a:rPr><a:t>{text}</a:t></a:r>'
    )


def _p(*runs, properties=""):
    return f"<a:p>{properties}{''.join(runs)}</a:p>"


def _body(paragraphs, body_attrs=""):
    return f"<xdr:txBody><a:bodyPr{body_attrs}/><a:lstStyle/>{paragraphs}</xdr:txBody>"


def _book(tmp_path, body, *, start=(1, 0, 1, 0), end=(4, 0, 7, 0)):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    wb.active["F10"] = "y"
    path = tmp_path / f"text{len(list(tmp_path.iterdir()))}.xlsx"
    wb.save(path)
    add_pictures(path, [Shape("twoCell", start, end, paint="<a:noFill/><a:ln><a:noFill/></a:ln>",
                              body=body)])  # fmt: skip
    return path


def _laid(path, platform="mac"):
    rendered = sheetmosaic.read(path, platform=platform).layout("excel")
    [draw] = rendered.shapes
    return draw, {
        (n.code, n.context["fallback"]) for n in rendered.notices if n.code == "shape.text"
    }


def test_a_shape_with_text_is_drawn_and_its_lines_placed(tmp_path):
    path = _book(tmp_path, _body(_p(_run("HELLO WORLD"))))
    sheet = sheetmosaic.read(path, platform="mac")
    assert "drawing.shape" not in {n.code for n in sheet.notices}
    draw, reported = _laid(path)
    assert reported == set()
    text = draw.text
    # B2 to E8: the text box is the box less 7.2 and 3.6 pt of insets, in the frame whose
    # origin is the box's center
    w, h = draw.width, draw.height
    assert (text.left, text.top, text.width, text.height) == pytest.approx(
        (-w / 2 + 7.2, -h / 2 + 3.6, w - 14.4, h - 7.2)
    )
    [line] = text.lines
    [run] = line.runs
    assert (run.text, run.font.name, run.font.size, run.color) == ("HELLO WORLD", "Calibri", 11.0,
                                                                   "1F4E79")  # fmt: skip
    assert line.x == pytest.approx(-w / 2 + 7.2)
    # the first baseline where xlformat's rule draws it on the Mac's screen, from the inset's top
    placed = xlformat.drawing_baselines(xlformat.Font("Calibri", 11.0), 1, platform="mac",
                                        top=15 + 3.6)  # fmt: skip
    assert draw.top + draw.height / 2 + line.baseline == pytest.approx(placed[0])
    page = sheetmosaic.render(sheetmosaic.read(path).layout("excel"), "html")
    assert ">HELLO WORLD</text>" in page


def test_wrapped_lines_break_where_the_words_end_not_their_spaces():
    """One routine for cells and shapes: in a cell a word joins a line only with the space after
    it, in a shape without (every character 1 point wide here)."""

    def width(a, b):
        return float(b - a)

    # "AAAA AAAA A" in 9.5 points: a cell's first line needs "AAAA AAAA " (10), a shape's
    # "AAAA AAAA" (9)
    assert wrap("AAAA AAAA A", 9.5, width) == [(0, 4), (5, 11)]
    assert wrap("AAAA AAAA A", 9.5, width, space_at_break=False) == [(0, 9), (10, 11)]


@pytest.mark.parametrize(
    ("body", "reason"),
    [
        (_body(_p(_run('AVATAR', 1400, 'Courier New', ' kern=\"1200\" i=\"1\"'))), "kerning"),
        (_body(_p(_run("SPACED"),
                  properties='<a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr>')),
         "spacing"),
        (_body(_p(_run("JUSTIFIED"), properties='<a:pPr algn="just"/>')), "justify"),
    ],
    ids=["kerning", "spacing", "justify"],
)  # fmt: skip
@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_each_fallback_is_drawn_and_reported(tmp_path, body, reason, platform):
    draw, reported = _laid(_book(tmp_path, body), platform)
    assert draw.text.lines
    assert reported == {("shape.text", reason)}


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_italic_lines_are_placed_as_regular_without_a_fallback(tmp_path, platform):
    italic = _laid(_book(tmp_path, _body(_p(_run("ITALIC", extra=' i="1"')))), platform)
    upright = _laid(_book(tmp_path, _body(_p(_run("ITALIC")))), platform)
    assert italic[1] == set()
    assert [line.baseline for line in italic[0].text.lines] == [
        line.baseline for line in upright[0].text.lines
    ]


def test_a_face_without_widths_in_shapes_is_measured_as_calibri_and_reported(tmp_path):
    # xlformat has MS Sans Serif's widths in shapes on the Mac, not on Windows
    body = _body(_p(_run("SANS", face="MS Sans Serif")))
    assert _laid(_book(tmp_path, body), "mac")[1] == set()
    assert _laid(_book(tmp_path, body), "windows")[1] == {("shape.text", "face")}


def test_kerning_where_it_is_measured_is_not_reported(tmp_path):
    kerned = _body(_p(_run("AVATAR", 1400, "Calibri", ' kern="1200"')))
    plain = _body(_p(_run("AVATAR", 1400, "Calibri")))
    (draw, reported), (flat, _) = _laid(_book(tmp_path, kerned)), _laid(_book(tmp_path, plain))
    assert reported == set()
    assert draw.text.lines[0].runs[0].width < flat.text.lines[0].runs[0].width


@pytest.mark.parametrize("size", [100, 1125, 7250, 100000, 1, 399999])
@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_size_off_xlformats_table_is_placed_in_proportion(tmp_path, size, platform):
    """Windows' lines are a table of whole and half points from 1 to 72; any size is placed by
    the face's layout values in proportion to it, which they are: no notice."""
    draw, reported = _laid(_book(tmp_path, _body(_p(_run("SIZED", size)))), platform)
    assert all(math.isfinite(line.baseline) for line in draw.text.lines)
    assert reported == set()


@bounded(seconds=60)
def test_a_long_word_breaks_in_time_proportional_to_its_lines(tmp_path):
    body = _body(_p(_run("W" * 32767)))
    draw, _ = _laid(_book(tmp_path, body, end=(2, 0, 3, 0)))
    assert len(draw.text.lines) > 1000


def test_text_a_shape_cuts_is_clipped_to_its_text_box(tmp_path):
    words = " ".join(["WORDS"] * 200)
    path = _book(tmp_path, _body(_p(_run(words)), ' vertOverflow="clip"'))
    draw, _ = _laid(path)
    assert draw.text.clip
    left, top, right, bottom = draw.text.lines[0].runs[0].clip
    assert (left, top, right, bottom) == pytest.approx(
        (draw.text.left, draw.text.top, -draw.text.left, draw.text.top + draw.text.height)
    )
    page = sheetmosaic.render(sheetmosaic.read(path).layout("excel"), "html")
    assert "<clipPath" in page
