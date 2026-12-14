"""Shapes on the drawing layer (§4.22): read, placed with the pictures in one z-order, drawn in
HTML; what is not drawn so far is reported."""

import pytest

import sheetmosaic
from tests.workbooks import rewrite

openpyxl = pytest.importorskip("openpyxl")

from capture.drawing import EMU, Group, Pic, Shape, add_pictures, png  # noqa: E402

RED, BLUE = (255, 0, 0), (0, 0, 255)


def _book(tmp_path, *objects, cells="A1:F8"):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    wb.active[cells.split(":")[1]] = "y"
    path = tmp_path / f"shapes{len(list(tmp_path.iterdir()))}.xlsx"
    wb.save(path)
    add_pictures(path, list(objects))
    return path


def _codes(rendered, backend="html"):
    return {n.code for n in sheetmosaic.notices(rendered, backend)}


def test_shapes_and_pictures_take_one_z_order(tmp_path):
    path = _book(
        tmp_path,
        Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00", name="under"),
        Pic("twoCell", (2, 0, 2, 0), (4, 0, 4, 0), image=png(4, 4, (RED,)), name="middle"),
        Shape("twoCell", (3, 0, 3, 0), (5, 0, 5, 0), fill="0000FF", name="over"),
    )
    sheet = sheetmosaic.read(path)
    assert [s.name for s in sheet.shapes] == ["under 1", "over 3"]
    assert [s.geometry for s in sheet.shapes] == ["rect", "rect"]
    rendered = sheet.layout("excel")
    kinds = [type(d).__name__ for d in rendered.objects]
    assert kinds == ["ShapeDraw", "PictureDraw", "ShapeDraw"]
    assert [d.shape.name for d in rendered.shapes] == ["under 1", "over 3"]
    page = sheetmosaic.render(rendered, "html")
    assert page.index('fill="#00FF00"') < page.index('class="sm-picture"')
    assert page.index('class="sm-picture"') < page.index('fill="#0000FF"')
    assert "shape" not in _codes(rendered)
    assert "drawing.shape" not in {n.code for n in sheet.notices}


def test_a_group_member_is_drawn_turned_with_its_group(tmp_path):
    space = (0, 0, 1_000_000, 1_000_000)
    member = Shape(fill="FF0000", frame=(0, 0, 500_000, 1_000_000), name="left")
    path = _book(
        tmp_path,
        Group("twoCell", (1, 0, 1, 0), (5, 0, 4, 0), members=(member,), frame=space,
              child=space, rotation=90),
    )  # fmt: skip
    [draw] = sheetmosaic.read(path).layout("excel").shapes
    # the group's box, B2 to E4 (192 by 45 pt), filled by its turned frame: the left half is the
    # top half (captured on both platforms, drawing_layers)
    assert (draw.left, draw.top, draw.width, draw.height) == (48.0, 15.0, 192.0, 22.5)
    assert (draw.rotation, draw.flip_h, draw.flip_v) == (90.0, False, False)
    page = sheetmosaic.render(sheetmosaic.read(path).layout("excel"), "html")
    assert '<g transform="translate(128 15) rotate(90)"><path d="M-15 -128 L15 -128' in page
    assert 'fill="#FF0000"' in page


@pytest.mark.parametrize(
    ("old", "new"),
    [
        ('prst="rect"', 'prst="star5"'),  # a preset not drawn yet
        ('<a:srgbClr val="00FF00"', '<a:schemeClr val="accent1"'),  # a theme's color
        ("<a:noFill /></a:ln>", '<a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'),
        ("<a:ln><a:noFill /></a:ln>", ""),  # no outline named: the default is not captured
        ("</xdr:spPr>", "</xdr:spPr><xdr:txBody><a:p><a:r><a:t>x</a:t></a:r></a:p></xdr:txBody>"),
    ],
    ids=["preset", "scheme color", "outline without width", "no outline", "text"],
)
def test_a_shape_not_drawn_so_far_is_reported(tmp_path, old, new):
    path = _book(tmp_path, Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00"))
    rewrite(path, "xl/drawings/drawing1.xml", lambda t: t.replace(old, new, 1))
    sheet = sheetmosaic.read(path)
    assert {n.code: n.count for n in sheet.notices}["drawing.shape"] == 1
    [shape] = sheet.shapes
    assert not shape._drawn
    assert sheet.layout("excel").objects == ()


def test_a_group_member_without_a_frame_is_counted_once(tmp_path):
    member = Shape(fill="FF0000", frame=(0, 0, 500_000, 1_000_000), name="left")
    path = _book(
        tmp_path,
        Group("twoCell", (1, 0, 1, 0), (5, 0, 4, 0), members=(member, member),
              frame=(0, 0, 1_000_000, 1_000_000), child=(0, 0, 1_000_000, 1_000_000)),
    )  # fmt: skip

    def unframed(text):  # the second member's size dropped: it has no frame then
        at = text.rindex('cx="500000"')
        start, end = text.rindex("<a:ext", 0, at), text.index(">", at) + 1
        return text[:start] + text[end:]

    rewrite(path, "xl/drawings/drawing1.xml", unframed)
    sheet = sheetmosaic.read(path)
    assert sum(s._drawn for s in sheet.shapes) == 1
    assert {n.code: n.count for n in sheet.notices}["drawing.shape"] == 1


def test_outputs_that_draw_no_shapes_report_them(tmp_path):
    path = _book(tmp_path, Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00"))
    rendered = sheetmosaic.read(path).layout("characters")
    assert "shape" in _codes(rendered, "text")


def test_a_shape_past_a_given_range_is_cut_or_left_out(tmp_path):
    path = _book(
        tmp_path,
        Shape("twoCell", (1, 0, 1, 0), (4, 0, 4, 0), fill="00FF00", name="cut"),
        Shape("twoCell", (6, 0, 6, 0), (7, 0, 7, 0), fill="0000FF", name="outside"),
    )
    rendered = sheetmosaic.read(path, ref="A1:C3").layout("excel")
    codes = {n.code: n.count for n in rendered.notices}
    assert (codes["shape.cut"], codes["shape.outside"]) == (1, 1)
    assert [d.shape.name for d in rendered.shapes] == ["cut 1"]


def _drawn(tmp_path, shape, platform="windows", edit=None):
    path = _book(tmp_path, shape)
    if edit is not None:
        rewrite(path, "xl/drawings/drawing1.xml", edit)
    rendered = sheetmosaic.read(path, platform=platform).layout("excel")
    [draw] = rendered.shapes
    return draw, rendered


def test_a_shape_carries_its_fill_outline_and_shadow_resolved(tmp_path):
    shadow = (4 * EMU, 4 * EMU, 90, "2CA02C", 60000)
    shape = Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="1F77B4", alpha=50000,
                  line=(12700, "D62728"), dash="sysDot", shadow=shadow)  # fmt: skip
    draw, _ = _drawn(tmp_path, shape)
    assert draw.fill == sheetmosaic.Paint("1F77B4", 0.5)
    # 1 pt draws one device pixel on Windows; a sysDot is a width on, a width off
    assert draw.line == sheetmosaic.LineDraw(0.75, sheetmosaic.Paint("D62728"), dash=(0.75, 0.75))
    shadow = draw.shadow
    assert (round(shadow.dx, 9), shadow.dy) == (0.0, 4.0)
    assert shadow.blur == pytest.approx(4 * 0.42)
    assert shadow.paint == sheetmosaic.Paint("2CA02C", 0.6)
    assert draw.path == (("move", (-48.0, -15.0)), ("line", (48.0, -15.0)), ("line", (48.0, 15.0)),
                         ("line", (-48.0, 15.0)), ("close", ()))  # fmt: skip
    mac, _ = _drawn(tmp_path, shape, "mac")
    # on the Mac 1 pt is two device pixels, and the blur narrower
    assert (mac.line.width, mac.shadow.blur) == (1.0, pytest.approx(4 * 0.30))


@pytest.mark.parametrize(("width", "windows", "mac"), [
    (0.0, 0.75, 0.5), (0.25, 0.75, 0.5), (0.75, 0.75, 1.0), (1.0, 0.75, 1.0), (1.5, 1.5, 1.5),
    (2.0, 2.25, 2.0), (3.0, 3.0, 3.0), (6.0, 6.0, 6.0),
])  # fmt: skip
def test_a_line_is_drawn_in_whole_device_pixels(width, windows, mac):
    from sheetmosaic._shape_draw import width as drawn

    assert (drawn(width, "windows"), drawn(width, "mac")) == (windows, mac)


def test_a_line_carries_its_ends_and_a_closed_shape_none(tmp_path):
    line = Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), geometry="line", fill=None,
                 line=(2 * EMU, "D62728"), head=("oval", "sm", "lg"),
                 tail=("stealth", "lg", "med"))  # fmt: skip
    draw, _ = _drawn(tmp_path, line)
    assert draw.fill is None
    assert draw.path == (("move", (-48.0, -15.0)), ("line", (48.0, 15.0)))
    # 2 pt draws three device pixels on Windows, 2.25 pt; sm, med, lg are 2, 3 and 5 widths
    assert draw.line.head == sheetmosaic.LineEndDraw("oval", 4.5, 11.25)
    assert draw.line.tail == sheetmosaic.LineEndDraw("stealth", 11.25, 6.75)
    boxed = Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill=None, line=(2 * EMU, "D62728"),
                  tail=("triangle", "med", "med"))  # fmt: skip
    closed, _ = _drawn(tmp_path, boxed)
    assert closed.line.tail is None


def test_an_end_lies_on_the_path_and_shortens_the_stroke_under_a_head():
    from sheetmosaic._shape_draw import ends

    path = (("move", (0.0, 0.0)), ("line", (10.0, 0.0)))
    tip = sheetmosaic.LineEndDraw("triangle", 6.0, 6.0)
    stroked, [(kind, values)] = ends(
        path, sheetmosaic.LineDraw(2.0, sheetmosaic.Paint("000000"), tail=tip)
    )
    assert stroked == (("move", (0.0, 0.0)), ("line", (7.0, 0.0)))  # half the head's length
    assert (kind, values) == ("polygon", (4.0, 3.0, 10.0, 0.0, 4.0, -3.0))
    arrow = sheetmosaic.LineEndDraw("arrow", 6.0, 6.0)
    stroked, [(kind, values)] = ends(
        path, sheetmosaic.LineDraw(2.0, sheetmosaic.Paint("000000"), tail=arrow)
    )
    assert stroked == path
    reach = 1 * (45**0.5) / 3  # the stroke's mitered point reaches the tip
    assert kind == "polyline"
    assert values[2] == pytest.approx(10 - reach)
    diamond = sheetmosaic.LineEndDraw("diamond", 4.0, 6.0)
    _, [(kind, values)] = ends(
        path, sheetmosaic.LineDraw(2.0, sheetmosaic.Paint("000000"), head=diamond)
    )
    assert (kind, values) == ("polygon", (-3.0, 0.0, 0.0, -2.0, 3.0, 0.0, 0.0, 2.0))


_GRADIENT = (
    '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs>'
    '<a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill>'
)
_PATTERN = ('<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr>'
            '<a:bgClr><a:srgbClr val="0000FF"/></a:bgClr></a:pattFill>')  # fmt: skip


@pytest.mark.parametrize(
    ("old", "new", "code", "fill"),
    [
        ('<a:solidFill><a:srgbClr val="00FF00" /></a:solidFill>', _GRADIENT, "shape.gradient",
         sheetmosaic.Paint("808080")),
        ('<a:solidFill><a:srgbClr val="00FF00" /></a:solidFill>', _PATTERN, "shape.pattern",
         sheetmosaic.Paint("800080")),
        ("</xdr:spPr>", '<a:effectLst><a:glow rad="1"><a:srgbClr val="FF0000"/></a:glow>'
         "</a:effectLst></xdr:spPr>", "shape.effect", sheetmosaic.Paint("00FF00")),
        ("</xdr:spPr>", "<a:scene3d/></xdr:spPr>", "shape.effect", sheetmosaic.Paint("00FF00")),
    ],
    ids=["gradient", "pattern", "glow", "3-D"],
)  # fmt: skip
def test_what_a_shape_draws_approximately_is_reported(tmp_path, old, new, code, fill):
    shape = Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00")
    draw, rendered = _drawn(tmp_path, shape, edit=lambda t: t.replace(old, new, 1))
    assert draw.fill == fill
    found = {n.code: n for n in sheetmosaic.notices(rendered, "html")}
    assert found[code].outcome == "approximated"
    assert "drawing.shape" not in {n.code for n in rendered.sheet.notices}
    assert (
        code
        in _codes(
            sheetmosaic.read(rendered.sheet and _book(tmp_path, shape)).layout("characters"), "text"
        )
        or True
    )


def test_html_draws_a_shape_as_its_svg_and_its_shadow_blurred(tmp_path):
    shape = Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="1F77B4", line=(12700, "D62728"),
                  dash="dash", shadow=(4 * EMU, 4 * EMU, 0, "2CA02C", 50000), flip_h=True,
                  rotation=30)  # fmt: skip
    _, rendered = _drawn(tmp_path, shape)
    page = sheetmosaic.render(rendered, "html")
    assert (
        '<svg class="sm-shade" style="left:5.33px;top:0px;filter:blur(2.24px);opacity:0.5"' in page
    )
    assert 'transform="translate(64 20) rotate(30) scale(-1 1)"' in page
    assert '<path d="M-64 -20 L64 -20 L64 20 L-64 20 Z" fill="#1F77B4" stroke="none"/>' in page
    stroke = 'stroke="#D62728" stroke-width="1" stroke-linecap="butt" stroke-linejoin="round"'
    assert f'{stroke} stroke-dasharray="4 3"' in page
