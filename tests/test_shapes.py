"""Shapes on the drawing layer (§4.22): read, placed with the pictures in one z-order, drawn in
HTML; what is not drawn so far is reported."""

import pytest
import xlio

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
        ('prst="rect"', 'prst="notAPreset"'),  # a preset Ecma does not define
        ('<a:srgbClr val="00FF00" />', '<a:prstClr val="red"/>'),  # a preset color
        ('<a:srgbClr val="00FF00" />', '<a:schemeClr val="accent1"><a:hueMod val="50000"/>'
         "</a:schemeClr>"),  # a modifier not captured
        ('<a:srgbClr val="00FF00" />', '<a:schemeClr val="accent7"/>'),  # no such slot
        ('<a:srgbClr val="00FF00" />', '<a:schemeClr val="phClr"/>'),  # a placeholder unplaced
        ('<a:srgbClr val="00FF00" />', '<a:schemeClr val="accent1"><a:lumMod val="x"/>'
         "</a:schemeClr>"),  # a modifier not a number
        ('<a:solidFill><a:srgbClr val="00FF00" /></a:solidFill>', ""),  # no fill
        ("<a:noFill /></a:ln>", '<a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'),
        ("<a:ln><a:noFill /></a:ln>", ""),  # no outline named: the default is not captured
        ("</xdr:spPr>", "</xdr:spPr><xdr:txBody><a:p><a:r><a:t>x</a:t></a:r></a:p></xdr:txBody>"),
    ],
    ids=["preset", "preset color", "hueMod", "no slot", "phClr", "odd modifier", "no fill",
         "outline without width", "no outline", "text"],
)  # fmt: skip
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
    assert draw.parts[0].fill == sheetmosaic.Paint("1F77B4", 0.5)
    # 1 pt draws one device pixel on Windows; a sysDot is a width on, a width off
    assert draw.parts[0].line == sheetmosaic.LineDraw(
        0.75, sheetmosaic.Paint("D62728"), dash=(0.75, 0.75)
    )
    shadow = draw.shadow
    assert (round(shadow.dx, 9), shadow.dy) == (0.0, 4.0)
    assert shadow.blur == pytest.approx(4 * 0.42)
    assert shadow.paint == sheetmosaic.Paint("2CA02C", 0.6)
    assert draw.parts[0].path == (("move", (-48.0, -15.0)), ("line", (48.0, -15.0)),
                                  ("line", (48.0, 15.0)), ("line", (-48.0, 15.0)),
                                  ("close", ()))  # fmt: skip
    mac, _ = _drawn(tmp_path, shape, "mac")
    # on the Mac 1 pt is two device pixels, and the blur narrower
    assert (mac.parts[0].line.width, mac.shadow.blur) == (1.0, pytest.approx(4 * 0.30))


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
    assert draw.parts[0].fill is None
    assert draw.parts[0].path == (("move", (-48.0, -15.0)), ("line", (48.0, 15.0)))
    # 2 pt draws three device pixels on Windows, 2.25 pt; sm, med, lg are 2, 3 and 5 widths
    assert draw.parts[0].line.head == sheetmosaic.LineEndDraw("oval", 4.5, 11.25)
    assert draw.parts[0].line.tail == sheetmosaic.LineEndDraw("stealth", 11.25, 6.75)
    boxed = Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill=None, line=(2 * EMU, "D62728"),
                  tail=("triangle", "med", "med"))  # fmt: skip
    closed, _ = _drawn(tmp_path, boxed)
    assert closed.parts[0].line.tail is None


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


def _grad(inner):
    return f"<a:gradFill><a:gsLst>{_STOPS}</a:gsLst>{inner}</a:gradFill>"


_STOPS = (
    '<a:gs pos="0"><a:srgbClr val="000000"/></a:gs>'
    '<a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs>'
)
_SOLID = '<a:solidFill><a:srgbClr val="00FF00" /></a:solidFill>'
_PATTERN = (
    '<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr>'
    '<a:bgClr><a:srgbClr val="0000FF"/></a:bgClr></a:pattFill>'
)
_OFF_CENTER = '<a:path path="circle"><a:fillToRect l="0" t="0" r="100000" b="100000"/></a:path>'


@pytest.mark.parametrize(
    ("old", "new", "code"),
    [
        (_SOLID, _grad(_OFF_CENTER), "shape.gradient"),
        (_SOLID, _PATTERN, "shape.pattern"),
        ("</xdr:spPr>", '<a:effectLst><a:softEdge rad="63500"/></a:effectLst></xdr:spPr>',
         "shape.effect"),
        ("</xdr:spPr>", "<a:scene3d/></xdr:spPr>", "shape.effect"),
    ],
    ids=["off-center path", "pattern", "soft edge", "3-D"],
)  # fmt: skip
def test_what_a_shape_draws_approximately_is_reported(tmp_path, old, new, code):
    shape = Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00")
    _, rendered = _drawn(tmp_path, shape, edit=lambda t: t.replace(old, new, 1))
    found = {n.code: n for n in sheetmosaic.notices(rendered, "html")}
    assert found[code].outcome == "approximated"
    assert "drawing.shape" not in {n.code for n in rendered.sheet.notices}


@pytest.mark.parametrize(
    "new",
    [
        _grad('<a:lin ang="0" scaled="0"/>'),
        _grad(
            '<a:path path="rect"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>'
        ),
        '<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst>'
        '<a:glow rad="381000"><a:srgbClr val="FF0000"/></a:glow><a:innerShdw blurRad="63500" '
        'dist="50800" dir="0"><a:srgbClr val="000000"/></a:innerShdw><a:reflection/></a:effectLst>',
    ],
    ids=["linear", "centered rect path", "a 30 pt glow, inner shadow, reflection"],
)
def test_what_excel_draws_as_captured_is_not_reported(tmp_path, new):
    shape = Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00")
    old = _SOLID + "<a:ln><a:noFill /></a:ln>" if "effectLst" in new else _SOLID
    _, rendered = _drawn(tmp_path, shape, edit=lambda t: t.replace(old, new, 1))
    codes = {n.code for n in sheetmosaic.notices(rendered, "html")}
    assert not codes & {"shape.gradient", "shape.effect", "drawing.shape"}


def test_a_two_color_gradient_follows_excels_curve(tmp_path):
    shape = Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00")
    draw, _ = _drawn(
        tmp_path, shape, edit=lambda t: t.replace(_SOLID, _grad('<a:lin ang="0" scaled="0"/>'), 1)
    )
    found = draw.parts[0].fill
    assert isinstance(found, sheetmosaic.GradientDraw)
    # left to right across the 96 by 30 pt box, from its center
    assert (found.kind, found.x1, found.y1, found.x2, found.y2) == ("linear", -48.0, 0.0, 48.0, 0.0)
    assert len(found.stops) == 33
    # black to white is B9B9B9 at its middle, Excel's BABABA within a level (captured,
    # shape_effects), not an even 808080
    assert found.stops[16] == sheetmosaic.GradientStopDraw(0.5, sheetmosaic.Paint("B9B9B9"))


def test_a_scaled_angle_stretches_with_the_box():
    from sheetmosaic._shape_draw import gradient

    stop = xlio.DrawingGradientStop(0.0, xlio.DrawingColor("srgbClr", "000000"))
    end = xlio.DrawingGradientStop(1.0, xlio.DrawingColor("srgbClr", "FFFFFF"))
    plain = gradient(xlio.DrawingFill("gradFill", stops=(stop, end), angle=45.0), 200, 50)
    scaled = gradient(
        xlio.DrawingFill("gradFill", stops=(stop, end), angle=45.0, scaled=True), 200, 50
    )
    # unscaled: along 45 degrees; scaled: along the box's diagonal's normal, steeper
    assert plain.x2 == pytest.approx(plain.y2)
    assert scaled.y2 / scaled.x2 == pytest.approx(4.0)


def test_glow_inner_shadow_and_reflection_are_resolved(tmp_path):
    shape = Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00")
    effects = (
        '<a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"><a:alpha val="60000"/>'
        '</a:srgbClr></a:glow><a:innerShdw blurRad="63500" dist="50800" dir="5400000">'
        '<a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:innerShdw>'
        '<a:reflection blurRad="6350" stA="50000" endA="300" endPos="55000" dist="50800" '
        'dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst></xdr:spPr>'
    )
    draw, rendered = _drawn(tmp_path, shape, edit=lambda t: t.replace("</xdr:spPr>", effects, 1))
    assert draw.glow == sheetmosaic.GlowDraw(2.0, sheetmosaic.Paint("FF0000", 0.6), 4.0)
    inner = draw.inner_shadow
    assert (round(inner.dx, 9), inner.dy, inner.blur) == (0.0, 4.0, 2.5)
    assert inner.paint == sheetmosaic.Paint("000000", 0.5)
    assert draw.reflection == sheetmosaic.ReflectionDraw(4.0, 0.25, 0.5, 0.003, 0.55)
    page = sheetmosaic.render(rendered, "html")
    assert 'class="sm-glow"' in page
    assert 'class="sm-reflection"' in page
    assert 'fill-rule="evenodd"' in page  # the inner shadow's outside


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


def test_a_shapes_text_is_read_whether_or_not_it_is_drawn(tmp_path):
    body = (
        "</xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>first</a:t></a:r><a:br/>"
        "<a:r><a:t>second</a:t></a:r></a:p><a:p><a:r><a:t>third</a:t></a:r></a:p></xdr:txBody>"
    )
    path = _book(tmp_path, Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00"))
    rewrite(path, "xl/drawings/drawing1.xml", lambda t: t.replace("</xdr:spPr>", body, 1))
    [shape] = sheetmosaic.read(path).shapes
    assert shape.text == "first\nsecond\nthird"
    plain = _book(tmp_path, Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), fill="00FF00"))
    assert sheetmosaic.read(plain).shapes[0].text is None


def _styled(line=(2, "accent1", 15000), fill=1, effect=0, paint=" "):
    """A shape with Excel's default style (``capture/shape_theme.py``), its indexes changed."""
    from capture.shape_theme import _scheme, _style

    slot, shade = line[1], line[2]
    accent = _scheme("accent1")
    style = _style(
        (line[0], _scheme(slot, ("shade", shade)) if shade else _scheme(slot)),
        (fill, accent),
        (effect, accent),
    )
    return Shape("twoCell", (1, 0, 1, 0), (3, 0, 3, 0), paint=paint, body=style)


def test_a_styled_shape_takes_its_themes_fill_line_and_effects(tmp_path):
    # openpyxl writes Office 2007's theme: fill 1 is the placeholder solid, line 2 the
    # placeholder 2 pt wide, effect 1 a shadow; accent 1 is 4F81BD, shaded 15% 1C334E
    # (captured on both platforms, shape_theme)
    draw, rendered = _drawn(tmp_path, _styled(effect=1))
    assert draw.parts[0].fill == sheetmosaic.Paint("4F81BD", 1.0)
    assert draw.parts[0].line is not None
    assert draw.parts[0].line.paint == sheetmosaic.Paint("1C334E", 1.0)
    assert draw.parts[0].line.width == 2.25  # 2 pt in whole device pixels on Windows
    assert draw.shadow is not None
    assert draw.shadow.paint.color == "000000"
    assert "drawing.shape" not in {n.code for n in rendered.sheet.notices}


@pytest.mark.parametrize(
    ("paint", "fill", "width", "shadow"),
    [
        ('<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>', "FF0000", 2.25, True),
        ('<a:ln w="50800"/>', "4F81BD", 3.75, True),
        ("<a:effectLst/>", "4F81BD", 2.25, False),
    ],
    ids=["own fill", "own line width", "own empty effects"],
)
def test_a_shapes_own_properties_win_over_its_style(tmp_path, paint, fill, width, shadow):
    draw, _ = _drawn(tmp_path, _styled(effect=1, paint=paint))
    assert draw.parts[0].fill == sheetmosaic.Paint(fill, 1.0)
    assert draw.parts[0].line is not None
    assert draw.parts[0].line.paint.color == "1C334E"
    assert draw.parts[0].line.width == width
    assert (draw.shadow is not None) == shadow


def test_a_style_index_of_zero_is_none(tmp_path):
    draw, _ = _drawn(tmp_path, _styled(line=(0, "accent1", 0), fill=0))
    assert (draw.parts[0].fill, draw.parts[0].line, draw.shadow) == (None, None, None)


@pytest.mark.parametrize(
    ("line", "fill", "effect"),
    [((9, "accent1", 0), 1, 0), ((1, "accent1", 0), 4, 0), ((1, "accent1", 0), 1004, 0),
     ((1, "accent1", 0), 1, 4)],
    ids=["line 9", "fill 4", "background fill 4", "effect 4"],
)  # fmt: skip
def test_a_style_the_theme_lacks_is_reported(tmp_path, line, fill, effect):
    path = _book(tmp_path, _styled(line=line, fill=fill, effect=effect))
    sheet = sheetmosaic.read(path)
    assert {n.code: n.count for n in sheet.notices}["drawing.shape"] == 1
    assert sheet.layout("excel").objects == ()


@pytest.mark.parametrize(
    ("slot", "modifiers", "expected"),
    [
        ("accent1", (("lumMod", 75000),), "376092"),
        ("accent1", (("lumMod", 60000), ("lumOff", 40000)), "95B3D7"),
        ("accent2", (("shade", 50000),), "8C3836"),
        ("accent2", (("tint", 40000),), "E8D0D0"),
        ("accent6", (("satMod", 200000),), "FF8D00"),
        ("tx1", (("lumMod", 50000), ("lumOff", 50000)), "7F7F7F"),
    ],
)
def test_scheme_colors_and_their_modifiers_resolve_as_captured(slot, modifiers, expected):
    # Office 2007's accents, as shape_theme's 2007 and current windows capture them
    from sheetmosaic._shape_theme import ShapeTheme, color

    theme = ShapeTheme({"dk1": "000000", "accent1": "4F81BD", "accent2": "C0504D",
                        "accent6": "F79646"}, None)  # fmt: skip
    found = xlio.DrawingColor("schemeClr", slot, None, tuple((k, str(v)) for k, v in modifiers))
    assert color(found, theme) == xlio.DrawingColor("srgbClr", expected)


def test_a_placeholder_takes_the_references_color_then_its_own_modifiers():
    from sheetmosaic._shape_theme import ShapeTheme, color

    theme = ShapeTheme({"accent5": "4BACC6"}, None)
    reference = xlio.DrawingColor("schemeClr", "accent5")
    style = xlio.DrawingColor("schemeClr", "phClr", None, (("tint", "95000"), ("satMod", "170000")))
    assert color(style, theme, reference) == xlio.DrawingColor("srgbClr", "3BC6EE")
    seen = xlio.DrawingColor("schemeClr", "accent5", None, (("alpha", "40000"),))
    assert color(xlio.DrawingColor("schemeClr", "phClr"), theme, seen) == xlio.DrawingColor(
        "srgbClr", "4BACC6", None, (("alpha", "40000"),)
    )


def test_a_preset_is_drawn_path_by_path_with_its_fill_modes_applied(tmp_path):
    shape = Shape("twoCell", (1, 0, 1, 0), (3, 0, 5, 0), fill="4080C0", line=(12700, "000000"),
                  geometry="cube")  # fmt: skip
    draw, rendered = _drawn(tmp_path, shape)
    fills = [p.fill.color if p.fill is not None else None for p in draw.parts]
    # the front face as filled, the top darkened less, the side lightened less, then the edges
    assert fills[0] == "4080C0"
    assert [p.line is not None for p in draw.parts] == [False, False, False, True]
    # as captured (preset_shapes): darkenLess keeps 205/255 of each channel, lightenLess goes
    # 50/255 of the way to white, each rounded to the nearest level
    channels = [int("4080C0"[k : k + 2], 16) for k in (0, 2, 4)]
    assert fills[1] == "".join(f"{round(c * 205 / 255):02X}" for c in channels) == "33679A"
    assert fills[2] == "".join(f"{round(c + (255 - c) * 50 / 255):02X}" for c in channels)
    assert fills[3] is None
    assert "drawing.shape" not in _codes(rendered)
    from sheetmosaic.backends import get_backend

    page = sheetmosaic.render(rendered, get_backend("html"), on_notice="ignore")
    assert page.count("<path ") >= 4


def test_a_star_is_one_part():
    from sheetmosaic._preset_geometry import paths

    assert len(paths("star5", 80, 80)) == 1
