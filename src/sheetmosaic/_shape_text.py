"""Text in shapes and text boxes: broken into lines and placed as Excel draws it (§4.22).

A shape's text is laid out with xlformat's measurements for drawings (``layout="drawing"``): each
glyph's unrounded advance at the run's size, kerned from the run's ``kern`` size up. Lines break
with the cells' routine (``_wrap.wrap``), the space at a break taking no room. Captured on both
platforms (``shape_text``): every wrapped case breaks where Excel breaks it.

Lines are laid out by each face's line height and first baseline (xlformat's
``layout_line_pitch`` and ``layout_baseline_from_top``), and drawn where xlformat's
``drawing_baselines`` puts them on the screen at zoom 100: the rule is xlformat's alone. A run of
lines in one font at single spacing is placed by one call from the top of its first line; a line
whose font or spacing differs from the line before, or that follows a paragraph's space, starts a
new run at its laid-out place (``drawing_baselines`` takes one font and a count), and a line of
several fonts is placed in its tallest. The baselines are moved into this repository's screen
frame (``FRAME``). Text that is turned stays where the layout puts it.

Where xlformat has no measurement the layout falls back and says why (``shape.text``):

- ``kerning``: kerning is measured in six faces; another face's text is measured unkerned.
- ``face``: a face xlformat does not measure in shapes is measured as Calibri, and a face
  whose lines it lacks takes Calibri's.
- ``spacing``, ``justify``: line spacing other than single, and justified paragraphs, are not
  captured; the lines are spaced and aligned as :func:`lay_out` describes.

Italic and bold lines place as regular ones, as xlformat measures them. The zoom needs no
fallback: the layout is zoom 100's for shapes as for cells (an output scales it).
"""

from __future__ import annotations

import math
from functools import lru_cache

import xlformat

from sheetmosaic import _platform
from sheetmosaic._model import Font
from sheetmosaic._rendered import TextRun
from sheetmosaic._shape_model import (
    ShapeBody,
    ShapeParagraph,
    ShapeTextDraw,
    ShapeTextLine,
    ShapeTextPiece,
)
from sheetmosaic._wrap import wrap

FRAME = {"mac": 0.5, "windows": 0.75}
"""How far below xlformat's ``drawing_baselines`` the screen captures of this repository find a
shape's baselines, in points: one device pixel on each platform. xlformat measures a line from
the first ink row of a rectangle at the text box's top, these captures from the gridline's own
pixel (``shape_text``); shifted by it, every level line of ``shape_text`` lies within 0.06
points of the ink at the 90th percentile on Windows and 0.53 on the Mac. Where the frames part is
an open question between the two packages; the rule itself is xlformat's."""
FALLBACKS = {
    "kerning": "kerning not measured in the face: measured unkerned",
    "face": "a face without measurements in shapes: measured as Calibri",
    "spacing": "line spacing other than single: not captured",
    "justify": "justified text drawn left-aligned",
}
"""Each fallback the layout takes (the notice's ``context["fallback"]``) and its message."""


# Measuring ------------------------------------------------------------------------------------


@lru_cache(maxsize=1024)
def _measured(name: str, bold: bool, italic: bool, platform: xlformat.Platform) -> tuple[str, bool]:
    """The face xlformat measures a shape's text in, and whether it is the font's own.

    The font's face or its fallback where xlformat measures it in shapes, else Calibri.
    """
    face = _platform.drawn_face(name, bold, italic, None, None, platform)
    if face is not None:
        try:
            xlformat.text_width("0", xlformat.Font(face, 11.0, bold, italic),
                                platform=platform, layout="drawing")  # fmt: skip
            return face, True
        except LookupError:
            pass
    return "Calibri", False


@lru_cache(maxsize=8192)
def _width(
    text: str,
    face: str,
    size: float,
    bold: bool,
    italic: bool,
    kerning: float | None,
    platform: xlformat.Platform,
) -> tuple[float, bool]:
    """A piece's width as Excel lays out text in a shape, and whether its kerning was measured."""
    font = xlformat.Font(face, size, bold, italic)
    if kerning is not None:
        try:
            return xlformat.text_width(text, font, platform=platform, layout="drawing",
                                       kerning=kerning), True  # fmt: skip
        except LookupError:
            pass
    return xlformat.text_width(text, font, platform=platform, layout="drawing"), kerning is None


@lru_cache(maxsize=4096)
def line_place(
    face: str, size: float, bold: bool, italic: bool, platform: xlformat.Platform
) -> tuple[float, float, xlformat.Font, frozenset[str]]:
    """A font's line height and first baseline as laid out, its lines' font and the fallbacks.

    The font is the one its lines are drawn in. xlformat's layout values (``vertical_metrics``,
    ``"drawing"``); a face without lines takes Calibri's (``face``).
    """
    font = xlformat.Font(face, size, bold, italic)
    try:
        found = xlformat.vertical_metrics(font, platform=platform, layout="drawing")
        reasons: frozenset[str] = frozenset()
    except LookupError:
        font = xlformat.Font("Calibri", size, bold, italic)
        found = xlformat.vertical_metrics(font, platform=platform, layout="drawing")
        reasons = frozenset({"face"})
    assert found.layout_line_pitch is not None
    assert found.layout_baseline_from_top is not None
    return found.layout_line_pitch, found.layout_baseline_from_top, font, reasons


class _Line:
    __slots__ = ("align", "baseline", "first", "font", "pieces", "pitch", "single", "width")

    def __init__(
        self,
        pieces: list[tuple[str, Font, float]],
        placed: tuple[float, float, float],
        font: xlformat.Font,
        align: str,
    ) -> None:
        self.pieces = pieces
        self.pitch, self.first, factor = placed
        self.single = factor == 1.0
        self.font = font
        self.align = align
        self.width = sum(w for _, _, w in pieces)
        self.baseline = 0.0


def lay_out(
    found: ShapeBody,
    width: float,
    height: float,
    platform: xlformat.Platform,
    center: float | None = None,
) -> tuple[ShapeTextDraw, frozenset[str]]:
    """A shape's text laid out in a box ``width`` by ``height`` points, and the fallbacks taken.

    ``center`` is the box's center's distance below the rendered range's top in points, for
    level text, whose baselines then go where xlformat's ``drawing_baselines`` draws them;
    ``None`` for text that is turned, whose baselines stay where the layout puts them.

    The text box is the shape's box less its insets, turned for vertical text. Each paragraph's
    words wrap to the box's width (``wrap="square"``) as :func:`~sheetmosaic._wrap.wrap` breaks
    them, the space at a break taking no room. A line is its largest font's pitch tall, its
    baseline that font's first baseline below its top; lines stack without gaps, paragraphs
    with their space before (not the first's) and after, in points or as a share of the
    paragraph's first line. The block of lines sits at the box's top, middle or bottom
    (``anchor``) and spills past the box when it is taller, cut there with ``clip``. Each line is
    placed left, centered or right in the box's width; a justified paragraph as left-aligned
    (``justify``). Line spacing as a share scales the pitch, in points sets it, and
    ``normAutofit``'s reduction takes its share off each pitch (``spacing``).
    """
    reasons: set[str] = set()
    vertical = found.vertical in ("vert", "vert270", "eaVert", "wordArtVert", "mongolianVert")
    left_in, top_in, right_in, bottom_in = found.insets
    turn = found.rotation
    if vertical:
        if found.vertical == "vert270":
            turn += 270
            left_in, top_in, right_in, bottom_in = bottom_in, left_in, top_in, right_in
        else:
            turn += 90
            left_in, top_in, right_in, bottom_in = top_in, right_in, bottom_in, left_in
        width, height = height, width
    room = max(width - left_in - right_in, 0.0)
    lines: list[_Line] = []
    gaps: list[float] = []  # the space above each line
    after = 0.0  # the previous paragraph's space after
    for k, paragraph in enumerate(found.paragraphs):
        laid = _paragraph(paragraph, room, found, platform, reasons)
        before = _amount(paragraph.before, laid[0].pitch) if k else 0.0
        for j, line in enumerate(laid):
            gaps.append(before + after if j == 0 else 0.0)
            lines.append(line)
        after = _amount(paragraph.after, laid[-1].pitch)
        if paragraph.align in ("just", "dist"):
            reasons.add("justify")
    block = sum(line.pitch for line in lines) + sum(gaps)
    left, top = -width / 2, -height / 2
    inner_top, inner_bottom = top + top_in, height / 2 - bottom_in
    if found.anchor == "b":
        y = inner_bottom - block
    elif found.anchor == "ctr":
        y = (inner_top + inner_bottom - block) / 2
    else:
        y = inner_top
    tops = []
    for line, gap in zip(lines, gaps, strict=True):
        y += gap
        tops.append(y)
        line.baseline = y + line.first
        y += line.pitch
    if center is not None and turn % 360 == 0:
        _on_screen(lines, gaps, tops, center, platform)
    inner = (left + left_in, inner_top, width / 2 - right_in, inner_bottom)
    clip = _clip(lines, left + left_in, room, inner, found)
    drawn = [_drawn(line, left + left_in, room, clip) for line in lines]
    return (
        ShapeTextDraw(
            left + left_in,
            inner_top,
            room,
            max(inner_bottom - inner_top, 0.0),
            turn % 360,
            found.clip_x or found.clip_y,
            tuple(drawn),
        ),
        frozenset(reasons),
    )


def _on_screen(
    lines: list[_Line],
    gaps: list[float],
    tops: list[float],
    center: float,
    platform: xlformat.Platform,
) -> None:
    """Each line's baseline where the screen draws it at zoom 100, in runs one call places.

    The baselines are xlformat's ``drawing_baselines``'. A run is lines in one font at single
    spacing with no space between them; a line that starts a run is placed from its laid-out
    top, its first baseline as laid out (a spaced line's scaled one) carried by moving that top.
    """
    k = 0
    while k < len(lines):
        first = lines[k]
        end = k + 1
        while (
            end < len(lines)
            and first.single
            and lines[end].single
            and lines[end].font == first.font
            and not gaps[end]
        ):
            end += 1
        unscaled = first.first if first.single else _first(first.font, platform)
        top = center + tops[k] + first.first - unscaled
        placed = xlformat.drawing_baselines(first.font, end - k, platform=platform, top=top)
        shift = FRAME.get(platform.name, FRAME["windows"]) - center
        for line, baseline in zip(lines[k:end], placed, strict=True):
            line.baseline = baseline + shift
        k = end


def _first(font: xlformat.Font, platform: xlformat.Platform) -> float:
    return line_place(font.name, font.size, font.bold, font.italic, platform)[1]


def _amount(found: tuple[float, bool], pitch: float) -> float:
    value, points = found
    return value if points else value * pitch


def _paragraph(
    paragraph: ShapeParagraph,
    room: float,
    found: ShapeBody,
    platform: xlformat.Platform,
    reasons: set[str],
) -> list[_Line]:
    pieces = [p for p in paragraph.pieces if p.text]
    text = "".join(p.text for p in pieces)
    starts = []
    at = 0
    for piece in pieces:
        starts.append(at)
        at += len(piece.text)
    scale = found.font_scale

    def measure(piece: ShapeTextPiece, part: str) -> float:
        font = piece.font
        face, own = _measured(font.name, font.bold, font.italic, platform)
        if not own:
            reasons.add("face")
        drawn, kerned = _width(part, face, shrunk(font.size, scale), font.bold, font.italic,
                               piece.kerning, platform)  # fmt: skip
        if not kerned:
            reasons.add("kerning")
        return drawn

    def cut(a: int, b: int) -> list[tuple[str, ShapeTextPiece]]:
        out = []
        for piece, start in zip(pieces, starts, strict=True):
            low, high = max(a, start), min(b, start + len(piece.text))
            if low < high:
                out.append((text[low:high], piece))
        return out

    def width(a: int, b: int) -> float:
        return sum(measure(piece, part.replace("\n", "")) for part, piece in cut(a, b))

    spans = wrap(text, room if found.wrap else math.inf, width, space_at_break=False)
    out = []
    for a, b in spans:
        parts = [(t.replace("\n", ""), p) for t, p in cut(a, b)]
        parts = [(t, p) for t, p in parts if t]
        fonts = [p.font for _, p in parts] or [_font_at(pieces, starts, a, paragraph)]
        pitch, first, tallest = 0.0, 0.0, None
        for font in fonts:
            face, _ = _measured(font.name, font.bold, font.italic, platform)
            p, f, drawn_in, why = line_place(face, shrunk(font.size, scale), font.bold,
                                             font.italic, platform)  # fmt: skip
            reasons |= why
            if tallest is None or p > pitch:
                tallest = drawn_in
            pitch, first = max(pitch, p), max(first, f)
        assert tallest is not None
        placed = _spaced(pitch, first, paragraph.spacing, found.spacing_reduction, reasons)
        drawn = [(t, _scaled(p.font, scale), measure(p, t)) for t, p in parts]
        out.append(_Line(drawn, placed, tallest, paragraph.align))
    return out


def shrunk(size: float, scale: float) -> float:
    """A run's size under ``normAutofit``'s font scale.

    The size times the scale, to the nearest half point, halves up: 14 points at 62.5% draw as
    9 on both platforms (captured, ``shape_text``'s ``shrunk``); whether Excel goes to a half or a
    whole point is not captured in this repository yet.
    """
    if scale == 1.0:
        return size
    return max(math.floor(size * scale * 2 + 0.5) / 2, 0.5)


def _scaled(font: Font, scale: float) -> Font:
    if scale == 1.0:
        return font
    from dataclasses import replace

    return replace(font, size=shrunk(font.size, scale))


def _font_at(
    pieces: list[ShapeTextPiece], starts: list[int], at: int, paragraph: ShapeParagraph
) -> Font:
    before = [p for p, s in zip(pieces, starts, strict=True) if s <= at]
    if before:
        return before[-1].font
    return pieces[0].font if pieces else paragraph.end


def _spaced(
    pitch: float,
    first: float,
    spacing: tuple[float, bool] | None,
    reduction: float,
    reasons: set[str],
) -> tuple[float, float, float]:
    """A line's height, first baseline and scale under its paragraph's spacing and the reduction.

    A share scales both, as ``normAutofit``'s reduction does (captured, ``shape_text``'s
    ``shrunk``); spacing in points sets the height and scales the baseline with it.
    """
    factor = 1.0
    if spacing is not None:
        value, points = spacing
        if points:
            factor = value / pitch if pitch else 1.0
            reasons.add("spacing")
        elif value != 1.0:
            factor = value
            reasons.add("spacing")
    factor *= 1 - reduction
    return pitch * factor, first * factor, factor


def _clip(
    lines: list[_Line],
    left: float,
    room: float,
    inner: tuple[float, float, float, float],
    found: ShapeBody,
) -> tuple[float, float, float, float]:
    """What of the text shows: the text box (the shape's box less its insets) where it is cut.

    Excel cuts a clipped text at its bottom inset: of nine lines it shows six whole ones and none
    of the seventh, whose top lies below the inset and above the box's edge (captured,
    ``shape_text``'s ``clipped``). Where the text is not cut, the box and every line's extent, as
    far as its pitch reaches.
    """
    x0, y0, x1, y1 = inner
    reach = [x0, y0, x1, y1]
    for line in lines:
        start = _start(line, left, room)
        reach[0] = min(reach[0], start)
        reach[2] = max(reach[2], start + line.width)
        reach[1] = min(reach[1], line.baseline - line.pitch)
        reach[3] = max(reach[3], line.baseline + line.pitch)
    if not found.clip_x:
        x0, x1 = reach[0], reach[2]
    if not found.clip_y:
        y0, y1 = reach[1], reach[3]
    return x0, y0, x1, y1


def _start(line: _Line, left: float, room: float) -> float:
    if line.align == "ctr":
        return left + (room - line.width) / 2
    if line.align == "r":
        return left + room - line.width
    return left


def _drawn(
    line: _Line, left: float, room: float, clip: tuple[float, float, float, float]
) -> ShapeTextLine:
    x = _start(line, left, room)
    runs = []
    at = x
    for text, font, run_width in line.pieces:
        runs.append(
            TextRun(
                text=text,
                x=at,
                y=line.baseline,
                width=run_width,
                clip=clip,
                align="left",
                source=(0, 0),
                font=font,
                color=font.color,
            )
        )
        at += run_width
    return ShapeTextLine(x, line.baseline, tuple(runs))
