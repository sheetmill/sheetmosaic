"""How a slicer is drawn: its built-in style's colors and its layout on each platform (§4.26).

Excel's built-in slicer styles are in no standard document: their colors are captured
(``slicers`` and ``windows/slicers``, the theme openpyxl writes), each a theme color at a tint
(``THEME``) or, for some grays, a fixed color; the two platforms draw the same colors. The layout
is captured at Excel's own button height (19 pt) in boxes of 144 by 180 pt, the two platforms
apart by about a point (``GEOMETRY``).
"""

from __future__ import annotations

from dataclasses import dataclass

from sheetmosaic._colors import apply_tint
from sheetmosaic._fill_border_model import Side
from sheetmosaic._model import Font
from sheetmosaic._rendered import TextRun
from sheetmosaic._shape_draw import curve_stops
from sheetmosaic._shape_model import GradientDraw, Paint, PathCommand, PathDraw
from sheetmosaic._slicer_model import CustomStyle, Slicer
from sheetmosaic._table_model import DifferentialFormat

THEME = {"lt1": 0, "dk1": 1, "lt2": 2, "dk2": 3,
         **{f"accent{k}": 3 + k for k in range(1, 7)}}  # fmt: skip
"""A theme color's place in ``Sheet.theme_colors``."""


@dataclass(frozen=True)
class Look:
    """A button's look: its fill, border and text.

    Its fill is two colors top to bottom for a gradient, none when empty; its border ``width``
    times the platform's.
    """

    fill: tuple[str, ...]
    border: str | None
    text: str
    width: float = 1.0
    bold: bool = False
    italic: bool = False


@dataclass(frozen=True)
class Style:
    """A slicer style: its frame, its header's line and each state's button.

    Also its background, and its header's band and caption: a built-in style's on white, its
    caption bold in text 1.
    """

    frame: str | None
    header_line: str | None
    selected: Look
    selected_no_data: Look
    unselected: Look
    unselected_no_data: Look
    background: str | None = "lt1"
    header_fill: str | None = None
    caption: Look = Look((), None, "dk1", bold=True)


_WIDTHS = {"thin": 1.0, "hair": 1.0, "dotted": 1.0, "dashed": 1.0, "medium": 2.0,
           "mediumDashed": 2.0, "thick": 3.0, "double": 3.0}  # fmt: skip
"""A border's width in the platform's widths of a thin one: a medium border draws two
(captured, ``slicer_styles``); the others by the cells' rule."""
_STATES = {
    (True, True): "selectedItemWithData",
    (True, False): "selectedItemWithNoData",
    (False, True): "unselectedItemWithData",
    (False, False): "unselectedItemWithNoData",
}
_DRAWN = frozenset({"wholeTable", "headerRow", *_STATES.values()})


def custom_style(found: CustomStyle) -> tuple[Style, bool]:
    """A slicer style the workbook defines, as drawn, and whether a part of it is not drawn.

    As captured on both platforms (``slicer_styles``): what an element leaves unset draws
    nothing of its own, neither a frame nor a fill nor a border, on white, and text is in text 1.
    The whole's fill is the slicer's background and its border the frame, the header's line and
    each button's border where the button's own element gives none; the header's fill is a band
    across the top, under its caption in the header's font color and styles (bold only where it
    says so); a button's element gives its fill, border and text. Not drawn and reported: a
    hovered button's element (never shown on opening), underlines, strikethrough, sizes and
    fills other than solid.
    """
    elements = dict(found)
    left_out = any(t not in _DRAWN for t in elements) or any(
        d.underline or d.strike or d.size is not None
        or (d.fill is not None and getattr(d.fill, "kind", "solid") != "solid")
        for d in elements.values()
    )  # fmt: skip
    whole = elements.get("wholeTable")
    edge = border_color(whole)

    def look(kind: str) -> Look:
        own = elements.get(kind)
        border = border_color(own) or edge
        side = _side(own) or _side(whole)
        width = _WIDTHS.get(side.style, 1.0) if side is not None else 1.0
        solid = solid_fill(own)
        return Look(
            (solid,) if solid is not None else (),
            border[0] if border else None,
            (own.color if own is not None and own.color else "dk1"),
            width if border else 1.0,
            bool(own is not None and own.bold),
            bool(own is not None and own.italic),
        )  # fmt: skip

    header = elements.get("headerRow")
    style = Style(
        edge[0] if edge else None,
        edge[0] if edge else None,
        look(_STATES[(True, True)]),
        look(_STATES[(True, False)]),
        look(_STATES[(False, True)]),
        look(_STATES[(False, False)]),
        solid_fill(whole) or "lt1",
        solid_fill(header),
        Look((), None, header.color if header is not None and header.color else "dk1",
             bold=bool(header is not None and header.bold),
             italic=bool(header is not None and header.italic)),
    )  # fmt: skip
    return style, left_out


def solid_fill(found: DifferentialFormat | None) -> str | None:
    fill = found.fill if found is not None else None
    return getattr(fill, "fg", None) if getattr(fill, "kind", None) == "solid" else None


def _side(found: DifferentialFormat | None) -> Side | None:
    """A format's first side with a border, or ``None``."""
    if found is None:
        return None
    return next((s for s in (found.top, found.left, found.bottom, found.right) if s), None)


def border_color(found: DifferentialFormat | None) -> tuple[str] | None:
    """A format's border color, where it has a border: its first side's."""
    side = _side(found)
    return (side.drawn_color,) if side is not None else None


def _light(accent: str) -> Style:
    return Style(
        accent, accent,
        Look((f"{accent}@0.6",), "dk1@0.6", "dk1"),
        Look((f"{accent}@0.8",), "dk1@0.8", "828282"),
        Look(("lt1",), "dk1@0.8", "dk1"),
        Look(("lt1",), "E0E0E0", "828282"),
    )  # fmt: skip


def _dark(accent: str) -> Style:
    return Style(
        accent, accent,
        Look((accent,), None, "lt1"),
        Look((f"{accent}@0.6",), None, f"{accent}@-0.25"),
        Look(("C0C0C0",), None, "dk1"),
        Look(("DFDFDF",), None, "959595"),
    )  # fmt: skip


STYLES: dict[str, Style] = {
    **{f"SlicerStyleLight{k}": _light(f"accent{k}") for k in range(1, 7)},
    "SlicerStyleOther1": Style(
        "lt1@-0.5", "lt1@-0.35",
        Look(("lt1@-0.25",), "dk1@0.6", "dk1"),
        Look(("lt1@-0.15",), "dk1@0.8", "dk1"),
        Look(("lt1",), "dk1@0.8", "dk1"),
        Look(("lt1",), "E0E0E0", "959595"),
    ),
    "SlicerStyleOther2": Style(
        "accent1", "accent1",
        Look(("A9C0E2", "C9DDF5"), "dk1@0.6", "dk1"),
        Look(("D5E3F6", "E8F2FB"), "dk1@0.8", "828282"),
        Look(("EAEDF0", "F8F8FA"), "dk1@0.8", "dk1"),
        Look(("F4F6F7", "FEFEFE"), "E0E0E0", "828282"),
    ),
    **{f"SlicerStyleDark{k}": _dark(f"accent{k}") for k in range(1, 7)},
}  # fmt: skip
"""Excel's built-in slicer styles, as captured (``slicers``, both platforms)."""
DEFAULT = "SlicerStyleLight1"
MISSING = Style("accent1", "accent1", *(Look(("lt1",), "accent1", "dk1"),) * 4)
"""What Excel draws for a style name neither the workbook nor Excel defines: a frame, a header
line and every button's border in accent 1, every button white with its text in text 1,
whatever its state (captured, ``slicer_styles``)."""


@dataclass(frozen=True)
class Geometry:
    """Where a platform draws a slicer's parts, in points from its box's top-left corner."""

    line: float
    """The frame's and the header line's width."""
    header_line: float
    """The header line's top."""
    border: float
    """A button's border width."""
    left: float
    """The buttons' left edge."""
    margin: float
    """Points from the last column's right edge to the box's."""
    first: float
    """The first row's top."""
    extra: float
    """A button's height less the button height the file gives."""
    gap: float
    """Points between columns."""
    no_header: float
    """Points the buttons move up when the header is hidden."""


GEOMETRY = {
    "mac": Geometry(0.5, 19.5, 1.0, 7.0, 7.0, 23.0, 0.0, 2.0, 17.0),
    "windows": Geometry(0.75, 19.75, 0.75, 6.5, 7.25, 24.25, -0.25, 2.3, 18.0),
}
"""Each platform's layout, as captured (``slicers``: one to three columns at 19 pt;
``slicer_styles``' window ``slicers_headless``: without a header)."""
PITCH = 2.0
"""Points between a row of buttons and the next, past the button height."""
RADIUS = 2.0
"""A button's corners' radius (approximated from the captures)."""
FONT = ("Calibri", 11.0)
"""The caption's and the buttons' font (approximated: not measured)."""


def color(ref: str, theme: tuple[str, ...]) -> str:
    """A style's color: ``RRGGBB``, or a theme color with an optional tint (``accent1@0.6``)."""
    name, _, tint = ref.partition("@")
    if name not in THEME:
        return name
    index = THEME[name]
    base = theme[index] if index < len(theme) else ("FFFFFF" if name == "lt1" else "000000")
    return apply_tint(base, float(tint)).upper() if tint else base.upper()


def _rect(x: float, y: float, w: float, h: float) -> tuple[PathCommand, ...]:
    return (("move", (x, y)), ("line", (x + w, y)), ("line", (x + w, y + h)),
            ("line", (x, y + h)), ("close", ()))  # fmt: skip


def _rounded(x: float, y: float, w: float, h: float, r: float) -> tuple[PathCommand, ...]:
    r = max(0.0, min(r, w / 2, h / 2))
    k = r * 0.4477152501692064  # 1 - kappa: a quarter circle's control points
    return (
        ("move", (x + r, y)), ("line", (x + w - r, y)),
        ("cubic", (x + w - k, y, x + w, y + k, x + w, y + r)), ("line", (x + w, y + h - r)),
        ("cubic", (x + w, y + h - k, x + w - k, y + h, x + w - r, y + h)), ("line", (x + r, y + h)),
        ("cubic", (x + k, y + h, x, y + h - k, x, y + h - r)), ("line", (x, y + r)),
        ("cubic", (x, y + k, x + k, y, x + r, y)), ("close", ()),
    )  # fmt: skip


def resolve(
    slicer: Slicer,
    left: float,
    top: float,
    width: float,
    height: float,
    platform: str,
    theme: tuple[str, ...],
) -> tuple[tuple[PathDraw, ...], tuple[TextRun, ...], bool]:
    """A slicer's parts, its text, and whether a part of its style is not drawn.

    A style the workbook defines is drawn as :func:`custom_style` says; a name neither the
    workbook nor Excel defines as ``MISSING`` says.
    """
    if slicer._custom is not None:
        style, fallback = custom_style(slicer._custom)
    else:
        style, fallback = STYLES.get(slicer.style) or MISSING, False
    geometry = GEOMETRY.get(platform, GEOMETRY["windows"])
    line = geometry.line

    def paint(ref: str) -> Paint:
        return Paint(color(ref, theme))

    parts = []
    if style.background is not None:
        parts.append(PathDraw(_rect(0, 0, width, height), paint(style.background), None))
    if style.header_fill is not None and slicer.show_header:
        parts.append(PathDraw(_rect(0, 0, width, geometry.header_line), paint(style.header_fill),
                              None))  # fmt: skip
    for x, y, w, h in ((0, 0, width, line), (0, height - line, width, line),
                       (0, 0, line, height), (width - line, 0, line, height)):  # fmt: skip
        if style.frame is not None:
            parts.append(PathDraw(_rect(x, y, w, h), paint(style.frame), None))
    text: list[TextRun] = []
    shift = 0.0
    if slicer.show_header:
        if style.header_line is not None:
            parts.append(PathDraw(_rect(0, geometry.header_line, width, line),
                                  paint(style.header_line), None))  # fmt: skip
        caption = Font(FONT[0], FONT[1], bold=style.caption.bold, italic=style.caption.italic)
        band = (left, top, width - 40.0, geometry.header_line)
        text.append(_run(slicer.caption, left + 4.0, top + 14.0, caption,
                         color(style.caption.text, theme), band))  # fmt: skip
    else:
        shift = geometry.no_header
    columns = max(1, slicer.columns)
    x0, margin, first, extra, gap = (geometry.left, geometry.margin, geometry.first,
                                     geometry.extra, geometry.gap)  # fmt: skip
    button = max(1.0, slicer.button_height + extra)
    pitch = slicer.button_height + PITCH
    span = (width - x0 - margin - gap * (columns - 1)) / columns
    looks = {(True, True): style.selected, (True, False): style.selected_no_data,
             (False, True): style.unselected, (False, False): style.unselected_no_data}  # fmt: skip
    border = geometry.border
    for k, item in enumerate(slicer.items):
        x = x0 + (k % columns) * (span + gap)
        y = first - shift + (k // columns) * pitch
        if y >= height - line or span <= 0:
            break
        look = looks[(item.selected, item.has_data)]
        outer = _rounded(x, y, span, button, RADIUS)
        if look.border is not None:
            parts.append(PathDraw(outer, paint(look.border), None))
            edge = border * look.width
            inner = _rounded(x + edge, y + edge, span - 2 * edge, button - 2 * edge,
                             RADIUS - edge)  # fmt: skip
            if not look.fill:  # an unfilled button shows the background inside its border
                parts.append(PathDraw(inner, paint(style.background or "lt1"), None))
        else:
            inner = outer
        fill: Paint | GradientDraw | None = paint(look.fill[0]) if look.fill else None
        if len(look.fill) > 1:
            cx, cy = x + span / 2, y + button / 2
            fill = GradientDraw(
                "linear",
                curve_stops(paint(look.fill[0]), paint(look.fill[1])),
                cx, y, cx, y + button,
            )  # fmt: skip
            del cy
        if fill is not None:
            parts.append(PathDraw(inner, fill, None))
        clip = (left + x, top + y, span, button)
        drawn = Font(FONT[0], FONT[1], bold=look.bold, italic=look.italic)
        text.append(_run(item.text, left + x + 6.0, top + y + button / 2 + 4.0, drawn,
                         color(look.text, theme), clip))  # fmt: skip
    return tuple(parts), tuple(text), fallback


def _run(
    text: str, x: float, baseline: float, font: Font, color: str,
    clip: tuple[float, float, float, float],
) -> TextRun:  # fmt: skip
    return TextRun(text=text, x=x, y=baseline, width=0.0, clip=clip, align="left",
                   source=(0, 0), font=font, color=color)  # fmt: skip
