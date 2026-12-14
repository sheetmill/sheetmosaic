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
from sheetmosaic._model import Font
from sheetmosaic._rendered import TextRun
from sheetmosaic._shape_draw import curve_stops
from sheetmosaic._shape_model import GradientDraw, Paint, PathCommand, PathDraw
from sheetmosaic._slicer_model import Slicer

THEME = {"lt1": 0, "dk1": 1, "lt2": 2, "dk2": 3,
         **{f"accent{k}": 3 + k for k in range(1, 7)}}  # fmt: skip
"""A theme color's place in ``Sheet.theme_colors``."""


@dataclass(frozen=True)
class Look:
    """A button's look: its fill (two colors top to bottom for a gradient), border and text."""

    fill: tuple[str, ...]
    border: str | None
    text: str


@dataclass(frozen=True)
class Style:
    """A built-in slicer style: its frame, its header's line and each state's button."""

    frame: str
    header_line: str
    selected: Look
    selected_no_data: Look
    unselected: Look
    unselected_no_data: Look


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


GEOMETRY = {
    "mac": Geometry(0.5, 19.5, 1.0, 7.0, 7.0, 23.0, 0.0, 2.0),
    "windows": Geometry(0.75, 19.75, 0.75, 6.5, 7.25, 24.25, -0.25, 2.3),
}
"""Each platform's layout, as captured (``slicers``: one to three columns at 19 pt)."""
PITCH = 2.0
"""Points between a row of buttons and the next, past the button height."""
NO_HEADER = 20.0
"""Points the buttons move up when the header is hidden (unverified: no capture in this
repository yet)."""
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
    """A slicer's parts, its text, and whether its style was drawn in the default's place."""
    style = STYLES.get(slicer.style)
    fallback = style is None
    style = style or STYLES[DEFAULT]
    geometry = GEOMETRY.get(platform, GEOMETRY["windows"])
    line = geometry.line

    def paint(ref: str) -> Paint:
        return Paint(color(ref, theme))

    parts = [PathDraw(_rect(0, 0, width, height), paint("lt1"), None)]
    for x, y, w, h in ((0, 0, width, line), (0, height - line, width, line),
                       (0, 0, line, height), (width - line, 0, line, height)):  # fmt: skip
        parts.append(PathDraw(_rect(x, y, w, h), paint(style.frame), None))
    font = Font(FONT[0], FONT[1])
    text: list[TextRun] = []
    shift = 0.0
    if slicer.show_header:
        parts.append(PathDraw(_rect(0, geometry.header_line, width, line),
                              paint(style.header_line), None))  # fmt: skip
        caption = Font(FONT[0], FONT[1], bold=True)
        band = (left, top, width - 40.0, geometry.header_line)
        text.append(_run(slicer.caption, left + 4.0, top + 14.0, caption, color("dk1", theme),
                         band))  # fmt: skip
    else:
        shift = NO_HEADER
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
            inner = _rounded(x + border, y + border, span - 2 * border, button - 2 * border,
                             RADIUS - border)  # fmt: skip
        else:
            inner = outer
        fill: Paint | GradientDraw = paint(look.fill[0])
        if len(look.fill) > 1:
            cx, cy = x + span / 2, y + button / 2
            fill = GradientDraw(
                "linear",
                curve_stops(paint(look.fill[0]), paint(look.fill[1])),
                cx, y, cx, y + button,
            )  # fmt: skip
            del cy
        parts.append(PathDraw(inner, fill, None))
        clip = (left + x, top + y, span, button)
        text.append(_run(item.text, left + x + 6.0, top + y + button / 2 + 4.0, font,
                         color(look.text, theme), clip))  # fmt: skip
    return tuple(parts), tuple(text), fallback


def _run(
    text: str, x: float, baseline: float, font: Font, color: str,
    clip: tuple[float, float, float, float],
) -> TextRun:  # fmt: skip
    return TextRun(text=text, x=x, y=baseline, width=0.0, clip=clip, align="left",
                   source=(0, 0), font=font, color=color)  # fmt: skip
