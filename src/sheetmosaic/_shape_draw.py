"""A shape's geometry, fill, outline and shadow as Excel draws them (§4.22).

The reader keeps xlio's records on the ``Shape`` (``_fill``, ``_outline``, ``_shadow``,
``_effects``, ``_adjustments``); :func:`drawable` tells whether the layout draws a shape, and
:func:`resolve` gives what it draws: the path, the paint inside it, the outline and the shadow,
resolved, so that an output draws and never derives. :func:`ends` gives the outlines of a line's
arrowheads, and the path its stroke follows, for every output to call.
"""

from __future__ import annotations

import math
from collections.abc import Iterator
from typing import Any, Literal

import xlio

from sheetmosaic._shape_model import (
    LineDraw,
    LineEndDraw,
    Paint,
    PathCommand,
    ShadowDraw,
    Shape,
)

GEOMETRIES = frozenset({"rect", "roundRect", "ellipse", "line", "straightConnector1"})
"""The preset geometries drawn; a shape of any other is reported (``drawing.shape``)."""

_OPEN = frozenset({"line", "straightConnector1"})
_FILLS = frozenset({"noFill", "solidFill", "gradFill", "pattFill"})
_HEX = frozenset("0123456789ABCDEFabcdef")
_ROUND_DEFAULT = 16667
"""A rounded rectangle's default adjust value: its corners' radius in thousandths of a percent of
the shorter side (Ecma's ``roundRect``)."""
_KAPPA = 0.5522847498307936
"""A quarter circle's control points lie this share of its radius along the tangents."""

DASHES: dict[str, tuple[float, ...]] = {
    "dash": (4, 3),
    "dot": (1, 3),
    "lgDash": (8, 3),
    "dashDot": (4, 3, 1, 3),
    "lgDashDot": (8, 3, 1, 3),
    "lgDashDotDot": (8, 3, 1, 3, 1, 3),
    "sysDash": (3, 1),
    "sysDot": (1, 1),
    "sysDashDot": (3, 1, 1, 1),
    "sysDashDotDot": (3, 1, 1, 1, 1, 1),
}
"""Each preset dash's dashes and gaps, in widths of the line (Ecma's ``ST_PresetLineDashVal``)."""

_END_SIZES = {"sm": 2.0, "med": 3.0, "lg": 5.0}
"""An end's width and length in widths of the line, by size."""

_END_KINDS = frozenset({"triangle", "stealth", "diamond", "oval", "arrow"})
_CAPS: dict[str | None, Literal["flat", "round", "square"]] = {
    None: "flat",
    "flat": "flat",
    "rnd": "round",
    "sq": "square",
}
_JOINS: dict[str | None, Literal["round", "bevel", "miter"]] = {
    None: "round",
    "round": "round",
    "bevel": "bevel",
    "miter": "miter",
}

DEVICE_PIXEL = {"mac": 0.5, "windows": 0.75}
"""A device pixel in points at zoom 100, by platform."""

SHADOW_BLUR = {"mac": 0.30, "windows": 0.42}
"""A shadow's Gaussian standard deviation per point of its blur radius (``blurRad``), by
platform, as measured on the captures ``shape_core`` and ``windows/shape_core``."""


def drawable(item: xlio.DrawingObject) -> bool:
    """Whether the layout draws this shape or connector; else it is reported (``drawing.shape``).

    Drawn: a rectangle, rounded rectangle, ellipse, line or straight connector without a theme
    style or text, whose fill is none, solid, a gradient or a pattern and whose outline is none
    or one of those fills with a width, one line (no compound) centered on the path, a preset
    dash or none; every color an ``srgbClr`` or a ``sysClr`` with its last color, with no
    modifier but ``alpha``. What Excel draws where the file names no fill or no outline, for a
    custom dash, a compound line or an inside outline, is not captured in this repository yet.
    """
    shape = item.shape
    if shape is None or item.kind not in ("shape", "connector"):
        return False
    if shape.style is not None or shape.geometry not in GEOMETRIES:
        return False
    if shape.custom_geometry is not None or _has_text(item.element):
        return False
    if shape.geometry == "roundRect" and _adjust(shape.adjustments) is None:
        return False
    if shape.fill is None or not _fill_drawn(shape.fill):
        return False
    line = shape.outline
    if line is None or line.fill is None or line.fill not in _FILLS:
        return False
    if line.fill != "noFill":
        if line.width is None or line.compound not in (None, "sng"):
            return False
        if line.alignment not in (None, "ctr") or not _line_fill_drawn(line):
            return False
        if line.dash not in (None, "solid") and line.dash not in DASHES:
            return False
        if line.cap not in _CAPS or line.join not in _JOINS:
            return False
    shadow = shape.shadow
    return shadow is None or color(shadow.color) is not None


def _has_text(element: Any) -> bool:
    if element is None:
        return False
    body = next((c for c in element if _local(c) == "txBody"), None)
    return body is not None and any((t.text or "").strip() for t in body.iter() if _local(t) == "t")


def _local(element: Any) -> str:
    return str(element.tag).rpartition("}")[2]


def _adjust(adjustments: tuple[tuple[str, str | None], ...]) -> int | None:
    """A rounded rectangle's adjust value, or ``None`` when it is not a plain number."""
    value = _ROUND_DEFAULT
    for name, formula in adjustments:
        if name != "adj":
            continue
        words = (formula or "").split()
        if len(words) != 2 or words[0] != "val":
            return None
        try:
            value = int(words[1])
        except ValueError:
            return None
    return max(0, min(value, 50000))


def _fill_drawn(fill: xlio.DrawingFill) -> bool:
    if fill.kind == "noFill":
        return True
    if fill.kind == "solidFill":
        return color(fill.color) is not None
    if fill.kind == "gradFill":
        return bool(fill.stops) and all(color(s.color) is not None for s in fill.stops)
    if fill.kind == "pattFill":
        return color(fill.foreground) is not None and color(fill.background) is not None
    return False


def _line_fill_drawn(line: xlio.DrawingLine) -> bool:
    if line.fill == "solidFill":
        return color(line.color) is not None
    source = line.source
    fill = next((c for c in source if _local(c) == line.fill), None) if source is not None else None
    return fill is not None and _fill_drawn(_raw_fill(fill))


def _raw_fill(element: Any) -> xlio.DrawingFill:
    """A line's gradient or pattern fill, which xlio gives raw (``DrawingLine.source``)."""
    kind = _local(element)
    if kind == "gradFill":
        listed = next((c for c in element if _local(c) == "gsLst"), None)
        stops = tuple(
            xlio.DrawingGradientStop(_position(gs.get("pos")), _raw_color(gs))
            for gs in (listed if listed is not None else ())
            if _local(gs) == "gs"
        )
        return xlio.DrawingFill("gradFill", stops=stops)
    fg = next((c for c in element if _local(c) == "fgClr"), None)
    bg = next((c for c in element if _local(c) == "bgClr"), None)
    return xlio.DrawingFill(
        "pattFill",
        pattern=element.get("prst"),
        foreground=_raw_color(fg) if fg is not None else None,
        background=_raw_color(bg) if bg is not None else None,
    )


def _position(text: str | None) -> float | None:
    try:
        return int(text or "") / 100000
    except ValueError:
        return None


def _raw_color(element: Any) -> xlio.DrawingColor | None:
    found = next(iter(element), None)
    if found is None:
        return None
    kind = _local(found)
    if kind != "srgbClr" and kind != "sysClr":
        return None
    modifiers = tuple((_local(m), m.get("val")) for m in found)
    named: Literal["srgbClr", "sysClr"] = "srgbClr" if kind == "srgbClr" else "sysClr"
    return xlio.DrawingColor(named, found.get("val"), found.get("lastClr"), modifiers)


def color(found: xlio.DrawingColor | None) -> Paint | None:
    """The paint a color draws, or ``None`` when the layout does not resolve it.

    An ``srgbClr``, or a ``sysClr`` by the color it had when the file was saved (``lastClr``);
    an ``alpha`` modifier is its opacity. Scheme colors and the other modifiers are not
    resolved here (a theme-styled shape is reported).
    """
    if found is None:
        return None
    value = {"srgbClr": found.value, "sysClr": found.last}.get(found.kind)
    if value is None or len(value) != 6 or not set(value) <= _HEX:
        return None
    alpha = 1.0
    for name, text in found.modifiers:
        if name != "alpha":
            return None
        try:
            alpha = max(0, min(int(text or ""), 100000)) / 100000
        except ValueError:
            return None
    return Paint(value.upper(), alpha)


def _mix(first: Paint, second: Paint, share: float) -> Paint:
    """``first`` and ``second`` blended, ``share`` of the way to ``second``."""
    a = [int(first.color[k : k + 2], 16) for k in (0, 2, 4)]
    b = [int(second.color[k : k + 2], 16) for k in (0, 2, 4)]
    mixed = "".join(f"{round(x + (y - x) * share):02X}" for x, y in zip(a, b, strict=True))
    return Paint(mixed, first.alpha + (second.alpha - first.alpha) * share)


def paint(fill: xlio.DrawingFill) -> Paint | None:
    """What a fill paints, or ``None`` for none.

    A solid color; a gradient as its color at its middle and a pattern as its two colors half
    and half (both approximated and reported).
    """
    if fill.kind == "solidFill":
        return color(fill.color)
    if fill.kind == "gradFill":
        stops = sorted(
            ((s.position if s.position is not None else 0.0, color(s.color)) for s in fill.stops),
            key=lambda s: s[0],
        )
        resolved = [(p, c) for p, c in stops if c is not None]
        before = [s for s in resolved if s[0] <= 0.5]
        after = [s for s in resolved if s[0] >= 0.5]
        if not before or not after:
            return (before or after)[-1 if before else 0][1]
        (p0, c0), (p1, c1) = before[-1], after[0]
        return c0 if p1 == p0 else _mix(c0, c1, (0.5 - p0) / (p1 - p0))
    if fill.kind == "pattFill":
        fg, bg = color(fill.foreground), color(fill.background)
        return _mix(bg, fg, 0.5) if fg is not None and bg is not None else None
    return None


def codes(shape: Shape) -> Iterator[str]:
    """The census codes of what the layout approximates in a drawn shape."""
    kinds = []
    if shape._fill is not None:
        kinds.append(shape._fill.kind)
    if shape._outline is not None and shape._outline.fill is not None:
        kinds.append(shape._outline.fill)
    if "gradFill" in kinds:
        yield "shape.gradient"
    if "pattFill" in kinds:
        yield "shape.pattern"
    shadow = shape._shadow
    warped = shadow is not None and (
        any(s not in (None, 1.0) for s in shadow.scale)
        or any(k not in (None, 0.0) for k in shadow.skew)
    )
    if warped or any(e != "outerShdw" for e in shape._effects):
        yield "shape.effect"


def width(found: float, platform: str) -> float:
    """A line's width as Excel draws it at zoom 100: whole device pixels, at least one.

    Captured on both platforms (``shape_core``): on Windows 0.25, 0.75 and 1 pt draw a device
    pixel, 1.5 pt two, 3 pt four and 6 pt eight; on the Mac 0.25 pt one, 0.75 and 1 pt two.
    """
    pixel = DEVICE_PIXEL.get(platform, 0.75)
    return max(1, math.floor(found / pixel + 0.5)) * pixel


def resolve(
    shape: Shape, width_pt: float, height_pt: float, platform: str
) -> tuple[tuple[PathCommand, ...], Paint | None, LineDraw | None, ShadowDraw | None]:
    """A drawn shape's path, fill, outline and shadow, in a frame of this size (§4.22)."""
    geometry = shape.geometry or "rect"
    path = _path(geometry, width_pt, height_pt, shape._adjustments)
    fill = None
    if shape._fill is not None and geometry not in _OPEN:
        fill = paint(shape._fill)
    line = _line(shape._outline, platform, geometry in _OPEN)
    shadow = None
    found = shape._shadow
    if found is not None and (shadow_paint := color(found.color)) is not None:
        distance = (found.distance or 0) / 12700
        turn = math.radians(found.direction or 0.0)
        blur = (found.blur or 0) / 12700 * SHADOW_BLUR.get(platform, 0.42)
        shadow = ShadowDraw(
            distance * math.cos(turn), distance * math.sin(turn), blur, shadow_paint
        )
    return path, fill, line, shadow


def _line(found: xlio.DrawingLine | None, platform: str, open_path: bool) -> LineDraw | None:
    if found is None or found.fill in (None, "noFill"):
        return None
    if found.fill == "solidFill":
        line_paint = color(found.color)
    else:
        element = next(c for c in found.source if _local(c) == found.fill)  # type: ignore[union-attr]
        line_paint = paint(_raw_fill(element))
    if line_paint is None:
        return None
    drawn = width((found.width or 0) / 12700, platform)
    pattern = DASHES.get(found.dash or "", ())
    return LineDraw(
        width=drawn,
        paint=line_paint,
        dash=tuple(k * drawn for k in pattern),
        cap=_CAPS[found.cap],
        join=_JOINS[found.join],
        head=_end(found.head, drawn) if open_path else None,
        tail=_end(found.tail, drawn) if open_path else None,
    )


def _end(found: xlio.LineEnd | None, line_width: float) -> LineEndDraw | None:
    if found is None or found.type not in _END_KINDS:
        return None
    across = _END_SIZES.get(found.width or "med", 3.0) * line_width
    along = _END_SIZES.get(found.length or "med", 3.0) * line_width
    return LineEndDraw(found.type, across, along)  # type: ignore[arg-type]


def _path(
    geometry: str, w: float, h: float, adjustments: tuple[tuple[str, str | None], ...]
) -> tuple[PathCommand, ...]:
    """The preset's outline in a frame ``w`` by ``h``, in points from its center."""
    left, top, right, bottom = -w / 2, -h / 2, w / 2, h / 2
    if geometry in _OPEN:
        return (("move", (left, top)), ("line", (right, bottom)))
    if geometry == "ellipse":
        rx, ry = w / 2, h / 2
        kx, ky = rx * _KAPPA, ry * _KAPPA
        return (
            ("move", (right, 0.0)),
            ("cubic", (right, ky, kx, bottom, 0.0, bottom)),
            ("cubic", (-kx, bottom, left, ky, left, 0.0)),
            ("cubic", (left, -ky, -kx, top, 0.0, top)),
            ("cubic", (kx, top, right, -ky, right, 0.0)),
            ("close", ()),
        )
    if geometry == "roundRect":
        r = min(w, h) * (_adjust(adjustments) or 0) / 100000
        if r > 0:
            k = r * (1 - _KAPPA)
            return (
                ("move", (left + r, top)),
                ("line", (right - r, top)),
                ("cubic", (right - k, top, right, top + k, right, top + r)),
                ("line", (right, bottom - r)),
                ("cubic", (right, bottom - k, right - k, bottom, right - r, bottom)),
                ("line", (left + r, bottom)),
                ("cubic", (left + k, bottom, left, bottom - k, left, bottom - r)),
                ("line", (left, top + r)),
                ("cubic", (left, top + k, left + k, top, left + r, top)),
                ("close", ()),
            )
    return (
        ("move", (left, top)),
        ("line", (right, top)),
        ("line", (right, bottom)),
        ("line", (left, bottom)),
        ("close", ()),
    )


EndShape = tuple[Literal["polygon", "ellipse", "polyline"], tuple[float, ...]]
"""An arrowhead's outline: ``polygon`` (x, y pairs, filled), ``ellipse`` (center, the radii
along and across the line, and the line's angle in degrees; filled) or ``polyline`` (x, y pairs,
stroked with the line's width)."""


def ends(
    path: tuple[PathCommand, ...], line: LineDraw
) -> tuple[tuple[PathCommand, ...], list[EndShape]]:
    """The path a line's stroke follows and its ends' outlines, in the path's frame.

    An end lies on the path's first or last point, along its first or last segment: a
    triangle, stealth arrow or open arrow with its tip there (an open arrow's two strokes,
    mitered, reach it), a diamond or oval centered there (captured on both platforms,
    ``shape_core``).
    Under a triangle or stealth arrow the stroke stops half the head's length short of the
    tip, so that its flat end does not show past the head.
    """
    if (line.head is None and line.tail is None) or len(path) < 2:
        return path, []
    points = [args[-2:] for _, args in path if args]
    start, after = points[0], points[1]
    end, before = points[-1], points[-2]
    shapes: list[EndShape] = []
    trimmed = list(path)
    for found, tip, back, index in ((line.head, start, after, 0), (line.tail, end, before, -1)):
        if found is None:
            continue
        dx, dy = tip[0] - back[0], tip[1] - back[1]
        size = math.hypot(dx, dy)
        if size == 0:
            continue
        ux, uy = dx / size, dy / size
        shapes.append(_end_shape(found, tip, ux, uy, line.width))
        if found.kind in ("triangle", "stealth"):
            cut = min(found.length / 2, size)
            command, args = trimmed[index]
            moved = (tip[0] - ux * cut, tip[1] - uy * cut)
            trimmed[index] = (command, (*args[:-2], *moved))
    return tuple(trimmed), shapes


def _end_shape(
    found: LineEndDraw, tip: tuple[float, ...], ux: float, uy: float, line_width: float
) -> EndShape:
    x, y = tip
    nx, ny = -uy, ux
    half, length = found.width / 2, found.length
    if found.kind == "arrow":  # its stroked point, mitered, reaches the tip
        reach = line_width / 2 * math.hypot(half, length) / half if half > 0 else 0.0
        x, y = x - ux * reach, y - uy * reach
    if found.kind == "oval":
        return ("ellipse", (x, y, length / 2, half, math.degrees(math.atan2(uy, ux))))
    if found.kind == "diamond":
        return ("polygon", (
            x + ux * length / 2, y + uy * length / 2, x + nx * half, y + ny * half,
            x - ux * length / 2, y - uy * length / 2, x - nx * half, y - ny * half,
        ))  # fmt: skip
    bx, by = x - ux * length, y - uy * length
    corners = (bx + nx * half, by + ny * half, x, y, bx - nx * half, by - ny * half)
    if found.kind == "arrow":
        return ("polyline", corners)
    if found.kind == "stealth":
        notch = (x - ux * length / 2, y - uy * length / 2)
        return ("polygon", (*corners, *notch))
    return ("polygon", corners)
