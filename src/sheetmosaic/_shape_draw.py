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
from typing import TYPE_CHECKING, Any, Literal

import xlio

from sheetmosaic._shape_model import (
    GlowDraw,
    GradientDraw,
    GradientStopDraw,
    LineDraw,
    LineEndDraw,
    Paint,
    PathCommand,
    PathDraw,
    ReflectionDraw,
    ShadowDraw,
    Shape,
)

if TYPE_CHECKING:
    from sheetmosaic._shape_theme import Styled

GEOMETRIES = frozenset({"rect", "roundRect", "ellipse", "line", "straightConnector1"})
"""The preset geometries drawn by their own paths; every other preset Ecma
defines is drawn from its definition (``_preset_geometry``)."""
SHADES = {"darken": (0.0, 0.6), "darkenLess": (0.0, 0.8), "lighten": (1.0, 0.4),
          "lightenLess": (1.0, 0.2)}  # fmt: skip
"""Each fill mode as a mix of the fill with black or white: (the mixed color, the fill's share).
Fitted on a black fill only (``preset_shapes``: a lightened face 60% of the way to white,
``lightenLess`` 80%; a darkened one black); on a colored fill unverified (no capture yet)."""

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


def drawable(item: xlio.DrawingObject, found: Styled) -> bool:
    """Whether the layout draws this shape or connector; else it is reported (``drawing.shape``).

    ``found`` is the shape's fill, outline and effects with its theme style applied and its
    colors resolved (``_shape_theme.styled``). Drawn: a rectangle, rounded rectangle, ellipse,
    line or straight connector without text, whose style references the theme holds, whose fill
    is none, solid, a gradient or a pattern and whose outline is none or one of those fills with
    a width, one line (no compound) centered on the path, a preset dash or none; every color one
    the theme resolves (``_shape_theme.color``). What Excel draws where neither the shape nor a
    style names a fill or an outline, for a custom dash, a compound line or an inside outline,
    is not captured in this repository yet.
    """
    shape = item.shape
    if shape is None or item.kind not in ("shape", "connector") or not found.known:
        return False
    if shape.geometry not in GEOMETRIES and not _evaluates(shape):
        return False
    if shape.custom_geometry is not None or _has_text(item.element):
        return False
    if shape.geometry == "roundRect" and _adjust(shape.adjustments) is None:
        return False
    if found.fill is None or not _fill_drawn(found.fill):
        return False
    line = found.outline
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
    shadow = found.shadow
    return shadow is None or color(shadow.color) is not None


def _evaluates(shape: Any) -> bool:
    """Whether a preset outside ``GEOMETRIES`` is Ecma's and evaluates with its adjust values."""
    from sheetmosaic._preset_geometry import GeometryError, known, paths

    name = shape.geometry
    if not name or not known(name):
        return False
    try:
        paths(name, 100.0, 100.0, tuple(shape.adjustments))
    except GeometryError:
        return False
    return True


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
    if kind not in ("srgbClr", "sysClr", "schemeClr"):
        return None
    modifiers = tuple((_local(m), m.get("val")) for m in found)
    return xlio.DrawingColor(kind, found.get("val"), found.get("lastClr"), modifiers)  # type: ignore[arg-type]


def color(found: xlio.DrawingColor | None) -> Paint | None:
    """The paint a color draws, or ``None`` when the layout does not resolve it.

    An ``srgbClr``, or a ``sysClr`` by the color it had when the file was saved (``lastClr``);
    an ``alpha`` modifier is its opacity. Scheme colors and the other modifiers are resolved
    when the sheet is read (``_shape_theme.color``); one left unresolved draws nothing.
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
    """The census codes of what the layout approximates in a drawn shape.

    ``shape.gradient``: a path gradient whose focus is off the center, or of the ``shape`` kind,
    or a gradient or pattern outline (drawn in one color); ``shape.pattern``: a pattern fill or
    outline; ``shape.effect``: a soft edge or any effect not drawn, an outer shadow's scale or
    skew, a reflection other than Excel's own (straight down, from the
    shape's bottom edge), and 3-D.
    """
    fill = shape._fill
    line = shape._outline.fill if shape._outline is not None else None
    if (fill is not None and fill.kind == "gradFill" and not _even(fill)) or line == "gradFill":
        yield "shape.gradient"
    if "pattFill" in ((fill.kind if fill is not None else None), line):
        yield "shape.pattern"
    shadow = shape._shadow
    warped = shadow is not None and (
        any(s not in (None, 1.0) for s in shadow.scale)
        or any(k not in (None, 0.0) for k in shadow.skew)
    )
    drawn = {name: dict(attrs) for name, attrs, _ in shape._effect_list}
    odd = "reflection" in drawn and not _plain_reflection(drawn["reflection"])
    if warped or odd or any(e not in _DRAWN_EFFECTS for e in shape._effects):
        yield "shape.effect"


_DRAWN_EFFECTS = frozenset({"outerShdw", "innerShdw", "glow", "reflection"})


def _even(fill: xlio.DrawingFill) -> bool:
    """Whether a gradient is drawn as Excel draws it: linear, or a path about the center."""
    if fill.path is None:
        return True
    if fill.path not in ("circle", "rect"):
        return False
    left, top, right, bottom = fill.focus or (0.0, 0.0, 0.0, 0.0)
    return left == right and top == bottom


def _emu(text: str | None) -> int:
    try:
        return max(0, int(text or "0"))
    except ValueError:
        return 0


def _plain_reflection(attrs: dict[str, str]) -> bool:
    """Whether a reflection is one of Excel's own.

    Straight down (``dir`` 90), flipped (``sy`` -100%), from the bottom left, unskewed, starting
    at the top.
    """
    expected = {"dir": "5400000", "sy": "-100000", "algn": "bl", "stPos": "0"}
    return (
        all(attrs.get(k, v) == v for k, v in expected.items())
        and all(attrs.get(k, "0") == "0" for k in ("kx", "ky"))
        and attrs.get("sx", "100000") == "100000"
    )


def effect_list(
    properties: Any,
) -> tuple[tuple[str, tuple[tuple[str, str], ...], xlio.DrawingColor | None], ...]:
    """Each effect of ``spPr``'s ``a:effectLst``: its name, attributes and color as written."""
    if properties is None:
        return ()
    listed = next((c for c in properties if _local(c) == "effectLst"), None)
    if listed is None:
        return ()
    found = []
    for effect in listed:
        color = _raw_color(effect) if len(effect) else None
        found.append((_local(effect), tuple(sorted(effect.attrib.items())), color))
    return tuple(found)


def width(found: float, platform: str) -> float:
    """A line's width as Excel draws it at zoom 100: whole device pixels, at least one.

    Captured on both platforms (``shape_core``): on Windows 0.25, 0.75 and 1 pt draw a device
    pixel, 1.5 pt two, 3 pt four and 6 pt eight; on the Mac 0.25 pt one, 0.75 and 1 pt two.
    """
    pixel = DEVICE_PIXEL.get(platform, 0.75)
    return max(1, math.floor(found / pixel + 0.5)) * pixel


class Resolved:
    """What :func:`resolve` gives: a drawn shape's path, paints and effects."""

    __slots__ = ("glow", "inner_shadow", "parts", "reflection", "shadow")

    def __init__(self) -> None:
        self.parts: tuple[PathDraw, ...] = ()
        self.shadow: ShadowDraw | None = None
        self.glow: GlowDraw | None = None
        self.inner_shadow: ShadowDraw | None = None
        self.reflection: ReflectionDraw | None = None


def resolve(shape: Shape, width_pt: float, height_pt: float, platform: str) -> Resolved:
    """A drawn shape's path, fill, outline, shadow and effects, in a frame of this size (§4.22)."""
    out = Resolved()
    geometry = shape.geometry or "rect"
    fill: Paint | GradientDraw | None = None
    if shape._fill is not None and geometry not in _OPEN:
        if shape._fill.kind == "gradFill":
            fill = gradient(shape._fill, width_pt, height_pt)
        else:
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
    if geometry in GEOMETRIES:
        out.parts = (
            PathDraw(_path(geometry, width_pt, height_pt, shape._adjustments), fill, line),
        )
    else:
        from sheetmosaic._preset_geometry import paths

        out.parts = tuple(
            PathDraw(found.path, _shaded(fill, found.fill), line if found.stroke else None)
            for found in paths(geometry, width_pt, height_pt, shape._adjustments)
        )
    out.shadow = shadow
    _effects(shape, out)
    return out


def _shaded(fill: Paint | GradientDraw | None, mode: str) -> Paint | GradientDraw | None:
    """A path's fill: the shape's, darkened or lightened as its mode says, or none."""
    if mode == "none" or fill is None:
        return None
    shade = SHADES.get(mode)
    if shade is None or not isinstance(fill, Paint):
        return fill
    toward, share = shade
    channels = (int(fill.color[k : k + 2], 16) / 255 for k in (0, 2, 4))
    mixed = (c * share + toward * (1 - share) for c in channels)
    return Paint("".join(f"{round(v * 255):02X}" for v in mixed), fill.alpha)


def _effects(shape: Shape, out: Resolved) -> None:
    """The glow, inner shadow and reflection, as captured on both platforms (``shape_effects``)."""
    for name, attributes, found in shape._effect_list:
        attrs = dict(attributes)
        if name == "glow" and (glow_paint := color(found)) is not None:
            radius = _emu(attrs.get("rad")) / 12700
            if radius > 0:
                out.glow = GlowDraw(GLOW_BLUR * radius, glow_paint, GLOW_GAIN)
        elif name == "innerShdw" and (shade := color(found)) is not None:
            distance = _emu(attrs.get("dist")) / 12700
            turn = math.radians(_degrees(attrs.get("dir")))
            blur = _emu(attrs.get("blurRad")) / 12700 / 2
            out.inner_shadow = ShadowDraw(
                distance * math.cos(turn), distance * math.sin(turn), blur, shade
            )
        elif name == "reflection":
            out.reflection = ReflectionDraw(
                gap=_emu(attrs.get("dist")) / 12700,
                blur=_emu(attrs.get("blurRad")) / 12700 / 2,
                start_alpha=_share(attrs.get("stA"), 1.0),
                end_alpha=_share(attrs.get("endA"), 0.0),
                end=_share(attrs.get("endPos"), 1.0),
            )


GLOW_BLUR = 0.4
"""A glow's Gaussian standard deviation per point of its radius."""
GLOW_GAIN = 4.0
"""What a glow's blurred coverage is multiplied by before it is capped at 1."""
GAMMA = 1.86
"""The exponent of Excel's curve between a two-color gradient's colors."""
CURVE_STOPS = 33
"""The stops a two-color gradient is drawn with, along the curve."""


def _degrees(text: str | None) -> float:
    try:
        value = int(text or "0") / 60000
    except ValueError:
        return 0.0
    return value if math.isfinite(value) else 0.0


def _share(text: str | None, default: float) -> float:
    if text is None:
        return default
    try:
        return max(0.0, min(int(text) / 100000, 1.0))
    except ValueError:
        return default


def gradient(fill: xlio.DrawingFill, w: float, h: float) -> GradientDraw | None:
    """A gradient fill in a frame ``w`` by ``h``, with its stops as Excel blends them.

    Linear at ``a:lin``'s angle (clockwise from the right), from the box's corner furthest back
    along it to the one furthest on; with ``scaled`` the angle is the box's square's, stretched
    with the box. A path gradient about the focus (``a:fillToRect``; the center when its insets
    are even): a circle to the farthest corner, a rectangle to the box. Captured on both
    platforms (``shape_effects``): two colors move along Excel's curve (each channel as
    ``1 - u^1.86`` from its higher end), three or more blend evenly.
    """
    stops = _gradient_stops(fill)
    if not stops:
        return None
    if fill.path is None:
        turn = math.radians(fill.angle or 0.0)
        dx, dy = math.cos(turn), math.sin(turn)
        if fill.scaled and w > 0 and h > 0:
            dx, dy = dx / w, dy / h
            size = math.hypot(dx, dy)
            dx, dy = dx / size, dy / size
        reach = abs(dx) * w / 2 + abs(dy) * h / 2
        return GradientDraw("linear", stops, -dx * reach, -dy * reach, dx * reach, dy * reach)
    left, top, right, bottom = (v or 0.0 for v in (fill.focus or (0.5, 0.5, 0.5, 0.5)))
    fx = (left + (1 - right)) / 2 * w - w / 2
    fy = (top + (1 - bottom)) / 2 * h - h / 2
    if fill.path == "circle":
        radius = max(
            math.hypot(cx - fx, cy - fy) for cx in (-w / 2, w / 2) for cy in (-h / 2, h / 2)
        )
        return GradientDraw("circle", stops, fx, fy, fx + radius, fy)
    return GradientDraw("rect", stops, fx, fy, w / 2, h / 2)


def _gradient_stops(fill: xlio.DrawingFill) -> tuple[GradientStopDraw, ...]:
    found = sorted(
        ((s.position if s.position is not None else 0.0, color(s.color)) for s in fill.stops),
        key=lambda s: s[0],
    )
    stops = [(max(0.0, min(p, 1.0)), c) for p, c in found if c is not None]
    if len(stops) != 2:
        return tuple(GradientStopDraw(p, c) for p, c in stops)
    (p0, c0), (p1, c1) = stops
    a = [int(c0.color[k : k + 2], 16) for k in (0, 2, 4)]
    b = [int(c1.color[k : k + 2], 16) for k in (0, 2, 4)]
    out = []
    for j in range(CURVE_STOPS):
        u = j / (CURVE_STOPS - 1)
        rgb = []
        for x, y in zip(a, b, strict=True):  # each channel nearer its higher end
            if y < x:
                rgb.append(y + (x - y) * (1 - u**GAMMA))
            elif y > x:
                rgb.append(x + (y - x) * (1 - (1 - u) ** GAMMA))
            else:
                rgb.append(x)
        hexed = "".join(f"{round(v):02X}" for v in rgb)
        alpha = c0.alpha + (c1.alpha - c0.alpha) * u
        out.append(GradientStopDraw(p0 + (p1 - p0) * u, Paint(hexed, alpha)))
    return tuple(out)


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
