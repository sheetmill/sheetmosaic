"""Theme-styled shapes: a shape's style references and scheme colors resolved (§4.22).

A shape takes from its theme style (``xdr:style``) what its own properties (``spPr``) leave out:
the fill of the format scheme's fill list its ``fillRef`` names, the outline of its ``lnRef``
with the shape's own outline settings over it, and the effects of its ``effectRef`` unless it
lists effects of its own. A style's placeholder color (``phClr``) is the reference's color. Every
color is then resolved to ``RRGGBB`` and an opacity through the theme's colors and its modifiers,
so that the layout draws theme-styled and plain shapes alike. Captured on both platforms
(``shape_theme``).
"""

from __future__ import annotations

import colorsys
import dataclasses
import math
from collections.abc import Callable
from dataclasses import dataclass
from typing import Any

import xlio

from sheetmosaic._shape_draw import effect_list

_SLOTS = (
    "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5",
    "accent6", "hlink", "folHlink",
)  # fmt: skip
_MAPPED = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
"""The text and background colors' slots: a workbook has no color map, and Excel takes the
default one (text 1 is dark 1; captured, ``shape_theme``'s ``tx1``)."""
_HEX = frozenset("0123456789ABCDEFabcdef")
_SOLID = ("scene3d", "sp3d")


@dataclass(frozen=True, slots=True)
class ShapeTheme:
    """What a shape's colors and style references resolve through: the book's theme.

    Attributes:
        colors: Each color slot of the theme's scheme (``dk1``, ``accent1``, ...) that holds a
            color, as ``RRGGBB``.
        formats: The theme's format scheme, or ``None`` when it has none.
        major_font: The theme's headings typeface (``+mj-lt``), or ``""``.
        minor_font: The theme's body typeface (``+mn-lt``), or ``""``.
    """

    colors: dict[str, str]
    formats: xlio.FormatScheme | None
    major_font: str = ""
    minor_font: str = ""


NO_THEME = ShapeTheme({}, None)


def shape_theme(theme: xlio.Theme | None) -> ShapeTheme:
    """The book's theme as shapes resolve through it."""
    if theme is None:
        return NO_THEME
    colors = {}
    for slot in _SLOTS if theme.colors is not None else ():
        rgb = getattr(theme.colors, slot).rgb
        if rgb is not None:
            colors[slot] = rgb
    return ShapeTheme(colors, theme.formats, theme.major_fonts.latin, theme.minor_fonts.latin)


def color(
    found: xlio.DrawingColor | None,
    theme: ShapeTheme,
    placeholder: xlio.DrawingColor | None = None,
) -> xlio.DrawingColor | None:
    """A color as an ``srgbClr`` whose only modifier is its ``alpha``, else ``found`` unchanged.

    An ``srgbClr``, a ``sysClr`` by its ``lastClr``, a scheme color through the theme, the
    placeholder ``phClr`` as ``placeholder`` resolved; then the modifiers in file order:
    ``lumMod``, ``lumOff``, ``satMod`` and ``satOff`` in HSL (the saturation not capped before
    the color is turned back to RGB, whose channels are), ``shade`` and ``tint`` in linear RGB
    (toward black and white), ``alpha`` the opacity. Each captured on both platforms
    (``shape_theme``), as is the last step: a channel exactly half way between two levels takes
    the lower (text 1, black, lightened 50% is ``7F7F7F``). A color the layout cannot resolve
    (a preset or HSL color, another modifier, a ``hueOff`` or ``alphaOff`` other than zero, a slot
    the theme lacks) is left as it is, so that the shape is reported.
    """
    if found is None:
        return None
    alpha = 1.0
    if found.kind == "schemeClr" and found.value == "phClr":
        base = color(placeholder, theme) if placeholder is not None else None
        if base is None or base.kind != "srgbClr":
            return found
        rgb = base.value
        alpha = _alpha(base)
    elif found.kind == "schemeClr":
        rgb = theme.colors.get(_MAPPED.get(found.value or "", found.value or ""))
    elif found.kind == "srgbClr":
        rgb = found.value
    elif found.kind == "sysClr":
        rgb = found.last
    else:
        return found
    if rgb is None or len(rgb) != 6 or not set(rgb) <= _HEX:
        return found
    channels = [int(rgb[k : k + 2], 16) / 255 for k in (0, 2, 4)]
    for name, text in found.modifiers:
        try:
            value = int(text or "") / 100000
        except ValueError:
            return found
        if name == "alpha":
            alpha = max(0.0, min(value, 1.0))
        elif name in _NO_OFFSET and value == 0:
            continue  # SmartArt's saved colors carry them at zero (capture smartart)
        elif name in _STEPS:
            channels = [max(0.0, min(c, 1.0)) for c in _STEPS[name](channels, value)]
        else:
            return found
    hexed = "".join(f"{math.ceil(c * 255 - 0.5):02X}" for c in channels)
    modifiers = (("alpha", str(round(alpha * 100000))),) if alpha < 1 else ()
    return xlio.DrawingColor("srgbClr", hexed, None, modifiers)


_NO_OFFSET = frozenset({"hueOff", "alphaOff"})
"""Modifiers taken only at zero, which changes nothing; another value is not captured in this
repository yet, and the color is left unresolved (the shape reported)."""


def _alpha(found: xlio.DrawingColor) -> float:
    return next((int(v or "") / 100000 for k, v in found.modifiers if k == "alpha"), 1.0)


def _hsl(change: Callable[[float, float, float, float], tuple[float, float, float]]) -> Any:
    def step(channels: list[float], value: float) -> list[float]:
        hue, lightness, saturation = colorsys.rgb_to_hls(*channels)
        hue, lightness, saturation = change(hue, lightness, saturation, value)
        lightness = max(0.0, min(lightness, 1.0))
        chroma = (1 - abs(2 * lightness - 1)) * max(saturation, 0.0)
        x = chroma * (1 - abs((hue * 6) % 2 - 1))
        low = lightness - chroma / 2
        sector = int(hue * 6) % 6
        r, g, b = ((chroma, x, 0), (x, chroma, 0), (0, chroma, x), (0, x, chroma),
                   (x, 0, chroma), (chroma, 0, x))[sector]  # fmt: skip
        return [r + low, g + low, b + low]

    return step


def _linear(change: Callable[[float, float], float]) -> Any:
    def step(channels: list[float], value: float) -> list[float]:
        return [_to_srgb(change(_to_linear(c), value)) for c in channels]

    return step


def _to_linear(c: float) -> float:
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def _to_srgb(c: float) -> float:
    c = max(0.0, min(c, 1.0))
    return 12.92 * c if c <= 0.0031308 else 1.055 * c ** (1 / 2.4) - 0.055


_STEPS: dict[str, Callable[[list[float], float], list[float]]] = {
    "lumMod": _hsl(lambda h, lum, s, v: (h, lum * v, s)),
    "lumOff": _hsl(lambda h, lum, s, v: (h, lum + v, s)),
    "satMod": _hsl(lambda h, lum, s, v: (h, lum, s * v)),
    "satOff": _hsl(lambda h, lum, s, v: (h, lum, s + v)),
    "shade": _linear(lambda c, v: c * v),
    "tint": _linear(lambda c, v: 1 - (1 - c) * v),
}


def fill(
    found: xlio.DrawingFill | None,
    theme: ShapeTheme,
    placeholder: xlio.DrawingColor | None = None,
) -> xlio.DrawingFill | None:
    """A fill with every color resolved (:func:`color`)."""
    if found is None:
        return None

    def own(c: xlio.DrawingColor | None) -> xlio.DrawingColor | None:
        return color(c, theme, placeholder)

    return dataclasses.replace(
        found,
        color=own(found.color),
        foreground=own(found.foreground),
        background=own(found.background),
        stops=tuple(dataclasses.replace(s, color=own(s.color)) for s in found.stops),
    )


@dataclass(frozen=True, slots=True)
class Styled:
    """A shape's fill, outline and effects as drawn: its own over its style's, colors resolved.

    Attributes:
        fill: The fill, or ``None`` when neither the shape nor its style gives one.
        outline: The outline, or ``None`` when neither gives one.
        shadow: The outer shadow, or ``None``.
        effects: The effects by element name, with ``scene3d`` and ``sp3d`` for 3-D.
        effect_list: Each effect's name, attributes and color (``_shape_draw.effect_list``).
        known: Every style reference was found in the theme; else the shape is reported.
    """

    fill: xlio.DrawingFill | None
    outline: xlio.DrawingLine | None
    shadow: xlio.DrawingShadow | None
    effects: tuple[str, ...]
    effect_list: tuple[tuple[str, tuple[tuple[str, str], ...], xlio.DrawingColor | None], ...]
    known: bool


def styled(item: xlio.DrawingObject, theme: ShapeTheme) -> Styled:
    """A shape's fill, outline and effects: its own over its theme style's, colors resolved."""
    shape = item.shape
    properties = _child(item.element, "spPr")
    solid = tuple(_local(c) for c in (properties if properties is not None else ())
                  if _local(c) in _SOLID)  # fmt: skip
    if shape is None:
        return Styled(None, None, None, solid, (), True)
    style = shape.style
    known = True
    found_fill = shape.fill
    if found_fill is None and style is not None and style.fill is not None:
        found_fill, placed = _reference(style.fill, theme, "fill")
        known &= placed
        found_fill = fill(found_fill, theme, style.fill.color)
    else:
        found_fill = fill(found_fill, theme)
    outline = shape.outline
    if style is not None and style.line is not None:
        line, placed = _reference(style.line, theme, "line")
        known &= placed
        outline = _over(outline, line)
        placeholder = style.line.color
    else:
        placeholder = None
    if outline is not None:
        outline = dataclasses.replace(outline, color=color(outline.color, theme, placeholder))
    own_effects = properties is not None and any(
        _local(c) in ("effectLst", "effectDag") for c in properties
    )
    if own_effects or style is None or style.effect is None:
        shadow = shape.shadow
        listed = effect_list(properties)
        effects = (*shape.effects, *solid)
        placeholder = None
    else:
        effect, placed = _reference(style.effect, theme, "effect")
        known &= placed
        shadow = effect.shadow if effect is not None else None
        listed = effect_list(effect.source) if effect is not None else ()
        inner = effect.source if effect is not None and effect.source is not None else ()
        effects = (
            *(effect.effects if effect is not None else ()),
            *solid,
            *(_local(c) for c in inner if _local(c) in _SOLID),
        )
        placeholder = style.effect.color
    if shadow is not None:
        shadow = dataclasses.replace(shadow, color=color(shadow.color, theme, placeholder))
    listed = tuple((n, a, color(c, theme, placeholder)) for n, a, c in listed)
    return Styled(found_fill, outline, shadow, tuple(dict.fromkeys(effects)), listed, known)


def _reference(reference: xlio.StyleReference, theme: ShapeTheme, kind: str) -> tuple[Any, bool]:
    """The style a reference names, and whether it was found: ``idx`` 0 is none.

    Fills, lines and effects count from 1 in their lists, and a fill from 1001 in the background
    fills (captured on both platforms, ``shape_theme``: effect 1 of the current Office scheme
    is its first, empty, one).
    """
    index = reference.index
    formats = theme.formats
    if index == 0:
        none: Any = {"fill": xlio.DrawingFill("noFill"), "line": xlio.DrawingLine(fill="noFill")}
        return none.get(kind), True
    if index is None or formats is None:
        return None, False
    listed: tuple[Any, ...] = {
        "fill": formats.fills,
        "line": formats.lines,
        "effect": formats.effects,
    }[kind]
    if kind == "fill" and index >= 1001:
        listed, index = formats.background_fills, index - 1000
    if not 1 <= index <= len(listed):
        return None, False
    return listed[index - 1], True


def _over(own: xlio.DrawingLine | None, style: xlio.DrawingLine | None) -> xlio.DrawingLine | None:
    """The shape's own outline settings over its style's line: each one the shape sets wins."""
    if own is None or style is None:
        return own or style
    changed = {
        f.name: getattr(own, f.name)
        for f in dataclasses.fields(own)
        if f.name not in ("color", "source") and getattr(own, f.name) is not None
    }
    if own.fill is not None:
        changed |= {"color": own.color, "source": own.source}
    return dataclasses.replace(style, **changed)


def _child(element: Any, name: str) -> Any:
    if element is None:
        return None
    return next((c for c in element if _local(c) == name), None)


def _local(element: Any) -> str:
    return str(element.tag).rpartition("}")[2]
