"""Icon sets: a conditional format's icon, drawn as an SVG background layer of the cell (§4.21).

The icon lies over the cell's fill and data bar and beneath its text, where
``_conditional_model.icon_box`` places it on the sheet's platform. The artwork is sheetmosaic's own,
in each set's shapes (Excel 2007's 17 and the extension's three), in the colors Excel draws them
(captures ``cf_icons``, ``cf_icons_ext`` and their Windows twins): Excel for Windows draws flat
icons, each in one color, given here as measured; Excel for Mac shades its own, given here as each
icon's median color.
"""

from __future__ import annotations

import re
from typing import TYPE_CHECKING
from urllib.parse import quote

from sheetmosaic._conditional_model import icon_box

if TYPE_CHECKING:
    from sheetmosaic._conditional_model import IconDraw
    from sheetmosaic._rendered import RenderedCell, RenderedRow
    from sheetmosaic.backends.html._bars import Layer

# Shapes, in a 16 by 16 box. Each takes its color.
_UP = "8,1 15,8 11,8 11,15 5,15 5,8 1,8"
_ANGLES = {"up": 0, "up-right": 45, "right": 90, "down-right": 135, "down": 180}


def _arrow(direction: str, color: str) -> str:
    angle = _ANGLES[direction]
    return f"<polygon points='{_UP}' fill='#{color}' transform='rotate({angle} 8 8)'/>"


def _circle(color: str) -> str:
    return f"<circle cx='8' cy='8' r='7.5' fill='#{color}'/>"


def _rimmed(color: str) -> str:
    return "<rect x='0.5' y='0.5' width='15' height='15' rx='3.5' fill='#404040'/>" + (
        f"<circle cx='8' cy='8' r='5.5' fill='#{color}'/>"
    )


def _flag(color: str) -> str:
    return "<rect x='2' y='1' width='1.5' height='14' fill='#727272'/>" + (
        f"<polygon points='3.5,1.5 14.5,5 3.5,9' fill='#{color}'/>"
    )


def _diamond(color: str) -> str:
    return f"<polygon points='8,0.5 15.5,8 8,15.5 0.5,8' fill='#{color}'/>"


def _triangle(color: str) -> str:
    return f"<polygon points='8,1 15.5,15 0.5,15' fill='#{color}'/>"


_GLYPHS = {
    "x": "M5 5 L11 11 M11 5 L5 11",
    "!": "M8 3.5 L8 9.5 M8 12 L8 12.5",
    "check": "M4.5 8.5 L7 11 L11.5 5",
}


def _symbol(glyph: str, color: str, *, circled: bool) -> str:
    path = _GLYPHS[glyph]
    if circled:
        return _circle(color) + (
            f"<path d='{path}' stroke='#FFFFFF' stroke-width='2' stroke-linecap='round' "
            "fill='none'/>"
        )
    return (
        f"<path d='{path}' stroke='#{color}' stroke-width='3' stroke-linecap='round' "
        "stroke-linejoin='round' fill='none' transform='translate(-2 -2) scale(1.25)'/>"
    )


def _rating(filled: int, on: str, off: str) -> str:
    bars = []
    for k in range(4):
        height = 4 + 3.5 * k
        color = on if k < filled else off
        x = 1 + 3.75 * k
        bars.append(
            f"<rect x='{x:g}' y='{15 - height:g}' width='2.75' height='{height:g}' "
            f"fill='#{color}'/>"
        )
    return "".join(bars)


def _quarters(quarters: int, color: str) -> str:
    ring = f"<circle cx='8' cy='8' r='7' fill='#FFFFFF' stroke='#{color}' stroke-width='1.2'/>"
    if quarters == 0:
        return ring
    if quarters == 4:
        return ring + f"<circle cx='8' cy='8' r='7' fill='#{color}'/>"
    ends = {1: "15,8", 2: "8,15", 3: "1,8"}
    large = 1 if quarters == 3 else 0
    return ring + (f"<path d='M8 8 L8 1 A7 7 0 {large} 1 {ends[quarters]} Z' fill='#{color}'/>")


_STAR = "8,0.8 10.2,5.6 15.4,6.1 11.5,9.6 12.6,14.8 8,12.1 3.4,14.8 4.5,9.6 0.6,6.1 5.8,5.6"


def _star(fill: str, gold: str, empty: str) -> str:
    """An empty, half or full star (``fill`` ``0``, ``half`` or ``full``)."""
    if fill == "full":
        return f"<polygon points='{_STAR}' fill='#{gold}'/>"
    outline = f"<polygon points='{_STAR}' fill='#FFFFFF' stroke='#{empty}' stroke-width='1'/>"
    if fill == "0":
        return outline
    return outline + (
        "<clipPath id='h'><rect width='8' height='16'/></clipPath>"
        f"<polygon points='{_STAR}' fill='#{gold}' clip-path='url(#h)'/>"
    )


def _boxes(filled: int, on: str, off: str) -> str:
    """Four boxes, two by two, ``filled`` of them in ``on`` (top left, top right, bottom left)."""
    places = ((1, 1), (8.5, 1), (1, 8.5), (8.5, 8.5))
    return "".join(
        f"<rect x='{x:g}' y='{y:g}' width='6.5' height='6.5' fill='#{on if k < filled else off}'/>"
        for k, (x, y) in enumerate(places)
    )


_RED, _YELLOW, _GREEN = 0, 1, 2
"""Indexes into a platform's traffic colors."""

PALETTES: dict[str, dict[str, tuple[str, ...]]] = {
    "windows": {
        "traffic": ("D65532", "EAC282", "68A490"),
        "gray": ("808080",),
        "black": ("505050",),
        "red_to_black": ("505050", "B1B1B1", "EDB2A3", "D86344"),
        "rating": ("335F8C", "B3B3B3"),
        "arrows": ("D65532", "EAC282", "68A490"),
        "flags": ("D65532", "EAC282", "68A490"),
        "rimmed": ("D65532", "EAC282", "68A490"),
        "signs": ("D65532", "EAC282", "68A490"),
        "symbols": ("D65532", "EAC282", "68A490"),
        "symbols2": ("D65532", "EAC282", "68A490"),
        "stars": ("EAC282", "727272"),
        "triangles": ("D65532", "EDC87E", "68A490"),
        "boxes": ("4A7DB1", "B3B3B3"),
    },
    "mac": {
        "traffic": ("E87776", "F8CD68", "5BB772"),
        "gray": ("6D6D6D",),
        "black": ("3E3E3E",),
        "red_to_black": ("010101", "BFBFBF", "FF8D89", "FF0000"),
        "rating": ("1D4773", "A7A7A7"),
        "arrows": ("B14942", "E69B34", "44844A"),
        "flags": ("E25755", "DEB043", "67AE51"),
        "rimmed": ("DB403B", "E19E2B", "48A446"),
        "signs": ("E67171", "F3C155", "5BB772"),
        "symbols": ("D76B65", "EAAF4E", "5AA263"),
        "symbols2": ("BE5E59", "E39743", "4B8E51"),
        "stars": ("DEC459", "BEBEBE"),
        "triangles": ("CA6D6C", "EEB14E", "5FA268"),
        "boxes": ("6485A8", "E5E5E5"),
    },
}
"""Each platform's colors, by family: red, yellow and green, or the family's own."""
_QUARTERS = {"windows": "505050", "mac": "202020"}

_ARROWS = {
    3: (("down", _RED), ("right", _YELLOW), ("up", _GREEN)),
    4: (("down", _RED), ("down-right", _YELLOW), ("up-right", _YELLOW), ("up", _GREEN)),
    5: (
        ("down", _RED),
        ("down-right", _YELLOW),
        ("right", _YELLOW),
        ("up-right", _YELLOW),
        ("up", _GREEN),
    ),
}


def artwork(icon_set: str, index: int, platform: str) -> str | None:
    """The SVG of ``icon_set``'s icon ``index`` (0 the lowest values') on ``platform``.

    ``None`` for a set or an index sheetmosaic has no artwork for.
    """
    colors = PALETTES.get(platform, PALETTES["windows"])
    count = int(icon_set[0]) if icon_set[:1].isdigit() else 0
    if not 0 <= index < count:
        return None
    name = icon_set[1:]
    shape: str | None = None
    if name in ("Arrows", "ArrowsGray") and count in _ARROWS:
        direction, tone = _ARROWS[count][index]
        color = colors["gray"][0] if name == "ArrowsGray" else colors["arrows"][tone]
        shape = _arrow(direction, color)
    elif icon_set == "3Flags":
        shape = _flag(colors["flags"][index])
    elif icon_set == "3TrafficLights1":
        shape = _circle(colors["traffic"][index])
    elif icon_set == "3TrafficLights2":
        shape = _rimmed(colors["rimmed"][index])
    elif icon_set == "4TrafficLights":
        shape = _circle(colors["black"][0] if index == 0 else colors["traffic"][index - 1])
    elif icon_set == "3Signs":
        shape = (_diamond, _triangle, _circle)[index](colors["signs"][index])
    elif icon_set in ("3Symbols", "3Symbols2"):
        family = "symbols" if icon_set == "3Symbols" else "symbols2"
        glyph = ("x", "!", "check")[index]
        shape = _symbol(glyph, colors[family][index], circled=icon_set == "3Symbols")
    elif icon_set == "4RedToBlack":
        shape = _circle(colors["red_to_black"][index])
    elif icon_set == "4Rating":
        shape = _rating(index + 1, *colors["rating"])
    elif icon_set == "5Rating":
        shape = _rating(index, *colors["rating"])
    elif icon_set == "3Stars":
        shape = _star(("0", "half", "full")[index], *colors["stars"])
    elif icon_set == "3Triangles":
        color = colors["triangles"][index]
        shape = (
            f"<polygon points='1,4 15,4 8,13' fill='#{color}'/>",
            f"<rect x='2' y='6.5' width='12' height='3' fill='#{color}'/>",
            f"<polygon points='1,12 15,12 8,3' fill='#{color}'/>",
        )[index]
    elif icon_set == "5Boxes":
        shape = _boxes(index, *colors["boxes"])
    elif icon_set == "5Quarters":
        shape = _quarters(index, _QUARTERS.get(platform, _QUARTERS["windows"]))
    if shape is None:
        return None
    return f"<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'>{shape}</svg>"


GLYPHS: dict[str, tuple[str, ...]] = {
    "Arrows3": ("↓", "→", "↑"),
    "Arrows4": ("↓", "↘", "↗", "↑"),
    "Arrows5": ("↓", "↘", "→", "↗", "↑"),
    "3Flags": ("⚑", "⚑", "⚑"),
    "3TrafficLights1": ("●", "●", "●"),
    "3TrafficLights2": ("●", "●", "●"),
    "4TrafficLights": ("●", "●", "●", "●"),
    "4RedToBlack": ("●", "●", "●", "●"),
    "3Signs": ("◆", "▲", "●"),
    "3Symbols": ("✖", "!", "✔"),
    "3Symbols2": ("✖", "!", "✔"),
    "4Rating": ("▂", "▄", "▆", "█"),
    "5Rating": (" ", "▂", "▄", "▆", "█"),
    "5Quarters": ("○", "◔", "◑", "◕", "●"),
    "3Stars": ("☆", "★", "★"),
    "3Triangles": ("▼", "▬", "▲"),
    "5Boxes": ("□", "▖", "▌", "▙", "█"),
}
"""One character standing for each icon, for outputs drawn in characters."""


def glyph(icon_set: str, index: int, platform: str) -> tuple[str, str] | None:
    """A character standing for ``icon_set``'s icon ``index``, and its color (``RRGGBB``).

    The color is the artwork's: a rating's or a box set's filled color (the character shows how
    many), a star's gold (its outline's gray when empty), else the one color the icon is drawn
    in. ``None`` where there is no artwork.
    """
    svg = artwork(icon_set, index, platform)
    if svg is None:
        return None
    colors = PALETTES.get(platform, PALETTES["windows"])
    name = icon_set[1:]
    key = f"Arrows{icon_set[0]}" if name in ("Arrows", "ArrowsGray") else icon_set
    if icon_set in ("4Rating", "5Rating"):
        color = colors["rating"][0]
    elif icon_set == "5Boxes":
        color = colors["boxes"][0]
    elif icon_set == "3Stars":
        color = colors["stars"][0 if index else 1]
    else:
        neutral = ("FFFFFF", "404040", "727272")
        color = next(c for c in re.findall(r"(?:fill|stroke)='#([0-9A-F]{6})'", svg)
                     if c not in neutral)  # fmt: skip
    return GLYPHS[key][index], color


def layer(platform: str, row: RenderedRow, cell: RenderedCell, icon: IconDraw) -> Layer | None:
    """The background layer that draws ``icon`` in ``cell``; ``None`` without artwork."""
    svg = artwork(icon.icon_set, icon.index, platform)
    if svg is None:
        return None
    style = cell.display_style
    left, top, side = icon_box(style.font.size, style.v_align, row.height_pt or 0.0, platform)
    image = "url('data:image/svg+xml," + quote(svg, safe=" =:/,.-") + "')"
    return image, side, side, left, top
