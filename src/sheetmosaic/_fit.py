"""Which face draws a run of text, and how it is fitted to Excel's measured width (§7.3).

One rule for every output that draws text in a face of its own (cells in HTML; charts next):

- a face viewers commonly lack (Calibri, Aptos Narrow and the other Office faces, and any face
  xlformat does not measure) is drawn in the bundled face, Sheetmosaic Sans (Carlito, which is
  metric-compatible with Calibri, renamed: ``fonts/NOTICE``), whose advances are known here;
- a face that ships with both Windows and macOS (``OWN``) is drawn in itself, its advances
  xlformat's (the face's own, unrounded), with its metric-compatible free faces as fallbacks;
- the run is scaled horizontally to Excel's width: within ``SQUEEZE`` to ``STRETCH``; past
  ``SQUEEZE`` the size is made smaller (and the run scaled by ``SQUEEZE``), past ``STRETCH`` the
  run is stretched by ``STRETCH`` and left short of Excel's width, placed by its alignment.

A run whose drawn face's advances are not all known (a character outside the bundled face, or
outside the cp1252 characters xlformat measures for an ``OWN`` face) is drawn unfitted.
"""

from __future__ import annotations

from dataclasses import dataclass
from functools import cache

import xlformat

from sheetmosaic import _bundled_font

SQUEEZE = 0.88
"""The narrowest horizontal scale, judged on pictures (85 % began to look condensed)."""
STRETCH = 1.12
"""The widest horizontal scale; a run that needs more is left short of Excel's width."""

BUNDLED = "sheetmosaic-sans"
"""The CSS family of the bundled face."""

# Faces that ship with both Windows and macOS: (name, fallback families, ascent, descent in em), the
# metrics from the faces' hhea tables as macOS ships them (unverified on Windows' browsers, which
# read the same values from OS/2 for every face here but Helvetica, which Windows draws as Arial).
OWN: dict[str, tuple[str, str, float, float]] = {
    "arial": ("Arial", "'Liberation Sans', Arimo, Helvetica, sans-serif", 0.9053, 0.2119),
    "arial black": ("Arial Black", "sans-serif", 1.1006, 0.3096),
    "comic sans ms": ("Comic Sans MS", "cursive", 1.1021, 0.2915),
    "courier new": ("Courier New", "'Liberation Mono', Cousine, monospace", 0.8325, 0.3003),
    "georgia": ("Georgia", "serif", 0.917, 0.2192),
    "helvetica": ("Helvetica", "Arial, 'Liberation Sans', Arimo, sans-serif", 0.77, 0.23),
    "impact": ("Impact", "sans-serif", 1.0088, 0.2109),
    "tahoma": ("Tahoma", "sans-serif", 1.0005, 0.2065),
    "times new roman": ("Times New Roman", "'Liberation Serif', Tinos, serif", 0.8911, 0.2163),
    "trebuchet ms": ("Trebuchet MS", "sans-serif", 0.939, 0.2222),
    "verdana": ("Verdana", "sans-serif", 1.0054, 0.21),
}
DRAWN_AS = {"consolas": "courier new", "lucida console": "courier new", "courier": "courier new"}
"""Monospaced faces viewers lack, drawn in a monospaced face that ships everywhere."""


@dataclass(frozen=True, slots=True)
class Face:
    """The face a run is drawn in."""

    family: str
    """The CSS family list."""
    bundled: bool
    name: str
    """The face's name (the bundled face's is ``BUNDLED``)."""
    ascent: float
    descent: float
    fitted: bool = True
    """Whether runs in it are fitted to Excel's widths (its advances are known)."""

    @property
    def baseline(self) -> float:
        """Where the baseline sits in a 1 em line box, in em (half the leading above the ascent)."""
        return self.ascent + (1 - self.ascent - self.descent) / 2


_UPM = _bundled_font.UNITS_PER_EM
BUNDLED_FACE = Face(
    f"'{BUNDLED}', sans-serif",
    True,
    BUNDLED,
    _bundled_font.ASCENT / _UPM,
    _bundled_font.DESCENT / _UPM,
)


def _codes(text: str) -> list[int]:
    codes: list[int] = []
    for part in text.split(","):
        a, _, b = part.partition("-")
        codes.extend(range(int(a, 16), int(b or a, 16) + 1))
    return codes


@cache
def _advances(style: str) -> dict[str, int]:
    values = map(int, _bundled_font.ADVANCES[style].split())
    return dict(zip(map(chr, _codes(_bundled_font.CODES)), values, strict=True))


@cache
def slices() -> dict[str, frozenset[str]]:
    """The characters of each WOFF2 slice of the bundled face."""
    return {k: frozenset(map(chr, _codes(v))) for k, v in _bundled_font.SLICES.items()}


def slice_ranges() -> dict[str, str]:
    """Each slice's code points, as ``unicode-range`` text without the ``U+``."""
    return dict(_bundled_font.SLICES)


def slices_of(text: str) -> set[str]:
    """The slices of the bundled face that ``text``'s characters fall in."""
    if text.isascii():  # the common case: printable ASCII is all in the Latin slice
        return {"latin"} if text else set()
    return {k for k, chars in slices().items() if not chars.isdisjoint(text)}


def style(bold: bool, italic: bool) -> str:
    """The style's name in the bundled face's tables and file names."""
    return ("bold_italic" if italic else "bold") if bold else ("italic" if italic else "regular")


@cache
def face(name: str) -> Face:
    """The face that draws text the workbook sets in ``name``."""
    key = DRAWN_AS.get(name.casefold(), name.casefold())
    found = OWN.get(key)
    if found is None:
        return BUNDLED_FACE
    own, fallbacks, ascent, descent = found
    return Face(f"'{own}', {fallbacks}", False, own, ascent, descent)


def natural(text: str, name: str, size: float, bold: bool, italic: bool) -> float | None:
    """``text``'s width in points as the face that draws it draws it, or None when not known."""
    drawn = face(name)
    if drawn.bundled:
        table = _advances(style(bold, italic))
        total = 0
        for char in text:
            advance = table.get(char)
            if advance is None:
                return None
            total += advance
        return total * size / _UPM
    try:
        text.encode("cp1252")
    except UnicodeEncodeError:
        return None
    if not text.isprintable():
        return None
    font = xlformat.Font(drawn.name, float(size), bold, italic)
    try:
        return float(
            sum(xlformat.glyph_widths(text, font, platform="mac", layout="drawing", kerning=0))
        )
    except LookupError:
        return None


@dataclass(frozen=True, slots=True)
class Fitted:
    """How a run is drawn to Excel's width."""

    scale: float
    """The horizontal scale (1 when unfitted)."""
    size: float
    """The size drawn, in points: the run's own, or smaller past ``SQUEEZE``."""
    width: float
    """The width drawn, in points: Excel's, or less past ``STRETCH``."""
    exact: bool
    """Whether the drawn face's advances are known, so that the fit is exact."""


def fit(width: float, own: float | None, size: float) -> Fitted:
    """Fit a run ``own`` points wide in its drawn face, at ``size``, to Excel's ``width``."""
    if own is None or own <= 0 or width <= 0:
        return Fitted(1.0, size, width if own is None else own, False)
    scale = width / own
    if scale < SQUEEZE:
        return Fitted(SQUEEZE, size * scale / SQUEEZE, width, True)
    if scale > STRETCH:
        return Fitted(STRETCH, size, own * STRETCH, True)
    return Fitted(scale, size, width, True)


def fitted_text(text: str, name: str, bold: bool, italic: bool) -> bool:
    """Whether a run of ``text`` in face ``name`` can be fitted exactly (the census's question)."""
    if text.isascii() and text.isprintable() and face(name).bundled:
        return True  # the bundled face maps every printable ASCII character
    return natural(text, name, 10.0, bold, italic) is not None
