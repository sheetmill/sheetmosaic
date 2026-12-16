"""Text in shapes and text boxes as the file states it, fonts and colors resolved (§4.22).

The layout places it (``_shape_text``).
"""

from __future__ import annotations

from collections.abc import Iterable
from typing import TypeVar

import xlio

from sheetmosaic._model import Font
from sheetmosaic._shape_model import ShapeBody, ShapeParagraph, ShapeTextPiece
from sheetmosaic._shape_theme import ShapeTheme, color

_T = TypeVar("_T")
EMU_PER_POINT = 12700
DEFAULT_INSETS = (91440, 45720, 91440, 45720)
"""ECMA-376's default insets in EMU (0.1 inch at the sides, 0.05 inch above and below)."""
DEFAULT_SIZE = 11.0
"""The size of a run no property sizes: Excel's for text in shapes."""
_UNDERLINES = {"none": None, "sng": "single", "dbl": "double"}
_HEX = frozenset("0123456789ABCDEF")


def body(
    found: xlio.TextBody | None, style: xlio.ShapeStyle | None, theme: ShapeTheme
) -> ShapeBody | None:
    """A shape's text body with its fonts and colors resolved, or ``None`` when it has no text.

    A run's properties come from the run, then its paragraph's defaults, then the list style's
    level, then the shape's style (``fontRef``: the theme's headings or body face, and the text
    color), then Excel's defaults: the theme's body face (Calibri without a theme), 11 points,
    text 1 (black).
    """
    if found is None:
        return None
    text = "".join(r.text for p in found.paragraphs for r in p.runs)
    if not text.strip():
        return None
    levels = dict(found.levels)
    reference = style.font if style is not None else None
    base_face = theme.minor_font or "Calibri"
    if reference is not None and reference.index == "major":
        base_face = theme.major_font or base_face
    base_color = _rgb(reference.color if reference is not None else None, theme)
    base_color = base_color or theme.colors.get("dk1") or "000000"
    paragraphs = []
    for paragraph in found.paragraphs:
        props = paragraph.properties
        level = levels.get((props.level or 0) + 1) if props is not None else levels.get(1)
        chain = [
            props.defaults if props is not None else None,
            level.defaults if level is not None else None,
        ]
        pieces = []
        for run in paragraph.runs:
            props_chain = [run.properties, *chain]
            if run.kind == "br":
                font = _font(props_chain, base_face, base_color, theme)
                pieces.append(ShapeTextPiece("\n", font))
                continue
            if not run.text:
                continue
            pieces.append(
                ShapeTextPiece(
                    run.text.replace("\r", "").replace("\t", " "),
                    _font(props_chain, base_face, base_color, theme),
                    _kerning(props_chain),
                )
            )
        end = _font([paragraph.end, *chain], base_face, base_color, theme)
        found_props = [props, level]
        paragraphs.append(
            ShapeParagraph(
                tuple(pieces),
                end,
                _first(p.alignment for p in found_props if p is not None) or "l",
                _spacing(_first(p.space_before for p in found_props if p is not None)),
                _spacing(_first(p.space_after for p in found_props if p is not None)),
                _line_spacing(_first(p.line_spacing for p in found_props if p is not None)),
            )
        )
    insets = tuple(
        (default if value is None else max(value, 0)) / EMU_PER_POINT
        for value, default in zip(found.insets, DEFAULT_INSETS, strict=True)
    )
    anchor = found.anchor if found.anchor in ("t", "ctr", "b") else "t"
    if found.anchor in ("just", "dist"):
        anchor = "ctr"
    return ShapeBody(
        tuple(paragraphs),
        (insets[0], insets[1], insets[2], insets[3]),
        anchor,
        found.wrap != "none",
        found.vertical or "horz",
        found.horizontal_overflow == "clip",
        found.vertical_overflow == "clip",
        _or(found.font_scale, 1.0) if found.autofit == "normAutofit" else 1.0,
        _or(found.line_spacing_reduction, 0.0) if found.autofit == "normAutofit" else 0.0,
        (found.rotation or 0.0) % 360,
        bool(found.upright),
    )


def _first(values: Iterable[_T | None]) -> _T | None:
    return next((v for v in values if v is not None), None)


def _font(
    chain: list[xlio.TextRunProperties | None], face: str, rgb: str, theme: ShapeTheme
) -> Font:
    found = [p for p in chain if p is not None]

    def pick(name: str) -> object:
        return _first(getattr(p, name) for p in found)

    latin = pick("latin")
    name = _face(latin if isinstance(latin, str) else None, face, theme)
    size = pick("size")
    drawn = float(size) if isinstance(size, (int, float)) else DEFAULT_SIZE
    fill = pick("fill")
    found_rgb = rgb
    if isinstance(fill, xlio.DrawingFill) and fill.kind == "solidFill":
        found_rgb = _rgb(fill.color, theme) or rgb
    underline = pick("underline")
    strike = pick("strike")
    return Font(
        name=name,
        size=drawn,
        bold=bool(pick("bold")),
        italic=bool(pick("italic")),
        underline=_UNDERLINES.get(underline, "single") if isinstance(underline, str) else None,
        strike=isinstance(strike, str) and strike != "noStrike",
        color=found_rgb,
    )


def _face(latin: str | None, face: str, theme: ShapeTheme) -> str:
    if not latin:
        return face
    if latin.startswith("+mj"):
        return theme.major_font or face
    if latin.startswith("+mn"):
        return theme.minor_font or face
    return latin


def _rgb(found: xlio.DrawingColor | None, theme: ShapeTheme) -> str | None:
    resolved = color(found, theme)
    if resolved is None or resolved.kind != "srgbClr" or resolved.value is None:
        return None
    value = resolved.value.upper()
    return value if len(value) == 6 and set(value) <= _HEX else None


def _kerning(chain: list[xlio.TextRunProperties | None]) -> float | None:
    for props in chain:
        source = props.source if props is not None else None
        value = source.get("kern") if source is not None else None
        if value is not None:
            try:
                kern = int(value) / 100
            except ValueError:
                return None
            return kern
    return None


def _spacing(found: xlio.TextSpacing | None) -> tuple[float, bool]:
    """Space before or after a paragraph: (amount, in points) or (fraction of a line, False)."""
    if found is None:
        return 0.0, True
    if found.points is not None:
        return found.points, True
    return found.percent or 0.0, False


def _line_spacing(found: xlio.TextSpacing | None) -> tuple[float, bool] | None:
    if found is None:
        return None
    if found.points is not None:
        return found.points, True
    if found.percent is not None:
        return found.percent, False
    return None


def _or(value: float | None, default: float) -> float:
    return default if value is None else value
