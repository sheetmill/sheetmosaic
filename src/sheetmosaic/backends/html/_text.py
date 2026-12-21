"""Text runs: each an absolutely positioned span, anchored as Excel anchors it, clipped.

A run's underlines and strikethrough are rules beside it in its clip window, one CSS pixel thick
at whole-pixel positions, as Excel draws them one screen point thick at any zoom (§4.13). An
angled run and its rules are turned with ``transform: rotate()`` about the start of its baseline
(§4.17).
"""

from __future__ import annotations

import html
from collections.abc import Callable
from typing import TYPE_CHECKING

from sheetmosaic import _fit
from sheetmosaic._model import Font, one_line
from sheetmosaic._rendered import TextRun
from sheetmosaic._runs_model import TextSpan
from sheetmosaic._text_model import TextRule

if TYPE_CHECKING:
    from sheetmosaic.backends.html._table import Page


def run(page: Page, run: TextRun) -> str:
    """One text run, positioned in sheet coordinates inside its clip window."""
    if run.spans:
        return _spanned(page, run)
    left, top, right, bottom = run.clip
    face = page.face(run.font.name)
    size = run.font.size * run.scale
    fitted = _fit.fit(run.width, page.natural(face, run.font, run.text, size), size)
    page.uses(face, run.font, run.text)
    drawn = page.size(fitted.size)
    ascent, descent = face.ascent * size, face.descent * size
    # A run fitted to Excel's width that lies inside its clip window needs no clip.
    inside = (
        not run.angle
        and fitted.exact
        and left <= run.x
        and run.x + run.width <= right
        and top <= run.y - ascent
        and run.y + descent <= bottom
        and (not run.rules or all(left <= r.x0 and r.x1 <= right and top <= r.y
             and r.y + 75 / page.zoom * (2 * r.lines - 1) <= bottom for r in run.rules))
    )  # fmt: skip
    # Each run is anchored where Excel anchors it: left text by its start, right text by its
    # end, centered text by its center, so another font changes only the far end.
    x0, x1, y0, y1 = (
        (0, page.width, 0, 0)
        if inside
        else (page.x(left), page.x(right), page.y(top), page.y(bottom))
    )
    anchor, classes = _anchor(page, run, x0, x1)
    baseline = page.y(run.y) - y0 - face.baseline * drawn * 4 / 3
    style = [anchor, f"top:{_number(baseline)}px"]
    if _face(run.font, drawn) != page.normal_face or face is not page.normal_drawn:
        style.append(f"font:{_font(run.font, drawn, face, '1')}")
    if run.direction == "rtl":
        style.append("direction:rtl")
    if run.color and run.color != "000000":  # the page's ink (--sheetmosaic-ink) is black
        style.append(f"color:#{run.color}")
    style += _transform(run, fitted.scale, face.baseline * drawn * 4 / 3)
    span = f'<span class="{classes}" style="{";".join(style)}">{html.escape(run.text)}</span>'
    if run.rules:
        span += "".join(_rule(page, rule, run.color, x0, y0, run) for rule in run.rules)
    if inside:
        return span
    return (
        f'<span class="sm-clip" style="left:{x0}px;top:{y0}px;width:{x1 - x0}px;'
        f'height:{y1 - y0}px">{span}</span>'
    ) + _below(page, run, lambda rule: run.color)


def _number(value: float) -> str:
    """A CSS number to three decimals, without trailing zeros."""
    text = f"{value:.3f}".rstrip("0").rstrip(".")
    return "0" if text in ("-0", "") else text


def _face(font: Font, size: float | None = None) -> tuple[str, float, bool, bool]:
    return font.name.lower(), font.size if size is None else size, font.bold, font.italic


def _style(font: Font) -> str:
    if font.bold:
        return "bold italic" if font.italic else "bold"
    return "italic" if font.italic else "regular"


def _font(
    font: Font, size: float | None = None, face: _fit.Face | None = None, line: str = ""
) -> str:
    """A CSS ``font`` shorthand, setting the line height ``line`` when given.

    The shorthand resets the line height to ``normal`` otherwise, which would move a run's
    baseline off the 1 em box its ``top`` is computed for.
    """
    family = (face or _fit.face(font.name)).family
    weight = "bold " if font.bold else ""
    italic = "italic " if font.italic else ""
    height = f"/{line}" if line else ""
    return f"{italic}{weight}{_number(font.size if size is None else size)}pt{height} {family}"


def _anchor(page: Page, run: TextRun, x0: int, x1: int) -> tuple[str, str]:
    """The run's anchor at its alignment edge in Excel's box, and its classes."""
    if run.align == "left":
        return f"left:{page.x(run.x) - x0}px", "sm-run"
    if run.align == "right":
        return f"right:{x1 - page.x(run.x + run.width)}px", "sm-run"
    center = (page.x(run.x) + page.x(run.x + run.width)) / 2 - x0
    return f"left:{center:g}px", "sm-run sm-center"


def _transform(run: TextRun, scale: float, baseline: float) -> list[str]:
    """The run's horizontal scale to Excel's width, about its anchor, then its angle.

    A centered run keeps the ``translateX(-50%)`` its class gives it. An angled run turns about
    the start of its baseline, after it is scaled along its own line.
    """
    # an angled run's inline transform replaces the class's, as it always has
    parts = ["translateX(-50%)"] if run.align == "center" and not run.angle else []
    if run.angle:
        parts.append(f"rotate({_number(-run.angle)}deg)")
    if abs(scale - 1) > 0.0005:
        parts.append(f"scaleX({scale:.4f})")
    if not parts or parts == ["translateX(-50%)"]:
        return []
    transform = f"transform:{' '.join(parts)}"
    if run.angle:
        return [transform, f"transform-origin:0px {_number(baseline)}px"]
    if run.align == "left":  # the class's origin, 0 0
        return [transform]
    return [transform, f"transform-origin:{'100%' if run.align == 'right' else '50%'} 0"]


def _quoted(name: str) -> str:
    return html.escape(one_line(name).replace("\\", "\\\\").replace("'", "\\'"))


def _rule(
    page: Page, rule: TextRule, color: str | None, x0: int, y0: int, run: TextRun | None = None
) -> str:
    """An underline or strikethrough: 1 px thick, a double one 1 px lines 2 px apart.

    A rule thicker than a point is its thickness at the page's zoom, a double one's lines its
    gap apart (unverified past zoom 100). The rule of an angled run turns with it, about
    the start of the run's baseline.
    """
    left = page.x(rule.x0)
    width = page.x(rule.x1) - left
    if width <= 0:
        return ""
    classes = "sm-rule sm-double" if rule.lines == 2 else "sm-rule"
    tint = f";color:#{color}" if color else ""
    double = rule.lines == 2
    if rule.thickness > 1 or (double and rule.gap != 2 * rule.thickness):
        # a 1 pt rule stays 1 px at any zoom, and so does its 2 px gap
        thin = rule.thickness <= 1
        thick = 1 if thin else max(1, round(page.size(rule.thickness)))
        gap = 2 * thick if rule.gap == 2 * rule.thickness else max(1, round(page.size(rule.gap)))
        tint += (
            f";height:{gap + thick}px;border-width:{thick}px" if double else f";height:{thick}px"
        )
    top = page.y(rule.y)
    turn = ""
    if run is not None and run.angle:
        turn = ";" + _turn(run.angle, page.x(run.x) - left, page.y(run.y) - top)
    return (
        f'<i class="{classes}" style="left:{left - x0}px;top:{top - y0}px;'
        f'width:{width}px{tint}{turn}"></i>'
    )


def _turn(angle: float, x: float, y: float) -> str:
    """CSS turning an element ``angle`` degrees counterclockwise about ``(x, y)`` in its box."""
    return f"transform:rotate({_number(-angle)}deg);transform-origin:{_number(x)}px {_number(y)}px"


def _spanned(page: Page, run: TextRun) -> str:
    """A run of rich text: a span per run inside the positioned run, all on one baseline (§4.16).

    The positioned run takes the font of its largest span, which sets the line box; each span
    has ``line-height: 0``, so that none grows the line box and moves the baseline, as a larger
    run nested in the default way would. Superscript and subscript spans are moved by a relative
    offset, never ``vertical-align``, which also moves the baseline.
    """
    left, top, right, bottom = run.clip
    x0, x1, y0, y1 = page.x(left), page.x(right), page.y(top), page.y(bottom)
    anchor, classes = _anchor(page, run, x0, x1)
    # One scale for the whole run, to Excel's width; past the squeeze limit every span smaller.
    owns = []
    for span in run.spans:
        size = span.font.size * span.scale
        drawn_face = page.face(span.font.name)
        owns.append(page.natural(drawn_face, span.font, span.text, size))
        page.uses(drawn_face, span.font, span.text)
    known = [w for w in owns if w is not None]
    fitted = _fit.fit(run.width, sum(known) if len(known) == len(owns) else None, 1.0)
    shrink = fitted.size  # the size's ratio, as fitted at size 1
    largest = max(run.spans, key=lambda s: s.font.size * s.scale)
    outer = page.face(largest.font.name)
    face = (largest.font, page.size(largest.font.size * largest.scale * shrink))
    baseline = page.y(run.y) - y0 - outer.baseline * face[1] * 4 / 3
    style = [anchor, f"top:{_number(baseline)}px", f"font:{_font(*face, outer, '1')}"]
    if run.direction == "rtl":
        style.append("direction:rtl")
    style += _transform(run, fitted.scale, outer.baseline * face[1] * 4 / 3)
    inner = "".join(_span(page, span, face, shrink) for span in run.spans)
    rules = "".join(_rule(page, r, _rule_color(run, r), x0, y0, run) for r in run.rules)
    return (
        f'<span class="sm-clip" style="left:{x0}px;top:{y0}px;width:{x1 - x0}px;'
        f'height:{y1 - y0}px"><span class="{classes}" style="{";".join(style)}">{inner}</span>'
        f"{rules}</span>"
    ) + _below(page, run, lambda rule: _rule_color(run, rule))


def _below(page: Page, run: TextRun, color: Callable[[TextRule], str | None]) -> str:
    """The part of a run's rules past its row's bottom, on Excel for Windows.

    Windows draws such a line on into the row below, under that row's top gridline (xlformat's
    ``RuleMetrics``): the rules again, in a clip window from the pixel row after that gridline.
    The Mac cuts them at the row (captured, ``rules_below``). An angled run's are cut.
    """
    if page.platform != "windows" or not run.rules or run.angle:
        return ""
    left, _, right, bottom = run.clip
    reach = max(rule.y + rule.gap * (rule.lines - 1) + rule.thickness for rule in run.rules)
    if reach <= bottom:
        return ""
    x0, x1 = page.x(left), page.x(right)
    y0 = page.y(bottom) + 1
    y1 = page.y(reach) + 1
    if y1 <= y0:
        return ""
    rules = "".join(_rule(page, rule, color(rule), x0, y0, run) for rule in run.rules)
    return (
        f'<span class="sm-clip" style="left:{x0}px;top:{y0}px;width:{x1 - x0}px;'
        f'height:{y1 - y0}px">{rules}</span>'
    )


def _span(page: Page, span: TextSpan, face: tuple[Font, float], shrink: float) -> str:
    """One run of rich text inside its line, at ``shrink`` times its size."""
    size = page.size(span.font.size * span.scale * shrink)
    style = ["line-height:0"]
    if _face(span.font, size) != _face(*face) or page.face(span.font.name) is not page.face(
        face[0].name
    ):
        style.append(f"font:{_font(span.font, size, page.face(span.font.name), '0')}")
    if span.font.color:
        style.append(f"color:#{span.font.color}")
    if span.shift:
        style.append(f"position:relative;top:{round(page.size(span.shift) * shrink * 4 / 3)}px")
    return f'<span style="{";".join(style)}">{html.escape(span.text)}</span>'


def _rule_color(run: TextRun, rule: TextRule) -> str | None:
    """The color of the span a rule belongs to.

    That is the last span with the rule's kind that starts at or before the rule, else the first
    with that kind.
    """
    x, found = run.x, None
    for span in run.spans:
        drawn = span.font.strike if rule.kind == "strike" else span.font.underline is not None
        if drawn and (found is None or x <= rule.x0 + 0.01):
            found = span
        x += span.width
    return found.font.color if found is not None else run.color
