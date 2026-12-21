"""Notes and threaded comments over the cells (§4.23), from ``RenderedSheet.notes``.

The layout has resolved each mark's and box's place, size and colors for the platform; here they
are snapped to the page's pixels, after the pictures. A mark is an ``<img>`` of an SVG drawn with
hard edges, as Excel draws it; a box is a ``div`` with its fill, line and shadow, its runs as
spans in their fonts, wrapped by the browser inside Excel's default inset (unverified, no capture
in this repository yet); the line from the cell is a thin rotated ``div``. Under ``"hover"`` a box
the file does not show is hidden until the pointer is on its cell (CSS alone, no script).
"""

from __future__ import annotations

import base64
import html
import math
from typing import TYPE_CHECKING, TextIO

from sheetmosaic._comment_model import NoteDraw
from sheetmosaic.backends.html import _text

if TYPE_CHECKING:
    from sheetmosaic.backends.html._table import Page

SHADOW_PT = 2.0
"""The shadow's offset right and below in points (the captures show it; its exact offset is
unverified, no capture in this repository measures it)."""


def write(page: Page, out: TextIO, window: tuple[float, float] | None = None) -> None:
    """Write the marks and boxes; ``window`` as for ``Page.write``."""
    sheet = page.sheet
    if not sheet.notes:
        return
    left, top = page.x(0), page.y(0)
    scale = 4 / 3 * page.zoom / 100
    columns = {c.index: c for c in sheet.columns}
    rows = {r.index: r for r in sheet.rows}
    marks = []
    for draw in sheet.notes:
        x, y = page.x(draw.mark_left), page.y(draw.mark_top)
        if window is not None and not (x < window[0] and y < window[1]):
            continue
        size = max(1, round(draw.mark_size * scale))
        mark = (
            f'<img class="sm-mark" alt="" src="{_mark(draw, size)}" '
            f'style="left:{x - left}px;top:{y - top}px;width:{size}px;height:{size}px">'
        )
        if draw.box is None:
            marks.append(mark)
            continue
        parts = _line(page, draw, scale, left, top) + _box(page, draw, scale, left, top)
        if draw.shown:
            marks.append(mark + parts)
            continue
        column, row = columns[draw.column], rows[draw.row]
        cx, cy = page.x(column.x_pt or 0.0), page.y(row.y_pt or 0.0)
        width = page.x((column.x_pt or 0.0) + (column.width_pt or 0.0)) - cx
        height = page.y((row.y_pt or 0.0) + (row.height_pt or 0.0)) - cy
        target = (
            f'<div class="sm-note-cell" style="left:{cx - left}px;top:{cy - top}px;'
            f'width:{width}px;height:{height}px"></div>'
        )
        marks.append(
            f'<div class="sm-hover">{target}{mark}<div class="sm-hide">{parts}</div></div>'
        )
    if not marks:
        return
    last = sheet.rows[-1]
    width = page.x(sheet.width_pt) - left
    height = page.y((last.y_pt or 0.0) + (last.height_pt or 0.0)) - top
    out.write(
        f'<div class="sm-notes" style="left:{left}px;top:{top}px;'
        f'width:{width}px;height:{height}px">{"".join(marks)}</div>'
    )


def _mark(draw: NoteDraw, size: int) -> str:
    """The mark's SVG as a ``data:`` URI: a note's right triangle, or a thread's flag."""
    half = f"{size / 2:g}"
    points = (
        f"0,0 {size},0 {size},{size}"
        if draw.mark == "note"
        else f"0,0 {size},0 {size},{size} {half},{half} 0,{half}"
    )
    svg = (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{size}" height="{size}" '
        f'viewBox="0 0 {size} {size}" shape-rendering="crispEdges">'
        f'<polygon points="{points}" fill="#{draw.mark_color}"/></svg>'
    )
    return f"data:image/svg+xml;base64,{base64.b64encode(svg.encode()).decode('ascii')}"


def _px(value: float) -> str:
    return f"{round(value, 2) or 0.0:g}"


def _line(page: Page, draw: NoteDraw, scale: float, left: int, top: int) -> str:
    if draw.line is None:
        return ""
    x0, y0, x1, y1 = draw.line
    dx, dy = (x1 - x0) * scale, (y1 - y0) * scale
    length = math.hypot(dx, dy)
    if length < 1:
        return ""
    turn = math.degrees(math.atan2(dy, dx))
    return (
        f'<div class="sm-note-line" style="left:{page.x(x0) - left}px;top:{page.y(y0) - top}px;'
        f'width:{_px(length)}px;background:#{draw.stroke};transform:rotate({_px(turn)}deg)"></div>'
    )


def _box(page: Page, draw: NoteDraw, scale: float, left: int, top: int) -> str:
    assert draw.box is not None
    x, y, w, h = draw.box
    px, py = page.x(x), page.y(y)
    width, height = page.x(x + w) - px, page.y(y + h) - py
    line = _px(draw.stroke_width * scale)
    style = (
        f"left:{px - left}px;top:{py - top}px;width:{width}px;height:{height}px;"
        f"background:#{draw.fill};border-color:#{draw.stroke};border-width:{line}px"
    )
    if draw.shadow:
        offset = _px(SHADOW_PT * scale)
        style += f";box-shadow:{offset}px {offset}px 0 #000000"
    runs = []
    for span in draw.comment.text if draw.comment is not None else ():
        face = page.face(span.font.name)
        page.uses(face, span.font, span.text)
        font = _text._font(span.font, span.font.size * page.zoom / 100, face)
        color = f";color:#{span.font.color}" if span.font.color else ""
        runs.append(f'<span style="font:{font}{color}">{html.escape(span.text)}</span>')
    return f'<div class="sm-note-box" style="{style}">{"".join(runs)}</div>'
