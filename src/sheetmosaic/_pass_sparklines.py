"""Place each sparkline in its cell (§4.24): ``RenderedSheet.sparklines``.

Only the ``excel`` mode draws them, in points, as Excel draws them on Windows (captured,
``windows/sparklines``) and on the Mac (``sparklines``), the Mac's top margin in its own device
pixels:

- The plot area is the cell less 3 device pixels left, right and bottom and 5 at the top (2.25
  and 3.75 points on Windows; on the Mac 2.25 points and 6 of its pixels, 3 points). Its
  width is cut into one equal slot a point; a line's point lies at its slot's center, a bar is
  0.745 of its slot wide, centered (fitted: 19 to 20 pixels of a 27-pixel slot, 29 to 30 of 41,
  7 to 8 of 11).
- The scale runs from the minimum at the area's bottom to the maximum at its top: the points'
  own (``individual``), the group's sparklines' together (``group``), or the file's
  (``custom``). Right to left mirrors the slots.
- A column grows from 0 where the scale spans 0, else from the minimum (all positive) or the
  maximum (all negative), where the extreme still shows a bar of a device pixel; a 0 on a scale
  spanning 0 shows none. A win/loss bar fills the upper half for a positive point, the lower half
  for a negative one, nothing for 0.
- Empty cells: ``gap`` breaks the line (a point between two gaps draws nothing), ``zero`` takes
  0, ``span`` joins the points around them.
- Markers are squares of 4 device pixels (3 points) on their points; the highlighted points take
  their colors (negative, first, last, high, low, the later over the earlier), on a column its
  bar. A line is at least a device pixel wide.
- The axis is a line at 0, where the scale spans 0, from the plot area's left edge to a device
  pixel past its right edge (captured on both platforms).
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from sheetmosaic._model import CellRange
from sheetmosaic._sparkline_model import (
    SparklineBar,
    SparklineDraw,
    SparklineGroup,
    SparklineMarker,
)

if TYPE_CHECKING:
    from sheetmosaic._layout import Draft
    from sheetmosaic._rendered import RenderedSheet

INSET = {"windows": (2.25, 3.75, 2.25, 2.25), "mac": (2.25, 3.0, 2.25, 2.25)}
"""The plot area's margins in the cell, left, top, right and bottom, in points: on Windows 3, 5,
3 and 3 device pixels; on the Mac the same in points but for the top, 6 of its device pixels
(a row's top measured from the first pixel row of its gridline, xlformat's CAPTURING item 159)."""
BAR = 0.745
"""A bar's width as a share of its slot."""
MARKER = 3.0
"""A marker's side in points (4 device pixels on Windows)."""
BLACK = "000000"


def presence(rendered: RenderedSheet) -> int:
    """The census's ``sparkline`` count: those placed in ``excel`` mode, else the sheet's."""
    if rendered.mode == "excel":
        return len(rendered.sparklines)
    return sum(len(g.sparklines) for g in rendered.sheet.sparkline_groups)


def reach(sheet: Any) -> tuple[int, int, int, int] | None:
    """The cells the sheet's sparklines are drawn in, as ``_pass_pictures.reach`` gives a box.

    Excel draws a sparkline past the sheet's values (captured, ``sparkline_reach``).
    """
    found = None
    for group in sheet.sparkline_groups:
        for (_, cell), values in zip(group.sparklines, group._values, strict=False):
            if values is None:
                continue
            try:
                at = CellRange.parse(cell)
            except ValueError:
                continue
            box = (at.min_col, at.min_row, at.min_col, at.min_row)
            found = box if found is None else (
                min(found[0], box[0]), min(found[1], box[1]),
                max(found[2], box[2]), max(found[3], box[3]),
            )  # fmt: skip
    return found


def sparklines_pass(draft: Draft) -> None:
    """Each sparkline whose cell the range shows, its geometry resolved."""
    sheet = draft.sheet
    if draft.mode != "excel" or not sheet.sparkline_groups:
        return
    columns = {c.index: c for c in draft.columns}
    rows = {r.index: r for r in draft.rows}
    pixel = 0.5 if sheet.platform.name == "mac" else 0.75
    inset = INSET["mac" if sheet.platform.name == "mac" else "windows"]
    placed = []
    for group in sheet.sparkline_groups:
        shared = [v for values in group._values if values for v in values if v is not None]
        for (_, cell), values in zip(group.sparklines, group._values, strict=False):
            if values is None:
                continue
            try:
                at = CellRange.parse(cell)
            except ValueError:
                continue
            column, row = columns.get(at.min_col), rows.get(at.min_row)
            if column is None or row is None or column.hidden:
                continue
            box = (
                (column.x_pt or 0.0) + inset[0],
                (row.y_pt or 0.0) + inset[1],
                (column.width_pt or 0.0) - inset[0] - inset[2],
                (row.height_pt or 0.0) - inset[1] - inset[3],
            )
            found = _draw(group, values, shared, box, (at.min_row, at.min_col), pixel)
            if found is not None:
                placed.append(found)
    draft.extra["sparklines"] = tuple(placed)


def _scale(group: SparklineGroup, own: list[float], shared: list[float]) -> tuple[float, float]:
    low = (
        group.manual_min
        if group.min_axis_type == "custom" and group.manual_min is not None
        else min(shared if group.min_axis_type == "group" and shared else own)
    )
    high = (
        group.manual_max
        if group.max_axis_type == "custom" and group.manual_max is not None
        else max(shared if group.max_axis_type == "group" and shared else own)
    )
    if high <= low:  # one value: a flat line across the middle
        low, high = low - 0.5, low + 0.5
    return low, high


def _draw(
    group: SparklineGroup,
    stored: tuple[float | None, ...],
    shared: list[float],
    box: tuple[float, float, float, float],
    cell: tuple[int, int],
    pixel: float,
) -> SparklineDraw | None:
    left, top, width, height = box
    values = [0.0 if v is None and group.display_empty_cells_as == "zero" else v for v in stored]
    own = [v for v in values if v is not None]
    if width <= 0 or height <= 0 or not own:
        return None
    low, high = _scale(group, own, shared)
    count = len(values)
    slot = width / count
    series = group.color_series or BLACK

    def x(i: int) -> float:
        return left + ((count - 1 - i if group.right_to_left else i) + 0.5) * slot

    def y(v: float) -> float:
        return top + min(max((high - v) / (high - low), 0.0), 1.0) * height

    colors = _colors(group, values)
    lines: list[tuple[tuple[float, float], ...]] = []
    bars: list[SparklineBar] = []
    markers: list[SparklineMarker] = []
    if group.type == "line":
        run: list[tuple[float, float]] = []
        for i, v in enumerate(values):
            if v is None:
                if group.display_empty_cells_as != "span":
                    if len(run) > 1:
                        lines.append(tuple(run))
                    run = []
                continue
            run.append((x(i), y(v)))
        if len(run) > 1:
            lines.append(tuple(run))
        for i, color in colors.items():
            v = values[i]
            if v is not None:
                markers.append(SparklineMarker(x(i), y(v), MARKER, color))
    else:
        middle = top + height / 2
        base = 0.0 if low <= 0 <= high else (low if low > 0 else high)
        for i, v in enumerate(values):
            if v is None:
                continue
            if group.type == "stacked":
                if v == 0:
                    continue
                y0, y1 = (top, middle) if v > 0 else (middle, top + height)
            else:
                if v == base and base == 0:
                    continue
                y0, y1 = sorted((y(v), y(base)))
                if y1 - y0 < pixel:  # the extreme next to the base still shows
                    y0, y1 = (y1 - pixel, y1) if v >= base else (y0, y0 + pixel)
            bars.append(
                SparklineBar(x(i) - BAR * slot / 2, y0, BAR * slot, y1 - y0, colors.get(i, series))
            )
    axis = None
    if group.display_x_axis and (group.type == "stacked" or low <= 0 <= high):
        level = top + height / 2 if group.type == "stacked" else y(0.0)
        axis = (level, left, left + width + pixel, group.color_axis or BLACK)
    return SparklineDraw(
        cell, left, top, width, height, series, tuple(lines), max(group.line_weight, pixel),
        tuple(bars), tuple(markers), axis,
    )  # fmt: skip


def _colors(group: SparklineGroup, values: list[float | None]) -> dict[int, str]:
    """The points drawn in a color of their own, and the color; the later rule over the earlier.

    A line's markers, a column's bars.
    """
    shown = [i for i, v in enumerate(values) if v is not None]
    found: dict[int, str] = {}
    if not shown:
        return found
    numbers = [values[i] for i in shown]
    top, bottom = max(numbers), min(numbers)  # type: ignore[type-var]
    rules: list[tuple[bool, list[int], str | None]] = [
        (group.markers and group.type == "line", shown, group.color_markers),
        (group.negative, [i for i in shown if (values[i] or 0) < 0], group.color_negative),
        (group.first, shown[:1], group.color_first),
        (group.last, shown[-1:], group.color_last),
        (group.high, [i for i in shown if values[i] == top], group.color_high),
        (group.low, [i for i in shown if values[i] == bottom], group.color_low),
    ]
    for on, points, color in rules:
        if on:
            found.update(dict.fromkeys(points, color or BLACK))
    return found
