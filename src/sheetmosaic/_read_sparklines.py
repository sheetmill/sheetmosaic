"""A sheet's sparkline groups from xlio, their colors resolved and their data read (§4.24)."""

from __future__ import annotations

import re
from collections.abc import Callable
from typing import Any

from sheetmosaic._model import CellRange
from sheetmosaic._sparkline_model import SparklineGroup

MAX_POINTS = 16_384
"""The most cells a sparkline's data range may hold: Excel's columns in a row. A wider range
is not read (``sparkline.data``), so that no range in the file can ask for more."""

_REFERENCE = re.compile(
    r"^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?\$?([A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)$"
)
"""A data range: an optional sheet name, quoted or not, and a cell or range."""

_COLORS = ("series", "negative", "axis", "markers", "first", "last", "high", "low")


def read_sparklines(
    source: Any, sheet_values: Callable[[str | None], Any], color: Callable[[Any], str | None]
) -> tuple[tuple[SparklineGroup, ...], int]:
    """The sheet's sparkline groups, and how many sparklines' data could not be read.

    ``sheet_values(name)`` gives the xlio sheet a data range names (``None``: this sheet), or
    ``None`` when there is no such worksheet; ``color`` resolves an ``xlio.Color``.
    """
    groups = []
    unread = 0
    for group in getattr(source, "sparkline_groups", ()) or ():
        values = []
        for data, _ in group.sparklines:
            found = _values(data, sheet_values)
            unread += found is None
            values.append(found)
        groups.append(
            SparklineGroup(
                sparklines=tuple((str(d), str(c)) for d, c in group.sparklines),
                type=group.type,
                date_axis=bool(group.date_axis),
                date_axis_formula=group.date_axis_formula,
                display_empty_cells_as=group.display_empty_cells_as,
                markers=bool(group.markers),
                high=bool(group.high),
                low=bool(group.low),
                first=bool(group.first),
                last=bool(group.last),
                negative=bool(group.negative),
                display_x_axis=bool(group.display_x_axis),
                display_hidden=bool(group.display_hidden),
                right_to_left=bool(group.right_to_left),
                min_axis_type=group.min_axis_type,
                max_axis_type=group.max_axis_type,
                manual_min=group.manual_min,
                manual_max=group.manual_max,
                line_weight=group.line_weight if group.line_weight is not None else 0.75,
                **{f"color_{c}": color(getattr(group, f"color_{c}", None)) for c in _COLORS},
                _values=tuple(values),
            )
        )
    return tuple(groups), unread


def _values(
    data: str, sheet_values: Callable[[str | None], Any]
) -> tuple[float | None, ...] | None:
    """A data range's values in order, a cell that holds no number ``None``.

    ``None`` when the range cannot be read: another workbook, a name, a missing sheet, more than
    one row or column, too many cells.
    """
    match = _REFERENCE.match(str(data).strip())
    if match is None:
        return None
    name = match.group(1).replace("''", "'") if match.group(1) else match.group(2)
    try:
        area = CellRange.parse(match.group(3).replace("$", ""))
    except ValueError:
        return None
    if area.min_row != area.max_row and area.min_col != area.max_col:
        return None  # Excel takes one row or one column
    count = (area.max_row - area.min_row + 1) * (area.max_col - area.min_col + 1)
    if count > MAX_POINTS:
        return None
    sheet = sheet_values(name)
    if sheet is None:
        return None
    found: dict[tuple[int, int], float] = {}
    for cell in sheet.cells(str(area)):
        if cell.type == "n" and isinstance(cell.value, (int, float)):
            found[(cell.row, cell.column)] = float(cell.value)
    return tuple(
        found.get((r, c))
        for r in range(area.min_row, area.max_row + 1)
        for c in range(area.min_col, area.max_col + 1)
    )
