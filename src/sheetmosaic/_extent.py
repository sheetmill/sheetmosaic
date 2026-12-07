"""A sheet's extent: the bounds of the cells that draw something (``ARCHITECTURE.md`` §3.2).

Excel draws nothing for an empty cell whose style sets only its alignment, number format or font
(captured, ``empty_styles`` and ``windows/empty_styles``): a cell counts when it holds a value or
a formula, or its own style has a fill, a border side or a diagonal. A cell the file has an
element for that draws nothing of its own counts when a table covers it, or a conditional format
that can be true on a blank and draws a fill or a border there. Merged ranges are added by
:func:`sheetmosaic._structure.fill`.
"""

from __future__ import annotations

import bisect
from collections.abc import Iterable
from typing import Any

from sheetmosaic._conditional_model import ConditionalRule
from sheetmosaic._detect import visible_style
from sheetmosaic._model import CellRange

NEVER_ON_BLANK = frozenset(
    {
        "colorScale",  # scales, bars and icons skip blanks (§4.21)
        "dataBar",
        "iconSet",
        "timePeriod",  # a blank is no date
        "containsErrors",
        "notContainsBlanks",
        "containsText",
        "beginsWith",
        "endsWith",
    }
)
"""Conditional format types that are never true on a blank cell."""


def draws_on_empty(styles: Any, index: int) -> bool:
    """Whether cell format ``index`` draws on an empty cell.

    It does with a fill, a border side, or a diagonal with a style and a direction. ``styles`` is
    the workbook's ``xlio.Styles``.
    """
    if visible_style(styles, index):
        return True
    formats = styles.cell_formats
    if not 0 <= index < len(formats):
        return False
    border = formats[index].border
    if border is None or not (border.diagonal_up or border.diagonal_down):
        return False
    return getattr(border.diagonal, "style", None) not in (None, "none")


def rule_draws_on_blank(rule: ConditionalRule) -> bool:
    """Whether ``rule`` can be true on a blank cell and then draws there: a fill or a side."""
    if rule.type in NEVER_ON_BLANK or rule.format is None:
        return False
    f = rule.format
    return f.fill is not None or any(
        side is not None for side in (f.left, f.right, f.top, f.bottom)
    )


class Spans:
    """The cells of a sheet that have an element but draw nothing: per row, the first and last.

    Built from the cell stream; a row given again, or out of order, is merged in.
    """

    __slots__ = ("_bounds", "_rows")

    def __init__(self) -> None:
        self._rows: dict[int, list[int]] = {}
        self._bounds: list[int] | None = None

    def add(self, row: int, first: int, last: int) -> None:
        """Columns ``first`` to ``last`` of ``row`` hold cells that draw nothing."""
        span = self._rows.get(row)
        if span is None:
            self._rows[row] = [first, last]
        else:
            span[0], span[1] = min(span[0], first), max(span[1], last)

    def __bool__(self) -> bool:
        return bool(self._rows)

    def widen(self, used: CellRange | None, regions: Iterable[CellRange]) -> CellRange | None:
        """``used`` grown to hold every spanned cell inside one of ``regions``.

        A span stands for the cells between its first and last column, so a region that meets
        a span's columns counts the cells they share, whether or not each has an element: the
        extent may grow a little past what is drawn, never short of it.
        """
        rows = sorted(self._rows)
        found = used
        for region in regions:
            if found is not None and _inside(region, found):
                continue
            start = bisect.bisect_left(rows, region.min_row)
            stop = bisect.bisect_right(rows, region.max_row)
            for row in rows[start:stop]:
                first, last = self._rows[row]
                first, last = max(first, region.min_col), min(last, region.max_col)
                if first > last:
                    continue
                hit = CellRange(row, first, row, last)
                found = hit if found is None else _union(found, hit)
        return found


def _inside(inner: CellRange, outer: CellRange) -> bool:
    return (
        outer.min_row <= inner.min_row
        and outer.min_col <= inner.min_col
        and inner.max_row <= outer.max_row
        and inner.max_col <= outer.max_col
    )


def _union(a: CellRange, b: CellRange) -> CellRange:
    return CellRange(
        min(a.min_row, b.min_row),
        min(a.min_col, b.min_col),
        max(a.max_row, b.max_row),
        max(a.max_col, b.max_col),
    )
