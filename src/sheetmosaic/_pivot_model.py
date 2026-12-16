"""Pivot tables as the layout paints them: each cell's style elements and their formats (§4.20).

Private: what a pivot table's style draws on its cells, read through xlio
(``PivotTable.regions``), for the tables pass to paint as it paints a table's style.
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from sheetmosaic._table_model import DifferentialFormat


@dataclass(frozen=True, slots=True)
class PivotPaint:
    """One pivot table's style, laid over its cells.

    Attributes:
        cells: Each cell of the table and its page fields that the range read holds, by (row,
            column): the style's element types that cover it, lowest first (Excel draws the
            last over the others), those the style formats only.
        formats: Each element type's differential format, colors resolved.
        cleared: Each element type's sides its format sets to no line (``style="none"``), which
            take away the line an element below drew there (capture ``pivot_styles``: a header
            row's ``none`` verticals over the whole table's).
    """

    cells: Mapping[tuple[int, int], tuple[str, ...]]
    formats: Mapping[str, DifferentialFormat]
    cleared: Mapping[str, frozenset[str]]
