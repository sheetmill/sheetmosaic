"""Sparklines: the read model's type (``Sheet.sparkline_groups``) and the layout's (§4.24)."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal


@dataclass(frozen=True, slots=True)
class SparklineGroup:
    """A group of sparklines (``x14:sparklineGroup``), as the file states it, with xlio's names.

    Colors are ``RRGGBB``, a theme or indexed color resolved as ``Font.color`` is, or ``None``
    where the file gives none.

    Attributes:
        sparklines: Each sparkline's data range as written (``Data!A1:F1``) and the cell it is
            drawn in (``B3``).
        type: ``line``, ``column`` or ``stacked`` (win/loss).
        date_axis: The points are placed by the dates in ``date_axis_formula``.
        date_axis_formula: The dates' range as written, or ``None``.
        display_empty_cells_as: ``gap``, ``zero`` or ``span``.
        markers: A marker on every point of a line.
        high: The highest points shown in ``color_high``.
        low: The lowest points shown in ``color_low``.
        first: The first point shown in ``color_first``.
        last: The last point shown in ``color_last``.
        negative: Negative points shown in ``color_negative``.
        display_x_axis: The horizontal axis is drawn where the scale spans 0.
        display_hidden: Data in hidden rows and columns counts.
        right_to_left: The points run from right to left.
        min_axis_type: ``individual``, ``group`` or ``custom``: where the scale's minimum comes
            from.
        max_axis_type: The same for the maximum.
        manual_min: The custom minimum, or ``None``.
        manual_max: The custom maximum, or ``None``.
        line_weight: A line's width in points.
        color_series: The series' color.
        color_negative: Negative points' color.
        color_axis: The axis' color.
        color_markers: The markers' color.
        color_first: The first point's color.
        color_last: The last point's color.
        color_high: The highest points' color.
        color_low: The lowest points' color.
    """

    sparklines: tuple[tuple[str, str], ...] = ()
    type: Literal["line", "column", "stacked"] = "line"
    date_axis: bool = False
    date_axis_formula: str | None = None
    display_empty_cells_as: Literal["gap", "zero", "span"] = "gap"
    markers: bool = False
    high: bool = False
    low: bool = False
    first: bool = False
    last: bool = False
    negative: bool = False
    display_x_axis: bool = False
    display_hidden: bool = False
    right_to_left: bool = False
    min_axis_type: Literal["individual", "group", "custom"] = "individual"
    max_axis_type: Literal["individual", "group", "custom"] = "individual"
    manual_min: float | None = None
    manual_max: float | None = None
    line_weight: float = 0.75
    color_series: str | None = None
    color_negative: str | None = None
    color_axis: str | None = None
    color_markers: str | None = None
    color_first: str | None = None
    color_last: str | None = None
    color_high: str | None = None
    color_low: str | None = None
    _values: tuple[tuple[float | None, ...] | None, ...] = field(
        default=(), compare=False, repr=False
    )
    """Each sparkline's values, an empty cell ``None``; ``None`` for data that could not be
    read (reported, ``sparkline.data``)."""


@dataclass(frozen=True, slots=True)
class SparklineBar:
    """A column or win/loss bar, in points from the rendered range's top-left corner."""

    left: float
    top: float
    width: float
    height: float
    color: str
    """``RRGGBB``."""


@dataclass(frozen=True, slots=True)
class SparklineMarker:
    """A line's marker: a square of ``size`` points centered on its point."""

    x: float
    y: float
    size: float
    color: str
    """``RRGGBB``."""


@dataclass(frozen=True, slots=True)
class SparklineDraw:
    """A sparkline placed in its cell, for an output to draw (§4.24): its geometry resolved.

    In points from the rendered range's top-left corner, as Excel draws it (captured on
    Windows, ``windows/sparklines``).

    Attributes:
        cell: The row and column it is drawn in.
        left: The plot area's left edge: the cell less its margins.
        top: The plot area's top edge.
        width: The plot area's width.
        height: The plot area's height.
        color: The series' color, ``RRGGBB``.
        lines: A line sparkline's polylines, its points' centers; a gap starts a new one.
        line_width: The lines' width in points.
        bars: A column or win/loss sparkline's bars.
        markers: A line's markers, drawn over it.
        axis: The horizontal axis, a device pixel thick: its height, its left and right ends and
            its color; or ``None``.
    """

    cell: tuple[int, int]
    left: float
    top: float
    width: float
    height: float
    color: str
    lines: tuple[tuple[tuple[float, float], ...], ...] = ()
    line_width: float = 0.75
    bars: tuple[SparklineBar, ...] = ()
    markers: tuple[SparklineMarker, ...] = ()
    axis: tuple[float, float, float, str] | None = None
