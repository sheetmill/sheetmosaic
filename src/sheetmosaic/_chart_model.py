"""Charts: the read model's type and the layout's (§4.27)."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Literal

if TYPE_CHECKING:
    import xlio

    from sheetmosaic._chart_dates import Unit
    from sheetmosaic._model import Font
    from sheetmosaic._shape_model import PathDraw
    from sheetmosaic._shape_theme import ShapeTheme

ChartKind = Literal["column", "bar", "line", "pie", "scatter", "area", "doughnut", "radar", "stock"]
"""The kinds of chart sheetmosaic draws."""


@dataclass(frozen=True, slots=True)
class ChartSeriesData:
    """One series' data as Excel plots it.

    Attributes:
        name: The series' name: its ``tx`` (a cell's text or one typed in), else Excel's
            ``Series1`` by its index.
        values: Its values in order, a blank or text ``None``.
        x_values: A scatter series' X values, or ``None``.
        number_format: The number format of its first value (the cache's or the cell's), for
            labels linked to the source.
    """

    name: str
    values: tuple[float | None, ...]
    x_values: tuple[float | None, ...] | None = None
    number_format: str | None = None


@dataclass(frozen=True, slots=True)
class ChartDates:
    """What a chart's date axis is drawn from (private to the layout).

    Attributes:
        serials: Each category's date, in the workbook's date system.
        code: The number format its labels are written in.
        date1904: The workbook's dates count from 1904.
        base: The base unit the file states, or ``None``.
        unit: The major unit's scale the file states, or ``None``.
        minor: The minor unit's, or ``None``.
    """

    serials: tuple[int, ...]
    code: str
    date1904: bool = False
    base: Unit | None = None
    unit: Unit | None = None
    minor: Unit | None = None


@dataclass(frozen=True, slots=True)
class Chart:
    """A chart on the sheet (§4.27).

    Attributes:
        name: Its frame's name in the drawing.
        kind: The kind drawn, or ``None`` for a chart sheetmosaic does not draw.
        reason: Why it is not drawn (a kind or a feature outside Excel's measured layout), or
            ``None`` where it is drawn.
        anchor: Where it is: its frame's anchor in the drawing.
        series: Its series' data, as Excel plots it.
        categories: Its category labels' texts, as Excel shows them.
    """

    name: str
    kind: ChartKind | None
    reason: str | None
    anchor: xlio.Anchor
    series: tuple[ChartSeriesData, ...] = ()
    categories: tuple[str, ...] = ()
    _source: xlio.Chart | None = field(default=None, repr=False, compare=False)
    """The chart part as xlio reads it."""
    _hidden: bool = field(default=False, repr=False, compare=False)
    """Its frame hidden: not drawn."""
    _order: int | None = field(default=None, repr=False, compare=False)
    """Its frame's place among the drawing's objects."""
    _theme: ShapeTheme | None = field(default=None, repr=False, compare=False)
    """The book's theme, which its colors and fonts resolve through."""
    _dates: ChartDates | None = field(default=None, repr=False, compare=False)
    """Its category axis's dates, where it is a date axis."""
    _points: tuple[str, ...] = field(default=(), repr=False, compare=False)
    """The categories in their cells' formats, a legend of points' entries, where the axis writes
    them in a format of its own."""


@dataclass(frozen=True, slots=True)
class ChartTextDraw:
    """One line of a chart's text, placed (§4.27).

    Attributes:
        text: The characters drawn.
        x: Where the line is anchored, in points from the chart's box's left edge.
        y: Its baseline there, in points from the box's top edge.
        width: Its width as Excel measures it, to which an output fits the line.
        anchor: Which point of the line ``x`` is: its start, middle or end.
        font: Its font, its color resolved (``Font.color``).
        angle: Degrees counterclockwise the line is turned about ``(x, y)``.
    """

    text: str
    x: float
    y: float
    width: float
    anchor: Literal["start", "middle", "end"]
    font: Font
    angle: float = 0.0


@dataclass(frozen=True, slots=True)
class ChartDraw:
    """A chart placed and resolved for an output to draw (§4.27).

    In points from the rendered range's top-left corner, as Excel lays the chart out on the
    sheet's platform.

    Attributes:
        chart: The chart.
        left: Its box's left edge (its frame's).
        top: Its box's top edge.
        width: Its box's width.
        height: Its box's height.
        parts: What it draws, back to front, in points from its box's top-left corner: the chart
            area, the plot area, gridlines, axis lines, bars, slices, lines, markers, legend keys.
        text: Its title, axis labels, legend entries and data labels.
    """

    chart: Chart
    left: float
    top: float
    width: float
    height: float
    parts: tuple[PathDraw, ...] = ()
    text: tuple[ChartTextDraw, ...] = ()
    _layout: dict[str, object] = field(default_factory=dict, repr=False, compare=False)
    """The layout's boxes and scales, in points from the chart area's corner (``plot``,
    ``title``, ``legend``, ``value_scale``, ``x_scale``), as Excel's object model reports them."""
