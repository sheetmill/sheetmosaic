"""A sheet's charts from xlio: the kind drawn, or why none, and the data Excel plots (§4.27)."""

from __future__ import annotations

import math
import re
from collections.abc import Callable
from dataclasses import dataclass
from typing import Any

import xlformat
import xlio

from sheetmosaic._chart_dates import UNITS, Unit, date_of, shows_date
from sheetmosaic._chart_layout import LINE_LIKE, axis_code
from sheetmosaic._chart_model import Chart, ChartDates, ChartKind, ChartSeriesData
from sheetmosaic._model import CellRange
from sheetmosaic._read_pictures import chart_order
from sheetmosaic._shape_theme import ShapeTheme

MAX_POINTS = 16_384
"""The most cells a series' range may hold to be read from its cells; a larger one is read from
its cache, whose points count toward the read limits."""

_REFERENCE = re.compile(
    r"^(?:(?:'((?:[^']|'')+)'|([^'!\[\]]+))!)?\$?([A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)$"
)
"""A series' range: an optional sheet name, quoted or not, and a cell or a range."""
_SHORT_DATE = "m/d/yyyy"
"""How a chart's cache writes number format 14, the system's short date, on either platform."""

_KINDS: dict[tuple[str, str | None], ChartKind] = {
    ("barChart", "col"): "column",
    ("barChart", "bar"): "bar",
    ("lineChart", None): "line",
    ("pieChart", None): "pie",
    ("scatterChart", None): "scatter",
    ("areaChart", None): "area",
    ("doughnutChart", None): "doughnut",
    ("radarChart", None): "radar",
    ("stockChart", None): "stock",
}


@dataclass(frozen=True, slots=True)
class _Writer:
    """How a chart's labels are written: the platform, its regional settings, the date system."""

    platform: str
    settings: xlformat.RegionalSettings | None
    format_of: Callable[[int], str] | None
    date1904: bool

    def text(self, value: float, code: str) -> str:
        found = xlformat.format_value(
            value, code, platform=self.platform, regional_settings=self.settings,
            date1904=self.date1904,
        )  # fmt: skip
        return found if isinstance(found, str) else str(getattr(found, "text", found))

    def cell_format(self, cell: Any) -> str | None:
        """A cell's own number format, or ``None`` where no styles are given."""
        return self.format_of(cell.style or 0) if self.format_of is not None else None

    def axis_format(self, code: str) -> str:
        """A code an axis states, as the viewer's region has it."""
        return axis_code(code, self.platform, self.settings)

    def cache_format(self, code: str) -> str:
        """The code a cache names for cells that cannot be read."""
        if code != _SHORT_DATE:
            return self.axis_format(code)
        return xlformat.builtin_format(14, platform=self.platform, regional_settings=self.settings)


def read_charts(
    source: Any,
    order: dict[int, int],
    sheet_values: Callable[[str | None], Any],
    theme: ShapeTheme | None = None,
    platform: str = "windows",
    format_of: Callable[[int], str] | None = None,
    date1904: bool = False,
    settings: xlformat.RegionalSettings | None = None,
) -> tuple[Chart, ...]:
    """The sheet's charts, each with the kind drawn or the reason it is not.

    ``order`` is ``read_drawing``'s third part (a chart frame's place in the z-order);
    ``sheet_values(name)`` gives the xlio worksheet a range names (``None``: this sheet), or
    ``None``. A frame's ``mc:AlternateContent`` lists the chart of each branch: Excel shows the
    first (``Choice``), so a ``Fallback``'s chart is left out. ``format_of(style)`` gives a cell
    style's number format as Excel on ``platform`` shows it under ``settings`` (by default the
    platform's en-US ones).
    """
    writer = _Writer(platform, settings, format_of, date1904)
    out = []
    for chart in getattr(source, "charts", ()) or ():
        if chart.branch == "Fallback":
            continue
        frame = chart.frame
        if frame is None:
            continue
        place = chart_order(frame, order)
        kind, reason = _kind(chart)
        if reason is None and place is None:
            reason = "in a group"
        series: tuple[ChartSeriesData, ...] = ()
        categories: tuple[str, ...] = ()
        points: tuple[str, ...] = ()
        dates = None
        if reason is None:
            series, categories, points = _data(chart, kind, sheet_values, writer)
            dates, reason = _dates(chart, kind, sheet_values, writer)
            if dates is not None and any(len(s.values) > len(dates.serials) for s in series):
                reason = "a date axis with fewer dates than its series has values"
        out.append(Chart(
            name=frame.name or "", kind=kind if reason is None else None, reason=reason,
            anchor=frame.anchor, series=series, categories=categories, _source=chart,
            _hidden=frame.hidden, _order=place, _theme=theme, _dates=dates,
            _points=points if points != categories else (),
        ))  # fmt: skip
    return tuple(out)


def _kind(chart: xlio.Chart) -> tuple[ChartKind | None, str | None]:
    """The kind of chart drawn, and why it is not drawn, else ``None``.

    The reason is a kind or a feature outside Excel's measured layout.
    """
    if chart.chartex:
        return None, "a chart of Excel 2016's newer kinds"
    if len(chart.groups) != 1:
        return None, "several chart types in one chart" if chart.groups else "no chart group"
    group = chart.groups[0]
    kind = _KINDS.get((group.type, group.bar_dir if group.type == "barChart" else None))
    if kind is None:
        name = group.type.removesuffix("Chart")
        return None, f"{'an' if name[:1] in 'aeiou' else 'a'} {name} chart"
    if chart.pivot_source is not None:
        return kind, "a pivot chart"
    plot = chart.plot_layout
    if plot is not None and plot.x is not None:
        if kind == "radar":
            return kind, "manual layout of a radar chart's plot area"
        if plot.x_mode != "edge" or plot.y_mode != "edge":
            return kind, "manual layout of the plot area by offsets"
    if chart.legend and chart.legend_pos not in ("r", "l", "t", "b"):
        return kind, "a legend in a corner"
    axes = chart.axes
    if len(axes) > 2:
        return kind, "secondary axes"
    for axis in axes:
        if axis.type == "dateAx" and (axis.min is not None or axis.max is not None):
            return kind, "a date axis with bounds of its own"
        if axis.log_base is not None:
            return kind, "a logarithmic scale"
        if axis.orientation == "maxMin":
            return kind, "an axis in reverse order"
        if axis.crosses_at is not None or axis.crosses not in (None, "autoZero"):
            return kind, "an axis crossing elsewhere"
        if axis.tick_lbl_pos not in (None, "nextTo", "none"):
            return kind, "axis labels low or high"
    if any(u.path.endswith("dTable") for u in chart.unparsed):
        return kind, "a data table"
    if group.drop_lines or (kind != "stock" and (group.hi_low_lines or group.up_down_bars)):
        return kind, "drop lines, high-low lines or up-down bars"
    for series in group.series:
        if series.trendlines:
            return kind, "trendlines"
        if series.error_bars:
            return kind, "error bars"
        data = series.x_val if kind == "scatter" else series.cat
        if data is not None and (
            data.type == "multiLvlStrRef" or isinstance(data.cache, xlio.MultiLevelStrCache)
        ):
            return kind, "multi-level categories"
    for labels in _labels(group):
        if labels.delete:
            continue
        if any((labels.show_cat_name, labels.show_ser_name, labels.show_percent,
                labels.show_legend_key)):  # fmt: skip
            return kind, "data labels other than values"
        if labels.show_val and kind in ("pie", "area", "doughnut", "radar", "stock"):
            return (
                kind,
                "data labels on a pie" if kind == "pie" else f"data labels on {kind} charts",
            )
        if labels.layout is not None or any(p.layout is not None for p in labels.points):
            return kind, "manual layout"
    return kind, None


def _dates(
    chart: xlio.Chart,
    kind: ChartKind | None,
    sheet_values: Callable[[str | None], Any],
    writer: _Writer,
) -> tuple[ChartDates | None, str | None]:
    """A date axis's dates, and why the chart is not drawn, else ``None``.

    Excel works an automatic axis's type (``c:auto``) out from its cells, whichever type the
    file writes, and so where it states neither: numbers in a format that shows a date make a
    date axis, any text among them a text axis (suite ``charts``, ``dates_axis_text_*``,
    ``dates_held_openpyxl_*`` and ``dates_held_some_text``).
    """
    axis = next((a for a in chart.axes if a.type in ("dateAx", "catAx")), None)
    if axis is None or kind not in ("column", "bar", *LINE_LIKE):
        return None, None
    if axis.type == "catAx" and axis.auto is False:
        return None, None
    group = chart.groups[0]
    first = min(group.series, key=lambda s: (s.order is None, s.order or 0), default=None)
    data = first.cat if first is not None else None
    cells = _cells(data, sheet_values)
    values: list[Any]
    code = None
    text = False
    if cells is not None:
        text = any(c is not None and isinstance(c.value, str | bool) for c in cells)
        values = [
            c.value if c is not None and c.type == "n" and not isinstance(c.value, bool) else None
            for c in cells
        ]
        style = next((c.style for c in cells if c is not None and c.value is not None), None)
        code = writer.format_of(style or 0) if writer.format_of is not None else None
    else:
        points = _cached(data)
        values = [p.value if p is not None else None for p in points]
        cache = data.cache if data is not None else None
        code = cache.format_code if isinstance(cache, xlio.NumCache) else None
        code = writer.cache_format(code or _SHORT_DATE)
    if not any(isinstance(v, int | float) for v in values):
        return None, None if axis.auto is not False else "a date axis over no dates"
    if axis.auto is not False and (text or not shows_date(code or "General")):
        return None, None
    if any(not isinstance(v, int | float) or date_of(v, writer.date1904) is None for v in values):
        return None, "a date axis over cells that are not all dates"
    if kind == "bar":
        return None, "a date axis of a bar chart"
    if axis.num_fmt is not None and not axis.source_linked:
        code = writer.axis_format(axis.num_fmt)
    return (
        ChartDates(
            tuple(math.floor(v) for v in values),
            code or "General",
            writer.date1904,
            _time_unit(axis.base_time_unit),
            _time_unit(axis.major_time_unit),
            _time_unit(axis.minor_time_unit),
        ),
        None,
    )


def _time_unit(stated: str | None) -> Unit | None:
    """A date axis's unit of time as the file states it, ``None`` for none or an unknown one."""
    return next((unit for unit in UNITS if unit == stated), None)


def _labels(group: xlio.ChartGroup) -> list[xlio.ChartDataLabels]:
    found = [group.data_labels] + [s.data_labels for s in group.series]
    return [x for x in found if x is not None]


def _data(
    chart: xlio.Chart,
    kind: ChartKind | None,
    sheet_values: Callable[[str | None], Any],
    writer: _Writer,
) -> tuple[tuple[ChartSeriesData, ...], tuple[str, ...], tuple[str, ...]]:
    """Each series' data, the categories as the axis writes them and as a legend of points does.

    An axis's own number format is its labels' alone (suite ``regional_charts``, ``date_own_*``).

    They come from their cells where the range can be read, else from their caches (Excel plots
    the cells).
    """
    group = chart.groups[0]
    ordered = sorted(enumerate(group.series), key=lambda p: (p[1].order is None, p[1].order, p[0]))
    series = []
    categories: tuple[str, ...] = ()
    points: tuple[str, ...] = ()
    for position, (_, found) in enumerate(ordered):
        values_data = found.y_val if kind == "scatter" else found.val
        values, number_format = _numbers(values_data, sheet_values, writer)
        x_values = None
        if kind == "scatter":
            x_values = (
                _numbers(found.x_val, sheet_values, writer)[0] if found.x_val is not None else None
            )
            if x_values is not None and (
                (found.x_val is not None and found.x_val.type in ("strRef", "strLit"))
                or all(x is None for x in x_values)
            ):
                x_values = None  # X values of text: Excel plots the points at 1, 2, 3 ...
        elif position == 0 and found.cat is not None:
            axis = next((a for a in chart.axes if a.type in ("catAx", "dateAx")), None)
            own = axis.num_fmt if axis is not None and not axis.source_linked else None
            categories = points = _texts(found.cat, sheet_values, writer, own)
            if own is not None:
                points = _texts(found.cat, sheet_values, writer)
        name = _name(found.tx, sheet_values, writer) or f"Series{(found.idx or position) + 1}"
        series.append(ChartSeriesData(name, values, x_values, number_format))
    if kind not in ("scatter",) and not categories:
        count = max((len(s.values) for s in series), default=0)
        categories = points = tuple(str(k + 1) for k in range(count))
    return tuple(series), categories, points


def _cells(
    data: xlio.ChartData | None, sheet_values: Callable[[str | None], Any]
) -> list[Any] | None:
    """The cells a series' range names, in order (``None`` for an empty one), else ``None``."""
    if data is None or data.reference is None:
        return None
    match = _REFERENCE.match(data.reference.strip())
    if match is None:
        return None
    name = match.group(1).replace("''", "'") if match.group(1) else match.group(2)
    try:
        area = CellRange.parse(match.group(3).replace("$", ""))
    except ValueError:
        return None
    if area.min_row != area.max_row and area.min_col != area.max_col:
        return None
    if (area.max_row - area.min_row + 1) * (area.max_col - area.min_col + 1) > MAX_POINTS:
        return None
    sheet = sheet_values(name)
    if sheet is None:
        return None
    found = {(c.row, c.column): c for c in sheet.cells(str(area))}
    return [
        found.get((r, c))
        for r in range(area.min_row, area.max_row + 1)
        for c in range(area.min_col, area.max_col + 1)
    ]


def _cached(data: xlio.ChartData | None) -> list[xlio.CachePoint | None]:
    cache = data.cache if data is not None else None
    if not isinstance(cache, xlio.NumCache | xlio.StrCache):
        return []
    count = max([cache.count or 0, *(p.idx + 1 for p in cache.points)])
    points: list[xlio.CachePoint | None] = [None] * min(count, MAX_POINTS)
    for point in cache.points:
        if point.idx < len(points):
            points[point.idx] = point
    return points


def _numbers(
    data: xlio.ChartData | None, sheet_values: Callable[[str | None], Any], writer: _Writer
) -> tuple[tuple[float | None, ...], str | None]:
    """A range's numbers (text and blanks ``None``) and the number format of its first value.

    Where the cells can be read, the format is the first value's own, as the viewer's region has
    it: a cache names it as the Excel that saved it showed it, and a file without caches
    (openpyxl's) not at all (suite ``regional_charts``: Excel takes the cells' in both).
    """
    cache = data.cache if data is not None else None
    cached_format = cache.format_code if isinstance(cache, xlio.NumCache) else None
    cells = _cells(data, sheet_values)
    if cells is not None:
        values = tuple(
            float(c.value) if c is not None and c.type == "n" and isinstance(c.value, int | float)
            and not isinstance(c.value, bool) else None
            for c in cells
        )  # fmt: skip
        first_cell = next((c for c, v in zip(cells, values, strict=True) if v is not None), None)
        if first_cell is not None:
            cached_format = writer.cell_format(first_cell) or cached_format
        return values, cached_format
    points = _cached(data)
    values = tuple(p.value if p is not None else None for p in points)
    first = next((p.format_code for p in points if p is not None and p.format_code), None)
    return values, first or cached_format


def _texts(
    data: xlio.ChartData,
    sheet_values: Callable[[str | None], Any],
    writer: _Writer,
    axis_format: str | None = None,
) -> tuple[str, ...]:
    """Category labels: the cache's texts, as Excel formatted them, else the cells' values.

    A number is written in the axis's own format, else in its cell's, else in the one the cache
    gives it.
    """
    points = _cached(data)
    cells = _cells(data, sheet_values)
    if points and any(p is not None for p in points):
        code = data.cache.format_code if isinstance(data.cache, xlio.NumCache) else None
        texts = []
        for j, point in enumerate(points):
            own = (point.format_code if point is not None else None) or code
            cell = cells[j] if cells is not None and j < len(cells) else None
            if axis_format is not None:
                own = writer.axis_format(axis_format)
            elif own is not None:
                stated = writer.cell_format(cell) if cell is not None else None
                own = stated or writer.cache_format(own)
            texts.append(_point_text(point, own, writer))
        return tuple(texts)
    if cells is None:
        return ()
    own = writer.axis_format(axis_format) if axis_format is not None else None
    return tuple(_cell_text(c, writer, own) for c in cells)


def _point_text(point: xlio.CachePoint | None, code: str | None, writer: _Writer) -> str:
    if point is None:
        return ""
    if point.value is not None and code:
        return writer.text(point.value, code)
    return point.text


def _cell_text(
    cell: Any,
    writer: _Writer,
    code: str | None = None,
) -> str:
    """A cell's text, a number in ``code``, else in the cell's own format."""
    if cell is None or cell.value is None:
        return ""
    if (
        cell.type == "n"
        and isinstance(cell.value, int | float)
        and not isinstance(cell.value, bool)
    ):
        return writer.text(cell.value, code or writer.cell_format(cell) or "General")
    if isinstance(cell.value, bool):
        return "TRUE" if cell.value else "FALSE"
    return str(cell.value)


def _name(
    data: xlio.ChartData | None,
    sheet_values: Callable[[str | None], Any],
    writer: _Writer,
) -> str | None:
    """A series' name: typed in, else its cell's text, else its cache's."""
    if data is None:
        return None
    if data.text is not None:
        return data.text
    cells = _cells(data, sheet_values)
    if cells:
        text = " ".join(
            _cell_text(c, writer) for c in cells if c is not None and c.value is not None
        )
        if text:
            return text
    points = _cached(data)
    found = [p.text for p in points if p is not None]
    return " ".join(found) if found else None
