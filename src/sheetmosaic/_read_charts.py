"""A sheet's charts from xlio: the kind drawn, or why none, and the data Excel plots (§4.27)."""

from __future__ import annotations

import re
from collections.abc import Callable
from typing import Any

import xlformat
import xlio

from sheetmosaic._chart_model import Chart, ChartKind, ChartSeriesData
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


def read_charts(
    source: Any,
    order: dict[int, int],
    sheet_values: Callable[[str | None], Any],
    theme: ShapeTheme | None = None,
    platform: str = "windows",
) -> tuple[Chart, ...]:
    """The sheet's charts, each with the kind drawn or the reason it is not.

    ``order`` is ``read_drawing``'s third part (a chart frame's place in the z-order);
    ``sheet_values(name)`` gives the xlio worksheet a range names (``None``: this sheet), or
    ``None``. A frame's ``mc:AlternateContent`` lists the chart of each branch: Excel shows the
    first (``Choice``), so a ``Fallback``'s chart is left out.
    """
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
        if reason is None:
            series, categories = _data(chart, kind, sheet_values, platform)
        out.append(Chart(
            name=frame.name or "", kind=kind if reason is None else None, reason=reason,
            anchor=frame.anchor, series=series, categories=categories, _source=chart,
            _hidden=frame.hidden, _order=place, _theme=theme,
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
        if kind in ("scatter", "radar"):
            return kind, "manual layout of a scatter or radar chart's plot area"
        if plot.x_mode != "edge" or plot.y_mode != "edge":
            return kind, "manual layout of the plot area by offsets"
    if chart.legend and chart.legend_pos not in ("r", "l", "t", "b"):
        return kind, "a legend in a corner"
    axes = chart.axes
    if len(axes) > 2:
        return kind, "secondary axes"
    for axis in axes:
        if axis.type == "dateAx":
            return kind, "a date axis"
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


def _labels(group: xlio.ChartGroup) -> list[xlio.ChartDataLabels]:
    found = [group.data_labels] + [s.data_labels for s in group.series]
    return [x for x in found if x is not None]


def _data(
    chart: xlio.Chart,
    kind: ChartKind | None,
    sheet_values: Callable[[str | None], Any],
    platform: str,
) -> tuple[tuple[ChartSeriesData, ...], tuple[str, ...]]:
    """Each series' data and the categories.

    They come from their cells where the range can be read, else from their caches (Excel plots
    the cells).
    """
    group = chart.groups[0]
    ordered = sorted(enumerate(group.series), key=lambda p: (p[1].order is None, p[1].order, p[0]))
    series = []
    categories: tuple[str, ...] = ()
    for position, (_, found) in enumerate(ordered):
        values_data = found.y_val if kind == "scatter" else found.val
        values, number_format = _numbers(values_data, sheet_values)
        x_values = None
        if kind == "scatter":
            x_values = _numbers(found.x_val, sheet_values)[0] if found.x_val is not None else None
            if x_values is not None and (
                (found.x_val is not None and found.x_val.type in ("strRef", "strLit"))
                or all(x is None for x in x_values)
            ):
                x_values = None  # X values of text: Excel plots the points at 1, 2, 3 ...
        elif position == 0 and found.cat is not None:
            categories = _texts(found.cat, sheet_values, platform)
        name = _name(found.tx, sheet_values, platform) or f"Series{(found.idx or position) + 1}"
        series.append(ChartSeriesData(name, values, x_values, number_format))
    if kind not in ("scatter",) and not categories:
        count = max((len(s.values) for s in series), default=0)
        categories = tuple(str(k + 1) for k in range(count))
    return tuple(series), categories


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
    data: xlio.ChartData | None, sheet_values: Callable[[str | None], Any]
) -> tuple[tuple[float | None, ...], str | None]:
    """A range's numbers (text and blanks ``None``) and the number format of its first value."""
    cache = data.cache if data is not None else None
    cached_format = cache.format_code if isinstance(cache, xlio.NumCache) else None
    cells = _cells(data, sheet_values)
    if cells is not None:
        values = tuple(
            float(c.value) if c is not None and c.type == "n" and isinstance(c.value, int | float)
            and not isinstance(c.value, bool) else None
            for c in cells
        )  # fmt: skip
        return values, cached_format
    points = _cached(data)
    values = tuple(p.value if p is not None else None for p in points)
    first = next((p.format_code for p in points if p is not None and p.format_code), None)
    return values, first or cached_format


def _texts(
    data: xlio.ChartData, sheet_values: Callable[[str | None], Any], platform: str
) -> tuple[str, ...]:
    """Category labels: the cache's texts, as Excel formatted them, else the cells' values."""
    points = _cached(data)
    if points and any(p is not None for p in points):
        code = data.cache.format_code if isinstance(data.cache, xlio.NumCache) else None
        return tuple(_point_text(p, code, platform) for p in points)
    cells = _cells(data, sheet_values)
    if cells is None:
        return ()
    return tuple(_cell_text(c, platform) for c in cells)


def _point_text(point: xlio.CachePoint | None, code: str | None, platform: str) -> str:
    if point is None:
        return ""
    if point.value is not None and (point.format_code or code):
        found = xlformat.format_value(
            point.value, point.format_code or code or "General", platform=platform
        )
        return found if isinstance(found, str) else str(getattr(found, "text", found))
    return point.text


def _cell_text(cell: Any, platform: str) -> str:
    if cell is None or cell.value is None:
        return ""
    if (
        cell.type == "n"
        and isinstance(cell.value, int | float)
        and not isinstance(cell.value, bool)
    ):
        found = xlformat.format_value(cell.value, "General", platform=platform)
        return found if isinstance(found, str) else str(getattr(found, "text", found))
    if isinstance(cell.value, bool):
        return "TRUE" if cell.value else "FALSE"
    return str(cell.value)


def _name(
    data: xlio.ChartData | None, sheet_values: Callable[[str | None], Any], platform: str
) -> str | None:
    """A series' name: typed in, else its cell's text, else its cache's."""
    if data is None:
        return None
    if data.text is not None:
        return data.text
    cells = _cells(data, sheet_values)
    if cells:
        text = " ".join(
            _cell_text(c, platform) for c in cells if c is not None and c.value is not None
        )
        if text:
            return text
    points = _cached(data)
    found = [p.text for p in points if p is not None]
    return " ".join(found) if found else None
