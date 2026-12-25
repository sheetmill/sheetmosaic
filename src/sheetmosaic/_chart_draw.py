"""A chart resolved for drawing: its scales, its layout, and each part and line of text (§4.27).

The layout is ``_chart_layout``'s; this module takes a chart's settings from xlio's model, works
out its scales as Excel does, and resolves the look: what the file states (each element's shape
and text properties), else Excel's own look for a chart it inserts, which its files write out
(theme accents in order, text in text 1 at 65 %, gridlines and the category axis in text 1 at
15 %, lines 2.25 points wide).
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field, replace
from typing import Any

import xlformat
import xlio

from sheetmosaic import _chart_dates as dates
from sheetmosaic import _chart_layout as rules
from sheetmosaic._chart_model import Chart, ChartTextDraw
from sheetmosaic._model import Font
from sheetmosaic._shape_draw import color as _paint_of
from sheetmosaic._shape_draw import paint as _fill_paint
from sheetmosaic._shape_model import LineDraw, Paint, PathCommand, PathDraw
from sheetmosaic._shape_theme import ShapeTheme
from sheetmosaic._shape_theme import color as _resolve
from sheetmosaic._shape_theme import fill as _resolve_fill

AREA_INSET = 4.0
"""The chart area's layout starts 4 points inside the frame on each side (the object less 8)."""

MAX_LINES = 1000
"""The most gridlines or tick marks of an axis drawn; more are reported."""
MAX_DATE_LABELS = 1000
"""The most labels a date axis's stated unit may give it; past them the unit is Excel's own."""
TICK = 1.875
"""How far a major tick mark reaches from its axis: 2.25 points with its round ends (Excel for
Windows' windows of ``dates_axis_ticks_*``: 3 pixels; ``chart_lines`` has them on other axes)."""

_TEXT = (("lumMod", "65000"), ("lumOff", "35000"))
_LABEL_TEXT = (("lumMod", "75000"), ("lumOff", "25000"))
_GRID = (("lumMod", "15000"), ("lumOff", "85000"))
_ACCENT_SHADES: tuple[tuple[tuple[str, str], ...], ...] = (
    (),
    (("lumMod", "60000"),),
    (("lumMod", "80000"), ("lumOff", "20000")),
    (("lumMod", "80000"),),
    (("lumMod", "60000"), ("lumOff", "40000")),
    (("lumMod", "50000"),),
)
"""Excel's automatic series colors: the six accents, then the six again darker or lighter."""
_MARKERS = ("diamond", "square", "triangle", "x", "star", "circle", "plus", "dot", "dash")
"""Excel's own markers, by the series' index."""


@dataclass
class Resolved:
    """What ``resolve`` gives: the parts, the text, the codes to report and their details."""

    parts: list[PathDraw] = field(default_factory=list)
    text: list[ChartTextDraw] = field(default_factory=list)
    codes: dict[str, str] = field(default_factory=dict)
    layout: dict[str, object] = field(default_factory=dict)


def resolve(
    chart: Chart, width: float, height: float, platform: str, theme: ShapeTheme,
    settings: xlformat.RegionalSettings | None = None,
) -> Resolved:  # fmt: skip
    """Resolve a chart drawn in a frame ``width`` by ``height`` points.

    Its labels are written by ``settings``, by default the platform's en-US ones.
    """
    out = Resolved()
    source = chart._source
    assert source is not None
    assert chart.kind is not None
    drawer = _Drawer(chart, source, width, height, platform, theme, out, settings)
    drawer.draw()
    return out


class _Drawer:
    def __init__(
        self, chart: Chart, source: xlio.Chart, width: float, height: float, platform: str,
        theme: ShapeTheme, out: Resolved, settings: xlformat.RegionalSettings | None = None,
    ) -> None:  # fmt: skip
        self.settings = settings
        self.chart, self.source, self.platform, self.theme, self.out = (
            chart, source, platform, theme, out)  # fmt: skip
        self.w, self.h = width, height
        assert chart.kind is not None
        self.kind: rules.Kind = chart.kind
        self.group = source.groups[0]
        self.styled = _has_text_properties(source)
        self.dates: dates.DateAxis | None = None
        self.places: tuple[int, ...] = ()
        self.ranks: tuple[int, ...] = ()
        self.ticks: list[int] = []
        self.date_step: tuple[int, dates.Unit] | None = None
        if chart._dates is not None:
            found = chart._dates
            base = found.base or dates.base_unit(list(found.serials), found.date1904)
            self.dates = dates.axis_of(list(found.serials), base, found.date1904)
            order = sorted(range(len(found.serials)), key=lambda j: found.serials[j])
            self.ranks = tuple(sorted(range(len(order)), key=order.__getitem__))
            self.places = tuple(self.dates.index(serial) for serial in found.serials)

    # Colors and fonts ------------------------------------------------------------------------

    def scheme(self, slot: str, modifiers: tuple[tuple[str, str], ...] = ()) -> Paint:
        found = _resolve(xlio.DrawingColor("schemeClr", slot, None, modifiers), self.theme)
        return _paint_of(found) or Paint("000000")

    def color(self, found: xlio.DrawingColor | None) -> Paint | None:
        return _paint_of(_resolve(found, self.theme)) if found is not None else None

    def fill(self, found: xlio.DrawingFill | None, default: Paint | None) -> Paint | None:
        """A part's fill: the file's (``noFill`` none), else ``default``."""
        if found is None:
            return default
        if found.kind == "noFill":
            return None
        if found.kind != "solidFill":
            self.out.codes.setdefault("chart.look", "a gradient or pattern fill drawn solid")
        resolved = _resolve_fill(found, self.theme)
        return _fill_paint(resolved) if resolved is not None else default

    def line(self, found: xlio.DrawingLine | None, default: LineDraw | None) -> LineDraw | None:
        """A part's line: the file's, its width and color each falling back to ``default``'s."""
        if found is None:
            return default
        if found.fill == "noFill":
            return None
        width = found.width / 12700 if found.width is not None else (
            default.width if default is not None else 0.75)  # fmt: skip
        paint = self.color(found.color) if found.color is not None else None
        if paint is None:
            if default is None:
                return None
            paint = default.paint
        dash = () if found.dash in (None, "solid") else _dash(found.dash, width)
        return LineDraw(width, paint, dash, "round", "round")

    def font(
        self, element: xlio.ChartFormat | None, size: float, kind: str
    ) -> tuple[Font, rules.Font]:
        """An element's font: its text properties, else the chart's, else Excel's default."""
        own = _defaults(element)
        base = _defaults(self.source.format)
        face = (own.latin if own and own.latin else None) or (
            base.latin if base and base.latin else None
        )
        face = self._face(face)
        measured_face = face
        try:
            rules.width("0", rules.Font(face, 10.0), self.platform)
        except LookupError:
            measured_face = "Calibri"
            self.out.codes.setdefault(
                "chart.look", "text in a face not measured, measured as Calibri"
            )
        found_size = (own.size if own and own.size else None) or (
            base.size if base and base.size and kind != "title" else None) or size  # fmt: skip
        bold = (
            own.bold
            if own and own.bold is not None
            else (
                base.bold
                if base and base.bold is not None
                else kind in ("title", "axis_title") and not self.styled
            )
        )
        italic = bool(
            own.italic if own and own.italic is not None else base.italic if base else False
        )
        paint = None
        for props in (own, base):
            if props is not None and props.fill is not None and paint is None:
                paint = self.fill(props.fill, None)
        if paint is None:
            if self.styled:
                paint = self.scheme("tx1", _LABEL_TEXT if kind == "label" else _TEXT)
            else:
                paint = self.scheme("tx1")
        return (
            Font(face, found_size, bool(bold), italic, color=paint.color),
            rules.Font(measured_face, found_size, bool(bold), italic),
        )

    def _face(self, face: str | None) -> str:
        if face is None or face in ("+mn-lt", "+mn-ea", "+mn-cs"):
            return self.theme.minor_font or "Calibri"
        if face in ("+mj-lt", "+mj-ea", "+mj-cs"):
            return self.theme.major_font or "Calibri Light"
        return face

    def series_paint(self, index: int) -> Paint:
        style = self.source.style
        if style is not None and style % 8 != 2 and self.unstated():
            self.out.codes.setdefault(
                "chart.look", f"chart style {style}'s series colors drawn as the theme's accents"
            )
        slot = f"accent{index % 6 + 1}"
        return self.scheme(slot, _ACCENT_SHADES[(index // 6) % len(_ACCENT_SHADES)])

    # The chart -------------------------------------------------------------------------------

    def draw(self) -> None:
        source, kind, out = self.source, self.kind, self.out
        area_line = LineDraw(0.75, self.scheme("tx1", _GRID), (), "round", "round")
        area = source.format
        fill = self.fill(area.fill if area else None, self.scheme("bg1"))
        line = self.line(area.line if area else None, area_line)
        self.part(_rect(0, 0, self.w, self.h, inset=(line.width / 2 if line else 0)), fill, line)
        self.lines_left_out()
        fonts, drawn = self.fonts()
        title = self.title_text()
        names, keys = self.legend_entries()
        legend_side = source.legend_pos if source.legend and names else None
        value_axis, category_axis = self.axes()
        spec = rules.Spec(
            self.w - 2 * AREA_INSET, self.h - 2 * AREA_INSET, kind, title, legend_side,
            tuple(names), self.line_key(), bool(source.legend_overlay),
            self.category_texts() if kind != "scatter" else (),
            value_axis is not None and not value_axis.delete,
            category_axis is not None and not category_axis.delete, fonts,
            mid=self.chart_mid(),
            title_overlay=bool(source.title is not None and source.title.overlay),
            side_title=_title_of(self.titled_axes()[0]),
            under_title=_title_of(self.titled_axes()[1]),
            frame=(self.w, self.h),
            placed_plot=_placed(source.plot_layout),
            placed_title=_placed(source.title.layout if source.title is not None else None),
            placed_legend=_placed(source.legend_layout),
        )  # fmt: skip
        if spec.placed_legend is not None and names:
            self.out.codes.setdefault("chart.look", "a legend placed by hand: its entries placed "
                                      "approximately")  # fmt: skip
        scales = self.scales(spec, value_axis, category_axis)
        if scales is None:
            return
        value_scale, x_scale, value_format = scales
        # Labels are drawn in General nine characters wide (xlformat's capture of axes, both
        # platforms); the room the layout leaves takes a horizontal axis's as eleven (chars)
        value_text, x_text, value_room, x_room = [], [], [], []
        if value_scale:
            chars = self.chars(value_axis, self.kind == "bar")
            value_text = self.value_labels(value_scale, value_format)
            value_room = self.value_labels(value_scale, value_format, chars)
        if x_scale:
            x_format = self.axis_format(category_axis)
            chars = self.chars(category_axis, True)
            x_text = self.value_labels(x_scale, x_format)
            x_room = self.value_labels(x_scale, x_format, chars)
        if self.dates is not None:
            spec = self.date_spec(spec, value_room, category_axis)
        found = rules.layout(spec, value_room, x_room, self.platform)
        out.layout.update(side_title=found.side_title, under_title=found.under_title)
        out.layout.update(plot=found.plot, title=found.title, legend=found.legend,
                          value_scale=value_scale, x_scale=x_scale)  # fmt: skip
        if not found.claimed:
            out.codes.setdefault(
                "chart.labels", "category labels skipped, turned or wrapped in a way not measured"
            )
        if found.plot is None:
            out.codes["chart.labels"] = (
                "category labels set in a way not measured: the plot placed approximately"
            )
            return
        o = AREA_INSET
        plot = (found.plot[0] + o, found.plot[1] + o, found.plot[2], found.plot[3])
        if kind not in rules.ROUND:
            plot_format = source.plot_format
            plot_fill = self.fill(plot_format.fill if plot_format else None, None)
            plot_line = self.line(plot_format.line if plot_format else None, None)
            if plot_fill is not None or plot_line is not None:
                self.part(_rect(*plot), plot_fill, plot_line)
        o = AREA_INSET
        if found.side_title is not None and spec.side_title:
            box, measured = found.side_title, fonts["side_title"]
            ascent, descent, line_pitch = rules.metrics(measured, self.platform)
            lines = found.side_lines or (spec.side_title,)
            cy = o + box[1] + box[3] / 2
            for k, piece in enumerate(lines):  # turned: the first line on the left
                cx = o + box[0] + 1.5 + line_pitch * (k + 0.5)
                self.say(piece, cx + (ascent - descent) / 2, cy, drawn["side_title"], measured,
                         "middle", 90.0, kern=True)  # fmt: skip
            share = (rules.width(spec.side_title, measured, self.platform, True) + 6) / spec.height
            if 0.75 < share < 0.84:
                out.codes.setdefault("chart.labels", "an axis title near the length Excel wraps at")
        if found.under_title is not None and spec.under_title:
            box, measured = found.under_title, fonts["under_title"]
            ascent, descent, _ = rules.metrics(measured, self.platform)
            cx, cy = o + box[0] + box[2] / 2, o + box[1] + box[3] / 2
            self.say(spec.under_title, cx, cy + (ascent - descent) / 2, drawn["under_title"],
                     measured, "middle", kern=True)  # fmt: skip
        if found.title is not None and title:
            self.title(found.title, title, drawn["title"], fonts["title"])
        if kind == "pie":
            self.pie(plot)
        elif kind == "doughnut":
            self.doughnut(plot)
        elif kind == "radar":
            assert value_scale is not None
            self.radar(plot, value_scale, value_axis, category_axis, value_text, drawn, fonts)
        else:
            assert value_scale is not None
            self.grid_and_axes(plot, value_scale, x_scale, value_axis, category_axis,
                               value_text, x_text, found, drawn, fonts)  # fmt: skip
            self.series(plot, value_scale, x_scale, drawn, fonts)
        if (
            found.legend is not None
            and spec.placed_legend is None
            and not rules.legend_fits(spec, found.title, found.legend)
        ):
            said = self.out.codes.get("chart.look")
            cut = "a legend too large for its chart, every entry drawn where Excel may cut some"
            self.out.codes["chart.look"] = f"{said}; {cut}" if said else cut
        if found.legend is not None:
            self.legend(found.legend, names, keys, drawn["legend"], fonts["legend"])

    def lines_left_out(self) -> None:
        """Report the gridlines and tick marks the chart has that are not drawn.

        Not drawn: a radar chart's minor gridlines and tick marks, and any axis's minor tick marks.
        """
        value = self.axes()[0]
        if self.kind in ("column", "bar", "stock") and value and value.cross_between == "midCat":
            self.out.codes.setdefault(
                "chart.look", "categories Excel puts at the plot's edges drawn between them"
            )
        for axis, which in zip(self.axes(), ("value", "category"), strict=True):
            if axis is None or self.kind in rules.ROUND:
                continue
            radar = self.kind == "radar"
            if radar and axis.minor_gridlines is not None:
                self.out.codes.setdefault("chart.look", f"a {which} axis's gridlines not drawn")
            skip = axis.tick_mark_skip or 1
            if which == "category" and axis.minor_gridlines and self.dates is None and (
                skip > 1 and skip % 2 and self.kind != "scatter"
            ):  # fmt: skip
                self.out.codes.setdefault(
                    "chart.look", "a category axis's minor gridlines placed approximately"
                )
            marks = [axis.minor_tick_mark] + ([axis.major_tick_mark] if radar else [])
            if not axis.delete and any(m in ("out", "in", "cross") for m in marks):
                self.out.codes.setdefault("chart.look", f"a {which} axis's tick marks not drawn")

    def value_labels(
        self, scale: tuple[float, float, float], number_format: str | None, chars: int = 9
    ) -> list[str]:
        """An axis's labels from its scale, General in ``chars`` characters."""
        return rules.value_labels(*scale, number_format, self.platform, chars, self.settings)

    def data_label(self, value: float, number_format: str | None) -> str:
        """A data label's text, without the blank a format's ``_)`` leaves at its end.

        An axis's labels keep it (suite ``regional_charts``, ``currency_id``: the label's box is as
        wide as ``$1,234.50``, the axis's room as ``$9,000.00`` and the blank).
        """
        text = rules.format_label(value, number_format, self.platform, settings=self.settings)
        return text.rstrip(" ")

    def category_texts(self) -> tuple[str, ...]:
        """The category labels' texts; on a date axis its two ends', until its unit is known."""
        if self.dates is None:
            return self.chart.categories
        return self.date_text(self.dates.first), self.date_text(self.dates.last)

    def date_text(self, serial: int) -> str:
        found = self.chart._dates
        assert found is not None
        text = xlformat.format_value(
            serial, found.code, platform=self.platform, date1904=found.date1904,
            regional_settings=self.settings,
        )  # fmt: skip
        return text if isinstance(text, str) else str(getattr(text, "text", text))

    def date_spec(
        self, spec: rules.Spec, value_room: list[str], axis: xlio.ChartAxis | None
    ) -> rules.Spec:
        """The layout's input with the date axis's labels: the dates its major unit falls on."""
        found, across = self.chart._dates, self.dates
        assert found is not None
        assert across is not None
        font = spec.fonts["category"]
        room = rules.date_room(spec, value_room, self.platform)
        texts = {self.date_text(serial) for serial in set(found.serials)}
        word = max(
            (rules.width(x, font, self.platform) for t in texts for x in t.split()), default=0.0
        )
        step, unit, certain = dates.major_unit(
            across, room, rules.height(font, self.platform), word
        )
        stated = axis.major_unit if axis is not None else None
        if stated is not None and stated >= 1:
            own = found.unit or across.base
            if across.count(own) / stated <= MAX_DATE_LABELS:
                step, unit, certain = int(stated), own, True
            else:
                certain = False
        elif axis is not None and axis.delete:  # no labels to make room for
            step, unit, certain = 1, across.base, True
        if not certain:
            self.out.codes.setdefault("chart.scale", "a date axis's unit, near where Excel changes")
        self.ticks = across.ticks(step, unit)
        self.date_step = step, unit
        self.out.layout["date_scale"] = (across.first, across.last, step, unit)
        return replace(
            spec,
            categories=tuple(self.date_text(serial) for serial in self.ticks),
            date_slots=across.slots,
            date_step=across.apart(step, unit),
        )

    def slots(self, count: int) -> int:
        """The category axis's slots: a date axis's base units, else its ``count`` categories."""
        return self.dates.slots if self.dates is not None else count

    def rank(self, j: int) -> int:
        """Point ``j``'s place among its series': Excel numbers a date axis's by date."""
        return self.ranks[j] if j < len(self.ranks) else j

    def slot(self, j: int) -> int:
        """The slot category ``j`` stands in."""
        return self.places[j] if j < len(self.places) else j

    def part(
        self, path: tuple[PathCommand, ...], fill: Paint | None, line: LineDraw | None
    ) -> None:
        if fill is not None or line is not None:
            self.out.parts.append(PathDraw(path, fill, line))

    def say(self, text: str, x: float, y: float, font: Font, measured: rules.Font,
            anchor: str = "start", angle: float = 0.0, kern: bool = False) -> None:  # fmt: skip
        width = rules.width(text, measured, self.platform, kern)
        self.out.text.append(ChartTextDraw(text, x, y, width, anchor, font, angle))  # type: ignore[arg-type]

    def baseline(self, measured: rules.Font, center: float) -> float:
        """The baseline of a line of text centered on ``center`` (its ascent and descent)."""
        ascent, descent, _ = rules.metrics(measured, self.platform)
        return center + (ascent - descent) / 2

    def fonts(self) -> tuple[dict[str, rules.Font], dict[str, Font]]:
        source, group = self.source, self.group
        title_format = _title_format(source.title)
        value_axis, category_axis = self.axes()
        side, under = self.titled_axes()
        own_labels = [x.data_labels for x in group.series if x.data_labels is not None]
        labels = next((x for x in own_labels if x.format is not None), None) or (
            group.data_labels if group.data_labels is not None else next(iter(own_labels), None)
        )

        # A chart without text properties: its own title text 10 points (openpyxl's, suite charts
        # writers_titled), the title Excel makes of a series' name 18 (XlsxWriter's pie)
        own_text = source.title is not None and (
            source.title.rich_text is not None or source.title.tx is not None
        )
        title_size = 14.0 if self.styled else 10.0 if own_text else 18.0
        base = 9.0 if self.styled else 10.0
        pairs = {
            "title": self.font(title_format, title_size, "title"),
            "value": self.font(value_axis.format if value_axis else None, base, "axis"),
            "category": self.font(category_axis.format if category_axis else None, base, "axis"),
            "legend": self.font(source.legend_format, base, "legend"),
            "label": self.font(labels.format if labels else None, base, "label"),
            "side_title": self.font(
                _title_format(side.title if side else None), 10.0, "axis_title"
            ),
            "under_title": self.font(
                _title_format(under.title if under else None), 10.0, "axis_title"
            ),
        }
        return {k: v[1] for k, v in pairs.items()}, {k: v[0] for k, v in pairs.items()}

    def titled_axes(self) -> tuple[xlio.ChartAxis | None, xlio.ChartAxis | None]:
        """The axis at the plot's left and the one under it (a bar chart's are swapped)."""
        value, category = self.axes()
        shown = [a if a is not None and not a.delete else None for a in (value, category)]
        return (shown[1], shown[0]) if self.kind == "bar" else (shown[0], shown[1])

    def title_text(self) -> str | None:
        source = self.source
        title = source.title
        series = self.chart.series
        if title is None:
            if source.auto_title_deleted is False and len(series) == 1:
                return series[0].name
            return None
        if title.rich_text is not None:
            lines = ["".join(r.text for r in p.runs) for p in title.rich_text.paragraphs]
            if len(lines) > 1:
                self.out.codes.setdefault("chart.look", "a title of several lines drawn on one")
            return " ".join(x for x in lines if x)
        if title.tx is not None:
            cache = title.tx.cache
            if isinstance(cache, xlio.StrCache) and cache.points:
                return " ".join(p.text for p in cache.points)
            return title.tx.text
        if len(series) == 1:
            return series[0].name
        return "Chart Title"

    def legend_entries(self) -> tuple[list[str], list[int]]:
        """The legend's texts and each entry's series (or point) index, in the legend's order."""
        chart, group = self.chart, self.group
        by_point = self.kind in rules.ROUND or (bool(group.vary_colors) and len(chart.series) == 1
                                          and self.kind in ("column", "bar", "line", "scatter")
                                          and self.kind != "scatter")  # fmt: skip
        names = (
            list(chart._points or chart.categories) if by_point else [s.name for s in chart.series]
        )
        hidden = {e.idx for e in self.source.legend_entries if e.delete}
        entries = [(n, k) for k, n in enumerate(names) if k not in hidden]
        if self.kind == "bar" and self.source.legend_pos in ("r", "l") and not by_point:
            entries.reverse()  # a bar chart lists its first series at the bottom
        return [n for n, _ in entries], [k for _, k in entries]

    def axes(self) -> tuple[xlio.ChartAxis | None, xlio.ChartAxis | None]:
        """The value axis and the category axis (a scatter chart's X axis)."""
        axes = self.source.axes
        if self.kind == "scatter":
            x = next((a for a in axes if a.ax_pos in ("b", "t")), axes[0] if axes else None)
            y = next((a for a in axes if a is not x), None)
            return y, x
        value = next((a for a in axes if a.type == "valAx"), None)
        category = next((a for a in axes if a.type in ("catAx", "dateAx")), None)
        return value, category

    def axis_format(
        self, axis: xlio.ChartAxis | None, data_format: str | None = None
    ) -> str | None:
        if axis is None or axis.num_fmt is None or axis.source_linked:
            return data_format if data_format and data_format != "General" else None
        return rules.axis_code(axis.num_fmt, self.platform, self.settings)

    # Scales ----------------------------------------------------------------------------------

    def stacked_values(self) -> list[float]:
        """The values the value axis covers: each point, or each stack's sums by sign."""
        grouping = self.group.grouping
        series = [s.values for s in self.chart.series]
        flat = [v for s in series for v in s if v is not None]
        if grouping not in ("stacked", "percentStacked") or self.kind not in (
            "column",
            "bar",
            "line",
            "area",
        ):
            return flat
        count = max((len(s) for s in series), default=0)
        out = []
        for j in range(count):
            column = [v if (v := s[j] if j < len(s) else None) is not None else 0.0 for s in series]
            total = sum(map(abs, column)) if grouping == "percentStacked" else 1.0
            if total == 0:
                continue
            if self.kind in ("line", "area"):
                running = 0.0
                for v in column:
                    running += v
                    out.append(running / total)
            else:
                for sign in (1, -1):
                    part = [v for v in column if v * sign > 0]
                    if part:
                        out.append(sum(part) / total)
        return out

    def scales(
        self,
        spec: rules.Spec,
        value_axis: xlio.ChartAxis | None,
        category_axis: xlio.ChartAxis | None,
    ) -> (
        tuple[tuple[float, float, float] | None, tuple[float, float, float] | None, str | None]
        | None
    ):
        if self.kind in rules.ROUND:
            return None, None, None
        values = self.stacked_values()
        if self.kind == "radar":
            return (
                self.radar_scale(spec, values, value_axis),
                None,
                self.axis_format(
                    value_axis, self.chart.series[0].number_format if self.chart.series else None
                ),
            )
        percent = self.group.grouping == "percentStacked" and self.kind != "scatter"
        data_format = self.chart.series[0].number_format if self.chart.series else None
        value_format = "0%" if percent and (value_axis is None or value_axis.source_linked
                                            or value_axis.num_fmt is None) else self.axis_format(
            value_axis, data_format)  # fmt: skip
        vertical, _, room = rules.count_limits(spec, self.platform)
        below = 0.05 if self.kind == "scatter" else 0.5
        low, high = (min(values), max(values)) if values else (0.0, 0.0)
        ends = (min(0.0, low), max(0.0, high)) if percent else None
        value_scale = self.scale_of(value_axis, low, high, vertical, room, self.kind == "bar",
                                    below, ends, spec.fonts["value"])  # fmt: skip
        x_scale = None
        if self.kind == "scatter":
            xs = [x for s in self.chart.series for x in (s.x_values or _ordinals(s.values))
                  if x is not None]  # fmt: skip
            x_low, x_high = (min(xs), max(xs)) if xs else (0.0, 0.0)
            x_scale = self.scale_of(category_axis, x_low, x_high, vertical, room, True, 0.05, None,
                                    spec.fonts["category"])  # fmt: skip
        if spec.placed_plot is not None:
            # a plot placed by hand: the counts from the box round its labels, which the
            # automatic scales' labels size
            chars = self.chars(value_axis, self.kind == "bar")
            labels = self.value_labels(value_scale, value_format, chars)
            x_format = self.axis_format(category_axis)
            x_labels = self.value_labels(x_scale, x_format, 11) if x_scale else []
            outer = rules.outer_box(spec, labels, self.platform, x_labels)
            if outer is not None:
                # a horizontal axis's room stops short of its last label's overhang
                across = outer[2] - rules.label_room(spec, labels, self.platform, x_labels)[2]
                h_value = rules.height(spec.fonts["value"], self.platform)
                vertical = max(1, min(10, math.floor(outer[3] / h_value) - 2))
                value_scale = self.scale_of(value_axis, low, high, vertical, across,
                                            self.kind == "bar", below, ends,
                                            spec.fonts["value"])  # fmt: skip
                if x_scale is not None:
                    x_scale = self.scale_of(category_axis, x_low, x_high, vertical, across,
                                            True, 0.05, None, spec.fonts["category"])  # fmt: skip
        return value_scale, x_scale, value_format

    def chars(self, axis: xlio.ChartAxis | None, horizontal: bool) -> int:
        """The characters General takes in the room the layout leaves an axis's labels.

        Eleven on a horizontal axis, its format its own or linked to its source, else nine
        (suite ``charts``, ``horizontal_*`` and ``scales_bar_large``, both platforms: the plot
        leaves half of ``5000000000`` past its right edge, of ``6E+11`` for 6 times 10^11). The
        labels drawn take nine on every axis (the windows show ``5E+09``).
        """
        del axis
        return 11 if horizontal else 9

    def scale_of(
        self, axis: xlio.ChartAxis | None, low: float, high: float, vertical: int, room: float,
        horizontal: bool, below: float, ends: tuple[float, float] | None, font: rules.Font,
    ) -> tuple[float, float, float]:  # fmt: skip
        fixed_min = axis.min if axis is not None else None
        fixed_max = axis.max if axis is not None else None
        unit = (
            axis.major_unit
            if axis is not None and axis.major_unit and axis.major_unit > 0
            else None
        )
        if fixed_min is not None or fixed_max is not None:
            raw = ends or rules.raw_ends(low, high, below)
            a = fixed_min if fixed_min is not None else raw[0]
            b = fixed_max if fixed_max is not None else raw[1]
            if (fixed_min is None) != (fixed_max is None):
                self.out.codes.setdefault("chart.scale", "a fixed bound with the other automatic")
            if b <= a:
                b = a + (unit or 1.0)
            ends = (a, b)
        if horizontal:
            found = rules.horizontal_scale(
                low, high, room, font, self.platform, below, ends, self.chars(axis, True),
                self.settings,
            )  # fmt: skip
        else:
            found = rules.scale(low, high, vertical, below, ends)
        lo, hi, u = found
        if unit is not None:
            u = unit
            lo = fixed_min if fixed_min is not None else math.floor(lo / u + 1e-9) * u
            hi = fixed_max if fixed_max is not None else math.ceil(hi / u - 1e-9) * u
        if fixed_min is not None:
            lo = fixed_min
        if fixed_max is not None:
            hi = fixed_max
        if hi <= lo:
            hi = lo + u
        return lo, hi, u

    # Parts -----------------------------------------------------------------------------------

    def title(self, box: rules.Box, text: str, font: Font, measured: rules.Font) -> None:
        o = AREA_INSET
        left, top, width, height = box
        self.say(text, o + left + width / 2, self.baseline(measured, o + top + height / 2), font,
                 measured, "middle", kern=True)  # fmt: skip

    def grid_and_axes(
        self, plot: rules.Box, value_scale: tuple[float, float, float],
        x_scale: tuple[float, float, float] | None, value_axis: xlio.ChartAxis | None,
        category_axis: xlio.ChartAxis | None, value_text: list[str], x_text: list[str],
        found: rules.Layout, drawn: dict[str, Font], fonts: dict[str, rules.Font],
    ) -> None:  # fmt: skip
        left, top, width, height = plot
        kind = self.kind
        grid = LineDraw(0.75, self.scheme("tx1", _GRID), (), "round", "round")
        lo, hi, unit = value_scale
        count = max(1, round((hi - lo) / unit))
        horizontal = kind == "bar"
        value_at = [k / count for k in range(count + 1)]
        share = (min(max(0.0, lo), hi) - lo) / (hi - lo)  # the value axis's zero
        x_major, x_minor = self.category_lines(category_axis, x_scale)
        for axis, minor, major, along in (
            (category_axis, x_minor, x_major, horizontal),
            (value_axis, self.value_minor(value_axis, unit, hi - lo), value_at, not horizontal),
        ):
            if axis is None:
                continue
            for lines, shares in ((axis.minor_gridlines, minor), (axis.major_gridlines, major)):
                if lines is None:
                    continue
                look = self.line(lines.line, grid)
                for at in shares:
                    if along:  # level lines, from the plot's bottom up
                        y = top + height - at * height
                        self.part(_segment(left, y, left + width, y), None, look)
                    else:
                        x = left + at * width
                        self.part(_segment(x, top, x, top + height), None, look)
            crossing = share if axis is category_axis and kind != "scatter" else 0.0
            self.tick_marks(plot, axis, major, along, crossing)
        # the category axis's line, at the value axis's zero (or its low end)
        if category_axis is not None and not category_axis.delete:
            axis_line = LineDraw(
                0.75, self.scheme("tx1", (("lumMod", "50000"), ("lumOff", "50000")))
            )
            look = self.line(category_axis.format.line if category_axis.format else None,
                             grid if self.styled else axis_line)  # fmt: skip
            if kind == "bar":
                x = left + share * width
                self.part(_segment(x, top, x, top + height), None, look)
            elif kind != "scatter":
                y = top + height - share * height
                self.part(_segment(left, y, left + width, y), None, look)
        if value_axis is not None and not value_axis.delete and value_axis.format is not None:
            look = self.line(value_axis.format.line, None)
            if look is not None:
                if kind != "bar":
                    self.part(_segment(left, top, left, top + height), None, look)
                else:
                    self.part(_segment(left, top + height, left + width, top + height), None, look)
        # value labels
        if value_axis is not None and not value_axis.delete and value_text:
            font, measured = drawn["value"], fonts["value"]
            gap = (rules._band(measured, self.platform)) / 2
            for k, text in enumerate(value_text):
                share = k / count
                if horizontal:
                    x = left + share * width
                    self.say(text, x, self.under(measured, top + height), font, measured, "middle")
                else:
                    y = self.baseline(measured, top + height - share * height)
                    self.say(text, left - gap, y, font, measured, "end")
        if category_axis is None or category_axis.delete:
            return
        font, measured = drawn["category"], fonts["category"]
        if kind == "scatter" and x_scale is not None:
            xlo, xhi, xunit = x_scale
            n = max(1, round((xhi - xlo) / xunit))
            for k, text in enumerate(x_text):
                x = left + k / n * width
                self.say(text, x, self.under(measured, top + height), font, measured, "middle")
            return
        cats = self.chart.categories
        m = max(1, len(cats))
        shown = list(enumerate(cats))
        if self.dates is not None:
            m = self.dates.slots
            shown = [(self.dates.index(s), self.date_text(s)) for s in self.ticks]
        labels = found.labels
        spacing = labels.spacing if labels is not None else 1
        h_cat = rules.height(measured, self.platform)
        ascent = rules.metrics(measured, self.platform)[0]
        for j, text in shown:
            if self.dates is None and j % spacing:
                continue
            if kind == "bar":
                y = top + height - (j + 0.5) * height / m
                gap = rules._band(fonts["category"], self.platform) / 2
                self.say(text, left - gap, self.baseline(measured, y), font, measured, "end")
                continue
            slots = m - 1 if self.chart_mid() else m
            x = left + (j if self.chart_mid() else j + 0.5) * width / max(slots, 1)
            if labels is not None and labels.angle:
                angle = labels.angle
                if angle == 45:
                    self.say(
                        text, x + 3, top + height + 4 + ascent * 0.7, font, measured, "end", 45.0
                    )
                else:
                    self.say(
                        text,
                        x + (ascent - h_cat / 2) / 2,
                        top + height + 4,
                        font,
                        measured,
                        "end",
                        90.0,
                    )
                continue
            texts = [text]
            if labels is not None and labels.lines > 1:
                texts = rules.wrap(text, measured, labels.room, self.platform)
            for n, piece in enumerate(texts):
                base = self.under(measured, top + height) + n * h_cat
                self.say(piece, x, base, font, measured, "middle")

    def category_lines(
        self,
        axis: xlio.ChartAxis | None,
        x_scale: tuple[float, float, float] | None,
    ) -> tuple[list[float], list[float]]:
        """Where a category axis's major and minor lines cross it, as shares of its length.

        Major: at every ``tickMarkSkip``-th slot's start, whatever labels are skipped, or at the
        categories themselves where they stand at the plot's edges; on a date axis at each major
        unit. Minor: halfway between, none where that is a slot's edge (an even ``tickMarkSkip``);
        on a date axis at each minor unit, its base unit where the file states none. The axis's
        end has a line only where a step falls on it. A scatter chart's X axis is a value axis.
        """
        if axis is None:
            return [], []
        if x_scale is not None:
            lo, hi, unit = x_scale
            n = max(1, round((hi - lo) / unit))
            return [k / n for k in range(n + 1)], self.value_minor(axis, unit, hi - lo)
        mid = self.chart_mid()
        slots = self.slots(max(1, len(self.chart.categories)))
        ends = max(slots - 1, 1) if mid else slots
        left_out = f"more than {MAX_LINES} gridlines of an axis not drawn"
        if self.dates is None:
            skip = max(1, axis.tick_mark_skip or 1)
            if slots / skip > MAX_LINES:
                self.out.codes.setdefault("chart.look", left_out)
                return [], []
            major = [k / ends for k in range(0, ends + 1, skip)]
            halves = [(2 * k + skip) / 2 / ends for k in range(0, ends, skip)]
            return major, [x for x in halves if x < 1] if skip % 2 else []
        found = self.chart._dates
        assert found is not None
        assert self.date_step is not None
        small: list[float] = []
        step, scale = axis.minor_unit or 1, found.minor or self.dates.base
        if axis.minor_gridlines is not None and step >= 1:
            if self.dates.count(scale) / step <= MAX_LINES:
                small = [k / ends for k in self.dates.lines(int(step), scale, not mid)]
            else:
                self.out.codes.setdefault("chart.look", left_out)
        return [k / ends for k in self.dates.lines(*self.date_step, not mid)], small

    def value_minor(self, axis: xlio.ChartAxis | None, unit: float, span: float) -> list[float]:
        """Where a value axis's minor lines cross it: its minor unit's, else fifths of a unit."""
        if axis is None or axis.minor_gridlines is None or span <= 0:
            return []
        step = axis.minor_unit if axis.minor_unit and axis.minor_unit > 0 else unit / 5
        if not span / step <= MAX_LINES:
            self.out.codes.setdefault(
                "chart.look", f"more than {MAX_LINES} gridlines of an axis not drawn"
            )
            return []
        return [k * step / span for k in range(math.floor(span / step + 1e-6) + 1)]

    def tick_marks(
        self, plot: rules.Box, axis: xlio.ChartAxis, at: list[float], along: bool, crossing: float
    ) -> None:
        """An axis's major tick marks, where the file has them, at its major lines' places.

        ``along``: the axis stands, else it lies. ``crossing``: where it crosses the other axis, as
        a share of that one's length.
        """
        mark = axis.major_tick_mark
        if mark not in ("out", "in", "cross") or axis.delete:
            return
        left, top, width, height = plot
        look = self.line(axis.format.line if axis.format else None,
                         LineDraw(0.75, self.scheme("tx1", _GRID)))  # fmt: skip
        rise, fall = TICK if mark != "out" else 0.0, TICK if mark != "in" else 0.0
        for share in at:
            if along:
                y = top + height - share * height
                x = left + crossing * width
                self.part(_segment(x - fall, y, x + rise, y), None, look)
            else:
                x, y = left + share * width, top + height - crossing * height
                self.part(_segment(x, y - rise, x, y + fall), None, look)

    def under(self, measured: rules.Font, bottom: float) -> float:
        """The baseline of a line of axis labels under a plot whose bottom is ``bottom``.

        ``5/3 A`` under it, its descent ending at the category band's edge (``D + 5/3 A``):
        Excel for Windows' windows of six faces at 8 to 14 points, a median of 0.19 points off,
        all within 0.82 (``tests/captures/windows/chart_ink.tsv``).
        """
        return bottom + 5 / 3 * rules.metrics(measured, self.platform)[0]

    def chart_mid(self) -> bool:
        """Categories at the plot's edges: the value axis crosses at them (``midCat``)."""
        value, _ = self.axes()
        return (
            self.kind in ("line", "area") and value is not None and value.cross_between == "midCat"
        )

    def series(
        self, plot: rules.Box, value_scale: tuple[float, float, float],
        x_scale: tuple[float, float, float] | None, drawn: dict[str, Font],
        fonts: dict[str, rules.Font],
    ) -> None:  # fmt: skip
        left, top, width, height = plot
        lo, hi, _ = value_scale
        kind, group = self.kind, self.group
        grouping = group.grouping
        stacked = grouping in ("stacked", "percentStacked")
        series = list(self.chart.series)
        n = len(series)
        m = max((len(s.values) for s in series), default=0)
        m = max(m, len(self.chart.categories)) if kind != "scatter" else m
        slots = self.slots(m)

        def share(v: float) -> float:
            return (min(max(v, lo), hi) - lo) / (hi - lo)

        sources = sorted(group.series, key=lambda s: (s.order is None, s.order))
        mixed = False
        labels_all: list[tuple[str, float, float, str]] = []
        for s, data in enumerate(series):
            own = sources[s] if s < len(sources) else None
            paint = self.series_paint(own.idx if own is not None and own.idx is not None else s)
            label_settings = (own.data_labels if own is not None and own.data_labels is not None
                              else group.data_labels)  # fmt: skip
            show = bool(label_settings and label_settings.show_val and not label_settings.delete)
            if kind in ("column", "bar"):
                fill = self.fill(own.fill if own else None, paint)
                line = self.line(own.line if own else None, None)
                gap = group.gap_width if group.gap_width is not None else 150
                overlap = group.overlap if group.overlap is not None else 0
                long_side, short_side = (width, height) if kind == "column" else (height, width)
                slot = long_side / max(slots, 1)
                if stacked:
                    bw = slot / (1 + gap / 100)
                    at_base = (slot - bw) / 2
                else:
                    bw = slot / (n - (n - 1) * overlap / 100 + gap / 100)
                    at_base = bw * gap / 200 + s * bw * (1 - overlap / 100)
                for j, x in enumerate(data.values):
                    if x is None:
                        continue
                    if stacked:
                        column = _column(series, j)
                        total = sum(map(abs, column)) if grouping == "percentStacked" else 1.0
                        total = total or 1.0
                        a0 = sum(q for q in column[:s] if q * x > 0) / total
                        a1 = a0 + x / total
                        if any(q < 0 for q in column) and any(q > 0 for q in column):
                            mixed = True
                    else:
                        a0, a1 = min(max(0.0, lo), hi), x
                    u0, u1 = share(a0) * short_side, share(a1) * short_side
                    at = self.slot(j) * slot + at_base
                    if kind == "column":
                        box = (left + at, top + height - max(u0, u1), bw, abs(u1 - u0))
                    else:
                        box = (left + min(u0, u1), top + height - at - bw, abs(u1 - u0), bw)
                    point_paint = self.point_paint(own, j, fill, s)
                    self.part(_rect(*box), point_paint, line)
                    self.mark(f"s{s + 1}.p{self.rank(j) + 1}", box)
                    if show and label_settings is not None:
                        self.bar_label(
                            x,
                            data,
                            label_settings,
                            box,
                            u0,
                            u1,
                            kind,
                            stacked,
                            drawn,
                            fonts,
                            f"s{s + 1}.p{self.rank(j) + 1}.label",
                        )
                continue
            if kind == "area":
                self.area_series(own, s, paint, series, plot, share, (lo, hi))
                continue
            # lines and points
            points: list[tuple[float, float] | None] = []
            for j, x in enumerate(data.values):
                if x is None:
                    points.append(None)
                    continue
                if stacked and kind in ("line", "area"):
                    column = _column(series, j)
                    total = (sum(map(abs, column)) if grouping == "percentStacked" else 1.0) or 1.0
                    yv = sum(column[: s + 1]) / total
                else:
                    yv = x
                if kind == "scatter":
                    xs = data.x_values or _ordinals(data.values)
                    xv = xs[j] if j < len(xs) else None
                    if xv is None or x_scale is None:
                        points.append(None)
                        continue
                    px = left + (xv - x_scale[0]) / (x_scale[1] - x_scale[0]) * width
                else:
                    px = self.at_category(plot, j, m)
                points.append((px, top + height - share(yv) * height))
                self.mark(f"s{s + 1}.p{self.rank(j) + 1}", (px, points[-1][1], 0.0, 0.0))  # type: ignore[index]
            self.line_series(own, s, paint, self.in_order(points))
            if show and label_settings is not None:
                for j, (p, x) in enumerate(zip(points, data.values, strict=True)):
                    if p is None or x is None:
                        continue
                    shown = self.label_format(label_settings, data)
                    text = self.data_label(x, shown)
                    position = label_settings.position or "r"
                    font, measured = drawn["label"], fonts["label"]
                    w = rules.width(text, measured, self.platform) + 6
                    h = rules.pitch(measured, self.platform) + 3
                    left_edge = p[0] - w / 2 if position == "ctr" else p[0] + 5.5
                    self.mark(
                        f"s{s + 1}.p{self.rank(j) + 1}.label", (left_edge, p[1] - h / 2, w, h)
                    )
                    if position == "ctr":
                        self.say(
                            text, p[0], self.baseline(measured, p[1]), font, measured, "middle"
                        )
                    elif position in ("r", None):
                        self.say(
                            text, p[0] + 5.5 + 3, self.baseline(measured, p[1]), font, measured
                        )
                    else:
                        self.out.codes.setdefault(
                            "chart.labels", f"data labels at position {position}"
                        )
                        self.say(
                            text, p[0] + 5.5 + 3, self.baseline(measured, p[1]), font, measured
                        )
        if kind == "stock":
            self.stock_parts(plot, series, share, m)
        if (mixed and any((s.data_labels and s.data_labels.show_val) for s in sources)) or (
            mixed and group.data_labels is not None and group.data_labels.show_val
        ):
            self.out.codes.setdefault("chart.labels", "data labels on stacks of both signs")
        del labels_all

    def point_paint(
        self, own: xlio.ChartSeries | None, j: int, fill: Paint | None, s: int
    ) -> Paint | None:
        """A point's own fill (``dPt``), or a varied color, else the series'."""
        if own is not None:
            for point in own.points:
                if point.idx == j and point.format is not None:
                    return self.fill(point.format.fill, fill)
        if self.group.vary_colors and len(self.chart.series) == 1:
            return self.series_paint(j)
        return fill

    def label_format(self, settings: xlio.ChartDataLabels, data: Any) -> str | None:
        if settings.num_fmt and not settings.source_linked:
            return settings.num_fmt
        if self.group.grouping == "percentStacked":
            return None
        return (
            data.number_format if data.number_format and data.number_format != "General" else None
        )

    def bar_label(
        self, value: float, data: Any, settings: xlio.ChartDataLabels, box: rules.Box, u0: float,
        u1: float, kind: str, stacked: bool, drawn: dict[str, Font], fonts: dict[str, rules.Font],
        key: str = "",
    ) -> None:  # fmt: skip
        font, measured = drawn["label"], fonts["label"]
        shown = self.label_format(settings, data)
        text = self.data_label(value, shown)
        h = rules.pitch(measured, self.platform) + 3
        w = rules.width(text, measured, self.platform) + 6
        position = settings.position or ("ctr" if stacked else "outEnd")
        size = h if kind == "column" else w
        sign = 1 if u1 >= u0 else -1
        short = position in ("inEnd", "inBase") and abs(u1 - u0) < size + 6
        effect = "inBase" if short else position
        c = {"ctr": (u0 + u1) / 2, "inEnd": u1 - sign * (3 + size / 2),
             "inBase": u0 + sign * (3 + size / 2),
             "outEnd": u1 + sign * (3 + size / 2)}.get(effect)  # fmt: skip
        if c is None:
            self.out.codes.setdefault("chart.labels", f"data labels at position {position}")
            c = (u0 + u1) / 2
        left, top, width, height = box
        if kind == "column":
            plot_bottom = top + height + (min(u0, u1))
            x, y = left + width / 2, plot_bottom - c
        else:
            plot_left = left - min(u0, u1)
            x, y = plot_left + c, top + height / 2
        self.mark(key, (x - w / 2, y - h / 2, w, h))
        self.say(text, x, self.baseline(measured, y), font, measured, "middle")

    def mark(self, key: str, box: rules.Box) -> None:
        """Record a point's or a data label's box in the chart area's points (Excel's report)."""
        if key:
            left, top, width, height = box
            points = self.out.layout.setdefault("points", {})
            assert isinstance(points, dict)
            points[key] = (left - AREA_INSET, top - AREA_INSET, width, height)

    def line_series(
        self,
        own: xlio.ChartSeries | None,
        s: int,
        paint: Paint,
        points: list[tuple[float, float] | None],
        closed: bool = False,
    ) -> None:
        kind = self.kind
        default_line: LineDraw | None = LineDraw(2.25, paint, (), "round", "round")
        scatter_style = self.group.scatter_style
        if (
            kind == "scatter"
            and scatter_style in ("marker",)
            and own is not None
            and own.line is None
        ):
            default_line = None
        line = self.line(own.line if own else None, default_line)
        smooth = bool(own.smooth) if own is not None else False
        if line is not None:
            runs: list[list[tuple[float, float]]] = [[]]
            for p in points:
                if p is None:
                    if self.source.disp_blanks_as in ("span",):
                        continue
                    runs.append([])
                else:
                    runs[-1].append(p)
            if closed and len(runs) == 1 and len(runs[0]) >= 3:
                runs[0].append(runs[0][0])  # a radar's series returns to its first point
            for run in runs:
                if len(run) >= 2:
                    self.part(_polyline(run, smooth), None, line)
        marker = own.marker if own is not None else None
        symbol = marker.symbol if marker is not None else "auto"
        if (
            self.kind in ("line", "stock", "radar")
            and self.group.marker is False
            and marker is None
        ):
            symbol = "none"
        if symbol == "none":
            return
        size = float(marker.size) if marker is not None else 7.0
        if symbol == "auto":
            symbol = _MARKERS[
                (own.idx if own is not None and own.idx is not None else s) % len(_MARKERS)
            ]
            self.out.codes.setdefault(
                "chart.look", "Excel's own markers drawn by the series' index"
            )
        fill = self.fill(marker.fill if marker is not None else None, paint)
        edge = self.line(marker.line if marker is not None else None, LineDraw(0.75, paint))
        for p in points:
            if p is not None:
                self.part(
                    _marker(symbol, p[0], p[1], size),
                    fill if symbol not in ("x", "plus", "star", "dash") else None,
                    edge,
                )

    def pie(self, plot: rules.Box) -> None:
        left, top, width, height = plot
        cx, cy, r = left + width / 2, top + height / 2, width / 2
        series = self.chart.series[0] if self.chart.series else None
        if series is None:
            return
        values = [abs(v) if v is not None else 0.0 for v in series.values]
        total = sum(values)
        if total <= 0:
            return
        own = self.group.series[0] if self.group.series else None
        start = math.radians(self.group.first_slice_ang or 0)
        line = self.line(own.line if own else None, LineDraw(1.5, self.scheme("lt1")))
        angle = start
        for j, v in enumerate(values):
            if v <= 0:
                continue
            sweep = v / total * 2 * math.pi
            fill: Paint | None = (self.series_paint(j) if self.group.vary_colors is not False
                                  else self.series_paint(0))  # fmt: skip
            if own is not None:
                if own.fill is not None and not self.group.vary_colors:
                    fill = self.fill(own.fill, fill)
                fill = self.point_paint(own, j, fill, 0)
            self.part(_slice(cx, cy, r, angle, sweep), fill, line)
            angle += sweep

    def at_category(self, plot: rules.Box, j: int, m: int) -> float:
        """The x of category ``j`` of ``m``: at the slots' middles, or at their edges (midCat)."""
        left, _, width, _ = plot
        j, m = self.slot(j), self.slots(m)
        if self.chart_mid():
            return left + j * width / max(m - 1, 1)
        return left + (j + 0.5) * width / max(m, 1)

    def in_order(self, points: list[Any]) -> list[Any]:
        """A series' points in the order they are joined: by date on a date axis."""
        if self.dates is None:
            return points
        return [points[j] for j in sorted(range(len(points)), key=self.slot)]

    def area_series(
        self, own: xlio.ChartSeries | None, s: int, paint: Paint, series: list[Any],
        plot: rules.Box, share: Any, ends: tuple[float, float],
    ) -> None:  # fmt: skip
        """An area series: from its values (or its stack's tops) down to the axis or the stack.

        Each point's box runs from its top to the base under it, as Excel reports it.
        """
        _, top, _, height = plot
        grouping = self.group.grouping
        stacked = grouping in ("stacked", "percentStacked")
        m = max((len(q.values) for q in series), default=0)
        m = max(m, len(self.chart.categories))
        lo, hi = ends
        tops, bases = [], []
        for j in range(m):
            column = _column(series, j)
            total = (sum(map(abs, column)) if grouping == "percentStacked" else 1.0) or 1.0
            value = column[s] if s < len(column) else 0.0
            base = sum(column[:s]) / total if stacked else min(max(0.0, lo), hi)
            high = base + value / total if stacked else value
            x = self.at_category(plot, j, m)
            y1, y0 = top + height - share(high) * height, top + height - share(base) * height
            tops.append((x, y1))
            bases.append((x, y0))
            self.mark(f"s{s + 1}.p{self.rank(j) + 1}", (x, min(y0, y1), 0.0, abs(y0 - y1)))
        if not tops:
            return
        tops, bases = self.in_order(tops), self.in_order(bases)
        path: list[PathCommand] = [("move", tops[0])]
        path += [("line", p) for p in tops[1:]]
        path += [("line", p) for p in reversed(bases)]
        path.append(("close", ()))
        fill = self.fill(own.fill if own else None, paint)
        self.part(tuple(path), fill, self.line(own.line if own else None, None))

    def stock_parts(self, plot: rules.Box, series: list[Any], share: Any, m: int) -> None:
        """A stock chart's high-low lines and up-down bars.

        High-low lines run from each category's highest value to its lowest, up-down bars from
        its first series to its last, as wide as columns of the bars' gap. Drawn from the
        points: their look is the file's, else Excel's as it writes it for a new stock chart;
        where the up-down bars sit is not in Excel's object model (reported).
        """
        _, top, width, height = plot
        group = self.group
        for j in range(m):
            column = [v for q in series if j < len(q.values) and (v := q.values[j]) is not None]
            if len(column) < 2:
                continue
            x = self.at_category(plot, j, m)
            if group.hi_low_lines is not None:
                look = self.line(group.hi_low_lines.line,
                                 LineDraw(0.75, self.scheme("tx1", _LABEL_TEXT)))  # fmt: skip
                y_high = top + height - share(max(column)) * height
                y_low = top + height - share(min(column)) * height
                self.part(_segment(x, y_high, x, y_low), None, look)
            bars = group.up_down_bars
            first, last = series[0].values, series[-1].values
            if bars is None or j >= len(first) or j >= len(last):
                continue
            a, b = first[j], last[j]
            if a is None or b is None or a == b:
                continue
            self.out.codes.setdefault("chart.look", "up-down bars placed approximately")
            gap = bars.gap_width if bars.gap_width is not None else 150
            bw = width / max(self.slots(m), 1) / (1 + gap / 100)
            up = b > a
            bar = bars.up if up else bars.down
            fill = self.fill(bar.fill if bar else None,
                             self.scheme("bg1") if up else self.scheme("tx1", _TEXT))  # fmt: skip
            edge = self.line(bar.line if bar else None,
                             LineDraw(0.75, self.scheme("tx1", _TEXT)))  # fmt: skip
            y0 = top + height - share(max(a, b)) * height
            y1 = top + height - share(min(a, b)) * height
            self.part(_rect(x - bw / 2, y0, bw, y1 - y0), fill, edge)

    def radar_scale(
        self, spec: rules.Spec, values: list[float], axis: xlio.ChartAxis | None
    ) -> tuple[float, float, float]:
        """A radar chart's scale, in at most ``_chart_layout.radar_count`` units.

        It runs from zero (or the lowest value below it) to the highest, with no headroom.
        """
        found = rules.layout(spec, [], [], self.platform).plot
        radius = found[2] / 2 if found is not None else 0.0
        count = rules.radar_count(radius, spec.fonts["value"], self.platform)
        low, high = (min(values), max(values)) if values else (0.0, 0.0)
        if low > 0 and low > high * 5 / 6:
            self.out.codes.setdefault("chart.scale", "a radar chart's scale over narrow data")
        ends = (min(0.0, low), max(0.0, high))
        return self.scale_of(axis, low, high, count, 0.0, False, 0.0, ends, spec.fonts["value"])

    def radar(
        self, plot: rules.Box, value_scale: tuple[float, float, float],
        value_axis: xlio.ChartAxis | None, category_axis: xlio.ChartAxis | None,
        value_text: list[str], drawn: dict[str, Font], fonts: dict[str, rules.Font],
    ) -> None:  # fmt: skip
        """A radar chart: its web, its labels and its series.

        A ring a unit and a spoke a category, the first at the top, clockwise; the value labels
        up the first spoke, the category labels round the web; each series' points at their
        share of the radius (or the area they enclose, filled).
        """
        left, top, side, _ = plot
        cx, cy, radius = left + side / 2, top + side / 2, side / 2
        lo, hi, unit = value_scale
        count = max(1, round((hi - lo) / unit))
        cats = self.chart.categories
        m = max(1, len(cats), max((len(q.values) for q in self.chart.series), default=0))

        def at(r: float, j: int) -> tuple[float, float]:
            a = 2 * math.pi * j / m
            return cx + r * math.sin(a), cy - r * math.cos(a)

        grid = LineDraw(0.75, self.scheme("tx1", _GRID), (), "round", "round")
        if value_axis is not None and value_axis.major_gridlines is not None:
            look = self.line(value_axis.major_gridlines.line, grid)
            for k in range(1, count + 1):
                ring = [at(radius * k / count, j) for j in range(m)]
                self.part(_polyline([*ring, ring[0]], False), None, look)
        if category_axis is not None and category_axis.major_gridlines is not None:
            look = self.line(category_axis.major_gridlines.line, grid)  # spokes: its gridlines
            for j in range(m):
                self.part(_segment(cx, cy, *at(radius, j)), None, look)
        if value_axis is not None and not value_axis.delete and value_text:
            self.out.codes.setdefault("chart.labels", "a radar chart's labels placed approximately")
            font, measured = drawn["value"], fonts["value"]
            # right-aligned two digit widths left of the first spoke (fitted: Excel for Windows'
            # windows of 15 radar charts, suite charts)
            end = cx - 2 * rules.width("0", measured, self.platform)
            for k, text in enumerate(value_text):
                y = self.baseline(measured, cy - radius * k / count)
                self.say(text, end, y, font, measured, "end")
        if category_axis is not None and not category_axis.delete and cats:
            self.out.codes.setdefault("chart.labels", "a radar chart's labels placed approximately")
            font, measured = drawn["category"], fonts["category"]
            ascent, descent, _ = rules.metrics(measured, self.platform)
            # at a point 4 points out along the spoke: from it on the right, to it on the left,
            # centered on it vertically; straight up or down centered on it across, its box's
            # edge at it (fitted: Excel for Windows' windows of 15 radar charts, suite charts)
            for j, text in enumerate(cats):
                x, y = at(radius + 4, j)
                sine, cosine = math.sin(2 * math.pi * j / m), math.cos(2 * math.pi * j / m)
                upright = abs(sine) < 1e-6
                anchor = "middle" if upright else "start" if sine > 0 else "end"
                if upright:
                    base = y - descent if cosine > 0 else y + ascent
                else:
                    base = self.baseline(measured, y)
                self.say(text, x, base, font, measured, anchor)
        filled = self.group.radar_style == "filled"
        sources = sorted(self.group.series, key=lambda q: (q.order is None, q.order))
        for s, data in enumerate(self.chart.series):
            own = sources[s] if s < len(sources) else None
            paint = self.series_paint(own.idx if own is not None and own.idx is not None else s)
            points: list[tuple[float, float] | None] = []
            for j, v in enumerate(data.values):
                if v is None:
                    points.append(None)
                    continue
                r = radius * (min(max(v, lo), hi) - lo) / (hi - lo)
                point = at(r, j)
                points.append(point)
                self.mark(f"s{s + 1}.p{self.rank(j) + 1}", (*point, 0.0, 0.0))
            if filled:
                shown = [p for p in points if p is not None]
                if len(shown) >= 3:
                    path = (*_polyline(shown, False), ("close", ()))
                    self.part(path, self.fill(own.fill if own else None, paint),
                              self.line(own.line if own else None, None))  # fmt: skip
                continue
            self.line_series(own, s, paint, points, closed=True)

    def doughnut(self, plot: rules.Box) -> None:
        """A doughnut: rings from the hole out, the first series innermost.

        The hole is ``holeSize`` of the radius; each slice runs clockwise from ``firstSliceAng``
        as a pie's; a point's box is that of its slice's four corners, as Excel reports it.
        """
        left, top, width, height = plot
        cx, cy, outer = left + width / 2, top + height / 2, width / 2
        series = list(self.chart.series)
        if not series:
            return
        hole = self.group.hole_size if self.group.hole_size is not None else 10  # the schema's
        inner = outer * hole / 100
        ring = (outer - inner) / len(series)
        sources = sorted(self.group.series, key=lambda q: (q.order is None, q.order))
        for s, data in enumerate(series):
            own = sources[s] if s < len(sources) else None
            values = [abs(v) if v is not None else 0.0 for v in data.values]
            total = sum(values)
            if total <= 0:
                continue
            r0, r1 = inner + s * ring, inner + (s + 1) * ring
            line = self.line(own.line if own else None, LineDraw(0.75, self.scheme("lt1")))
            angle = math.radians(self.group.first_slice_ang or 0)
            for j, v in enumerate(values):
                if v <= 0:
                    continue
                sweep = v / total * 2 * math.pi
                fill: Paint | None = (self.series_paint(j) if self.group.vary_colors is not False
                                      else self.series_paint(s))  # fmt: skip
                if own is not None:
                    fill = self.point_paint(own, j, fill, s)
                self.part(_sector(cx, cy, r0, r1, angle, sweep), fill, line)
                corners = [(cx + r * math.sin(a), cy - r * math.cos(a))
                           for r in (r0, r1) for a in (angle, angle + sweep)]  # fmt: skip
                xs, ys = [c[0] for c in corners], [c[1] for c in corners]
                self.mark(f"s{s + 1}.p{self.rank(j) + 1}", (min(xs), min(ys), max(xs) - min(xs),
                                                 max(ys) - min(ys)))  # fmt: skip
                angle += sweep

    def legend(
        self, box: rules.Box, names: list[str], keys: list[int], font: Font, measured: rules.Font
    ) -> None:
        o = AREA_INSET
        left, top, _width, _height = box
        left, top = left + o, top + o
        h = rules.height(measured, self.platform)
        row = 0.99 * h + 6
        line_key = self.line_key()
        key = 24.0 if line_key else 0.9 * h
        entries = [rules.width(n, measured, self.platform) + key for n in names]
        side = self.source.legend_pos in ("r", "l")
        # Excel's entries (suite charts): H high, 3 points under their row's top; at a side 1.5 in
        # from the legend's left, at the bottom or top spaced by equal gaps before, between and
        # after them, each spaced by its own width but every entry as wide as the widest (fonts_22:
        # Georgia's figures differ in width, Excel's entries' widths are all the widest's)
        spacing = (box[2] - sum(entries)) / (len(entries) + 1)
        widest = max(entries, default=0.0)
        x = left + spacing
        for k, (name, index) in enumerate(zip(names, keys, strict=True)):
            if side:
                ex, y = left + 1.5, top + row * k + 3 + h / 2
            else:
                ex, y = x, top + 3 + h / 2
                x += entries[k] + spacing
            box_entry = (ex - o, y - h / 2 - o, widest + (3 if side else 0), h)
            found_entries = self.out.layout.setdefault("entries", [])
            assert isinstance(found_entries, list)
            found_entries.append(box_entry)
            paint = self.series_paint(index)
            own = self.series_source(index)
            if self.kind in rules.ROUND or (self.group.vary_colors and len(self.chart.series) == 1):
                own_series = self.group.series[0] if self.group.series else None
                paint = self.point_paint(own_series, index, paint, 0) or paint
            if own is not None and own.fill is not None and self.kind in ("column", "bar", "area"):
                paint = self.fill(own.fill, paint) or paint
            if line_key:
                line = self.line(
                    own.line if own else None, LineDraw(2.25, paint, (), "round", "round")
                )
                if line is not None:
                    self.part(_segment(ex + 3, y, ex + 19, y), None, line)
                marker = own.marker if own is not None else None
                if marker is not None and marker.symbol not in ("none", "auto"):
                    fill = self.fill(marker.fill, paint)
                    edge = self.line(marker.line, LineDraw(0.75, paint))
                    self.part(_marker(marker.symbol, ex + 11, y, float(marker.size)), fill, edge)
            elif self.kind == "scatter":  # markers alone: the series' marker in the key's box
                marker = own.marker if own is not None else None
                symbol = marker.symbol if marker is not None else "circle"
                if symbol not in ("none", "auto"):
                    fill = self.fill(marker.fill if marker is not None else None, paint)
                    edge = self.line(marker.line if marker is not None else None,
                                     LineDraw(0.75, paint))  # fmt: skip
                    size = float(marker.size) if marker is not None else 5.0
                    self.part(_marker(symbol, ex + key / 2, y, size), fill, edge)
            else:
                side_key = 5.2 * measured.size / 9
                self.part(_rect(ex + 1, y - side_key / 2, side_key, side_key), paint, None)
            self.say(name, ex + key, self.baseline(measured, y), font, measured)

    def unstated(self) -> bool:
        """Whether a series states neither its fill nor its line (its colors are the style's)."""
        return any(
            x.fill is None and not x.points
            and (x.line is None or (x.line.color is None and x.line.fill is None))
            for x in self.group.series
        )  # fmt: skip

    def line_key(self) -> bool:
        """Whether the legend's keys are lines.

        A line or scatter chart whose series draw their lines; a scatter chart of markers alone
        takes a box key, ``0.9 H`` wide, as a column chart does (suite ``charts``).
        """
        if self.kind == "radar":  # lines, but a filled radar's boxes
            return self.group.radar_style != "filled"
        if self.kind not in ("line", "scatter"):
            return False
        for own in self.group.series:
            if own.line is None:
                if self.kind == "line" or self.group.scatter_style not in ("marker",):
                    return True
            elif own.line.fill != "noFill":
                return True
        return False

    def series_source(self, index: int) -> xlio.ChartSeries | None:
        if self.kind in rules.ROUND:
            return None
        for found in self.group.series:
            if found.idx == index:
                return found
        ordered = sorted(self.group.series, key=lambda s: (s.order is None, s.order))
        return ordered[index] if index < len(ordered) else None


# Helpers ------------------------------------------------------------------------------------


def _placed(found: xlio.ChartLayout | None) -> rules.Placed | None:
    """An element's manual layout as the layout takes it; ``None`` where it has none.

    A mode the file leaves out is ``factor``, the schema's default.
    """
    if found is None or found.x is None or found.y is None:
        return None
    return rules.Placed(
        found.x, found.y, found.w, found.h,
        x_edge=found.x_mode == "edge", y_edge=found.y_mode == "edge",
        w_edge=found.w_mode == "edge", h_edge=found.h_mode == "edge",
        inner=found.target == "inner",
    )  # fmt: skip


def _has_text_properties(chart: xlio.Chart) -> bool:
    """Whether the chart states any text properties (Excel's own files do, openpyxl's not)."""
    if chart.format is not None and chart.format.text is not None:
        return True
    if (
        chart.title is not None
        and chart.title.format is not None
        and chart.title.format.text is not None
    ):
        return True
    return any(a.format is not None and a.format.text is not None for a in chart.axes)


def _title_format(title: xlio.ChartTitle | None) -> xlio.ChartFormat | None:
    """A title's text properties: its opening text run's over its paragraph's, else ``txPr``."""
    if title is None:
        return None
    rich = title.rich_text
    if rich is not None and rich.paragraphs and rich.paragraphs[0].runs:
        run = rich.paragraphs[0].runs[0]
        if run.properties is not None:
            return xlio.ChartFormat(text=_body_of(run.properties, rich))
        return xlio.ChartFormat(text=rich)
    return title.format


def _title_of(axis: xlio.ChartAxis | None) -> str | None:
    """An axis title's text (its runs, or its cell's cache), or ``None`` without a title."""
    title = axis.title if axis is not None else None
    if title is None:
        return None
    if title.rich_text is not None:
        return " ".join("".join(r.text for r in p.runs) for p in title.rich_text.paragraphs).strip()
    if title.tx is not None and isinstance(title.tx.cache, xlio.StrCache):
        return " ".join(p.text for p in title.tx.cache.points)
    return "Axis Title"


def _defaults(element: xlio.ChartFormat | None) -> xlio.TextRunProperties | None:
    body = element.text if element is not None else None
    if body is None or not body.paragraphs:
        return None
    first = body.paragraphs[0]
    if first.properties is not None and first.properties.defaults is not None:
        return first.properties.defaults
    return None


def _body_of(run: xlio.TextRunProperties, rich: xlio.TextBody) -> xlio.TextBody:
    """A text body whose first paragraph takes a run's own properties over its defaults."""
    first = rich.paragraphs[0]
    defaults = first.properties.defaults if first.properties is not None else None
    merged = run
    if defaults is not None:
        import dataclasses

        merged = dataclasses.replace(
            defaults, **{f.name: getattr(run, f.name) for f in dataclasses.fields(run)
                         if getattr(run, f.name) is not None and f.name != "source"}
        )  # fmt: skip
    import dataclasses

    props = xlio.TextParagraphProperties(defaults=merged)
    return dataclasses.replace(rich, paragraphs=(dataclasses.replace(first, properties=props),))


def _column(series: list[Any], j: int) -> list[float]:
    """The ``j``-th value of each series, a blank or a missing one 0."""
    out = []
    for q in series:
        v = q.values[j] if j < len(q.values) else None
        out.append(v if v is not None else 0.0)
    return out


def _ordinals(values: tuple[float | None, ...]) -> tuple[float | None, ...]:
    return tuple(float(k + 1) for k in range(len(values)))


def _dash(name: str | None, width: float) -> tuple[float, ...]:
    pattern = {"dash": (4, 3), "sysDash": (3, 1), "sysDot": (1, 1), "dot": (1, 3),
               "lgDash": (8, 3), "dashDot": (4, 3, 1, 3), "lgDashDot": (8, 3, 1, 3),
               "lgDashDotDot": (8, 3, 1, 3, 1, 3), "sysDashDot": (3, 1, 1, 1),
               "sysDashDotDot": (3, 1, 1, 1, 1, 1)}.get(name or "", ())  # fmt: skip
    return tuple(p * width for p in pattern)


def _rect(
    left: float, top: float, width: float, height: float, inset: float = 0.0
) -> tuple[PathCommand, ...]:
    x0, y0, x1, y1 = left + inset, top + inset, left + width - inset, top + height - inset
    return (
        ("move", (x0, y0)),
        ("line", (x1, y0)),
        ("line", (x1, y1)),
        ("line", (x0, y1)),
        ("close", ()),
    )


def _segment(x0: float, y0: float, x1: float, y1: float) -> tuple[PathCommand, ...]:
    return (("move", (x0, y0)), ("line", (x1, y1)))


def _polyline(points: list[tuple[float, float]], smooth: bool) -> tuple[PathCommand, ...]:
    path: list[PathCommand] = [("move", points[0])]
    if not smooth or len(points) < 3:
        path.extend(("line", p) for p in points[1:])
        return tuple(path)
    for k in range(len(points) - 1):  # a Catmull-Rom curve through the points, as Bézier steps
        p0 = points[k - 1] if k > 0 else points[k]
        p1, p2 = points[k], points[k + 1]
        p3 = points[k + 2] if k + 2 < len(points) else p2
        c1 = (p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6)
        c2 = (p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6)
        path.append(("cubic", (*c1, *c2, *p2)))
    return tuple(path)


def _slice(cx: float, cy: float, r: float, start: float, sweep: float) -> tuple[PathCommand, ...]:
    """A pie slice from ``start`` (radians clockwise from the top) through ``sweep``."""
    path: list[PathCommand] = []
    if sweep < 2 * math.pi - 1e-9:
        path.append(("move", (cx, cy)))
        path.append(("line", (cx + r * math.sin(start), cy - r * math.cos(start))))
    else:
        path.append(("move", (cx + r * math.sin(start), cy - r * math.cos(start))))
    steps = max(1, math.ceil(sweep / (math.pi / 2)))
    step = sweep / steps
    k = 4 / 3 * math.tan(step / 4)
    a = start
    for _ in range(steps):
        b = a + step
        x0, y0 = cx + r * math.sin(a), cy - r * math.cos(a)
        x1, y1 = cx + r * math.sin(b), cy - r * math.cos(b)
        c1 = (x0 + k * r * math.cos(a), y0 + k * r * math.sin(a))
        c2 = (x1 - k * r * math.cos(b), y1 - k * r * math.sin(b))
        path.append(("cubic", (*c1, *c2, x1, y1)))
        a = b
    path.append(("close", ()))
    return tuple(path)


def _arc(cx: float, cy: float, r: float, start: float, sweep: float) -> list[PathCommand]:
    """Cubic steps along a circle from ``start`` through ``sweep``.

    Radians clockwise from the top; a negative sweep runs back.
    """
    steps = max(1, math.ceil(abs(sweep) / (math.pi / 2)))
    step = sweep / steps
    k = 4 / 3 * math.tan(step / 4)
    out: list[PathCommand] = []
    a = start
    for _ in range(steps):
        b = a + step
        x0, y0 = cx + r * math.sin(a), cy - r * math.cos(a)
        x1, y1 = cx + r * math.sin(b), cy - r * math.cos(b)
        c1 = (x0 + k * r * math.cos(a), y0 + k * r * math.sin(a))
        c2 = (x1 - k * r * math.cos(b), y1 - k * r * math.sin(b))
        out.append(("cubic", (*c1, *c2, x1, y1)))
        a = b
    return out


def _sector(
    cx: float, cy: float, r0: float, r1: float, start: float, sweep: float
) -> tuple[PathCommand, ...]:
    """A ring's slice between radii ``r0`` and ``r1``.

    A whole ring is two circles run in opposite directions, so that its hole stays empty under
    either fill rule.
    """
    whole = sweep >= 2 * math.pi - 1e-9
    path: list[PathCommand] = [("move", (cx + r1 * math.sin(start), cy - r1 * math.cos(start)))]
    path += _arc(cx, cy, r1, start, sweep)
    end = start + sweep
    if whole:
        path.append(("close", ()))
        path.append(("move", (cx + r0 * math.sin(end), cy - r0 * math.cos(end))))
    else:
        path.append(("line", (cx + r0 * math.sin(end), cy - r0 * math.cos(end))))
    path += _arc(cx, cy, r0, end, -sweep)
    path.append(("close", ()))
    return tuple(path)


def _marker(symbol: str, x: float, y: float, size: float) -> tuple[PathCommand, ...]:
    h = size / 2
    if symbol == "circle" or symbol == "dot":
        if symbol == "dot":
            h = size / 4
        k = 0.5523 * h
        return (("move", (x + h, y)), ("cubic", (x + h, y + k, x + k, y + h, x, y + h)),
                ("cubic", (x - k, y + h, x - h, y + k, x - h, y)),
                ("cubic", (x - h, y - k, x - k, y - h, x, y - h)),
                ("cubic", (x + k, y - h, x + h, y - k, x + h, y)), ("close", ()))  # fmt: skip
    if symbol == "diamond":
        return (
            ("move", (x, y - h)),
            ("line", (x + h, y)),
            ("line", (x, y + h)),
            ("line", (x - h, y)),
            ("close", ()),
        )
    if symbol == "triangle":
        return (
            ("move", (x, y - h)),
            ("line", (x + h, y + h)),
            ("line", (x - h, y + h)),
            ("close", ()),
        )
    if symbol == "x":
        return (
            ("move", (x - h, y - h)),
            ("line", (x + h, y + h)),
            ("move", (x - h, y + h)),
            ("line", (x + h, y - h)),
        )
    if symbol == "plus":
        return (
            ("move", (x - h, y)),
            ("line", (x + h, y)),
            ("move", (x, y - h)),
            ("line", (x, y + h)),
        )
    if symbol == "star":
        return (("move", (x - h, y - h)), ("line", (x + h, y + h)),
                ("move", (x - h, y + h)), ("line", (x + h, y - h)),
                ("move", (x, y - h)), ("line", (x, y + h)))  # fmt: skip
    if symbol == "dash":
        return (("move", (x - h, y)), ("line", (x + h, y)))
    return _rect(x - h, y - h, size, size)
