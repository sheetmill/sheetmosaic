"""Excel's automatic layout of a chart: its boxes, its value scales and its category labels (§4.27).

Every rule here holds on both platforms alike (the two lay charts out identically) and comes
from Excel's own numbers for its charts, read from its scripting: the plot area's inside box, the
title's and the legend's boxes, each axis's scale and each point's box, given the chart area (the
frame less 8 points on each platform). Each element's height and gap is a multiple of its own
font size through its face's ascent ``A`` and descent ``D`` (xlformat's drawing metrics, without
the line gap; ``H = A + D``) or through its line pitch (with the line gap). Lengths in points.
"""

from __future__ import annotations

import contextlib
import math
from dataclasses import dataclass, field, replace
from functools import lru_cache
from typing import Literal

import xlformat

from sheetmosaic import _chart_dates as dates

Box = tuple[float, float, float, float]
"""Left, top, width and height."""

Kind = Literal["column", "bar", "line", "pie", "scatter", "area", "doughnut", "radar", "stock"]

LINE_LIKE = ("line", "area", "stock")
"""Kinds laid out as a line chart: categories along the bottom, a value axis at the left."""
ROUND = ("pie", "doughnut")
"""Kinds drawn in the pie's square."""

EDGE = 2.5
"""How far a label's band reaches past the plot's margin of 7 points."""
TITLE_GAP = 11.0
"""The gap under a title or beside a legend, and over the plot under a top legend."""
MARGIN = 7.0
"""The plot's margin from the chart area's edges."""
AXIS_TITLE_EDGE = 7.0
"""An axis title's distance from the chart area's edge (or the legend's room)."""
AXIS_TITLE_GAP = 6.0
"""What an axis title adds beyond its box before the axis's labels."""
AXIS_TITLE_WRAP = 0.8
"""A turned axis title longer than this share of the chart area's height is wrapped at spaces
(estimated: Excel kept one of 0.76 on one line and wrapped three of 0.83 to 0.95)."""
SKIPPED_NARROWER = 3.0
"""How much narrower Excel's plot is where it skips level or 45-degree category labels (fitted on
the suite charts' five such charts: 3.1 to 3.4 points on Windows, 2.7 to 3.4 on the Mac; not
where they turn 90 degrees)."""
DATE_BAND = 0.22
"""The share of the chart area's height past which turned date labels were seen cut (reported)."""
DATE_TURN = 0.01
"""How near, as a share, the room of date labels comes to what 45 degrees takes for the angle to be
reported (``chart_lines``' ``months_many`` turns 90 degrees 0.02 % past it)."""
DATE_CROWDED = (75, 2, 1.15)
"""On an axis of more slots than the first, labels more slots apart than the second were seen
turned 90 degrees, not 45, up to the third's share of the room 45 degrees takes (and not always:
reported)."""
DATE_ACROSS = 5.0
"""Added to the plot's right edge for the length a date axis's slot is taken from where its labels
turn 45 degrees."""
DEEP_BAND = 0.49
"""The share of the room for the plot and its category labels past which wrapped or turned
labels are reported: up to 0.489 (``dates_62`` on the Mac) Excel sets them as here; past it, it
was seen to give the plot more room and cut them (0.586, ``ellipsis_0`` on the Mac, and
``dates_more_long_0`` and ``dates_more_long_1`` on both platforms, 14 to 150 points off)."""
ROTATED_BANDS = (89.2, 118.9)
"""Bands of turned labels between which Excel was not seen to break or keep a label (not drawn
as claimed: reported)."""


@dataclass(frozen=True, slots=True)
class Font:
    """A chart element's font, as the layout measures it."""

    face: str
    size: float
    bold: bool = False
    italic: bool = False


@lru_cache(maxsize=4096)
def width(text: str, font: Font, platform: str, kern: bool = False) -> float:
    """``text``'s width as Excel's charts measure it: kerned from 12 points where ``kern`` (titles).

    A face or style xlformat has no kerning for is measured without it. Text of several lines is
    as wide as its widest line, a tab as a space (approximated). The layout of a sheet's drawings
    empties the cache when it is done, so no text of a workbook stays in memory after it.
    """
    if "\n" in text or "\r" in text or "\t" in text:
        lines = text.replace("\t", " ").replace("\r\n", "\n").replace("\r", "\n").split("\n")
        return max(width(line, font, platform, kern) for line in lines)
    measured = xlformat.Font(font.face, font.size, font.bold, font.italic)
    if kern:
        try:
            return float(xlformat.text_width(text, measured, platform=platform,
                                             layout="drawing", kerning=12))  # fmt: skip
        except LookupError:
            pass
    return float(xlformat.text_width(text, measured, platform=platform, layout="drawing"))


@lru_cache(maxsize=256)
def metrics(font: Font, platform: str) -> tuple[float, float, float]:
    """The face's ascent, descent and line pitch at the font's size (xlformat, drawing layout)."""
    found = xlformat.vertical_metrics(
        xlformat.Font(font.face, 10.0, font.bold, font.italic), platform=platform, layout="drawing"
    )
    k = font.size / 10
    ascent, descent = (found.layout_ascent or 0.0) * k, (found.layout_descent or 0.0) * k
    return ascent, descent, (found.layout_line_pitch or ascent + descent) * k


def height(font: Font, platform: str) -> float:
    """``H``: ascent plus descent at the size, the line gap left out."""
    ascent, descent, _ = metrics(font, platform)
    return ascent + descent


def pitch(font: Font, platform: str) -> float:
    """The line pitch, its line gap included."""
    return metrics(font, platform)[2]


def _band(font: Font, platform: str) -> float:
    """The category labels' band: descent plus 5/3 ascent.

    The margin's 4.5 points past the band's edge are taken from it where it is used.
    """
    ascent, descent, _ = metrics(font, platform)
    return descent + 5 / 3 * ascent


# The scale ------------------------------------------------------------------------------------


def raw_ends(low: float, high: float, below: float = 0.5) -> tuple[float, float]:
    """The scale's ends before rounding, from the data's lowest and highest values.

    Data from zero (the lowest at most 5/6 of the highest): 0 and the highest plus 5 %. Narrow data:
    the lowest less ``below`` of the range (0.5 for columns, bars and lines, 0.05 for scatter's),
    and the highest plus 5 % of the distance from there (scatter: of the range). Data crossing zero:
    5 % of the range past each end. Negative data: the mirror image.
    """
    if high <= 0 and low < 0:
        a, b = raw_ends(-high, -low, below)
        return -b, -a
    if low == high:
        return 0.0, high * 1.05
    spread = high - low
    if low < 0:
        return low - 0.05 * spread, high + 0.05 * spread
    if low <= high * 5 / 6:
        return 0.0, high * 1.05
    a = low - below * spread
    return a, high + 0.05 * (spread if below < 0.5 else high - a)


def scale(
    low: float, high: float, count: int, below: float = 0.5,
    ends: tuple[float, float] | None = None,
) -> tuple[float, float, float]:  # fmt: skip
    """Minimum, maximum and major unit of a value scale.

    The unit is the smallest 1, 2 or 5 times a power of ten for which the unrounded span is at
    most ``count`` units; the ends are then rounded outward to it.
    """
    a, b = ends or raw_ends(low, high, below)
    if b <= a:
        b = a + 1.0
    k = math.floor(math.log10((b - a) / count)) - 1
    while True:
        for m in (1, 2, 5):
            unit = m * 10.0**k
            if (b - a) / unit <= count * (1 + 1e-9):
                digits = 12 - k if k < 0 else 0
                lo = round(math.floor(a / unit + 1e-9) * unit, digits) + 0.0
                hi = round(math.ceil(b / unit - 1e-9) * unit, digits) + 0.0
                return lo, hi, unit
        k += 1


_BUILT_IN = {
    platform: {
        xlformat.builtin_format(
            i, platform=platform, regional_settings=xlformat.RegionalSettings()
        ): i
        for i in (14, 15, 16, 17, 18, 19, 20, 21, 22)
    }
    for platform in ("mac", "windows")
}
"""The built-in dates and times by the codes each platform's Excel has for them in the United
States: a chart part names a format by its code alone, and Excel shows such a code as that built-in,
in the viewer's region's form. An amount's code is not among them: an axis keeps it as stated
(``regional_charts``, ``amount_own_*``)."""


def axis_code(code: str, platform: str, settings: xlformat.RegionalSettings | None) -> str:
    """A code an axis states: a built-in date's or time's is the region's form of it.

    Captured in Germany's region (suites ``charts_de``, ``regional_charts``): an axis's own
    ``d-mmm`` shows ``01. Jan``, as number format 16 does in a cell, and ``h:mm`` ``06:00``; in
    Mexico's on Windows ``h:mm AM/PM`` shows ``06:00 a. m.``, as 18 does (19 not captured). A cell
    that states such a code itself keeps it (``regional_cells``, ``own id``), and so does the Mac
    an axis's ``m/d/yyyy``, which is Windows' code (``dates_axis_format_own_short``).
    """
    number = _BUILT_IN[platform].get(code)
    if number is None:
        return code
    return xlformat.builtin_format(number, platform=platform, regional_settings=settings)


def value_labels(
    minimum: float,
    maximum: float,
    unit: float,
    number_format: str | None = None,
    platform: str = "windows",
    chars: int = 9,
    settings: xlformat.RegionalSettings | None = None,
) -> list[str]:
    """The value axis's labels from its scale.

    They are written in General as a chart writes it (nine characters on either axis, xlformat's
    ``width=9``), or in the axis's number format.
    """
    count = math.floor((maximum - minimum) / unit + 1e-6)
    digits = 15 if unit < 1e-3 else 12
    values = [round(minimum + k * unit, digits) for k in range(count + 1)]
    return [format_label(v, number_format, platform, chars, settings) for v in values]


def format_label(
    value: float,
    number_format: str | None,
    platform: str = "windows",
    chars: int = 9,
    settings: xlformat.RegionalSettings | None = None,
) -> str:
    """One value as a chart's label writes it: General in ``chars`` characters.

    ``settings`` are the sheet's regional settings, by default the platform's en-US ones.

    Nine as the labels are drawn on every axis; eleven for the room a plot leaves a horizontal
    axis's, whether its General is its own or linked to its source (the bar charts
    ``horizontal_*`` and ``scales_bar_large`` of the suite ``charts``).
    """
    found = None
    if number_format is not None and number_format != "General":
        with contextlib.suppress(ValueError, LookupError):
            found = xlformat.format_value(
                value, number_format, platform=platform, regional_settings=settings
            )
    if found is None:
        found = xlformat.format_value(
            value, "General", width=chars, platform=platform, regional_settings=settings
        )
    return found if isinstance(found, str) else str(getattr(found, "text", found))


# The layout -----------------------------------------------------------------------------------


@dataclass(frozen=True, slots=True)
class Placed:
    """An element placed by hand (``manualLayout``), in fractions of the chart's frame.

    Attributes:
        x: Its left edge (``x_edge``), else how far it moves from its automatic place.
        y: Its top edge (``y_edge``), else how far it moves down.
        w: Its width, or its right edge (``w_edge``); ``None``: its automatic width.
        h: Its height, or its bottom edge (``h_edge``); ``None``: its automatic height.
        inner: A plot area's box is its inside box (``layoutTarget`` ``inner``), else the box
            round its axis labels too.
    """

    x: float
    y: float
    w: float | None = None
    h: float | None = None
    x_edge: bool = True
    y_edge: bool = True
    w_edge: bool = False
    h_edge: bool = False
    inner: bool = False

    def box(self, frame: tuple[float, float], size: tuple[float, float]) -> Box:
        """Its box in the chart area: the frame's fractions, less the area's 4-point inset.

        ``size`` is the automatic width and height, for what the file leaves out.
        """
        big_w, big_h = frame
        left, top = self.x * big_w - 4, self.y * big_h - 4
        w = size[0] if self.w is None else (self.w - self.x if self.w_edge else self.w) * big_w
        h = size[1] if self.h is None else (self.h - self.y if self.h_edge else self.h) * big_h
        return left, top, w, h


@dataclass(frozen=True, slots=True)
class Spec:
    """What the layout needs of a chart (in points; fonts by element).

    Attributes:
        width: The chart area's width: the frame less 8.
        height: Its height.
        kind: The chart's kind.
        title: The title's text, or ``None`` without a title.
        legend: The legend's side (``r``, ``l``, ``t``, ``b``), or ``None`` without one.
        legend_names: The legend's entries' texts.
        line_key: The legend keys are lines (line and scatter charts), else boxes.
        legend_overlay: The legend is drawn over the plot area, taking no room.
        categories: The category labels' texts (a scatter chart's: none).
        value_shown: The value axis's labels are shown.
        category_shown: The category axis's (a scatter chart's X axis's) labels are shown.
        fonts: ``title``, ``category``, ``value``, ``legend`` and ``label`` (data labels).
        mid: Categories at the plot's edges (``crossBetween`` ``midCat``).
        title_overlay: The title is drawn over the plot area, taking no room.
        side_title: The title of the axis at the plot's left (turned), or ``None``.
        under_title: The title of the axis under the plot, or ``None``.
        frame: The chart's frame (width and height): what manual layout's fractions are of.
        date_slots: A date axis's slots (its base units from the first date to the last), the
            ``categories`` then the texts of the dates it labels; 0 for a text axis.
        date_step: The slots from one of a date axis's labels to the next.
        placed_plot: The plot area placed by hand, or ``None``.
        placed_title: The title placed by hand, or ``None``.
        placed_legend: The legend placed by hand, or ``None``.
    """

    width: float
    height: float
    kind: Kind
    title: str | None
    legend: str | None
    legend_names: tuple[str, ...]
    line_key: bool
    legend_overlay: bool
    categories: tuple[str, ...]
    value_shown: bool
    category_shown: bool
    fonts: dict[str, Font] = field(hash=False)
    mid: bool = False
    title_overlay: bool = False
    side_title: str | None = None
    under_title: str | None = None
    frame: tuple[float, float] = (0.0, 0.0)
    date_slots: int = 0
    date_step: float = 1.0
    placed_plot: Placed | None = None
    placed_title: Placed | None = None
    placed_legend: Placed | None = None


@dataclass(frozen=True, slots=True)
class Labels:
    """How Excel sets the category labels under a plot.

    Attributes:
        spacing: Every ``spacing``-th label is shown.
        angle: 0 (level), 45 or 90 degrees counterclockwise.
        lines: The most lines a wrapped label takes.
        band: The height the labels add to the band under the plot, past one level line.
        reach: How far the first label reaches left of its anchor.
        room: The width a label may take before it wraps (the slots it spans).
        broken: Turned labels past a band of 118.9 points, which Excel cuts with an ellipsis:
            ``band`` and ``reach`` are their widest word's (reported).
    """

    spacing: int
    angle: int
    lines: int
    band: float
    reach: float
    room: float
    broken: bool = False


@dataclass(frozen=True, slots=True)
class Layout:
    """The boxes Excel puts a chart's parts in, in points from the chart area's corner.

    Attributes:
        title: The title's box, or ``None``.
        legend: The legend's box, or ``None``.
        plot: The plot area's inside box (inside its axis labels), or ``None`` where the layout is
            not known (category labels Excel would set in a way not measured).
        labels: How the category labels are set, for a column or line chart.
        claimed: Whether every box is within the measured rules.
    """

    title: Box | None
    legend: Box | None
    plot: Box | None
    labels: Labels | None = None
    claimed: bool = True
    side_title: Box | None = None
    under_title: Box | None = None
    side_lines: tuple[str, ...] = ()


def layout(spec: Spec, value_text: list[str], x_text: list[str], platform: str) -> Layout:
    """The boxes of a chart: its automatic layout, then what the file places by hand.

    An element placed by hand moves nothing else: a title or legend leaves the plot where it is
    with that element in its automatic place, and a plot leaves the title and legend where they
    are. A title or legend at an edge sits at its fractions of the frame (less the chart area's
    4-point inset), its size the file's or its automatic one; one moved by a factor sits that
    far from its automatic place. A plot at an edge is :func:`placed_plot`'s.
    """
    found = _automatic(spec, value_text, x_text, platform)
    title, legend = found.title, found.legend
    frame = spec.frame
    if spec.placed_title is not None and title is not None:
        title = _moved(spec.placed_title, title, frame)
    if spec.placed_legend is not None and legend is not None:
        legend = _moved(spec.placed_legend, legend, frame)
    if spec.placed_plot is None:
        return replace(found, title=title, legend=legend)
    plot, labels, claimed = placed_plot(spec, value_text, platform, x_text)
    return Layout(title, legend, plot, labels, claimed and found.claimed)


def _moved(placed: Placed, auto: Box, frame: tuple[float, float]) -> Box:
    if placed.x_edge and placed.y_edge:
        return placed.box(frame, (auto[2], auto[3]))
    x = placed.x * frame[0] - 4 if placed.x_edge else auto[0] + placed.x * frame[0]
    y = placed.y * frame[1] - 4 if placed.y_edge else auto[1] + placed.y * frame[1]
    return x, y, auto[2], auto[3]


def label_room(
    spec: Spec, value_text: list[str], platform: str, x_text: list[str] | None = None
) -> tuple[float, float, float, float]:
    """The room a plot keeps between its inside box and the box round its labels.

    Left, top, right and bottom: the side labels' widest plus their gap plus 1.5; half the top
    value label's line (but on a bar chart); on a bar chart half the last value label plus 6,
    with categories at the plot's edges half the last category label plus 6; the band under the
    plot plus 1.5.
    """
    fonts, kind = spec.fonts, spec.kind
    cats = list(spec.categories) if spec.category_shown else []
    vals = value_text if spec.value_shown else []
    side, under = ("category", "value") if kind == "bar" else ("value", "category")
    side_texts = cats if kind == "bar" else vals
    under_texts = vals if kind == "bar" else cats
    if kind == "scatter":
        under_texts = list(x_text or []) if spec.category_shown else []
    left = top = right = bottom = 0.0
    if side_texts:
        widest = max(width(t, fonts[side], platform) for t in side_texts)
        left = widest + _band(fonts[side], platform) / 2 + 1.5
    if under_texts:
        bottom = _band(fonts[under], platform) + 1.5
    if kind != "bar" and vals:
        top = height(fonts["value"], platform) / 2
    if kind == "bar" and vals:
        right = width(vals[-1], fonts["value"], platform) / 2 + 6
    if spec.mid and cats:  # categories at the plot's edges: the last label's half past it
        right = width(cats[-1], fonts["category"], platform) / 2 + 6
    if kind == "scatter" and under_texts:
        right = width(under_texts[-1], fonts["category"], platform) / 2 + 6
    return left, top, right, bottom


def placed_plot(
    spec: Spec, value_text: list[str], platform: str, x_text: list[str] | None = None
) -> tuple[Box | None, Labels | None, bool]:
    """A plot placed by hand at an edge: its inside box, its category labels, and whether claimed.

    The file's box is the inside box (``inner``) or the box round the axis labels (``outer``),
    :func:`label_room` between the two; a pie or doughnut is a square centered in it. Category
    labels other than level ones on a line, and axis titles, are not measured with it.
    """
    placed = spec.placed_plot
    assert placed is not None
    box = placed.box(spec.frame, (0.0, 0.0))
    if spec.kind in ROUND:
        side = min(box[2], box[3])
        return (box[0] + (box[2] - side) / 2, box[1] + (box[3] - side) / 2, side, side), None, True
    if placed.inner:
        inner = (_clamped(spec, value_text, box[0], platform), box[1], box[2], box[3])
    else:
        left, top, right, bottom = label_room(spec, value_text, platform, x_text)
        inner = (box[0] + left, box[1] + top, box[2] - left - right, box[3] - top - bottom)
    if inner[2] <= 0 or inner[3] <= 0:
        return None, None, False
    labels = None
    claimed = not (spec.side_title or spec.under_title)
    cats = list(spec.categories) if spec.category_shown else []
    if spec.kind in ("column", *LINE_LIKE) and cats:
        slots = len(cats) - (1 if spec.mid else 0)
        if spec.date_slots:
            labels = date_labels(spec, inner[2], platform)[0]
            if labels is not None and not placed.inner:  # the box holds its turned labels too
                inner = (inner[0], inner[1], inner[2], inner[3] - labels.band)
                if inner[3] <= 0:
                    return None, None, False
        else:
            labels = category_labels(cats, spec.fonts["category"], inner[2] / max(slots, 1),
                                     platform)  # fmt: skip
        claimed = (
            claimed
            and labels is not None
            and (labels.spacing, labels.angle, labels.lines) == (1, 0, 1)
            and (placed.inner or not spec.date_slots)
        )
    return inner, labels, claimed


def outer_box(
    spec: Spec, value_text: list[str], platform: str, x_text: list[str] | None = None
) -> Box | None:
    """A plot placed by hand at an edge: the box round its labels, which its scale is taken from."""
    placed = spec.placed_plot
    if placed is None or spec.kind in ROUND:
        return None
    box = placed.box(spec.frame, (0.0, 0.0))
    if not placed.inner:
        return box
    left, top, right, bottom = label_room(spec, value_text, platform, x_text)
    x = _clamped(spec, value_text, box[0], platform)
    return x - left, box[1] - top, box[2] + left + right, box[3] + top + bottom


def _clamped(spec: Spec, value_text: list[str], left: float, platform: str) -> float:
    """An inside box's left edge: moved right where its labels' room would pass the frame.

    Measured on a column chart (``manual_42``); a bar chart's category labels' room by hand is
    narrower than :func:`label_room` gives (``manual_32``), so it is left where the file puts it.
    """
    if spec.kind == "bar":
        return left
    return max(left, -4 + label_room(spec, value_text, platform)[0])


def _automatic(spec: Spec, value_text: list[str], x_text: list[str], platform: str) -> Layout:
    """The boxes of a chart with automatic layout.

    The chart's value labels (and a scatter chart's X axis labels) are given as its scale writes
    them.
    """
    w_area, h_area, kind = spec.width, spec.height, spec.kind
    fonts = spec.fonts

    def text_w(text: str, element: str) -> float:
        return width(
            text, fonts[element], platform, element in ("title", "side_title", "under_title")
        )

    h_value = height(fonts["value"], platform)
    title_box = None
    title_bottom = None
    if spec.title:
        w = text_w(spec.title, "title") + 6
        title_box = ((w_area - w) / 2, 2.0, w, pitch(fonts["title"], platform) + 3)
        title_bottom = 2.0 + title_box[3]
    # half the top value label over the plot; none on a radar chart, whose labels sit inside
    over = h_value / 2 if kind not in ("bar", *ROUND, "radar") and spec.value_shown else 0.0
    if title_bottom is not None and not spec.title_overlay:
        top = title_bottom + max(TITLE_GAP, 5 + over)
    else:
        top = max(MARGIN, 1 + over)
    left, right, low = MARGIN, w_area - MARGIN, h_area - MARGIN
    legend_box = None
    names = spec.legend_names
    if spec.legend and names:
        h_legend = height(fonts["legend"], platform)
        key = 24.0 if spec.line_key else 0.9 * h_legend
        entries = [text_w(n, "legend") + key for n in names]
        row = 0.99 * h_legend + 6
        if spec.legend in ("b", "t"):
            w = 1.2 * sum(entries)
            lt = h_area - 2 - row if spec.legend == "b" else (
                title_bottom + 6 if title_bottom is not None else 2.0)  # fmt: skip
            legend_box = ((w_area - w) / 2, lt, w, row)
            if not spec.legend_overlay:
                if spec.legend == "b":
                    low = lt - TITLE_GAP
                else:
                    top = lt + row + max(TITLE_GAP, 5 + over)
        else:
            w, h = max(entries) + 6, row * len(names)
            # centered under the title, or in the whole height beside a title over the plot
            beneath = (
                title_bottom + 4 if title_bottom is not None and not spec.title_overlay else 0.0
            )
            lt = (beneath + h_area) / 2 - h / 2
            legend_box = (w_area - 2 - w if spec.legend == "r" else 2.0, lt, w, h)
            if not spec.legend_overlay:
                if spec.legend == "r":
                    right = w_area - 2 - w - TITLE_GAP
                else:
                    left = 2 + w + TITLE_GAP
    side_box = under_box = None
    side_lines: list[str] = []
    if spec.side_title and kind not in (*ROUND, "radar"):
        side_lines = [spec.side_title]
        longest = AXIS_TITLE_WRAP * h_area - 6
        if text_w(spec.side_title, "side_title") > longest:  # wrapped at spaces (estimated)
            side_lines = wrap(spec.side_title, fonts["side_title"], longest, platform, kern=True)
        w = pitch(fonts["side_title"], platform) * len(side_lines) + 3
        tall = max(text_w(x, "side_title") for x in side_lines) + 6
        side_box = (left - MARGIN + AXIS_TITLE_EDGE, 0.0, w, tall)
        left = side_box[0] + w + AXIS_TITLE_GAP
    if spec.under_title and kind not in (*ROUND, "radar"):
        h = pitch(fonts["under_title"], platform) + 3
        under_box = (
            0.0,
            low + MARGIN - AXIS_TITLE_EDGE - h,
            text_w(spec.under_title, "under_title") + 6,
            h,
        )
        low = under_box[1] - AXIS_TITLE_GAP
    if kind in (*ROUND, "radar"):
        square = min(right - left, low - top)
        plot = ((left + right - square) / 2, (top + low - square) / 2, square, square)
        if kind != "radar":
            return Layout(title_box, legend_box, plot)
        return _radar(spec, plot, (right - left), title_box, legend_box, platform)
    cats = list(spec.categories) if spec.category_shown else []
    vals = value_text if spec.value_shown else []
    side, under = ("category", "value") if kind == "bar" else ("value", "category")
    side_texts = cats if kind == "bar" else vals
    side_w = max((text_w(s, side) for s in side_texts), default=0.0)
    crossing = bool(vals) and vals[0].startswith("-")
    gap = _band(fonts[side], platform) / 2  # the value labels' gap: half the band
    take = 0.0 if not side_texts or (kind == "bar" and crossing) else side_w + gap - (MARGIN - EDGE)
    if kind == "bar" and vals:
        take = max(take, text_w(vals[0], "value") / 2)
    edge = left
    left += take
    half = max(0.0, over - 6)
    shown_x = x_text if spec.category_shown else []
    under_texts = vals if kind == "bar" else (cats if kind != "scatter" else shown_x)
    band = _band(fonts[under], platform) - (MARGIN - EDGE) if under_texts else 0.0
    foot = low  # the category labels' bottom
    if kind != "bar" and crossing:
        low -= half
    else:
        low -= max(half, band)
    if kind == "scatter" and x_text and spec.category_shown:
        if x_text[0].startswith("-") and side_texts:
            left -= side_w + gap - (MARGIN - EDGE)
        floor = MARGIN if spec.legend != "l" or not names or spec.legend_overlay else left
        left = max(left, floor + text_w(x_text[0], "category") / 2)
        right -= text_w(x_text[-1], "category") / 2
    if kind == "bar" and vals:
        right -= text_w(vals[-1], "value") / 2
    labels = None
    claimed = True
    if spec.date_slots and cats:
        labels, claimed = date_labels(spec, right - left, platform)
        if labels is None:
            return Layout(title_box, legend_box, None, None, False)
        low -= labels.band
        left, right = _date_edges(spec, labels, edge, left, right, platform)
    elif spec.mid and cats:
        left = max(left, edge + text_w(cats[0], "category") / 2)
        right -= text_w(cats[-1], "category") / 2
    if not spec.date_slots and kind in ("column", *LINE_LIKE) and cats:
        slots = len(cats) - (1 if spec.mid else 0)
        labels = category_labels(cats, fonts["category"], (right - left) / max(slots, 1), platform)
        if labels is None:
            return Layout(title_box, legend_box, None, None, False)
        claimed = labels.spacing == 1 and not labels.broken
        low -= labels.band
        if labels.spacing > 1 and labels.angle != 90:  # fitted (SKIPPED_NARROWER)
            right -= SKIPPED_NARROWER
        if labels.angle == 45:  # the first label's reach (fitted): w/sqrt 2 - slot/2 + 7 - 12.55/n
            h_cat = height(fonts["category"], platform)
            first = min(labels.reach * 2**0.5 - h_cat, width(cats[0], fonts["category"], platform))
            n = len(cats)
            left = max(left, first / 2**0.5 - (right - left) / n / 2 + 7.0 - 12.55 / n)
    if right - left <= 0 or low - top <= 0:
        return Layout(title_box, legend_box, None, labels, False)
    if labels is not None and labels.band > 0 and foot - low > DEEP_BAND * (foot - top):
        claimed = False
    if side_box is not None:  # centered on the plot, its top no higher than the plot's
        at = max(top, top + (low - top) / 2 - side_box[3] / 2)
        side_box = (side_box[0], at, side_box[2], side_box[3])
    if under_box is not None:
        under_box = (left + (right - left) / 2 - under_box[2] / 2, *under_box[1:])
    return Layout(title_box, legend_box, (left, top, right - left, low - top), labels, claimed,
                  side_box, under_box, tuple(side_lines))  # fmt: skip


def _date_edges(
    spec: Spec, labels: Labels, edge: float, left: float, right: float, platform: str
) -> tuple[float, float]:
    """The plot's left and right edges as a date axis's labels move them.

    ``edge`` is the plot's margin at the left, ``left`` its edge right of the value labels.
    """
    font, cats, slots = spec.fonts["category"], spec.categories, spec.date_slots
    h, root = height(font, platform), 2**0.5

    def across(text: str) -> float:  # a wrapped label's widest line (charts_de: dates_8, dates_38)
        lines = wrap(text, font, labels.room, platform) if labels.lines > 1 else [text]
        return max(width(line, font, platform) for line in lines)

    first, last = across(cats[0]), across(cats[-1])
    if spec.mid:
        if labels.angle == 0:
            return max(left, edge + first / 2), right - last / 2
        if labels.angle == 45:
            return max(left, edge + first / root), right - h / root
        return max(left, edge + h / 2), right
    if labels.angle == 45:
        half = (right + DATE_ACROSS) / slots / 2
        left = max(left, edge + first / root - half)
        right -= max(0.0, h / root - half)
    return left, right


LEGEND_SPARE = 23.7
"""The least height a legend at a side was seen to leave free, in points: Excel shows 10 of 12
entries where 11 would leave 5.7 (suite ``regional_charts``, ``short_dates``)."""


def legend_fits(spec: Spec, title: Box | None, legend: Box) -> bool:
    """Whether Excel is known to show every entry of an automatic ``legend``.

    One too tall for its chart loses the entries that do not fit; how many is not known, nor what
    becomes of one at the bottom or top wider than its chart.
    """
    if spec.legend in ("b", "t"):
        return legend[2] <= spec.width
    beneath = title[1] + title[3] + 4 if title is not None and not spec.title_overlay else 0.0
    return spec.height - beneath - legend[3] >= LEGEND_SPARE


def _radar(
    spec: Spec, room: Box, room_width: float, title: Box | None, legend: Box | None, platform: str
) -> Layout:
    """A radar chart's boxes: the pie's square, its drawing inset by ``m`` on every side.

    ``m = D + 4/3 A - 5.25`` of the category labels' font: the labels round the web take that
    much of the square. Labels wider than 0.6 of the room beside the square may be wrapped,
    which the rule leaves out: such a chart is not claimed. Suite ``charts``, ``radar_*``, both
    platforms: every box within half a point, as is :func:`radar_count`'s scale.
    """
    left, top, side, _ = room
    font = spec.fonts["category"]
    ascent, descent, _ = metrics(font, platform)
    m = descent + 4 / 3 * ascent - 5.25 if spec.category_shown else 0.0
    inner = side - 2 * m
    if inner <= 0:
        return Layout(title, legend, None, None, False)
    widest = max((width(c, font, platform) for c in spec.categories), default=0.0)
    claimed = not spec.category_shown or widest <= 0.6 * (room_width - side) / 2
    return Layout(title, legend, (left + m, top + m, inner, inner), None, claimed)


def radar_count(radius: float, font: Font, platform: str) -> int:
    """A radar chart's most value units: ``(R + 2H) / 1.25 H``, at most 10.

    ``H`` is its value labels' font's.
    """
    h = height(font, platform)
    return max(1, min(10, math.floor((radius + 2 * h) / (1.25 * h))))


def category_labels(cats: list[str], font: Font, slot: float, platform: str) -> Labels | None:
    """How Excel sets category labels of slots ``slot`` wide, or ``None`` where not measured.

    At the smallest spacing ``s`` (every ``s``-th label shown) at which one of these fits ``s``
    slots: level, if the widest label fits; wrapped at spaces, if every word fits (each extra line
    adds one line ``H`` to the band); 45 degrees, if the slot is at least ``H`` times the square
    root of 2; 90, if at least ``H``. A turned label is never wrapped. Past a band of 118.9 points
    Excel cuts it at a word and adds an ellipsis, at a length not found: the band here is its
    widest word's (``broken``, reported). Between 89.2 and 118.9 points it was not seen which
    (``None``).
    """
    h = height(font, platform)
    widest = max(width(t, font, platform) for t in cats)
    words = [x for t in cats for x in t.split()]
    for s in range(1, 50):
        room = s * slot
        if widest <= room:
            return Labels(s, 0, 1, 0.0, widest / 2, room)
        if words and all(width(x, font, platform) <= room for x in words):
            lines = max(len(wrap(t, font, room, platform)) for t in cats)
            return Labels(s, 0, lines, (lines - 1) * h, room / 2, room)
        if h <= room:
            angle = 45 if h * 2**0.5 <= room else 90

            def band(length: float, angle: int = angle) -> float:
                return (length + h) / 2**0.5 - h if angle == 45 else length - h

            def reach(length: float, angle: int = angle) -> float:
                return (length + h) / 2**0.5 if angle == 45 else h / 2

            if band(widest) <= ROTATED_BANDS[0]:
                return Labels(s, angle, 1, band(widest), reach(widest), room)
            if band(widest) >= ROTATED_BANDS[1] and words:
                word = max(width(x, font, platform) for x in words)
                return Labels(s, angle, 1, band(word), reach(word), room, broken=True)
            return None
    return None


def date_room(spec: Spec, value_text: list[str], platform: str) -> float:
    """A date axis's length before its labels move the plot's edges.

    Its major unit is taken from it. 0 where the chart leaves no plot.
    """
    plot = layout(replace(spec, categories=(), date_slots=0), value_text, [], platform).plot
    return plot[2] if plot is not None else 0.0


def date_labels(spec: Spec, room: float, platform: str) -> tuple[Labels | None, bool]:
    """How Excel sets a date axis's labels in a plot ``room`` wide before they move its edges.

    With it, whether the choice is certain. Each label has its even share of the room and takes
    1.2 times its extent there, the first label standing for all: level where 1.2 times its width
    fits; wrapped at spaces where 1.2 times its widest word does; else turned 45 degrees where 1.2
    times ``H`` times the square root of 2 does, else 90. None is skipped: the major unit has
    made the room.
    """
    cats, font = list(spec.categories), spec.fonts["category"]
    h = height(font, platform)
    each = room / len(cats)
    share = each / dates.ROOM * (1 + 1e-3)  # a hair's breadth still fits (dates_66)
    widest = max(width(t, font, platform) for t in cats)
    level = width(cats[0], font, platform) <= share
    words = max(width(x, font, platform) for x in cats[0].split() or [""])
    if level or (" " in cats[0] and words <= share):
        lines = max(len(wrap(t, font, each, platform)) for t in cats)
        # a later label's word wider than its share: seen to move the edges, not how
        fits = all(width(x, font, platform) <= each for t in cats for x in t.split() if " " in t)
        reach = widest / 2 if lines == 1 else each / 2
        return Labels(1, 0, lines, (lines - 1) * h, reach, each), lines < 3 and fits
    turned = h * 2**0.5
    angle = 45 if turned <= share else 90
    band = (widest + h) / 2**0.5 - h if angle == 45 else widest - h
    if band > ROTATED_BANDS[0]:
        return None, False
    apart = room / spec.date_slots * spec.date_step / dates.ROOM  # from one label to the next
    certain = (turned <= apart) == (angle == 45) and band <= DATE_BAND * spec.height
    slots, steps, most = DATE_CROWDED
    if abs(turned / share - 1) < DATE_TURN:
        certain = False
    if spec.date_slots > slots and spec.date_step > steps and turned <= share < most * turned:
        certain = False
    return Labels(1, angle, 1, band, (widest + h) / 2**0.5 if angle == 45 else h / 2, each), certain


def wrap(text: str, font: Font, room: float, platform: str, kern: bool = False) -> list[str]:
    """A category label's lines, broken at spaces where the next word would pass ``room``."""
    lines: list[str] = []
    current = ""
    for word in text.split():
        joined = f"{current} {word}" if current else word
        if current and width(joined, font, platform, kern) > room:
            lines.append(current)
            current = word
        else:
            current = joined
    if current or not lines:
        lines.append(current)
    return lines


def count_limits(spec: Spec, platform: str) -> tuple[int, int, float]:
    """The value axis's most units: vertical, and the room a horizontal axis's count is taken from.

    The plot box before any axis label is taken from it: vertically its height over the value
    labels' ``H``, less 2, at most 10; horizontally (``horizontal_limit``) its width.
    """
    bare = layout(
        Spec(spec.width, spec.height, "bar", spec.title, spec.legend, spec.legend_names,
             spec.line_key, spec.legend_overlay, (), False, False, spec.fonts),
        [], [], platform,
    ).plot  # fmt: skip
    if bare is None:
        return 1, 1, 0.0
    h = height(spec.fonts["value"], platform)
    vertical = max(1, min(10, math.floor(bare[3] / h) - 2))
    return vertical, 10, bare[2]


def horizontal_limit(
    room: float,
    high: float,
    low: float,
    font: Font,
    platform: str,
    chars: int = 9,
    settings: xlformat.RegionalSettings | None = None,
) -> int:
    """A horizontal value axis's most units.

    That is its room over 1.25 times the digits of its top value (at least 6) in digit widths; a
    negative axis's lowest label counts by its own width if more.
    """
    zero = width("0", font, platform)
    digits = len(str(int(high))) if high > 0 else 1
    need = 1.25 * max(6, digits) * zero
    if low < 0:
        need = max(need, width(format_label(low, None, platform, chars, settings), font, platform))
    return max(1, min(10, math.floor(room / need + 1e-3)))


def horizontal_scale(
    low: float, high: float, room: float, font: Font, platform: str, below: float = 0.5,
    ends: tuple[float, float] | None = None, chars: int = 9,
    settings: xlformat.RegionalSettings | None = None,
) -> tuple[float, float, float]:  # fmt: skip
    """A horizontal axis's scale: the first count from 10 down whose own lowest label allows it."""
    a, b = ends or raw_ends(low, high, below)
    found = scale(low, high, 10, below, ends)
    for count in range(10, 0, -1):
        found = scale(low, high, count, below, ends)
        most = horizontal_limit(room, b, found[0], font, platform, chars, settings)
        if (b - a) / found[2] <= most * (1 + 1e-9):
            return found
    return found
