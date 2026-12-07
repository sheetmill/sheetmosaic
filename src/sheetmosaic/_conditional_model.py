"""Conditional formats: a sheet's rules as the file states them (``ARCHITECTURE.md`` §4.21)."""

from __future__ import annotations

import itertools
import math
from dataclasses import dataclass

from sheetmosaic._model import CellRange
from sheetmosaic._table_model import DifferentialFormat

SHOWN = "shown"
"""The :attr:`ConditionalRule.status` of a rule sheetmosaic computes and draws."""


@dataclass(frozen=True, slots=True)
class Cfvo:
    """A threshold of a color scale, data bar or icon set, as the file states it."""

    type: str | None
    """How the value is taken, one of ``min``, ``max``, ``num``, ``percent``, ``percentile``,
    ``formula`` (and the extension's ``autoMin`` and ``autoMax``); ``None`` for another."""
    value: str | None = None
    """The value or formula as written, or ``None``."""
    gte: bool = True
    """The threshold includes its value (icon sets)."""


@dataclass(frozen=True, slots=True)
class ColorScale:
    """A color scale: its thresholds and their colors (``RRGGBB``), in order."""

    cfvos: tuple[Cfvo, ...] = ()
    colors: tuple[str, ...] = ()


@dataclass(frozen=True, slots=True)
class DataBar:
    """A data bar: its two thresholds, its color and lengths, as the file states them."""

    cfvos: tuple[Cfvo, ...] = ()
    """The minimum and maximum thresholds."""
    color: str = "638EC6"
    """The bar's color, ``RRGGBB``."""
    min_length: int = 10
    """The shortest bar, in percent of the cell's bar room."""
    max_length: int = 90
    """The longest bar, in percent of the cell's bar room."""
    show_value: bool = True
    """The cell's value is shown beside the bar."""
    gradient: bool = True
    """The bar fades to white (Excel 2007's); a solid bar is an extension's choice."""
    border: bool = False
    """The bar has a border (the extension's)."""
    direction: str = "context"
    """``context``, ``leftToRight`` or ``rightToLeft`` (the extension's)."""
    negative_bar_color_same_as_positive: bool = False
    """Negative bars take ``color`` (the extension's)."""
    negative_bar_border_color_same_as_positive: bool = True
    """Negative bars take ``border_color`` (the extension's)."""
    axis_position: str = "automatic"
    """``automatic``, ``middle`` or ``none`` (the extension's). A 2007 bar alone is read as
    ``none`` with negative bars in ``color``: Excel draws it from its minimum to its maximum
    (capture ``cf_bars``)."""
    border_color: str | None = None
    """The border's color, ``RRGGBB``."""
    negative_fill_color: str | None = None
    """Negative bars' fill, ``RRGGBB``."""
    negative_border_color: str | None = None
    """Negative bars' border, ``RRGGBB``."""
    axis_color: str | None = None
    """The axis's color, ``RRGGBB``."""
    extension: bool = False
    """The bar has the Excel 2010 extension's half, joined by ``x14:id``."""


@dataclass(frozen=True, slots=True)
class DataBarDraw:
    """The data bar drawn in a cell, for an output to place (§4.21).

    Its geometry is resolved: ``start`` and ``end`` are shares of the cell's bar room, from 0 to
    1, left to right on the page, after the bar's direction and its axis are applied; ``color``
    and ``border`` are the colors drawn (a negative bar's own where it has them). Where the room
    lies in the cell, in points on a platform, is ``bar_box``'s and ``axis_box``'s to work out.
    """

    start: float
    end: float
    color: str
    """``RRGGBB``."""
    gradient: bool
    """It fades from ``color`` toward white, from ``start`` to ``end``."""
    priority: int
    """The priority of the rule that draws it."""
    border: str | None = None
    """The border's color, ``RRGGBB``; ``None``: no border."""
    axis: float | None = None
    """The axis's place, a share of the room; ``None`` where Excel draws no axis."""
    axis_color: str | None = None
    """The axis's color, ``RRGGBB``."""

    @property
    def length(self) -> float:
        """The share of the room the bar covers, ``end - start``."""
        return self.end - self.start


ICON_SETS = {
    "3Arrows": 3, "3ArrowsGray": 3, "3Flags": 3, "3TrafficLights1": 3, "3TrafficLights2": 3,
    "3Signs": 3, "3Symbols": 3, "3Symbols2": 3, "4Arrows": 4, "4ArrowsGray": 4,
    "4RedToBlack": 4, "4Rating": 4, "4TrafficLights": 4, "5Arrows": 5, "5ArrowsGray": 5,
    "5Rating": 5, "5Quarters": 5, "3Stars": 3, "3Triangles": 3, "5Boxes": 5,
}  # fmt: skip
"""The icon sets and how many icons each holds: Excel 2007's 17 and the extension's three."""


@dataclass(frozen=True, slots=True)
class IconSet:
    """An icon set: its icons, thresholds and options, as the file states them."""

    icon_set: str = "3TrafficLights1"
    """The set's name, as written."""
    cfvos: tuple[Cfvo, ...] = ()
    """The thresholds, one an icon, the first counting always."""
    show_value: bool = True
    """The cell's value is shown beside the icon."""
    percent: bool = True
    """Thresholds are percentages."""
    reverse: bool = False
    """The icons are in reverse order."""
    custom: bool = False
    """The icons are chosen one by one (an extension's)."""
    icons: tuple[tuple[str, int], ...] = ()
    """The chosen icons, (set, index) a threshold; ``NoIcons`` draws none. ``reverse`` does not
    turn them (captures ``cf_icons_ext`` and ``windows/cf_icons_ext``)."""


@dataclass(frozen=True, slots=True)
class IconDraw:
    """The icon drawn in a cell, for an output to draw (§4.21)."""

    icon_set: str
    """The set's name."""
    index: int
    """Which of the set's icons, 0 the one it lists first (the lowest values' unless reversed)."""
    priority: int
    """The priority of the rule that draws it."""


BAR_UNIT = {"mac": 1.0, "windows": 0.75}
"""A platform's unit of data bar geometry, in points: a point on the Mac, a device pixel on
Windows."""


def _half_up(units: float) -> int:
    """``units`` rounded to a whole unit, a half up (a share's float error past it ignored)."""
    return math.floor(units + 0.5 + 1e-9)


def _axis_units(bar: DataBarDraw, room: float) -> int:
    """How many whole units of the room lie before the axis.

    Its share of the room less the axis's own unit, rounded down (captures ``cf_bars_ext`` and
    ``windows/cf_bars_ext``).
    """
    return math.floor((bar.axis or 0.0) * (room - 1) + 1e-9)


def bar_box(
    bar: DataBarDraw, width: float, height: float, platform: str
) -> tuple[float, float, float, float] | None:
    """Where ``bar`` lies in a cell ``width`` by ``height`` points: left, top, width, height.

    In points from the cell's top left (its gridlines included), as Excel draws a bar on
    ``platform`` (captures ``cf_bars``, ``cf_bars_ext`` and their Windows twins): two units in
    from the left and the top (past the gridline, then one unit), in a room the cell's width less
    three units, the cell's height less four units tall. A bar from either end of the room has
    its length rounded to a whole unit, a half up; with an axis, the axis takes the unit after the
    room's whole units before it (``_axis_units``), and a bar on either side has its share of that
    side's units, rounded the same way, from the axis. ``None`` for a bar of no length or no
    height. Every output that draws geometry places a bar with this.
    """
    unit = BAR_UNIT.get(platform, BAR_UNIT["windows"])
    room = (width - 3 * unit) / unit
    tall = height - 4 * unit
    if bar.axis is None:
        if bar.start <= 0:
            left, length = 0, _half_up(bar.end * room)
        elif bar.end >= 1:
            length = _half_up((1 - bar.start) * room)
            left = round(room) - length
        else:
            left = _half_up(bar.start * room)
            length = _half_up(bar.end * room) - left
    else:
        before = _axis_units(bar, room)
        if bar.end <= bar.axis + 1e-9:  # left of the axis
            side = (bar.axis - bar.start) / bar.axis if bar.axis > 0 else 0.0
            length = _half_up(side * before)
            left = before - length
        else:
            side = (bar.end - bar.axis) / (1 - bar.axis) if bar.axis < 1 else 0.0
            length = _half_up(side * (room - 1 - before))
            left = before + 1
    if length <= 0 or tall <= 0:
        return None
    return (2 + left) * unit, 2 * unit, length * unit, tall


def axis_box(
    bar: DataBarDraw, width: float, height: float, platform: str
) -> tuple[float, float, float, float] | None:
    """Where ``bar``'s axis lies in its cell: left, top, width, height, as ``bar_box`` gives.

    One unit wide, the cell's height below its top gridline (captures ``cf_bars_ext`` and
    ``windows/cf_bars_ext``); ``None`` where Excel draws no axis.
    """
    if bar.axis is None:
        return None
    unit = BAR_UNIT.get(platform, BAR_UNIT["windows"])
    before = _axis_units(bar, (width - 3 * unit) / unit)
    return (2 + before) * unit, unit, unit, height - unit


ICON_SIZES: dict[str, tuple[tuple[float, float, float, float], ...]] = {
    "mac": (
        (6, 0, 6.5, 2.5), (8, 0, 8.5, 2.5), (9, 1, 9.5, 2.5), (10, 1, 10.5, 1.5),
        (11, 1, 11.5, 1.5), (12, 1, 11.5, 1.5), (14, 1, 14.5, 1.5), (16, 1, 15.5, 1.5),
        (18, 2, 18.5, 1.5), (20, 2, 20.5, 1.5), (24, 2.5, 23, 1.5), (28, 3.5, 28, 1.5),
        (36, 4, 35.5, 2.5), (48, 6, 47, 2),
    ),
    "windows": (
        (6, 0.75, 6.75, 2.25), (8, 0.75, 9, 1.5), (9, 0.75, 9, 1.5), (10, 0.75, 9, 1.5),
        (11, 0.75, 12, 0.75), (12, 0.75, 12, 0.75), (14, 1.5, 15, 0.75), (16, 1.5, 16.5, 0.75),
        (18, 2.25, 16.5, 1.5), (20, 3, 19.5, 1.5), (24, 3.75, 21, 2.25), (28, 4.5, 25.5, 2.25),
        (36, 6, 31.5, 3), (48, 8.25, 42.75, 3.75),
    ),
}  # fmt: skip
"""Each captured font size's icon: its left inset, its side and its gap above the cell's bottom,
in points inside the cell's gridlines (captures ``cf_icon_size`` and ``windows/cf_icon_size``)."""
ICON_TOP = {"mac": 1.0, "windows": 1.5}
"""A top-aligned icon's gap below the cell's top gridline (11 pt, the same captures)."""
ICON_TEXT_GAP = {"mac": 2.0, "windows": 0.75}
"""How far after the icon left-aligned text starts (11 pt, the same captures)."""


def icon_size(size: float, platform: str) -> tuple[float, float, float]:
    """The icon's left inset, side and bottom gap for a font of ``size`` points on ``platform``.

    Captured sizes are exact (``ICON_SIZES``); between them each figure is interpolated, and past
    either end scaled with the size: both unverified (no capture in this repository yet).
    """
    table = ICON_SIZES.get(platform, ICON_SIZES["windows"])
    if size <= table[0][0]:
        scale = size / table[0][0]
        return table[0][1] * scale, table[0][2] * scale, table[0][3]
    if size >= table[-1][0]:
        scale = size / table[-1][0]
        return table[-1][1] * scale, table[-1][2] * scale, table[-1][3]
    for low, high in itertools.pairwise(table):
        if low[0] <= size <= high[0]:
            t = (size - low[0]) / (high[0] - low[0])
            left, side, gap = (a + (b - a) * t for a, b in zip(low[1:], high[1:], strict=True))
            return left, side, gap
    raise AssertionError(size)  # pragma: no cover


def icon_box(size: float, v_align: str, height: float, platform: str) -> tuple[float, float, float]:
    """Where an icon lies in a cell: left, top and side, in points from its top left.

    The cell is ``height`` points tall, gridlines included, and its font ``size`` points. As Excel
    draws it on ``platform`` (captures ``cf_icon_size`` and ``windows/cf_icon_size``): a square at
    the cell's left, one unit (``BAR_UNIT``) in past the gridline, sized by the font whatever the
    row's height or the face; at the bottom, the top or the middle of the room by the cell's
    vertical alignment (``justify`` and ``distributed`` as ``top``, unverified: no capture in this
    repository yet). A centered icon is placed at the room's middle, within one unit of where Excel
    puts it. Every output that draws geometry places an icon with this; one that cannot draw past a
    row (Windows clips there, the Mac does not) keeps the box as it is. A face other than Calibri
    can move the icon by a unit (Times New Roman and Arial at 20 pt draw it a unit higher).
    """
    unit = BAR_UNIT.get(platform, BAR_UNIT["windows"])
    left, side, gap = icon_size(size, platform)
    room = height - unit
    if v_align == "bottom":
        top = room - gap - side
    elif v_align == "center":
        top = (room - side) / 2
    else:
        top = ICON_TOP.get(platform, ICON_TOP["windows"])
    return unit + left, unit + top, side


@dataclass(frozen=True, slots=True)
class ConditionalRule:
    """One conditional formatting rule, with the range it applies to.

    A rule's format is drawn where the rule is true, over the cell's own format, property by
    property, the higher-priority true rule winning each property (§4.21).
    """

    priority: int
    """Lower wins; rules a file gives no priority come after the others, in file order."""
    type: str
    """The rule's type as the file states it (``cellIs``, ``expression``, ``top10``, ...)."""
    ranges: tuple[CellRange, ...]
    """The areas it applies to, whole rows and columns included."""
    stop_if_true: bool = False
    """Where it is true, lower-priority rules are not applied."""
    format: DifferentialFormat | None = None
    """What it draws, holding only the properties its format sets."""
    formulas: tuple[str, ...] = ()
    """Its formulas as written, without ``=``: an expression rule's, a ``cellIs`` rule's bounds,
    the standard formulas of text, blank and error rules."""
    operator: str | None = None
    """A ``cellIs`` rule's operator (``between``, ``greaterThan``, ...), or ``None``."""
    time_period: str | None = None
    """A ``timePeriod`` rule's period (``today``, ``last7Days``, ``thisMonth``, ...), as written,
    or ``None``."""
    color_scale: ColorScale | None = None
    """A ``colorScale`` rule's scale, or ``None``."""
    data_bar: DataBar | None = None
    """A ``dataBar`` rule's bar, or ``None``."""
    icon_set: IconSet | None = None
    """An ``iconSet`` rule's set, or ``None``."""
    rank: int | None = None
    """A ``top10`` rule's N, or ``None``."""
    percent: bool = False
    """A ``top10`` rule's ``rank`` is a percentage."""
    bottom: bool = False
    """A ``top10`` rule takes the bottom N rather than the top."""
    above_average: bool = True
    """An ``aboveAverage`` rule marks above (rather than below) the average."""
    equal_average: bool = False
    """An ``aboveAverage`` rule includes the average itself."""
    std_dev: int | None = None
    """An ``aboveAverage`` rule's distance from the average in standard deviations, or ``None``."""
    status: str = SHOWN
    """``"shown"`` when sheetmosaic computes the rule, else why it does not."""

    def applies_to(self, row: int, column: int) -> bool:
        """Whether the cell at ``row`` and ``column`` is in one of the rule's areas."""
        return any(
            r.min_row <= row <= r.max_row and r.min_col <= column <= r.max_col for r in self.ranges
        )
