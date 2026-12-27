"""Color scales and data bars: what a ``colorScale`` or ``dataBar`` rule gives each number (§4.21).

As Excel draws them (capture ``cf_scales``, both platforms): only numbers take a color (text,
logicals, blanks and errors in the range are left out and change nothing); the stops are
``min`` and ``max`` of the numbers, a ``num`` (a number, or a formula giving one), a ``percent``
of the way from the minimum to the maximum, a ``percentile`` (``PERCENTILE.INC``) or a
``formula``; their values are sorted, the colors keeping their places; a number at or past an end
stop takes its color, all numbers equal taking the last; between two stops each channel is
``a + trunc((b - a) * t)``, ``t`` the number's share of the segment, taken from its share of the
whole scale (in floating point, so that a step of a whole number can fall one short: 0.6 of the
way is 0.19999999999999996 of the upper half of a three-color scale, as Excel draws it).
"""

from __future__ import annotations

import math
import re
from collections.abc import Callable, Iterable
from typing import Any

import xlformat
import xlrecalc

from sheetmosaic._conditional_model import Cfvo, ColorScale, DataBar, DataBarDraw

STOPS = ("min", "max", "num", "percent", "percentile", "formula")
"""The stop types sheetmosaic computes."""
BAR_STOPS = (*STOPS, "autoMin", "autoMax")
"""A data bar's: the extension's ``autoMin`` and ``autoMax`` are the lowest and highest numbers
with zero (capture ``cf_bars_ext``: all-positive bars start at nothing, all-negative ones end
at nothing)."""


def numbers(values: Iterable[Any]) -> list[float]:
    """The values a scale measures: finite numbers, logicals left out."""
    return [
        float(v)
        for v in values
        if isinstance(v, int | float) and not isinstance(v, bool) and math.isfinite(v)
    ]


def _percentile(found: list[float], share: float) -> float:
    ordered = sorted(found)
    h = (len(ordered) - 1) * min(max(share, 0.0), 1.0)
    low = math.floor(h)
    high = min(low + 1, len(ordered) - 1)
    return ordered[low] + (h - low) * (ordered[high] - ordered[low])


def stops(
    scale: ColorScale, found: list[float], value_of: Callable[[str], float | None]
) -> list[float] | None:
    """Each stop's value over the numbers ``found``, sorted, or ``None`` when one cannot be had.

    ``value_of`` gives a ``num`` or ``formula`` stop's text as a number, or ``None``.
    """
    values = thresholds(scale.cfvos, found, value_of)
    return None if values is None else sorted(values)


def thresholds(
    cfvos: tuple[Cfvo, ...], found: list[float], value_of: Callable[[str], float | None]
) -> list[float] | None:
    """Each threshold's value over the numbers ``found``, in order, or ``None`` (as ``stops``)."""
    low, high = min(found), max(found)
    out = []
    for cfvo in cfvos:
        if cfvo.type == "min":
            out.append(low)
        elif cfvo.type == "max":
            out.append(high)
        elif cfvo.type == "autoMin":
            out.append(min(low, 0.0))
        elif cfvo.type == "autoMax":
            out.append(max(high, 0.0))
        elif cfvo.type in ("num", "formula", "percent", "percentile"):
            number = value_of(cfvo.value or "")
            if number is None or not math.isfinite(number):
                return None
            if cfvo.type == "percent":
                number = low + (high - low) * number / 100
            elif cfvo.type == "percentile" and _operator(cfvo.value or ""):
                # Excel draws a percentile stop whose formula holds an operator (25+25,
                # $A$1/10) as the lowest value, on both platforms (xlrecalc's capture cf_cfvo).
                number = low
            elif cfvo.type == "percentile":
                number = _percentile(found, number / 100)
            out.append(number)
        else:
            return None
    return out


def _operator(text: str) -> bool:
    """``text`` is a formula holding an operator.

    Past its first character and outside its strings, one of ``+ - * / ^ & = < >``; a number's
    sign or exponent does not count.
    """
    body = text[1:] if text.startswith("=") else text
    try:
        float(body)
        return False
    except ValueError:
        pass
    plain = re.sub(r'"[^"]*"', "", body)
    return re.search(r"(?<=.)[-+*/^&=<>]", plain) is not None


def _channels(color: str) -> tuple[int, int, int]:
    return int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16)


def color_at(value: float, at: list[float], colors: tuple[str, ...]) -> str:
    """The color of ``value`` on stops ``at`` (sorted) of ``colors``."""
    if value >= at[-1]:
        return colors[-1]
    if value <= at[0]:
        return colors[0]
    span = at[-1] - at[0]
    share = (value - at[0]) / span  # the number's share of the whole scale, then of its segment
    marks = [(stop - at[0]) / span for stop in at]
    for k in range(len(at) - 1):
        if marks[k] <= share <= marks[k + 1] and marks[k + 1] > marks[k]:
            t = (share - marks[k]) / (marks[k + 1] - marks[k])
            a, b = _channels(colors[k]), _channels(colors[k + 1])
            return "".join(f"{x + math.trunc((y - x) * t):02X}" for x, y in zip(a, b, strict=True))
    return colors[-1]


def bar_length(value: float, at: list[float], min_length: int, max_length: int) -> float:
    """A data bar's share of its room for ``value`` on stops ``at`` (capture ``cf_bars``).

    The number's place between the two stops, clipped to them (half way when they are equal),
    takes the bar from ``min_length`` to ``max_length`` percent; lengths past 0 or 100 are held
    there.
    """
    low = min(max(min_length, 0), 100)
    high = min(max(max_length, 0), 100)
    lo, hi = at[0], at[-1]
    place = 0.5 if hi == lo else min(max((value - lo) / (hi - lo), 0.0), 1.0)
    return (low + (high - low) * place) / 100


def bar_draw(value: float, at: list[float], bar: DataBar, priority: int) -> DataBarDraw:
    """The bar ``value`` draws on stops ``at`` (captures ``cf_bars`` and ``cf_bars_ext``).

    Without an axis (``axis_position`` ``none``, a 2007 bar, or numbers all on one side of zero)
    a bar runs from the room's left by ``bar_length``, or, where the stops are both at or below
    zero, from its right by the number's share of the lowest stop. With an axis it lies at zero's
    place between the stops (``automatic``) or at the middle (``middle``, each side then scaled to
    the larger of the stops' sizes), and a bar runs from it left or right by the number's share of
    its side's stop. ``rightToLeft`` mirrors all of it. A negative bar takes the negative fill and
    border unless the rule gives them as the positive's; where it gives the fill so, the axis is
    drawn in the negative fill's color.
    """
    lo, hi = at[0], at[-1]
    axis: float | None = None
    if bar.axis_position == "none" or lo >= 0:
        start, end = 0.0, bar_length(value, at, bar.min_length, bar.max_length)
    elif hi <= 0:
        share = 0.5 if hi == lo else min(max((hi - value) / (hi - lo), 0.0), 1.0)
        start, end = 1.0 - share, 1.0
    else:
        if bar.axis_position == "middle":
            axis, low_side, high_side = 0.5, max(-lo, hi), max(-lo, hi)
        else:
            axis, low_side, high_side = -lo / (hi - lo), -lo, hi
        if value < 0:
            start, end = axis - axis * min(-value / low_side, 1.0), axis
        else:
            start, end = axis, axis + (1 - axis) * min(value / high_side, 1.0)
    if bar.direction == "rightToLeft":
        start, end = 1.0 - end, 1.0 - start
        axis = None if axis is None else 1.0 - axis
    negative = value < 0
    fill = bar.color
    if negative and not bar.negative_bar_color_same_as_positive:
        fill = bar.negative_fill_color or "FF0000"
    border = None
    if bar.border:
        border = bar.border_color or bar.color
        if negative and not bar.negative_bar_border_color_same_as_positive:
            border = bar.negative_border_color or border
    axis_color = None
    if axis is not None:
        axis_color = bar.axis_color or "000000"
        if bar.negative_bar_color_same_as_positive and bar.negative_fill_color:
            # Excel draws the axis in the negative fill then, on both platforms (cf_bars_ext,
            # one case: negative fill red, axis black).
            axis_color = bar.negative_fill_color
    return DataBarDraw(
        start,
        end,
        fill,
        bar.gradient,
        priority,
        border=border,
        axis=axis,
        axis_color=axis_color,
    )


def icon_index(value: float, at: list[float], gte: list[bool], reverse: bool) -> int:
    """The icon a number takes in a set of ``len(at)`` icons (capture ``cf_icons``).

    The highest threshold the number reaches, the first counting always: at or past it, or past it
    where ``gte`` is false; ``reverse`` turns the order. 0 is the icon the set lists first.
    """
    index = 0
    for k in range(1, len(at)):
        if value > at[k] or (gte[k] and value == at[k]):
            index = k
    return len(at) - 1 - index if reverse else index


# The most wildcard matches a duplicate rule makes: distinct patterns times distinct texts (about
# a second's work); past it the rule's cells are held back with a notice.
DUPLICATE_MATCHES = 1_000_000


def statistic_marks(
    rule: Any,
    cells: dict[tuple[int, int], Any],
    platform: str,
    regional_settings: xlformat.RegionalSettings | None = None,
    date1904: bool = False,
) -> set[tuple[int, int]] | None:
    """The cells a statistics rule marks among ``cells``, its whole range (capture ``cf_rules``).

    ``top10``: the numbers at or past the Nth largest (smallest with ``bottom``), ties in, N a
    percentage of the count of numbers rounded down and at least 1 with ``percent``.
    ``aboveAverage``: the numbers past the numbers' mean (at it too with ``equal_average``), or
    ``std_dev`` population standard deviations past it. ``duplicateValues`` and
    ``uniqueValues``: the cells whose count of their kind over the range
    (``xlrecalc.duplicate_counts``, themselves included) is more than one, or at most one; a
    blank counts 0 and is neither, and empty text counts the blanks beside it (capture
    ``cf_duplicate_ranges`` in xlrecalc, both platforms). A text is read as a number or a date by
    ``regional_settings`` and the workbook's date system. ``None`` where the range holds more
    wildcard texts against other texts than ``DUPLICATE_MATCHES`` allows.
    """
    if rule.type in ("duplicateValues", "uniqueValues"):
        try:
            counts = xlrecalc.duplicate_counts(
                cells.values(),
                platform=platform,
                regional_settings=regional_settings,
                date1904=date1904,
                limit=DUPLICATE_MATCHES,
            )
        except xlrecalc.LimitError:
            return None
        duplicate = rule.type == "duplicateValues"
        return {
            position
            for position, count in zip(cells, counts, strict=True)
            if count and (count > 1) == duplicate
        }
    numeric = {p: n[0] for p, v in cells.items() if (n := numbers([v]))}
    found = list(numeric.values())
    if not found:
        return set()
    if rule.type == "top10":
        count = len(found)
        wanted = max(1, math.floor(count * rule.rank / 100)) if rule.percent else rule.rank
        ordered = sorted(found, reverse=not rule.bottom)
        limit = ordered[min(wanted, count) - 1]
        if rule.bottom:
            return {p for p, v in numeric.items() if v <= limit}
        return {p for p, v in numeric.items() if v >= limit}
    mean = sum(found) / len(found)
    spread = 0.0
    if rule.std_dev:
        spread = rule.std_dev * math.sqrt(sum((v - mean) ** 2 for v in found) / len(found))
    if rule.above_average:
        line = mean + spread
        return {p for p, v in numeric.items() if v > line or (rule.equal_average and v == line)}
    line = mean - spread
    return {p for p, v in numeric.items() if v < line or (rule.equal_average and v == line)}
