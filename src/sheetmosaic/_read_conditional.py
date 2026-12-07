"""The reader's conditional formats: xlio's rules, with their formats, as the model's (§4.21)."""

from __future__ import annotations

import re
from typing import Any

import xlio

from sheetmosaic._cf_period import PERIODS
from sheetmosaic._cf_scale import BAR_STOPS, STOPS
from sheetmosaic._conditional_model import (
    ICON_SETS,
    SHOWN,
    Cfvo,
    ColorScale,
    ConditionalRule,
    DataBar,
    IconSet,
)
from sheetmosaic._model import CellRange
from sheetmosaic._read_tables import differential
from sheetmosaic._style import Context
from sheetmosaic._style.fill import color

_MAX_ROW, _MAX_COL = 1_048_576, 16_384
_AREA = re.compile(r"^\$?([A-Za-z]{1,3})?\$?(\d{1,7})?(?::\$?([A-Za-z]{1,3})?\$?(\d{1,7})?)?$")
TYPES = frozenset({
    "expression", "cellIs", "colorScale", "dataBar", "iconSet", "top10", "uniqueValues",
    "duplicateValues", "containsText", "notContainsText", "beginsWith", "endsWith",
    "containsBlanks", "notContainsBlanks", "containsErrors", "notContainsErrors", "timePeriod",
    "aboveAverage",
})  # fmt: skip
"""Excel's rule types (ECMA-376's ``ST_CfType``). A rule of another type, which a newer Excel
or a hand-written file can hold, xlio reads with no type and sheetmosaic leaves out, reported
``cf``."""
FORMULA_TYPES = (
    "expression",
    "containsText",
    "notContainsText",
    "beginsWith",
    "endsWith",
    "containsBlanks",
    "notContainsBlanks",
    "containsErrors",
    "notContainsErrors",
)
"""The rule types whose stored formula decides where they apply: Excel follows a text, blank or
error rule's formula, not its attributes (capture ``windows/cf_rules``)."""
STATISTICS = ("top10", "aboveAverage", "duplicateValues", "uniqueValues")
"""The rule types decided by the values of their whole range."""
COMPUTED = (
    "cellIs", "timePeriod", "colorScale", "dataBar", "iconSet", *STATISTICS, *FORMULA_TYPES,
)  # fmt: skip
"""The rule types sheetmosaic computes: ``cellIs`` and the formula types through xlrecalc's
``ConditionalFormula``; ``timePeriod``, the statistics (with xlrecalc's ``equal``), color scales,
data bars and icon sets in sheetmosaic."""
NOT_COMPUTED = "not computed by sheetmosaic yet"
"""The status of a rule of a computed type in a form sheetmosaic does not compute (``_computed``):
a ``timePeriod`` rule of a period it does not know; a color scale without two or three stops, a
color for each, or of a stop type it does not know; a data bar in the extension alone, without
two stops of the types it knows, or the extension's with lengths other than 0 and 100; an icon
set whose stops or icons do not fit its set; a ``top10`` rule without a rank of at least 1."""


def _column(letters: str) -> int:
    number = 0
    for letter in letters.upper():
        number = number * 26 + ord(letter) - 64
    return number


def _area(text: str) -> CellRange | None:
    """One area of a range list: a cell, a rectangle, whole columns (``C:D``) or rows (``2:3``)."""
    found = _AREA.match(text)
    if not found or not any(found.groups()):
        return None
    c1, r1, c2, r2 = found.groups()
    if found.group(0).count(":") == 0:
        c2, r2 = c1, r1
    if (c1 is None) != (c2 is None) or (r1 is None) != (r2 is None) or (c1 is None and r1 is None):
        return None
    cols = (1, _MAX_COL) if c1 is None else sorted((_column(c1), _column(c2)))
    rows = (1, _MAX_ROW) if r1 is None else sorted((int(r1), int(r2)))
    if not (rows[0] >= 1 and rows[1] <= _MAX_ROW and cols[0] >= 1 and cols[1] <= _MAX_COL):
        return None
    return CellRange(rows[0], cols[0], rows[1], cols[1])


def areas(sqref: str) -> tuple[CellRange, ...] | None:
    """The areas of a range list as a file writes it, or ``None`` when one is not a range."""
    found = tuple(_area(part) for part in sqref.split())
    return None if not found or any(a is None for a in found) else found  # type: ignore[return-value]


def read_conditional(
    source: xlio.Sheet, ref: CellRange | None, context: Context
) -> tuple[ConditionalRule, ...]:
    """The rules whose ranges touch ``ref``, by priority (lower first; none given last)."""
    if ref is None:
        return ()
    found: list[tuple[tuple[int, int, int], ConditionalRule]] = []
    order = 0
    for group in source.conditional_formats:
        ranges = areas(group.sqref)
        if ranges is None or not any(r.intersects(ref) for r in ranges):
            continue
        for rule in group.rules:
            order += 1
            made = _rule(rule, ranges, context)
            if made is not None:
                key = (rule.priority is None, rule.priority or 0, order)
                found.append((key, made))
    return tuple(rule for _, rule in sorted(found, key=lambda item: item[0]))


def _rule(rule: Any, ranges: tuple[CellRange, ...], context: Context) -> ConditionalRule | None:
    if rule.type is None:
        return None
    return ConditionalRule(
        priority=rule.priority if rule.priority is not None else 0,
        type=rule.type,
        ranges=ranges,
        stop_if_true=bool(rule.stop_if_true),
        format=differential(rule.dxf, context, gradients=True) if rule.dxf is not None else None,
        formulas=tuple(rule.formulas),
        operator=rule.operator,
        time_period=rule.time_period,
        color_scale=_scale(rule.color_scale, context),
        data_bar=_bar(rule.data_bar, context, rule.x14.data_bar if rule.x14 is not None else None),
        icon_set=_icons(rule.icon_set),
        rank=rule.rank,
        percent=bool(rule.percent),
        bottom=bool(rule.bottom),
        above_average=bool(rule.above_average),
        equal_average=bool(rule.equal_average),
        std_dev=rule.std_dev,
        status=SHOWN if _computed(rule) else NOT_COMPUTED,
    )


def _computed(rule: Any) -> bool:
    if rule.type == "timePeriod":
        return rule.time_period in PERIODS
    if rule.type == "colorScale":
        scale = rule.color_scale
        return (
            scale is not None
            and len(scale.cfvos) in (2, 3)
            and len(scale.colors) == len(scale.cfvos)
            and all(c.type in STOPS for c in scale.cfvos)
        )
    if rule.type == "dataBar":
        # Excel 2007's bar, or one joined to its extension's half; an extension's with lengths
        # other than 0 and 100 is not captured as a rule yet, nor a bar in the extension alone.
        ext = rule.x14.data_bar if rule.x14 is not None else None
        bar = ext or rule.data_bar
        return (
            rule.data_bar is not None
            and not rule.extension
            and (rule.x14 is None or ext is not None)
            and len(bar.cfvos) == 2
            and all(c.type in BAR_STOPS for c in bar.cfvos)
            and (ext is None or (ext.min_length, ext.max_length) == (0, 100))
        )
    if rule.type == "iconSet":  # Excel 2007's sets, the extension's, and icons chosen one by one
        icons = rule.icon_set
        return (
            icons is not None
            and all(c.type in STOPS for c in icons.cfvos)
            and (
                all(
                    name == "NoIcons" or 0 <= index < ICON_SETS.get(name, 0)
                    for name, index in icons.icons
                )
                and len(icons.icons) == len(icons.cfvos)
                if icons.custom
                else ICON_SETS.get(icons.icon_set) == len(icons.cfvos)
            )
        )
    if rule.type == "top10":
        return isinstance(rule.rank, int) and rule.rank >= 1
    return rule.type in COMPUTED


def _scale(scale: Any, context: Context) -> ColorScale | None:
    if scale is None:
        return None
    return ColorScale(
        cfvos=tuple(Cfvo(c.type, c.value, c.gte) for c in scale.cfvos),
        colors=tuple(color(c, context) or "000000" for c in scale.colors),
    )


def _bar(bar: Any, context: Context, ext: Any = None) -> DataBar | None:
    """A data bar: the 2007 ``bar`` alone, or with its extension's half ``ext``.

    The extension's half, joined by ``x14:id``, gives the stops, lengths and options, and the
    fill color where it has one.
    """
    if bar is None:
        return None

    def rgb(found: Any) -> str | None:
        return color(found, context) if found is not None else None

    base = rgb(bar.color) or "638EC6"
    if ext is None:
        return DataBar(
            cfvos=tuple(Cfvo(c.type, c.value, c.gte) for c in bar.cfvos),
            color=base,
            min_length=bar.min_length,
            max_length=bar.max_length,
            show_value=bool(bar.show_value),
            gradient=bool(bar.gradient),
            axis_position="none",
            negative_bar_color_same_as_positive=True,
        )
    return DataBar(
        cfvos=tuple(Cfvo(c.type, c.value, c.gte) for c in ext.cfvos),
        color=rgb(ext.color) or base,
        min_length=ext.min_length,
        max_length=ext.max_length,
        show_value=bool(bar.show_value),
        gradient=bool(ext.gradient),
        border=bool(ext.border),
        direction=ext.direction,
        negative_bar_color_same_as_positive=bool(ext.negative_bar_color_same_as_positive),
        negative_bar_border_color_same_as_positive=bool(
            ext.negative_bar_border_color_same_as_positive
        ),
        axis_position=ext.axis_position,
        border_color=rgb(ext.border_color),
        negative_fill_color=rgb(ext.negative_fill_color),
        negative_border_color=rgb(ext.negative_border_color),
        axis_color=rgb(ext.axis_color),
        extension=True,
    )


def _icons(icons: Any) -> IconSet | None:
    if icons is None:
        return None
    return IconSet(
        icon_set=icons.icon_set,
        cfvos=tuple(Cfvo(c.type, c.value, c.gte) for c in icons.cfvos),
        show_value=bool(icons.show_value),
        percent=bool(icons.percent),
        reverse=bool(icons.reverse),
        custom=bool(icons.custom),
        icons=tuple((name, int(index)) for name, index in icons.icons),
    )
