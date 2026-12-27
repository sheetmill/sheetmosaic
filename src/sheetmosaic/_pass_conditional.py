"""The conditional formats pass: each rule's format over the cells where it is true (§4.21).

Rules are taken by priority on each cell of the range laid out. A rule sheetmosaic computes
(``status == "shown"``: ``cellIs``, and the types whose stored formula decides, ``expression`` and
the text, blank and error rules, through xlrecalc's ``ConditionalFormula``; ``timePeriod`` by its
period, ``_cf_period``; ``colorScale`` by its numbers, ``_cf_scale``, its color the fill;
``dataBar`` likewise, its bar not style but ``Draft.data_bars``, the highest one drawn)
that is true there sets each property of its format that no higher true rule has set; a true
``stopIfTrue`` rule ends the walk. How sheetmosaic handles a rule it cannot compute on a cell
(another type, a function xlrecalc does not compute, a reference it cannot read) is its own
choice, since Excel always computes its rules: lower rules do not draw the properties its
format sets there, and none of them draws there at all when it has ``stopIfTrue``; both are
reported ``cf.suppressed``, the rule itself ``cf.formula``. Which rule wins each property is
captured on both platforms (``cf_stacking``).
"""

from __future__ import annotations

import dataclasses
from typing import TYPE_CHECKING, Any, Literal

import xlrecalc

from sheetmosaic import _cf_period, _cf_scale
from sheetmosaic._conditional_model import SHOWN, ColorScale, ConditionalRule, DataBarDraw, IconDraw
from sheetmosaic._dxf import overlay
from sheetmosaic._fill_border_model import Pattern
from sheetmosaic._read_conditional import FORMULA_TYPES, STATISTICS
from sheetmosaic._table_model import DifferentialFormat

if TYPE_CHECKING:
    from sheetmosaic._layout import Draft
    from sheetmosaic._model import CellRange, Sheet

_FIELDS = tuple(f.name for f in dataclasses.fields(DifferentialFormat))
_NOT_DONE: tuple[Literal["approximated"], Literal["not_implemented"]] = (
    "approximated",
    "not_implemented",
)


class _UnreadableError(Exception):
    """A rule's formula reads what the sheet read does not hold."""


def _whole(sheet: Sheet) -> bool:
    """Whether the range read holds the sheet's whole used range: blank past it."""
    ref, used = sheet.ref, sheet.used_range
    return used is None or (
        ref is not None
        and ref.min_row <= used.min_row
        and ref.min_col <= used.min_col
        and used.max_row <= ref.max_row
        and used.max_col <= ref.max_col
    )


def _resolver(sheet: Sheet) -> Any:
    """The sheet's values for xlrecalc; blank past the range read only if it is the whole sheet."""
    ref = sheet.ref
    whole = _whole(sheet)

    def value(row: int, column: int) -> Any:
        if (
            ref is not None
            and ref.min_row <= row <= ref.max_row
            and ref.min_col <= column <= ref.max_col
        ):
            return sheet.cell(row, column).value
        if whole:
            return None
        raise _UnreadableError

    boxes: dict[tuple[int, int, int, int], Any] = {}

    def resolve(reference: xlrecalc.Reference) -> Any:
        if reference.sheet is not None and reference.sheet != sheet.name:
            raise _UnreadableError
        r1, c1 = reference.first_row, reference.first_col
        r2, c2 = reference.last_row, reference.last_col
        if (r1, c1) == (r2, c2):
            return value(r1, c1)
        if whole and ref is not None:  # blank past the range read: a shorter box says so
            r2, c2 = min(r2, ref.max_row), min(c2, ref.max_col)
            if r1 > r2 or c1 > c2:
                return None
        key = (r1, c1, r2, c2)
        if key not in boxes:  # the values do not change during the pass
            boxes[key] = tuple(
                tuple(value(r, c) for c in range(c1, c2 + 1)) for r in range(r1, r2 + 1)
            )
        return boxes[key]

    return resolve


def _formula(rule: ConditionalRule, sheet: Sheet) -> xlrecalc.ConditionalFormula | None:
    sqref = " ".join(str(r) for r in rule.ranges)
    try:
        if rule.type == "cellIs" and rule.operator:
            # the operator as the file spells it (greaterThan): from_rule takes the file's words
            return xlrecalc.ConditionalFormula.from_rule(
                "cellIs",
                rule.formulas,
                sqref=sqref,
                operator=rule.operator,
                sheet=sheet.name,
                platform=sheet.platform,
                regional_settings=sheet.regional_settings,
            )
        if rule.type in FORMULA_TYPES and rule.formulas:
            # The rule's own semantics where Excel's differ from its formula's (a
            # notContainsBlanks formula's error marks the cell): xlrecalc's from_rule.
            return xlrecalc.ConditionalFormula.from_rule(
                rule.type,
                rule.formulas,
                sqref=sqref,
                operator=rule.operator,
                sheet=sheet.name,
                platform=sheet.platform,
                regional_settings=sheet.regional_settings,
            )
    except (ValueError, xlrecalc.FormulaError):
        return None
    return None


def _marks(
    formula: xlrecalc.ConditionalFormula,
    rule: ConditionalRule,
    ref: CellRange,
    resolve: Any,
    date1904: bool,
) -> dict[tuple[int, int], bool | None]:
    """Whether ``formula`` is true at each of the rule's cells in ``ref``; ``None``: not computed.

    One call for the rule (xlrecalc's ``applies_many``: each range the formula reads asked once,
    one moment for every cell); where that cannot be had, cell by cell, so that a cell xlrecalc
    cannot compute holds back only itself.
    """
    cells = sorted(
        {
            (row, column)
            for area in rule.ranges
            if area.intersects(ref)
            for row in range(max(area.min_row, ref.min_row), min(area.max_row, ref.max_row) + 1)
            for column in range(max(area.min_col, ref.min_col), min(area.max_col, ref.max_col) + 1)
        }
    )
    names = [f"{_letters(column)}{row}" for row, column in cells]
    try:
        found = formula.applies_many(names, resolver=resolve, date1904=date1904)
        return dict(zip(cells, found, strict=True))
    except (_UnreadableError, xlrecalc.UnsupportedError, ValueError):
        pass
    out: dict[tuple[int, int], bool | None] = {}
    for position, at in zip(cells, names, strict=True):
        try:
            out[position] = formula.applies(at, resolver=resolve, date1904=date1904)
        except (_UnreadableError, xlrecalc.UnsupportedError, ValueError):
            out[position] = None
    return out


def _scale_colors(
    rule: ConditionalRule, sheet: Sheet, resolve: Any
) -> dict[tuple[int, int], Any] | None:
    """Each number's color or ``DataBarDraw`` under a scale or bar rule; ``None``: not computed."""
    ref = sheet.ref
    bar, icons = rule.data_bar, rule.icon_set
    scale = rule.color_scale or (ColorScale(bar.cfvos) if bar is not None else None)
    if icons is not None:
        scale = ColorScale(icons.cfvos)
    if ref is None or scale is None:
        return None
    if not _whole(sheet) and any(
        a.min_row < ref.min_row or a.min_col < ref.min_col
        or a.max_row > ref.max_row or a.max_col > ref.max_col
        for a in rule.ranges
    ):  # fmt: skip
        return None  # numbers past the range read count, and they are not read
    cells = {
        (row, column): sheet.cell(row, column).value
        for area in rule.ranges
        if area.intersects(ref)
        for row in range(max(area.min_row, ref.min_row), min(area.max_row, ref.max_row) + 1)
        for column in range(max(area.min_col, ref.min_col), min(area.max_col, ref.max_col) + 1)
    }
    found = _cf_scale.numbers(cells.values())
    if not found:
        return {}

    def value_of(text: str) -> float | None:
        """A stop's value, or ``None``: a text, an error or a logical draws no scale.

        Excel evaluates a stop's formula once for the rule, at A1, its relative references
        measured from the rule's top-left corner (xlrecalc's ``cfvo``, capture ``cf_cfvo``).
        """
        try:
            return float(text)
        except ValueError:
            pass
        try:
            stop = xlrecalc.ConditionalFormula.cfvo(
                text,
                sqref=" ".join(str(r) for r in rule.ranges),
                sheet=sheet.name,
                platform=sheet.platform,
                regional_settings=sheet.regional_settings,
            )
            return stop.value(resolver=resolve, date1904=sheet.date1904)
        except (_UnreadableError, xlrecalc.UnsupportedError, xlrecalc.FormulaError, ValueError):
            return None

    if icons is not None:
        limits = _cf_scale.thresholds(icons.cfvos, found, value_of)
        if limits is None:
            return None
        gte = [c.gte for c in icons.cfvos]
        drawn = {}
        for position, value in cells.items():
            number = _cf_scale.numbers([value])
            if not number:
                continue
            if icons.custom:  # the chosen icon, which reverse does not turn (cf_icons_ext)
                name, index = icons.icons[_cf_scale.icon_index(number[0], limits, gte, False)]
                if name == "NoIcons":
                    continue
            else:
                name = icons.icon_set
                index = _cf_scale.icon_index(number[0], limits, gte, icons.reverse)
            drawn[position] = IconDraw(name, index, rule.priority)
        return drawn
    at = _cf_scale.stops(scale, found, value_of)
    if at is None:
        return None
    colors: dict[tuple[int, int], Any] = {}
    for position, value in cells.items():
        number = _cf_scale.numbers([value])
        if not number:
            continue
        if bar is not None:
            colors[position] = _cf_scale.bar_draw(number[0], at, bar, rule.priority)
        else:
            colors[position] = _cf_scale.color_at(number[0], at, scale.colors)
    return colors


def _statistic(rule: ConditionalRule, sheet: Sheet) -> set[tuple[int, int]] | None:
    """The cells a statistics rule marks, or ``None`` when its range is not all read."""
    ref = sheet.ref
    if ref is None:
        return None
    if not _whole(sheet) and any(
        a.min_row < ref.min_row or a.min_col < ref.min_col
        or a.max_row > ref.max_row or a.max_col > ref.max_col
        for a in rule.ranges
    ):  # fmt: skip
        return None
    cells = {
        (row, column): sheet.cell(row, column).value
        for area in rule.ranges
        if area.intersects(ref)
        for row in range(max(area.min_row, ref.min_row), min(area.max_row, ref.max_row) + 1)
        for column in range(max(area.min_col, ref.min_col), min(area.max_col, ref.max_col) + 1)
    }
    return _cf_scale.statistic_marks(
        rule, cells, sheet.platform.name, sheet.regional_settings, sheet.date1904
    )


def _set(layer: DifferentialFormat | None) -> set[str]:
    """The properties a rule's format sets."""
    if layer is None:
        return set()
    return {name for name in _FIELDS if getattr(layer, name) is not None}


def conditional_pass(draft: Draft) -> None:
    """Lay each true rule's format over ``draft.display_styles`` (or the cell's own style)."""
    sheet = draft.sheet
    ref = sheet.ref
    rules = sheet.conditional_formats
    if ref is None or not rules:
        return
    formulas = {id(r): _formula(r, sheet) if r.status == SHOWN else None for r in rules}
    resolve = _resolver(sheet)
    statistics = {
        id(r): _statistic(r, sheet) for r in rules if r.type in STATISTICS and r.status == SHOWN
    }
    scales = {
        id(r): _scale_colors(r, sheet, resolve)
        for r in rules
        if r.type in ("colorScale", "dataBar", "iconSet") and r.status == SHOWN
    }
    now = _cf_period.today()
    marks = {
        id(rule): _marks(formula, rule, ref, resolve, sheet.date1904)
        for rule in rules
        if (formula := formulas[id(rule)]) is not None
    }
    positions = sorted(
        {
            (row, column)
            for rule in rules
            for area in rule.ranges
            if area.intersects(ref)
            for row in range(max(area.min_row, ref.min_row), min(area.max_row, ref.max_row) + 1)
            for column in range(max(area.min_col, ref.min_col), min(area.max_col, ref.max_col) + 1)
        }
    )
    for row, column in positions:
        taken: dict[str, Any] = {}
        blocked: set[str] = set()
        for rule in rules:
            if not rule.applies_to(row, column):
                continue
            formula = formulas[id(rule)]
            true: bool | None = None
            layer = rule.format
            if id(rule) in statistics:
                marked = statistics[id(rule)]
                true = None if marked is None else (row, column) in marked
            elif id(rule) in scales:
                colors = scales[id(rule)]
                if colors is not None:
                    color = colors.get((row, column))
                    true = color is not None
                    if isinstance(color, DataBarDraw | IconDraw):  # not style: the highest
                        drawn_by = (
                            draft.data_bars if isinstance(color, DataBarDraw) else draft.icons
                        )
                        if (row, column) not in drawn_by:
                            drawn_by[(row, column)] = color  # type: ignore[assignment]
                            show = rule.data_bar or rule.icon_set
                            if show is not None and not show.show_value:
                                draft.hidden_values.add((row, column))
                        layer = None
                    else:
                        layer = DifferentialFormat(fill=Pattern("solid", color)) if color else None
            elif rule.type == "timePeriod" and rule.status == SHOWN:
                value = sheet.cell(row, column).value
                true = _cf_period.applies(rule.time_period or "", value, now, sheet.date1904)
            elif formula is not None:
                true = marks[id(rule)].get((row, column))
            if true is None:
                detail = f"priority {rule.priority}, {rule.type}"
                draft.notes.add("cf.formula", *_NOT_DONE, row=row, column=column, detail=detail)
                if rule.stop_if_true:
                    blocked = set(_FIELDS)
                    break
                blocked |= {"fill"} if rule.type == "colorScale" else _set(rule.format)
                if rule.type == "dataBar":
                    draft.data_bars.setdefault((row, column), None)  # held back, not guessed
                if rule.type == "iconSet":
                    draft.icons.setdefault((row, column), None)
                continue
            if not true:
                continue
            for name in _set(layer):
                if name in taken:
                    continue
                if name in blocked:
                    detail = f"priority {rule.priority}, {name}"
                    draft.notes.add(
                        "cf.suppressed", *_NOT_DONE, row=row, column=column, detail=detail
                    )
                    continue
                taken[name] = getattr(layer, name)
            if rule.stop_if_true:
                break
        if taken:
            display = draft.display_styles.get((row, column)) or sheet.cell(row, column).style
            drawn = overlay(display, DifferentialFormat(**taken))
            if drawn is not display:
                draft.display_styles[(row, column)] = drawn
            if "color" in taken:
                draft.rule_colors.add((row, column))


def _letters(column: int) -> str:
    letters = ""
    while column:
        column, rest = divmod(column - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


def bars_pass(draft: Draft) -> None:
    """Put each cell's data bar, icon and hidden value (``Draft``) on its ``RenderedCell``."""
    bars, icons, hidden = draft.data_bars, draft.icons, draft.hidden_values
    if not any(bars.values()) and not any(icons.values()) and not hidden:
        return
    rows = list(draft.rows)
    for i, rendered_row in enumerate(rows):
        cells = []
        changed = False
        for c in rendered_row.cells:
            where = (c.row, c.column)
            bar, icon = bars.get(where), icons.get(where)
            if bar is None and icon is None and where not in hidden:
                cells.append(c)
                continue
            changed = True
            cells.append(
                dataclasses.replace(c, data_bar=bar, icon=icon, value_shown=where not in hidden)
            )
        if changed:
            rows[i] = dataclasses.replace(rendered_row, cells=tuple(cells))
    draft.rows = tuple(rows)
