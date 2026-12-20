"""Reading tables: the sheet's table parts and the styles they name (§4.20).

xlio reads the parts and the styles, the workbook's own and Excel's presets
(``Styles.table_style`` looks the workbook's up first). A differential format sets only what its
``<dxf>`` holds: xlio's font record gives defaults for what is absent, so which font properties
are set is read from the element's own children. A solid fill, or a ``patternFill`` without a
type (as differential formats write one), is drawn in its ``bgColor``.
"""

from __future__ import annotations

from collections.abc import Callable
from types import MappingProxyType
from typing import Any, cast

import xlio

from sheetmosaic._fill_border_model import TILES, Fill, Pattern, PatternKind
from sheetmosaic._model import CellRange
from sheetmosaic._pivot_model import PivotPaint
from sheetmosaic._style import Context
from sheetmosaic._style.border import side
from sheetmosaic._style.fill import color, to_fill
from sheetmosaic._table_model import (
    ELEMENT_ORDER,
    DifferentialFormat,
    Table,
    TableStyle,
    TableStyleElement,
    TableStyleInfo,
)

_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_STRICT_MAIN = "{http://purl.oclc.org/ooxml/spreadsheetml/main}"  # ISO/IEC 29500 Strict
_UNDERLINES = frozenset({"single", "double", "singleAccounting", "doubleAccounting", "none"})


def read_tables(
    source: xlio.Sheet,
    ref: CellRange | None,
    lookup: Callable[[str], Any],
    context: Context,
) -> tuple[tuple[Table, ...], tuple[TableStyle, ...]]:
    """The tables that touch ``ref``, and the styles they name that ``lookup`` finds."""
    if ref is None:
        return (), ()
    tables: list[Table] = []
    styles: dict[str, TableStyle] = {}
    for part in source.tables:
        table = _table(part)
        if table is None or not table.ref.intersects(ref):
            continue
        tables.append(table)
        name = table.style.name if table.style is not None else None
        if name and name not in styles:
            found = lookup(name)
            if found is not None:
                styles[name] = _style(found, context)
    return tuple(tables), tuple(styles.values())


def read_pivots(
    source: xlio.Sheet,
    ref: CellRange | None,
    lookup: Callable[[str], Any],
    context: Context,
) -> tuple[PivotPaint, ...]:
    """The pivot tables that touch ``ref``, each as its style paints the cells ``ref`` holds.

    A table without a style, or whose style ``lookup`` does not find, paints nothing; so does
    one whose map would be too large or cannot be made (``_mapped``).
    """
    if ref is None:
        return ()
    found: list[PivotPaint] = []
    styles: dict[str, tuple[dict[str, DifferentialFormat], dict[str, frozenset[str]]]] = {}
    for table in source.pivot_tables:
        name = table.style.name if table.style is not None else None
        if not name:
            continue
        if name not in styles:
            style = lookup(name)
            elements = [e for e in style.elements if e.dxf is not None] if style else []
            styles[name] = (
                {e.type: differential(e.dxf, context) for e in elements},
                {e.type: none for e in elements if (none := _cleared(e.dxf))},
            )
        formats, cleared = styles[name]
        if not formats:
            continue
        if not _mapped(table, ref):
            continue
        try:
            regions = table.regions()
        except ValueError:  # header offsets past its location: a file at odds with itself
            continue
        cells = {
            position: kinds
            for position, region in regions.items()
            if position in ref and (kinds := tuple(k for k in region.elements if k in formats))
        }
        if cells:
            found.append(
                PivotPaint(
                    MappingProxyType(cells), MappingProxyType(formats), MappingProxyType(cleared)
                )
            )
    return tuple(found)


REGION_CELLS = 1 << 20
"""The cells of a pivot table mapped whatever the range read: one full column. A larger map is
made only when the range read is as large."""


def _mapped(table: Any, ref: CellRange) -> bool:
    """Whether the table's cells are mapped (``PivotTable.regions``, a record a cell).

    xlio maps no further than the lines the table stores (its header rows and row lines, its
    label columns and column lines) and refuses header offsets past its location; what that
    leaves, the stored lines one way times the other, is bounded here: no larger than ``ref``
    or ``REGION_CELLS``.
    """
    location = table.location
    try:
        box = CellRange.parse(location.ref)
    except (TypeError, ValueError):
        return False
    rows, columns = box.max_row - box.min_row + 1, box.max_col - box.min_col + 1
    tall = min(rows, max(location.first_data_row + len(table.row_items), 1))
    wide = min(columns, location.first_data_column + max(len(table.column_items), 1))
    area = (ref.max_row - ref.min_row + 1) * (ref.max_col - ref.min_col + 1)
    return bool(tall * wide <= max(area, REGION_CELLS))


def _cleared(dxf: Any) -> frozenset[str]:
    """The sides a ``<dxf>`` sets to no line (``style="none"``), not merely leaves out."""
    border = dxf.border
    if border is None:
        return frozenset()
    return frozenset(
        name
        for name in ("left", "right", "top", "bottom", "horizontal", "vertical")
        if getattr(getattr(border, name, None), "style", None) == "none"
    )


def _table(part: Any) -> Table | None:
    try:
        ref = CellRange.parse(part.ref)
    except (TypeError, ValueError):
        return None
    info = part.style
    style = (
        None
        if info is None
        else TableStyleInfo(
            info.name or None,
            bool(info.show_first_column),
            bool(info.show_last_column),
            bool(info.show_row_stripes),
            bool(info.show_column_stripes),
        )
    )
    header = 1 if part.header_row_count else 0
    totals = 1 if part.totals_row_count else 0
    return Table(part.display_name or part.name, ref, header, totals, style)


def _style(found: Any, context: Context) -> TableStyle:
    elements = []
    for element in found.elements:
        if element.type not in ELEMENT_ORDER or element.dxf is None:
            continue
        size = element.size if isinstance(element.size, int) and 1 <= element.size <= 9 else 1
        elements.append(TableStyleElement(element.type, differential(element.dxf, context), size))
    return TableStyle(found.name, tuple(elements))


def differential(dxf: Any, context: Context, *, gradients: bool = False) -> DifferentialFormat:
    """An ``xlio.DifferentialFormat`` as the model's, with only what the ``<dxf>`` sets.

    A gradient fill is kept with ``gradients`` (a conditional format's, which Excel displays:
    capture ``windows/cf_stacking``), and left out otherwise (a table style's, not drawn yet).
    """
    font: dict[str, Any] = {}
    if dxf.font is not None:
        given = _children(dxf.font.source)
        if "b" in given:
            font["bold"] = bool(dxf.font.bold)
        if "i" in given:
            font["italic"] = bool(dxf.font.italic)
        if "strike" in given:
            font["strike"] = bool(dxf.font.strike)
        if "u" in given:
            underline = dxf.font.underline or "single"
            font["underline"] = underline if underline in _UNDERLINES else "single"
        if "color" in given and dxf.font.color is not None:
            font["color"] = context.color(dxf.font.color)
        if "sz" in given and isinstance(dxf.font.size, int | float) and dxf.font.size > 0:
            font["size"] = float(dxf.font.size)
        if "vertAlign" in given and dxf.font.vert_align in ("superscript", "subscript", "baseline"):
            font["vert_align"] = dxf.font.vert_align
    if dxf.number_format is not None:
        font["number_format"] = dxf.number_format
    if dxf.alignment is not None and getattr(dxf.alignment, "horizontal", None):
        font["h_align"] = dxf.alignment.horizontal
    sides: dict[str, Any] = {}
    if dxf.border is not None:
        for name in ("left", "right", "top", "bottom", "horizontal", "vertical"):
            found = side(getattr(dxf.border, name, None), context)
            if found is not None:
                sides[name] = found
    return DifferentialFormat(**font, fill=_fill(dxf.fill, context, gradients), **sides)


def _fill(part: Any, context: Context, gradients: bool) -> Fill | None:
    if part is None:
        return None
    if not hasattr(part, "pattern"):  # a gradient, read as a cell's
        return to_fill(part, context) if gradients else None
    kind = part.pattern or "solid"
    if kind == "solid":
        found = color(part.background, context, background=True)
        return Pattern("solid", found) if found is not None else None
    if kind not in TILES:
        return None
    tile = cast("PatternKind", kind)
    return Pattern(
        tile, color(part.foreground, context), color(part.background, context, background=True)
    )


def _children(element: Any) -> set[str]:
    if element is None:
        return set()
    return {child.tag.removeprefix(_MAIN).removeprefix(_STRICT_MAIN) for child in element}
