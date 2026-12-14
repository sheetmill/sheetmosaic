"""Slicers and timelines: the read model's types and the layout's (§4.26)."""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Literal

if TYPE_CHECKING:
    import xlio

    from sheetmosaic._rendered import TextRun
    from sheetmosaic._shape_model import PathDraw
    from sheetmosaic._table_model import DifferentialFormat

TimelineLevel = Literal["years", "quarters", "months", "days"]
"""The periods a timeline shows."""


@dataclass(frozen=True, slots=True)
class SlicerItem:
    """One button of a slicer, as its cache stores it.

    Attributes:
        text: The item's text, as its field's pivot cache holds it.
        selected: The item is chosen.
        has_data: The item has data under the other filters of the tables the slicer filters
            (the cache's ``nd`` unset).
    """

    text: str
    selected: bool
    has_data: bool


@dataclass(frozen=True, slots=True)
class Slicer:
    """A slicer on the sheet, with the states Excel shows as the sheet opens (§4.26).

    Excel shows the item states and their order as the slicer's cache stores them (captured on
    both platforms, ``slicers``).

    Attributes:
        name: Its name, which its frame in the drawing names too.
        caption: Its header's text.
        style: Its slicer style's name as the workbook names it: one of Excel's built-in styles
            (``"SlicerStyleLight1"``) or a custom style's own name; the workbook's default style
            where the slicer names none, else ``"SlicerStyleLight1"``.
        columns: Its buttons' columns.
        button_height: The height of its buttons in points (Excel's own 19 where the file has
            none).
        show_header: Its header shown.
        anchor: Where it is: its frame's anchor in the drawing.
        items: Its buttons, in the order its cache stores them.
    """

    name: str
    caption: str
    style: str
    columns: int
    button_height: float
    show_header: bool
    anchor: xlio.Anchor
    items: tuple[SlicerItem, ...] = ()
    _hidden: bool = field(default=False, repr=False, compare=False)
    """Its frame hidden: not drawn."""
    _order: int | None = field(default=None, repr=False, compare=False)
    """Its frame's place among the drawing's objects."""
    _custom: CustomStyle | None = field(default=None, repr=False, compare=False)
    """Its style's elements where the workbook defines the style; ``None`` for a built-in one."""


@dataclass(frozen=True, slots=True)
class Timeline:
    """A timeline on the sheet, with the selection Excel shows as the sheet opens (§4.26).

    Attributes:
        name: Its name, which its frame in the drawing names too.
        caption: Its header's text.
        style: Its timeline style's name as the workbook names it: one of Excel's built-in
            styles (``"TimeSlicerStyleLight1"``) or a custom style's own name; the workbook's
            default style where the timeline names none, else ``"TimeSlicerStyleLight1"``.
        level: The periods it shows.
        selection: The first and last day chosen, both inclusive, as the file has them; ``None``
            where nothing is chosen.
        bounds: The first day it runs from, inclusive, and the day it runs to, exclusive, as the
            file has them; ``None`` where the file states none.
        show_header: Its header shown.
        show_selection_label: The label of the dates chosen shown.
        show_time_level: The choice of periods shown.
        show_scrollbar: Its scroll bar shown.
        anchor: Where it is: its frame's anchor in the drawing.
    """

    name: str
    caption: str
    style: str
    level: TimelineLevel
    selection: tuple[dt.date, dt.date] | None
    bounds: tuple[dt.date, dt.date] | None
    show_header: bool
    show_selection_label: bool
    show_time_level: bool
    show_scrollbar: bool
    anchor: xlio.Anchor
    _hidden: bool = field(default=False, repr=False, compare=False)
    """Its frame hidden: not drawn."""
    _order: int | None = field(default=None, repr=False, compare=False)
    """Its frame's place among the drawing's objects."""
    _custom: CustomStyle | None = field(default=None, repr=False, compare=False)
    """Its style's elements where the workbook defines the style; ``None`` for a built-in one."""


@dataclass(frozen=True, slots=True)
class SlicerDraw:
    """A slicer placed and resolved for an output to draw (§4.26).

    In points from the rendered range's top-left corner, as Excel draws it on the sheet's
    platform (captured, ``slicers`` and ``windows/slicers``).

    Attributes:
        slicer: The slicer.
        left: Its box's left edge.
        top: Its box's top edge.
        width: Its box's width.
        height: Its box's height.
        parts: What it draws, back to front, in points from its box's top-left corner: its
            face and frame, its header's line, each button's face and border.
        text: Its caption and its buttons' texts, as runs in sheet points, each clipped to its
            button or header.
    """

    slicer: Slicer
    left: float
    top: float
    width: float
    height: float
    parts: tuple[PathDraw, ...] = ()
    text: tuple[TextRun, ...] = ()


@dataclass(frozen=True, slots=True)
class TimelineDraw:
    """A timeline placed and resolved for an output to draw (§4.26).

    As :class:`SlicerDraw` (captured, ``timelines`` and ``windows/timelines``).

    Attributes:
        timeline: The timeline.
        left: Its box's left edge.
        top: Its box's top edge.
        width: Its box's width.
        height: Its box's height.
        parts: What it draws, back to front, in points from its box's top-left corner: its
            face and frame, its header's line, the period tiles and the selection, its scroll
            bar.
        text: Its caption, the selection's label, the level's name and the period labels, as
            runs in sheet points.
    """

    timeline: Timeline
    left: float
    top: float
    width: float
    height: float
    parts: tuple[PathDraw, ...] = ()
    text: tuple[TextRun, ...] = ()


CustomStyle = tuple[tuple[str, "DifferentialFormat"], ...]
"""A custom slicer or timeline style's elements as the workbook defines them (private): each
element's type (``wholeTable``, ``headerRow`` from its table style; ``selectedItemWithData``,
``selectedTimeBlock``, ... from the extension's style) and its format."""
