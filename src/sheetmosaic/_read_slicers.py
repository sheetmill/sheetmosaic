"""Reading slicers and timelines: each view, its cache and its frame in the drawing (§4.26).

xlio reads the views (``Sheet.slicers``, ``Sheet.timelines``), their caches (the workbook's
``slicer_caches`` and ``timeline_caches``) and the frame each is drawn in (a drawing object whose
``slicer`` or ``timeline`` names it). A slicer's items take their texts from the field it shows in
the pivot cache of a table it filters. What cannot be read so (no frame, a cache or a field not
found, a data model's slicer) is reported (``slicer.unread``, ``timeline.unread``) and not drawn.
"""

from __future__ import annotations

import datetime as dt
from typing import Any

import xlformat

from sheetmosaic._dates import iso_serial
from sheetmosaic._notices import Collector
from sheetmosaic._platform import DEFAULT_PLATFORM, DEFAULT_REGIONAL_SETTINGS, plain_text
from sheetmosaic._slicer_model import CustomStyle, Slicer, SlicerItem, Timeline, TimelineLevel

LEVELS: tuple[TimelineLevel, ...] = ("years", "quarters", "months", "days")
"""A timeline's ``level`` as the file numbers it, 0 to 3."""
SLICER_STYLE = "SlicerStyleLight1"
TIMELINE_STYLE = "TimeSlicerStyleLight1"
"""The styles Excel draws where neither the view nor the workbook names one."""


def read_slicers(
    book: Any,
    source: Any,
    notes: Collector,
    context: Any = None,
    platform: xlformat.Platform = DEFAULT_PLATFORM,
    settings: xlformat.RegionalSettings = DEFAULT_REGIONAL_SETTINGS,
) -> tuple[tuple[Slicer, ...], tuple[Timeline, ...]]:
    """The sheet's slicers and timelines that can be drawn, in file order.

    A style the workbook defines comes with its elements (``custom``), their colors resolved
    through ``context`` (the book's ``styles.Context``).
    """
    slicers_found = tuple(getattr(source, "slicers", ()) or ())
    timelines_found = tuple(getattr(source, "timelines", ()) or ())
    if not slicers_found and not timelines_found:
        return (), ()
    frames: dict[tuple[str, str], tuple[int, Any]] = {}
    drawing = getattr(source, "drawing", None)
    for k, item in enumerate(drawing.objects if drawing is not None else ()):
        for kind in ("slicer", "timeline"):
            name = getattr(item, kind, None)
            if name:
                frames.setdefault((kind, name.lower()), (k, item))
    defaults = book.styles
    slicers = []
    caches = {c.name.lower(): c for c in getattr(book, "slicer_caches", ()) or ()}
    default_slicer = getattr(defaults.slicer_styles, "default_slicer_style", None) or SLICER_STYLE
    unread = 0
    for view in slicers_found:
        frame = frames.get(("slicer", view.name.lower()))
        cache = caches.get(view.cache.lower())
        texts = _texts(book, cache) if cache is not None and not cache.olap else None
        if frame is None or cache is None or frame[1].anchor is None or texts is None:
            unread += 1
            continue
        order, item = frame
        items = tuple(
            SlicerItem(
                _text(texts[i.index], platform, settings) if 0 <= i.index < len(texts) else "",
                i.selected, not i.no_data,
            )
            for i in cache.items
        )  # fmt: skip
        slicers.append(Slicer(
            view.name, view.caption if view.caption is not None else cache.source_name,
            view.style or default_slicer, max(1, view.column_count),
            view.row_height if view.row_height and view.row_height > 0 else 19.0,
            view.show_header, item.anchor, items, _hidden=bool(item.hidden), _order=order,
            _custom=custom(book, view.style or default_slicer, "slicer", context),
        ))  # fmt: skip
    if unread:
        notes.add("slicer.unread", "omitted", "not_implemented", count=unread)
    timelines = []
    caches_t = {c.name.lower(): c for c in getattr(book, "timeline_caches", ()) or ()}
    default_timeline = (
        getattr(defaults.timeline_styles, "default_timeline_style", None) or TIMELINE_STYLE
    )
    unread = 0
    for view in timelines_found:
        frame = frames.get(("timeline", view.name.lower()))
        cache = caches_t.get(view.cache.lower())
        if frame is None or frame[1].anchor is None or cache is None:
            unread += 1
            continue
        order, item = frame
        timelines.append(Timeline(
            view.name, view.caption if view.caption is not None else cache.source_name,
            view.style or default_timeline, LEVELS[view.level if 0 <= view.level < 4 else 2],
            _dates(cache.selection) if cache.filter_type == "dateBetween" else None,
            _dates(cache.bounds), view.show_header, view.show_selection_label,
            view.show_time_level, view.show_scrollbar, item.anchor,
            _hidden=bool(item.hidden), _order=order,
            _custom=custom(book, view.style or default_timeline, "timeline", context),
        ))  # fmt: skip
    if unread:
        notes.add("timeline.unread", "omitted", "not_implemented", count=unread)
    return tuple(slicers), tuple(timelines)


def custom(book: Any, name: str, kind: str, context: Any) -> CustomStyle | None:
    """The elements of the workbook's own slicer or timeline style ``name``, or ``None``.

    Excel saves such a style in two parts of one name (``slicer_styles`` captures what Excel
    draws of each): a table style of neither tables nor pivot tables holding the whole and the
    header (``wholeTable``, ``headerRow``), and the extension's slicer or timeline style holding
    the rest. ``None`` where the workbook defines neither, as for a built-in style or a name no
    style holds, which Excel draws in its default style.
    """
    from sheetmosaic._read_tables import differential

    if context is None:
        return None
    styles = book.styles
    listed = styles.slicer_styles if kind == "slicer" else styles.timeline_styles
    own = next((s for s in getattr(listed, "styles", ()) or () if s.name == name), None)
    table = next((s for s in styles.table_styles.styles if s.name == name), None)
    if own is None and table is None:
        return None
    return tuple(
        (str(element.type), differential(element.dxf, context))
        for part in (table, own)
        for element in getattr(part, "elements", ()) or ()
        if element.dxf is not None
    )


def _texts(book: Any, cache: Any) -> tuple[Any, ...] | None:
    """The items of the cache's field, from the pivot cache of a table it filters, or ``None``."""
    for sheet_name, table_name in cache.tables:
        try:
            tables = book[sheet_name].pivot_tables
        except (KeyError, ValueError):
            continue
        for table in tables:
            if table.name.lower() != table_name.lower():
                continue
            for found in table.cache.fields:
                if found.name == cache.source_name:
                    return tuple(found.items)
    return None


def _text(value: Any, platform: xlformat.Platform, settings: xlformat.RegionalSettings) -> str:
    """An item as its button shows it (approximated: a number or a date in its plain form).

    A text is shown as the pivot cache stores it, a group's label among them.
    """
    if value is None:
        return "(blank)"
    if isinstance(value, dt.datetime):
        serial = iso_serial(value.date().isoformat())
        assert settings.short_date is not None
        return xlformat.format_value(
            serial, settings.short_date, platform=platform, regional_settings=settings
        )
    return plain_text(value, settings)


def _dates(pair: Any) -> tuple[dt.date, dt.date] | None:
    if not pair or len(pair) != 2 or not all(isinstance(d, dt.date) for d in pair):
        return None
    first, last = pair
    return (
        first.date() if isinstance(first, dt.datetime) else first,
        last.date() if isinstance(last, dt.datetime) else last,
    )
