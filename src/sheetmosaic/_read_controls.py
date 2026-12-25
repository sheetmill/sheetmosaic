"""A sheet's form controls from xlio's VML shapes and ``<controls>`` entries (§4.25)."""

from __future__ import annotations

import re
from collections.abc import Callable, Mapping
from typing import Any

import xlformat
import xlio

from sheetmosaic._control_model import CheckState, Control, ControlKind
from sheetmosaic._model import CellRange
from sheetmosaic._platform import DEFAULT_REGIONAL_SETTINGS, plain_text

KINDS: dict[str, ControlKind] = {
    "Button": "button",
    "Checkbox": "check_box",
    "Radio": "option_button",
    "Drop": "drop_down",
    "List": "list_box",
    "Spin": "spinner",
    "Scroll": "scroll_bar",
    "GBox": "group_box",
    "Label": "label",
}
"""VML object types the reader reads, by the kind they are; any other (an edit box, a dialog's
frame) stays reported (``control``)."""

_CHECKED: dict[str, CheckState] = {"1": "checked", "2": "mixed", "Checked": "checked",
                                   "Mixed": "mixed"}  # fmt: skip
_CELL = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d{1,7})$")
PIXEL_EMU = {"mac": 12700, "windows": 9525}
"""EMU in a VML anchor's pixel: 1 pt on the Mac and 0.75 on Windows (captured, ``note_boxes``)."""
_COLOR = re.compile(r"^#?([0-9A-Fa-f]{6})$")
_HIDDEN = re.compile(r"visibility\s*:\s*hidden", re.I)
MAX_ITEMS = 32767
"""The most items read from a drop-down's or list box's range (Excel's own limit)."""


def read_controls(
    source: Any,
    order: Mapping[int, int],
    values: Callable[[CellRange], Mapping[tuple[int, int], Any]],
    platform: str = "windows",
    settings: xlformat.RegionalSettings = DEFAULT_REGIONAL_SETTINGS,
) -> tuple[Control, ...]:
    """The sheet's form controls, in the VML part's order.

    ``order`` gives each control's place in the drawing part (by its VML shape's number), where
    it has an entry there; ``values`` gives the cached values of a range of this sheet by row and
    column (1-based), for items and linked cells. A VML anchor becomes a two-cell anchor, its
    pixels at the size Excel gives them on ``platform`` (``PIXEL_EMU``). A control whose
    properties part is present takes its state from it; one of VML only takes its linked
    cell's value over its stored state.
    """
    vml = getattr(source, "legacy_drawing", None)
    if vml is None:
        return ()
    entries: dict[int, Any] = {}
    for entry in getattr(source, "controls", ()) or ():
        if entry.shape_id is not None:
            entries[entry.shape_id] = entry
    found = []
    for shape in vml.shapes:
        kind = KINDS.get(shape.object_type or "")
        if kind is None:
            continue
        number = _number(shape.id)
        entry = entries.get(number) if number is not None else None
        found.append(
            _control(
                kind,
                shape,
                entry,
                order.get(number or -1),
                values,
                PIXEL_EMU.get(platform, 9525),
                settings,
            )
        )
    return tuple(found)


def _number(shape_id: str | None) -> int | None:
    """A VML shape's number: ``_x0000_s1025`` is 1025."""
    match = re.search(r"_s(\d{1,9})$", shape_id or "")
    return int(match.group(1)) if match else None


def _control(
    kind: ControlKind,
    shape: Any,
    entry: Any,
    order: int | None,
    values: Callable[[CellRange], Mapping[tuple[int, int], Any]],
    pixel: int,
    settings: xlformat.RegionalSettings,
) -> Control:
    fields: dict[str, str] = {}
    multi = ""
    for name, value in shape.client_fields:
        fields.setdefault(name, value)
        if name == "MultiSel":
            multi = value
    props = entry.properties if entry is not None else None
    link = (props.fmla_link if props is not None else None) or fields.get("FmlaLink") or None
    item_range = (props.fmla_range if props is not None else None) or fields.get("FmlaRange")
    if props is not None:
        checked = _CHECKED.get(props.checked or "", "unchecked")
        sel = props.sel
        multi = props.multi_sel or ""
        value, low, high = props.val, props.min, props.max
        flat, horizontal = bool(props.no_three_d), bool(props.horiz)
    else:
        checked = _CHECKED.get(fields.get("Checked", ""), "unchecked")
        sel = _integer(fields.get("Sel"))
        value, low, high = (_integer(fields.get(k)) for k in ("Val", "Min", "Max"))
        flat = "NoThreeD" in fields or "NoThreeD2" in fields
        horizontal = "Horiz" in fields
    linked = _cell(link)
    if linked is not None and (props is None or kind == "list_box"):
        # a control of VML only shows its linked cell's value, and so does a list box with a
        # properties part (captured on Windows, controls' window items_more)
        found = values(CellRange(linked[0], linked[1], linked[0], linked[1])).get(linked)
        checked, sel, value = _linked(kind, found, checked, sel, value)
    selected = tuple(n for n in _numbers(multi) if n > 0) or ((sel,) if sel else ())
    runs = tuple((r.text, r.face, r.size, _rgb(r.color), r.bold, r.italic) for r in shape.text)
    text = "".join(r[0] for r in runs) or None
    anchor = entry.anchor if entry is not None and entry.anchor is not None else None
    if anchor is None:
        anchor = _anchor(shape.anchor, pixel)
    return Control(
        kind=kind,
        name=entry.name if entry is not None else None,
        text=text if kind in ("button", "check_box", "option_button", "group_box", "label")
        else None,
        anchor=anchor,
        checked=checked if kind in ("check_box", "option_button") else None,
        selected=selected if kind in ("drop_down", "list_box") else (),
        items=_items(item_range, values, settings) if kind in ("drop_down", "list_box") else (),
        value=value if kind in ("spinner", "scroll_bar") else None,
        minimum=low if kind in ("spinner", "scroll_bar") else None,
        maximum=high if kind in ("spinner", "scroll_bar") else None,
        linked_cell=link,
        hidden=bool(_HIDDEN.search(shape.style or "")),
        _flat=flat,
        _horizontal=horizontal,
        _runs=runs,
        _page=_integer(fields.get("Page")) if kind == "list_box" else None,
        _top=max(value or 0, 0) if kind == "list_box" else 0,
        _dx=props.dx if props is not None else None,
        _order=order,
    )  # fmt: skip


def _anchor(found: tuple[int, ...] | None, pixel: int) -> xlio.Anchor | None:
    """A VML anchor's eight numbers as the two-cell anchor they are, its pixels ``pixel`` EMU."""
    if found is None or len(found) != 8:
        return None
    c0, dx0, r0, dy0, c1, dx1, r1, dy1 = found
    return xlio.Anchor(
        "twoCell",
        from_=xlio.Marker(c0, dx0 * pixel, r0, dy0 * pixel),
        to=xlio.Marker(c1, dx1 * pixel, r1, dy1 * pixel),
    )


def _linked(
    kind: ControlKind, found: Any, checked: CheckState, sel: int | None, value: int | None
) -> tuple[CheckState, int | None, int | None]:
    """The state a linked cell's value gives a control of VML only.

    A check box's ``TRUE`` or ``FALSE``, a drop-down's item number (captured on both platforms,
    ``controls``); a list box's, a spinner's and a scroll bar's number by the same rule
    (unverified: no capture in this repository yet).
    """
    if kind in ("check_box", "option_button") and isinstance(found, bool):
        return ("checked" if found else "unchecked"), sel, value
    if isinstance(found, bool) or not isinstance(found, (int, float)) or found != found:
        return checked, sel, value
    if abs(found) > 2**31:
        return checked, sel, value
    number = int(found)
    if kind in ("drop_down", "list_box"):
        return checked, number, value
    if kind in ("spinner", "scroll_bar"):
        return checked, sel, number
    return checked, sel, value


def _rgb(text: str | None) -> str | None:
    """A text run's ``#RRGGBB`` as ``RRGGBB``; anything else (a name, a stray string) ``None``."""
    found = _COLOR.match((text or "").strip())
    return found.group(1).upper() if found else None


def _integer(text: str | None) -> int | None:
    try:
        value = int((text or "").strip())
    except ValueError:
        return None
    return value if abs(value) <= 2**31 else None


def _numbers(text: str) -> list[int]:
    return [n for n in (_integer(p) for p in text.split(",")[:MAX_ITEMS]) if n is not None]


def _cell(reference: str | None) -> tuple[int, int] | None:
    """A linked cell of this sheet, row and column; ``None`` for another sheet or a name."""
    match = _CELL.match((reference or "").strip())
    if match is None:
        return None
    try:
        cell = CellRange.parse(f"{match.group(1)}{match.group(2)}")
    except ValueError:
        return None
    return cell.min_row, cell.min_col


def _items(
    reference: str | None,
    values: Callable[[CellRange], Mapping[tuple[int, int], Any]],
    settings: xlformat.RegionalSettings,
) -> tuple[str, ...]:
    """The text of an item range's cells on this sheet, its first column top to bottom.

    A wider range's other columns are not items (unverified: no capture in this repository
    yet); ``()`` for none. A string is shown as it is, a logical value as ``TRUE`` or ``FALSE``.
    A number as General shows a whole one (unverified: no capture in this repository yet).
    """
    text = (reference or "").strip().replace("$", "")
    if not text or "!" in text:
        return ()
    try:
        area = CellRange.parse(text)
    except ValueError:
        return ()
    if area.max_row - area.min_row + 1 > MAX_ITEMS:
        return ()
    column = CellRange(area.min_row, area.min_col, area.max_row, area.min_col)
    found = values(column)
    rows = range(area.min_row, area.max_row + 1)
    return tuple(plain_text(found.get((r, area.min_col)), settings) for r in rows)
