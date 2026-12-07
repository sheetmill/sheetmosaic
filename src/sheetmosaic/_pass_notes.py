"""Lay out the notes and threaded comments of the cells laid out (§4.23): ``RenderedSheet.notes``.

Only the ``excel`` mode, under ``Sheet.layout``'s ``notes`` other than ``"off"``. As captured on
both platforms (``note_marks``, ``note_boxes``): a note's mark is a right triangle in its cell's
top-right corner, its right edge on the cell's and its top a device pixel under the top gridline,
6 pt across on the Mac and 4.5 on Windows; a thread's is a flag there, 8 pt and 6, purple when
open and gray when resolved, and its placeholder note draws nothing. A note's box follows
``x:Anchor``, whose pixel is 1 pt on the Mac and 0.75 on Windows, on the cells (a hidden row has
no size, so a box across one shrinks), else its ``style``'s margins from the sheet's corner at the
style's size; a line runs from the cell to it. A box is placed on the whole sheet, the columns and
rows before the range at their own sizes (``_Lead``), and drawn as far as the range's edge: a box
the range cuts, or that has no place in it, is reported (``comment.cut``), its mark drawn.
"""

from __future__ import annotations

import bisect
import math
import re
from collections.abc import Callable
from typing import TYPE_CHECKING, Any

import xlformat

from sheetmosaic._comment_model import Comment, NoteDraw, NoteMark, ThreadedComment
from sheetmosaic._model import Column, Row
from sheetmosaic._page import MAX_COLUMN, MAX_ROW
from sheetmosaic._pass_pictures import _Axis, _default_width
from sheetmosaic._read_comments import _position
from sheetmosaic._rows import row_height

if TYPE_CHECKING:
    from sheetmosaic._layout import Draft
    from sheetmosaic._model import Sheet
    from sheetmosaic._rendered import RenderedSheet

ANCHOR_PIXEL = {"mac": 1.0, "windows": 0.75}
"""Points in an ``x:Anchor`` pixel (captured, ``note_boxes``)."""
DEVICE_PIXEL = {"mac": 0.5, "windows": 0.75}
"""A device pixel in points at zoom 100: a mark's top lies one under the cell's top gridline."""
MARK_COLOR = {
    "mac": {"note": "FF0000", "thread": "6B67DA", "resolved": "797472"},
    "windows": {"note": "FF0000", "thread": "BD67C9", "resolved": "797472"},
}
"""A mark's color (captured, ``note_marks``)."""
MARK_SIZE = {"mac": {"note": 6.0, "thread": 8.0}, "windows": {"note": 4.5, "thread": 6.0}}
"""A mark's width and height in points (captured, ``note_marks``)."""
LIMIT = 10_000_000.0
"""The farthest a box lies from the range's corner, and its largest size, in points: a style may
say 1e308 pt, which an output's pixels (four thirds of a point and more) cannot hold."""
_UNITS = {"pt": 1.0, "px": 0.75, "in": 72.0, "cm": 72 / 2.54, "mm": 72 / 25.4, "": 0.75}
_LENGTH = re.compile(r"(margin-left|margin-top|width|height)\s*:\s*([-+]?[\d.]+(?:e[-+]?\d+)?)"
                     r"\s*(pt|px|in|cm|mm)?", re.IGNORECASE)  # fmt: skip
_HEX = re.compile(r"#?([0-9a-fA-F]{6}|[0-9a-fA-F]{3})")


def notes_pass(draft: Draft) -> None:
    """Each note's and thread's mark, and the boxes the option draws."""
    sheet = draft.sheet
    option = draft.extra.get("notes_option", "off")
    if option == "off" or not draft.rows or not draft.columns:
        return
    if not sheet.comments and not sheet.threaded_comments:
        return
    if draft.mode != "excel":
        draft.extra["notes"] = _listed(draft)
        return
    platform = "windows" if sheet.platform.name == "windows" else "mac"
    shown_columns = {c.index: c for c in draft.columns if not c.hidden}
    shown_rows = {r.index: r for r in draft.rows}
    columns = _Lead(
        [(c.index, c.x_pt or 0.0, 0.0 if c.hidden else c.width_pt or 0.0) for c in draft.columns],
        _default_width(draft),
        _column_runs(draft),
        sheet.ref.min_col if sheet.ref else draft.columns[0].index,
    )
    rows = _Lead(
        [(r.index, r.y_pt or 0.0, r.height_pt or 0.0) for r in draft.rows],
        row_height(Row(1), sheet),  # an unlisted row
        [(a, b, 0.0 if row.hidden else row_height(row, sheet)) for a, b, row in sheet._lead_rows],
        sheet.ref.min_row if sheet.ref else draft.rows[0].index,
    )
    threads: dict[str, list[ThreadedComment]] = {}
    for comment in sheet.threaded_comments:
        threads.setdefault(comment.ref.upper(), []).append(comment)
    placed: list[NoteDraw] = []

    def mark_at(ref: str, kind: str) -> tuple[int, int, float, float, float] | None:
        at = _position(ref)
        if at is None:
            return None
        row, column = at[0] + 1, at[1] + 1
        cell_column, cell_row = shown_columns.get(column), shown_rows.get(row)
        if cell_column is None or cell_row is None:
            return None  # not laid out, or hidden
        size = MARK_SIZE[platform][kind]
        right = (cell_column.x_pt or 0.0) + (cell_column.width_pt or 0.0)
        return row, column, right - size, (cell_row.y_pt or 0.0) + DEVICE_PIXEL[platform], size

    for note in sheet.comments:
        if note.ref.upper() in threads and (note.author or "").startswith("tc="):
            continue  # a thread's placeholder: the thread is drawn
        found = mark_at(note.ref, "note")
        if found is None:
            continue
        row, column, left, top, size = found
        shown = option == "all" or note.visible
        box = None
        if shown or option == "hover":
            box = _box(note, columns, rows, ANCHOR_PIXEL[platform])
            if box is not None:
                x, y, w, h = box
                if x >= columns.end or y >= rows.end or x + w <= 0 or y + h <= 0:
                    box = None  # wholly outside the range laid out
                elif x < 0 or y < 0 or x + w > columns.end or y + h > rows.end:
                    draft.notes.add(
                        "comment.cut", "approximated", "not_implemented", row=row,
                        column=column, detail="drawn as far as the edge of the range laid out",
                    )  # fmt: skip
            if box is None:
                draft.notes.add(
                    "comment.cut", "omitted", "not_implemented", row=row, column=column,
                    detail="the box has no place in the range laid out; its mark is drawn",
                )  # fmt: skip
        line = None
        if box is not None:
            line = (left + size, top - DEVICE_PIXEL[platform], box[0], box[1])
        fill, stroke, width = _look(note)
        placed.append(
            NoteDraw(
                row,
                column,
                note,
                (),
                "note",
                left,
                top,
                size,
                MARK_COLOR[platform]["note"],
                box,
                shown and box is not None,
                line,
                fill,
                stroke,
                width,
                _shadow(note),
            )
        )
    for ref, comments in threads.items():
        first = next((c for c in comments if c.parent_id is None), comments[0])
        kind: NoteMark = "resolved" if first.done else "thread"
        found = mark_at(ref, "thread")
        if found is None:
            continue
        row, column, left, top, size = found
        ordered = (first, *(c for c in comments if c is not first))
        placed.append(
            NoteDraw(row, column, None, ordered, kind, left, top, size, MARK_COLOR[platform][kind])
        )
    draft.extra["notes"] = tuple(placed)


class _Lead(_Axis):
    """The range's columns or rows, those before it at their own sizes, not the default's.

    A box placed from the sheet's corner, or anchored on a cell above or left of the range, falls
    where it does on the whole sheet. ``runs`` are the sizes of the indices before ``start`` (the
    range's first index) that the file states, as ``(first, last, size)``, the others the
    default; an index from ``start`` to the first one laid out is hidden, of no size. A row Excel
    fits to its cells takes the height ``row_height`` gives it without them (its cells are not
    read: sheetmosaic's own approximation).
    """

    def __init__(
        self,
        found: list[tuple[int, float, float]],
        default: float,
        runs: list[tuple[int, int, float]],
        start: int,
    ) -> None:
        super().__init__(found, default)
        self.start = min(start, self.first)
        self.runs = [r for r in runs if r[0] < self.start]
        self.firsts = [r[0] for r in self.runs]
        self.before: list[float] = []
        """The size of the indices before each run's first, the default's between runs."""
        total, end = 0.0, 1
        for first, last, size in self.runs:
            total += (first - end) * self.default
            self.before.append(total)
            last = min(last, self.start - 1)
            total += (last - first + 1) * size
            end = last + 1
        self.origin = self._upto(self.start)
        """Where the range starts, in points from the sheet's corner."""

    def _upto(self, index: int) -> float:
        """The size of the indices from 1 to ``index``, excluded (``index`` at most ``start``)."""
        k = bisect.bisect_right(self.firsts, index - 1) - 1
        if k < 0:
            return (index - 1) * self.default
        first, last, size = self.runs[k]
        last = min(last, self.start - 1)
        if index - 1 <= last:
            return self.before[k] + (index - first) * size
        return self.before[k] + (last - first + 1) * size + (index - 1 - last) * self.default

    def _size(self, index: int) -> float:
        if index >= self.start:
            return 0.0  # hidden, before the first laid out
        k = bisect.bisect_right(self.firsts, index) - 1
        if k >= 0 and index <= self.runs[k][1]:
            return self.runs[k][2]
        return self.default

    def get(self, index: int) -> tuple[float, float]:
        if index >= self.first or index in self.at:
            return super().get(index)
        if index >= self.start:
            return 0.0, 0.0  # hidden, before the first laid out
        index = max(index, 1)
        return self._upto(index) - self.origin, self._size(index)


def _column_runs(draft: Draft) -> list[tuple[int, int, float]]:
    """The widths in points of the columns before the range, as runs of equal widths."""
    sheet = draft.sheet
    font = draft.fonts.get(sheet.normal_font)
    runs: list[tuple[int, int, float]] = []
    widths: dict[float | None, float] = {}
    for column in sheet._lead_columns:
        if column.width not in widths:
            widths[column.width] = float(
                xlformat.file_column_metrics(
                    column.width,
                    base_col_width=sheet.base_column_width,
                    default_col_width=sheet.default_column_width,
                    normal_font=font,
                    platform=sheet.platform,
                ).points
            )
        size = 0.0 if _hidden(column) else widths[column.width]
        if runs and runs[-1][1] == column.index - 1 and runs[-1][2] == size:
            runs[-1] = (runs[-1][0], column.index, size)
        else:
            runs.append((column.index, column.index, size))
    return runs


def _hidden(column: Column) -> bool:
    return column.hidden or column.width == 0


def _box(
    note: Comment, columns: _Lead, rows: _Lead, pixel: float
) -> tuple[float, float, float, float] | None:
    """A note's box in points from the range's corner.

    From its anchor on the cells, else from its style, placed from the sheet's corner.
    """
    anchor = note.anchor
    if anchor is not None and len(anchor) == 8:
        c0, dx0, r0, dy0, c1, dx1, r1, dy1 = anchor
        x0 = columns.get(c0 + 1)[0] + dx0 * pixel
        y0 = rows.get(r0 + 1)[0] + dy0 * pixel
        x1 = columns.get(c1 + 1)[0] + dx1 * pixel
        y1 = rows.get(r1 + 1)[0] + dy1 * pixel
        if x1 <= x0 or y1 <= y0:
            return None
        return x0, y0, x1 - x0, y1 - y0
    if not note.style:
        return None
    lengths = {}
    for name, number, unit in _LENGTH.findall(note.style):
        value = float(number) * _UNITS[unit.lower()]
        if math.isfinite(value):
            lengths[name.lower()] = max(-LIMIT, min(LIMIT, value))
    width, height = lengths.get("width", 0.0), lengths.get("height", 0.0)
    if width <= 0 or height <= 0:
        return None
    left = lengths.get("margin-left", 0.0) - columns.origin
    top = lengths.get("margin-top", 0.0) - rows.origin
    return left, top, width, height


def _look(note: Comment) -> tuple[str, str, float]:
    """The box's fill and line color (``RRGGBB``) and line width in points, as written.

    A color other than ``#RRGGBB`` or ``#RGB`` (a system color's name) takes Excel's default
    note look (unverified, no capture in this repository yet); a line Excel is told not to draw
    (``stroked="f"``) has no width.
    """
    attributes = note.attributes
    fill = _color(attributes.get("fillcolor"), "FFFFE1")
    stroke_attributes = note.stroke or {}
    stroke = _color(stroke_attributes.get("color") or attributes.get("strokecolor"), "000000")
    width = 0.75
    weight = stroke_attributes.get("weight") or attributes.get("strokeweight")
    if weight:
        found = re.fullmatch(r"\s*([\d.]+)\s*(pt|px|in|cm|mm)?\s*", weight, re.IGNORECASE)
        if found:
            value = float(found[1]) * _UNITS[(found[2] or "pt").lower()]
            if math.isfinite(value):
                width = min(value, 100.0)
    if attributes.get("stroked", "t").lower() in ("f", "false"):
        width = 0.0
    return fill, stroke, width


def _color(value: str | None, default: str) -> str:
    if not value:
        return default
    found = _HEX.fullmatch(value.strip().split(" ", 1)[0])
    if found is None:
        return default
    digits = found[1]
    if len(digits) == 3:
        digits = "".join(d * 2 for d in digits)
    return digits.upper()


def _shadow(note: Comment) -> bool:
    shadow = note.shadow
    return shadow is not None and shadow.get("on", "f").lower() in ("t", "true")


def _counter(sheet: Sheet, rows: Any, columns: Any) -> Callable[[str], tuple[int, int] | None]:
    """A test of whether a note's cell counts, giving its row and column.

    A cell laid out counts; read without a range, one past it too (a hidden cell inside the range
    does not, as it is not laid out: sheetmosaic's choice).
    """
    ref = sheet.ref
    whole = ref is None or ref == sheet.used_range
    shown = {(r.index, c.index) for r in rows for c in columns if not c.hidden}

    def counted(cell: str) -> tuple[int, int] | None:
        at = _position(cell)
        if at is None:
            return None
        row, column = at[0] + 1, at[1] + 1
        if (row, column) in shown:
            return row, column
        inside = (
            ref is not None
            and ref.min_row <= row <= ref.max_row
            and ref.min_col <= column <= ref.max_col
        )
        return (row, column) if whole and not inside else None

    return counted


def _counted(
    sheet: Sheet, counted: Callable[[str], tuple[int, int] | None]
) -> tuple[
    list[tuple[Comment, tuple[int, int]]], dict[str, tuple[tuple[int, int], list[ThreadedComment]]]
]:
    """The notes (a thread's placeholder left out) and the threads, by cell, that count."""
    threads: dict[str, tuple[tuple[int, int], list[ThreadedComment]]] = {}
    for comment in sheet.threaded_comments:
        found = counted(comment.ref)
        if found is not None:
            threads.setdefault(comment.ref.upper(), (found, []))[1].append(comment)
    notes = []
    for note in sheet.comments:
        if note.ref.upper() in threads and (note.author or "").startswith("tc="):
            continue
        found = counted(note.ref)
        if found is not None:
            notes.append((note, found))
    return notes, threads


def _listed(draft: Draft) -> tuple[NoteDraw, ...]:
    """The notes and threads that count, with no places, to be listed.

    In ``characters`` and ``none`` modes, where nothing is placed.
    """
    notes, threads = _counted(draft.sheet, _counter(draft.sheet, draft.rows, draft.columns))
    found = [NoteDraw(r, c, note, (), "note", 0.0, 0.0, 0.0) for note, (r, c) in notes]
    for (row, column), comments in threads.values():
        first = next((c for c in comments if c.parent_id is None), comments[0])
        ordered = (first, *(c for c in comments if c is not first))
        mark: NoteMark = "resolved" if first.done else "thread"
        found.append(NoteDraw(row, column, None, ordered, mark, 0.0, 0.0, 0.0))
    return tuple(found)


def presence(rendered: RenderedSheet) -> dict[str, list[tuple[int, int]]]:
    """The census's note codes and the cells of each, in file order.

    Laid out (under ``notes``, ``excel`` or ``characters`` mode): the notes and threads laid out.
    Else those that count (``_counter``): ``comment.off`` under ``"off"``, the two codes of what
    would be laid out under the others.
    """
    sheet = rendered.sheet
    if not sheet.comments and not sheet.threaded_comments:
        return {}
    option = rendered.extra.get("notes_option", "off")
    if option != "off":
        return {
            "comment": [(d.row, d.column) for d in rendered.notes if d.comment is not None],
            "comment.threaded": [(d.row, d.column) for d in rendered.notes if d.comment is None],
        }
    notes, threads = _counted(sheet, _counter(sheet, rendered.rows, rendered.columns))
    places = [at for _, at in notes]
    thread_places = [at for at, _ in threads.values()]
    if option == "off":
        return {"comment.off": sorted([*places, *thread_places])}
    return {"comment": places, "comment.threaded": thread_places}


def reach(sheet: Sheet, option: str) -> tuple[int, int, int, int] | None:
    """The cells the sheet's notes and threads lie on, with the anchored boxes ``option`` draws.

    First column, first row, last column and last row, 1-based, clamped to the grid; ``None``
    without one.
    """
    found = None
    threads = {c.ref.upper() for c in sheet.threaded_comments}
    places = [_position(c.ref) for c in sheet.threaded_comments]
    for note in sheet.comments:
        if note.ref.upper() in threads and (note.author or "").startswith("tc="):
            continue
        places.append(_position(note.ref))
        anchor = note.anchor
        drawn = option in ("hover", "all") or note.visible
        if drawn and anchor is not None and len(anchor) == 8:
            places.append((max(anchor[2], anchor[6]), max(anchor[0], anchor[4])))
    for at in places:
        if at is None:
            continue
        row = min(max(at[0], 0) + 1, MAX_ROW)
        column = min(max(at[1], 0) + 1, MAX_COLUMN)
        found = (column, row, column, row) if found is None else (
            min(found[0], column), min(found[1], row), max(found[2], column), max(found[3], row),
        )  # fmt: skip
    return found
