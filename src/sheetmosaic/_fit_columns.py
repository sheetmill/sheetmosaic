"""The ``characters`` layout's columns, wide enough for what Excel shows in them.

Whether a cell shows its number or a run of ``#`` is decided as ``excel`` mode decides it, by
glyph widths at the column's own width (``_layout._Grid.excel_shows``). Here each column then
takes the characters that the numbers shown in it need, and what depends on a column's final
width follows: the runs of ``#``, the ``*`` fills and the texts (ARCHITECTURE.md §2.2). With a
``scale`` a count of characters decides instead (``_layout._Formatter.show`` with ``width``),
and nothing here runs.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, TypeAlias

if TYPE_CHECKING:
    from sheetmosaic._layout import _Grid, _Origin

_PLACED = ("center", "fill")
"""Alignments an indent does not move in whole characters."""

_Parts: TypeAlias = tuple[str, tuple[int, str]]
"""A number's text without its fill's copies; the fill's place in it and its character."""


def fit_columns(grid: _Grid, origins: list[_Origin], widest: int) -> set[int]:
    """Widen ``grid``'s columns to the numbers ``origins`` show; the positions widened.

    No column grows past ``widest`` characters, and a number that still does not fit is a run of
    ``#``. A merge, or a number centered across a selection, takes what its own columns need
    first, then widens them evenly by what it lacks, the narrower blocks first.
    """
    first = list(grid.widths)
    widths = list(first)
    numbers = []
    filled: dict[int, _Parts] = {}  # the few numbers whose format has a * fill, by their identity
    blocks: list[tuple[_Origin, int]] = []
    for origin in origins:
        _shrunk(origin)
        cell, shown = origin.cell, origin.shown
        if cell.kind == "text" or not shown.text:
            continue
        numbers.append(origin)
        if shown.overflow:
            continue
        text, fill = grid.formatter.parts(cell, shown)
        if fill is not None:
            filled[id(origin)] = (text, fill)
        need = _length(text) + (origin.indent if shown.align not in _PLACED else 0)
        if len(origin.cols) > 1:
            blocks.append((origin, need))
        elif need > widths[origin.cols[0]]:
            widths[origin.cols[0]] = max(widths[origin.cols[0]], min(need, widest))
    for origin, need in sorted(blocks, key=lambda b: len(b[0].cols)):
        _spread(widths, origin.cols, need - grid.gap * (len(origin.cols) - 1), widest)
    grid.set_widths(widths)
    for origin in numbers:
        _settle(origin, grid.block_width(origin.cols), filled.get(id(origin)))
    changed = {p for p, width in enumerate(widths) if width != first[p]}
    for origin in origins:
        if origin.cell.kind == "text":
            if not changed.isdisjoint(origin.cols):  # its fill and its run of # are by the width
                origin.shown.take(grid.show(origin.cell, origin.cols))
                _shrunk(origin)
            if origin.shown.overflow:
                origin.indent = 0
    return changed


def _shrunk(origin: _Origin) -> None:
    """Show what Excel draws smaller to fit; a date before the calendar's first is always ``#``."""
    shown = origin.shown
    if shown.overflow and origin.shrinks and shown.full_text.strip("#"):
        origin.show_whole()


def _length(text: str) -> int:
    """The characters drawn of a number's text: a line break its format holds is not (§4.1)."""
    return len(text) - text.count("\r") - text.count("\n")


def _spread(widths: list[int], cols: list[int], need: int, widest: int) -> None:
    """Widen ``cols`` evenly until they hold ``need`` characters together, or none can grow."""
    lack = need - sum(widths[p] for p in cols)
    while lack > 0:
        open_ = [p for p in cols if widths[p] < widest]
        if not open_:
            return
        share, more = divmod(lack, len(open_))
        for k, p in enumerate(open_):
            grown = min(widths[p] + share + (k < more), widest)
            lack -= grown - widths[p]
            widths[p] = grown


def _settle(origin: _Origin, width: int, filled: _Parts | None) -> None:
    """What a number draws in its final ``width``: its text, filled to it, or a run of ``#``."""
    shown = origin.shown
    text = filled[0] if filled else shown.text
    length = _length(text)
    if shown.overflow or length > width:
        shown.text, shown.overflow = "#" * width, True
        origin.indent = 0  # the run fills the width
        return
    origin.indent = min(origin.indent, width - length)  # a digit is never cut for an indent
    if filled:
        at, char = filled[1]
        shown.text = text[:at] + char * (width - origin.indent - length) + text[at:]
