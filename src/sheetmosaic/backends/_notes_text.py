"""Notes and threaded comments listed after a table (``Sheet.layout``'s ``notes``, §4.23).

The text, ``rich`` and Markdown outputs have no place over the cells to draw a note, so they list
the notes and threads laid out (``characters`` mode's ``RenderedSheet.notes``) after the table, by
cell: a note's text as the file holds it (its author's name too where its runs hold it), a
thread's comments in order with their authors, a resolved thread marked so.
"""

from __future__ import annotations

import re

from sheetmosaic._comment_model import NoteDraw
from sheetmosaic._model import column_letter, one_line
from sheetmosaic._rendered import RenderedSheet


def footnotes(sheet: RenderedSheet) -> list[tuple[str, str]]:
    """Each note and thread laid out as (cell, text), in row then column order."""
    ordered = sorted(sheet.notes, key=lambda d: (d.row, d.column))
    return [(f"{column_letter(d.column)}{d.row}", _text(d)) for d in ordered]


def _text(draw: NoteDraw) -> str:
    if draw.comment is not None:
        return _one("".join(span.text for span in draw.comment.text))
    said = [
        f"{_one(c.person.display_name) if c.person is not None else '?'}: {_one(c.text)}"
        for c in draw.thread
    ]
    return " | ".join(said) + (" (resolved)" if draw.mark == "resolved" else "")


def _one(text: str) -> str:
    """Text on one line: its line breaks as spaces, nothing a terminal would take as a command."""
    return one_line(re.sub(r"[\r\n]+", " ", text)).strip()
