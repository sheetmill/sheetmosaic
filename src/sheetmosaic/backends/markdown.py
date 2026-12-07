"""Markdown tables (GitHub Flavored Markdown pipe tables)."""

from __future__ import annotations

import re
from itertools import groupby
from typing import Literal, TextIO
from urllib.parse import quote

from sheetmosaic._hyperlink import external_url
from sheetmosaic._notices import Support
from sheetmosaic._rendered import Mode, RenderedCell, RenderedSheet
from sheetmosaic._runs import drawn_spans
from sheetmosaic._runs_model import TextSpan
from sheetmosaic.backends import _support
from sheetmosaic.backends._notes_text import footnotes

_RULE = {"right": "---:", "center": ":---:"}
# What makes text act as markup inside a table cell, which holds inline content only, so line-start
# markers such as # and > are inert. $ is GitHub's math, @ its mentions.
_MARKUP = re.compile(r"[\\`*_\[\]<&~|$@]")
# GFM's bare autolinks. An email address stays one in cmark-gfm whatever is escaped: the same text,
# as a mailto: link.
_AUTOLINK = re.compile(r"(?i)\b(?:(?:https?|ftp|mailto|xmpp)(?=:)|www(?=\.))")
# What a link destination keeps as it is; everything else is percent-encoded, so that no
# parenthesis, angle bracket, pipe, space or backslash ends it, and & is written as an entity.
_DESTINATION_SAFE = "/:?#@!$&'*+,;=%-._~"


class MarkdownBackend:
    """A pipe table in ``none`` mode.

    A Markdown table needs a header row. By default the sheet's first visible row is the header;
    ``header="letters"`` uses the column letters instead and keeps every row in the body. Each
    column's alignment in the separator row follows the first body row's cell. Merges and
    widths cannot be shown: a merged range's text is in its anchor cell. A link to a web page or
    an e-mail address is a Markdown link, ``[text](url)``; other links are plain text.

    Args:
        header: ``"first"`` (the first row) or ``"letters"`` (column letters).
        emphasis: Mark bold and italic cells with ``**`` and ``*``, and the bold and italic runs
            of a cell's rich text.
        local_links: Also link ``file:`` URLs and relative, UNC and drive-letter paths, which
            Excel follows. Off by default: such links point into the viewer's own files, they
            reveal the paths the workbook names, and a target starting with ``//`` names a
            network host.
    """

    name = "markdown"
    mode: Mode = "none"

    def __init__(
        self,
        header: Literal["first", "letters"] = "first",
        *,
        emphasis: bool = False,
        local_links: bool = False,
    ) -> None:
        if header not in ("first", "letters"):
            raise ValueError("header must be 'first' or 'letters'")
        self.header = header
        self.emphasis = emphasis
        self.local_links = local_links

    @property
    def support(self) -> dict[str, Support]:
        """What this output shows of each feature the census finds (``backends/_support.py``)."""
        return _support.markdown(
            emphasis=self.emphasis, letters=self.header == "letters", local_links=self.local_links
        )

    def render(self, sheet: RenderedSheet, out: TextIO, /) -> None:
        """Write the table; nothing for a sheet without visible cells."""
        rows = [list(row.cells) for row in sheet.rows]
        if not rows or not sheet.columns:
            return
        if self.header == "letters":
            head = [c.letter for c in sheet.columns]
            body = rows
        else:
            head = [self.cell_text(cell) for cell in rows[0]]
            body = rows[1:]
        out.write(_line(head))
        first = body[0] if body else rows[0]
        out.write(_line([_RULE.get(cell.align, "---") for cell in first]))
        for row in body:
            out.write(_line([self.cell_text(cell) for cell in row]))
        listed = footnotes(sheet)
        if listed:
            out.write("\n")
            for cell, said in listed:
                out.write(f"- {cell}: {_escape(said)}\n")

    def cell_text(self, cell: RenderedCell) -> str:
        """A cell's text escaped for a table cell, with emphasis if asked for.

        With emphasis, a cell with rich-text runs marks each run's bold and italic (§4.16).
        """
        spans = drawn_spans(cell.cell, cell.lines[0]) if self.emphasis else None
        text = _runs(spans) if spans else _inline(cell.lines[0])
        link = cell.cell.hyperlink
        if link is not None and text and cell.cell.kind != "empty":
            url = external_url(link, self.local_links)
            if url is not None:
                text = f"[{text}]({_destination(url)})"
        if self.emphasis and not spans and text.strip() and cell.font is not None:
            if cell.font.italic:
                text = f"*{text}*"
            if cell.font.bold:
                text = f"**{text}**"
        return text


def _inline(text: str) -> str:
    """Text escaped for a table cell, its line breaks as ``<br>``."""
    # A lone carriage return is no line break in Excel (§4.1), and would end the table's row.
    text = text.replace("\r\n", "\n").replace("\r", "")
    return _escape(text).replace("\n", "<br>")


def _runs(spans: tuple[TextSpan, ...]) -> str:
    """Rich text with each run's bold and italic as emphasis.

    The markers go inside a run's leading and trailing whitespace, where CommonMark would not
    take them; adjacent runs alike in both are marked together.
    """
    result = []
    for (bold, italic), group in groupby(spans, lambda s: (s.font.bold, s.font.italic)):
        text = "".join(span.text for span in group)
        core = text.strip()
        marker = "*" * (italic + 2 * bold)
        if not marker or not core:
            result.append(_inline(text))
            continue
        start = text.index(core)
        result.append(
            _inline(text[:start])
            + marker
            + _inline(core)
            + marker
            + _inline(text[start + len(core) :])
        )
    return "".join(result)


def _line(cells: list[str]) -> str:
    return "| " + " | ".join(cells) + " |\n"


def _destination(url: str) -> str:
    """A URL as a link destination that a CommonMark or GFM renderer takes whole."""
    return quote(url, safe=_DESTINATION_SAFE).replace("&", "&amp;")


def _escape(text: str) -> str:
    """Text that a CommonMark or GFM renderer shows literally, whether it allows HTML or not."""
    escaped = _MARKUP.sub(lambda m: "\\" + m[0], text)
    return _AUTOLINK.sub(lambda m: f"{m[0]}\\", escaped)
