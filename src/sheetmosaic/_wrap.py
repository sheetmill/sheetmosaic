"""Lines of text broken at spaces to a width: one routine for cells and shapes (§4.7, §4.22)."""

from __future__ import annotations

from collections.abc import Callable


def wrap(
    text: str,
    budget: float,
    width: Callable[[int, int], float],
    *,
    space_at_break: bool = True,
) -> list[tuple[int, int]]:
    """Lines of ``text`` broken at spaces to fit ``budget`` points, as offsets into ``text``.

    The one routine for text in cells and in shapes, which differ in their measurements and in
    ``space_at_break``. ``width(start, end)`` measures a part of the text: whole-point advances
    in a cell, unrounded ones (kerned where the run says so) in a shape. Explicit line breaks are
    kept; a word wider than the budget is broken between characters. With ``space_at_break`` a
    word joins a line only if the line fits with the space after the word, when one follows: a
    cell keeps that space on the line (captured, ``text_style`` groups ``wrap`` and ``lone``,
    ``ARCHITECTURE.md`` §4.7). Without it the space at a break takes no room, as in a shape
    (captured, ``shape_text``, §4.22). A space at a break is not drawn, and neither are spaces
    that would start a line.
    """
    lines: list[tuple[int, int]] = []
    position = 0
    for paragraph in text.split("\n"):
        start = end = position  # the line so far is text[start:end]; empty when equal
        offset = position
        words = paragraph.split(" ")
        last = len(words) - 1
        for k, word in enumerate(words):
            word_start, word_end = offset, offset + len(word)
            offset = word_end + 1
            after = word_end + (space_at_break and k < last)  # with the space after, if any
            if end > start and width(start, after) > budget:
                lines.append((start, end))
                start = word_start
            elif end == start:
                start = word_start
            end = word_end
            while end - start > 1 and width(start, end) > budget:
                # a word wider than the budget: the most characters from the line's start that
                # fit, at least one; grown from the start, so a long word costs its lines'
                # lengths, not its own. A line that fits is not measured again.
                cut = 1
                while start + cut < end and width(start, start + cut + 1) <= budget:
                    cut += 1
                if start + cut >= end:
                    break
                lines.append((start, start + cut))
                start += cut
        lines.append((start, end))
        position += len(paragraph) + 1
    return lines
