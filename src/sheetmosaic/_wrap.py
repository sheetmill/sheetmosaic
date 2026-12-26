"""Lines of text broken at spaces to a width: one routine for cells and shapes (§4.7, §4.22)."""

from __future__ import annotations

from collections.abc import Callable


def wrap(
    text: str,
    budget: float,
    width: Callable[[int, int], float],
) -> list[tuple[int, int]]:
    """Lines of ``text`` broken at spaces to fit ``budget`` points, as offsets into ``text``.

    The one routine for text in cells and in shapes, which differ in their measurements.
    ``width(start, end)`` measures a part of the text: whole-point advances in a cell, unrounded
    ones (kerned where the run says so) in a shape. Explicit line breaks are kept; a word wider
    than the budget is broken between characters. The space at a break takes no room: a word joins
    a line if the line up to the word fits (captured in cells, ``line_spaces``, ``ARCHITECTURE.md``
    §4.7, and in shapes, ``shape_text``, §4.22). It is not drawn, and neither are spaces that would
    start a line.
    """
    lines: list[tuple[int, int]] = []
    position = 0
    for paragraph in text.split("\n"):
        start = end = position  # the line so far is text[start:end]; empty when equal
        offset = position
        words = paragraph.split(" ")
        for word in words:
            word_start, word_end = offset, offset + len(word)
            offset = word_end + 1
            if end > start and width(start, word_end) > budget:
                if not word:  # spaces past the budget start no line, a text's last ones either
                    continue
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
