"""Lay out a :class:`~sheetmosaic.Sheet` for one width mode: what each visible cell shows.

Each cell is formatted through xlformat at its width. Its text is then placed on a character
canvas per row, aligned, spilled into free neighbors, and clipped. The canvas is cut back into
columns and gaps, so that every column records the characters drawn in it and whose they are.
The rules and the evidence for them are in ``ARCHITECTURE.md`` §4; where characters mode must
differ from Excel, the comments say so.
"""

from __future__ import annotations

import bisect
import math
import re
import textwrap
from collections.abc import Callable
from dataclasses import dataclass, field, replace
from typing import Any

import xlformat

from sheetmosaic._comment_model import NOTES_OPTIONS, NotesOption
from sheetmosaic._conditional_model import DataBarDraw, IconDraw
from sheetmosaic._fit_columns import fit_columns
from sheetmosaic._model import Cell, CellRange, CellStyle, Column, Font, Row, Sheet
from sheetmosaic._notices import Collector, Notice, visible
from sheetmosaic._package import LimitError
from sheetmosaic._pass_borders import borders_pass
from sheetmosaic._pass_buttons import buttons_pass
from sheetmosaic._pass_conditional import bars_pass, conditional_pass
from sheetmosaic._pass_notes import notes_pass
from sheetmosaic._pass_outline import outline_pass
from sheetmosaic._pass_pictures import pictures_pass
from sheetmosaic._pass_sparklines import sparklines_pass
from sheetmosaic._pass_tables import tables_pass
from sheetmosaic._platform import (
    covers,
    current,
    estimated,
    font_face,
    lines_measured,
    measuring,
)
from sheetmosaic._rendered import (
    Alignment,
    Gap,
    Mode,
    RangeEdge,
    RenderedCell,
    RenderedColumn,
    RenderedRow,
    RenderedSheet,
)
from sheetmosaic._rows import (
    baseline_offsets,
    font_row_height,
    line_inset,
    row_height,
    script_parts,
)
from sheetmosaic._text_styles import right_to_left, vert_scale

# Characters per indent level in the characters layout: a level is three spaces of the Normal
# font (ARCHITECTURE.md §4.6), 6 pt at Calibri 11, one digit's width.
_INDENT = 1
_EXPLICIT: dict[str, Alignment] = {
    "left": "left",
    "center": "center",
    "right": "right",
    "fill": "fill",
    "justify": "justify",
    "distributed": "distributed",
    "center_across": "center",
}
_NOBODY = -1
_SPREAD = ("justify", "distributed")
_MAX_COLUMN = 16_384
_LAST_ROW = 1_048_576
_WIDEST_CHARACTERS = 255  # Excel's own limit; every character costs about 10 bytes in every row
# Excel draws no control character, and these must never reach a terminal. Line breaks stay: the
# wrapping decides what they do (§4.1).
_UNDRAWN = re.compile("[\x00-\x09\x0b\x0c\x0e-\x1f\x7f-\x9f]")


def layout(
    sheet: Sheet,
    mode: Mode = "characters",
    *,
    show_hidden: bool = False,
    scale: float = 1.0,
    max_width: int | None = None,
    range_edge: RangeEdge = "extend",
    notes: NotesOption = "off",
) -> RenderedSheet:
    """Lay out a sheet as its platform's Excel shows it; see :meth:`sheetmosaic.Sheet.layout`."""
    with measuring(sheet.platform):
        return _laid_out(
            sheet,
            mode,
            show_hidden=show_hidden,
            scale=scale,
            max_width=max_width,
            range_edge=range_edge,
            notes_option=notes,
        )


def _laid_out(
    sheet: Sheet,
    mode: Mode,
    *,
    show_hidden: bool,
    scale: float,
    max_width: int | None,
    range_edge: RangeEdge,
    notes_option: NotesOption = "off",
) -> RenderedSheet:
    if mode not in ("excel", "characters", "none"):
        raise ValueError(f"unknown width mode {mode!r}; expected 'excel', 'characters' or 'none'")
    if scale <= 0:
        raise ValueError("scale must be positive")
    if range_edge != "extend":
        raise ValueError(f"unknown range_edge {range_edge!r}; only 'extend' is available")
    if notes_option not in NOTES_OPTIONS:
        raise ValueError(
            f"unknown notes {notes_option!r}; expected 'off', 'shown', 'hover' or 'all'"
        )
    if mode == "excel" and (scale != 1.0 or max_width is not None):
        raise ValueError("scale and max_width apply to characters mode only")
    notes = Collector(sheet.name)
    draft = Draft(
        sheet,
        mode,
        [c for c in sheet.columns if show_hidden or not _column_hidden(c)],
        [r for r in sheet.rows if show_hidden or not _row_hidden(r, sheet)],
        notes,
        _Fonts(notes),
        scale,
        max_width,
    )
    draft.extra["notes_option"] = notes_option
    draft.extra["show_hidden"] = show_hidden
    if show_hidden:
        _report_shown_hidden(sheet, notes)
    for step in PASSES:
        step(draft)
    return RenderedSheet(
        sheet,
        mode,
        draft.columns,
        draft.rows,
        draft.gap,
        finish(sheet, notes, draft.kept_rows, draft.kept_columns),
        outline=draft.extra.get("outline"),
        borders=draft.extra.get("borders"),
        pictures=draft.extra.get("pictures", ()),
        shapes=draft.extra.get("shapes", ()),
        controls=draft.extra.get("controls", ()),
        slicers=draft.extra.get("slicers", ()),
        timelines=draft.extra.get("timelines", ()),
        charts=draft.extra.get("charts", ()),
        objects=draft.extra.get("objects", ()),
        sparklines=draft.extra.get("sparklines", ()),
        notes=draft.extra.get("notes", ()),
        extra={k: v for k, v in draft.extra.items() if k not in _TYPED},
        _widened=draft.widened,
    )


@dataclass(slots=True)
class Draft:
    """A layout in progress: what each pass reads and adds to."""

    sheet: Sheet
    mode: Mode
    kept_columns: list[Column]
    """The columns laid out: all of them with ``show_hidden``, else the visible ones."""
    kept_rows: list[Row]
    notes: Collector
    fonts: _Fonts
    scale: float = 1.0
    max_width: int | None = None
    columns: tuple[RenderedColumn, ...] = ()
    rows: tuple[RenderedRow, ...] = ()
    gap: int = 0
    extra: dict[str, Any] = field(default_factory=dict)
    """What features' own passes add, by feature."""
    display_styles: dict[tuple[int, int], CellStyle] = field(default_factory=dict)
    """The style a cell is displayed in where it is not its own (``RenderedCell.display_style``),
    by (row, column): a table's, stacked beneath the cell's own."""
    data_bars: dict[tuple[int, int], DataBarDraw | None] = field(default_factory=dict)
    """The data bar each cell draws, by (row, column): the highest-priority bar rule's, ``None``
    where a bar rule sheetmosaic cannot compute is highest (§4.21)."""
    icons: dict[tuple[int, int], IconDraw | None] = field(default_factory=dict)
    """The icon each cell draws, as ``data_bars``."""
    hidden_values: set[tuple[int, int]] = field(default_factory=set)
    """The cells whose value a bar or icon rule hides (``showValue="0"``): shown as no text."""
    rule_colors: set[tuple[int, int]] = field(default_factory=set)
    """The cells whose font color a conditional format sets: drawn over the color a number
    format's section gives (§4.21)."""
    widened: frozenset[int] = frozenset()
    """The columns ``characters`` mode widened to the numbers they show, by index (§2.2)."""


Pass = Callable[[Draft], None]


def _cells(draft: Draft) -> None:
    """Values through their formats, alignment, spill, merges; geometry in ``excel`` mode."""
    if draft.mode == "excel":
        from sheetmosaic._excel import lay_out

        draft.columns, draft.rows = lay_out(draft)
        return
    sheet, columns, rows = draft.sheet, draft.kept_columns, draft.kept_rows
    characters = draft.mode == "characters"
    draft.gap = gap = 1 if characters else 0
    normal_font = draft.fonts.get(sheet.normal_font) if characters else None

    def width_of(column: Column) -> int | None:
        if normal_font is None:
            return None
        metrics = column_metrics(column, sheet, normal_font)
        return _characters(metrics, draft.scale, draft.max_width)

    if sheet.ref is None or not columns or not rows:
        draft.columns = tuple(
            RenderedColumn(c.index, width_of(c), _column_hidden(c)) for c in columns
        )
        return
    before: list[Column] = []
    after: list[Column] = []
    if characters:
        before, after = _edge_columns(sheet, width_of(Column(1)) or 1)
    every = before + columns + after
    widths = [width_of(c) for c in every]
    added = set(range(len(before))) | set(range(len(before) + len(columns), len(every)))
    grid = _Grid(
        sheet,
        rows,
        every,
        widths,
        added,
        gap,
        characters,
        _Formatter(sheet, draft.notes, draft.fonts, draft.rule_colors, draft.hidden_values),
        draft.display_styles,
    )
    if normal_font is not None and _as_excel(draft):
        # Excel's own decision of what each number shows, and columns wide enough for it (§2.2).
        # A hidden column laid out (show_hidden) counts at the width the file keeps for it.
        points = [float(column_metrics(c, sheet, normal_font).points) for c in every]
        grid.units = block_units(points, sheet, normal_font)
        grid.formatter.placed = False
        grid.widest = min(draft.max_width or _WIDEST_CHARACTERS, _WIDEST_CHARACTERS)
    draft.rows, kept = grid.render()
    draft.widened = frozenset(every[p].index for p in grid.widened)
    if characters:
        widths = [*grid.widths]
    draft.columns = tuple(
        RenderedColumn(every[p].index, widths[p], _column_hidden(every[p]), p in added)
        for p in kept
    )


def _as_excel(draft: Draft) -> bool:
    """Whether Excel's own measure decides what a number shows in ``characters`` mode.

    Under a ``scale`` the widths are the caller's, and a count of characters decides (§2.2).
    ``tools/reader_snapshot.py`` answers no here to compare with releases that always counted.
    """
    return draft.scale == 1.0


_TYPED = frozenset(
    {
        "outline",
        "borders",
        "pictures",
        "shapes",
        "controls",
        "slicers",
        "timelines",
        "charts",
        "objects",
        "sparklines",
        "notes",
    }
)
"""Pass results that have a typed field of their own on ``RenderedSheet``."""

PASSES: list[Pass] = [
    tables_pass,
    conditional_pass,
    _cells,
    borders_pass,
    outline_pass,
    buttons_pass,
    bars_pass,
    pictures_pass,
    sparklines_pass,
    notes_pass,
]
"""The layout's passes, in order. A feature adds its own here: borders after the cells (they
depend on spill), chrome such as outline symbols after the geometry. Tables come first: their
bold changes text widths and spill."""


def finish(
    sheet: Sheet, notes: Collector, rows: list[Row], columns: list[Column]
) -> tuple[Notice, ...]:
    """The sheet's notices on the cells laid out, then the layout's own."""
    kept_rows = {r.index for r in rows}
    kept_columns = {c.index for c in columns}
    hidden_rows = {r.index for r in sheet.rows if r.index not in kept_rows}
    hidden_columns = {c.index for c in sheet.columns if c.index not in kept_columns}
    return tuple(visible(sheet.notices, hidden_rows, hidden_columns)) + notes.notices()


def _report_shown_hidden(sheet: Sheet, notes: Collector) -> None:
    """Hidden rows and columns kept by ``show_hidden``: shown where Excel hides them."""
    for code, count in (
        ("rows.hidden_shown", sum(1 for r in sheet.rows if _row_hidden(r, sheet))),
        ("columns.hidden_shown", sum(1 for c in sheet.columns if _column_hidden(c))),
    ):
        if count:
            notes.add(
                code,
                "approximated",
                "option",
                count=count,
                detail="shown, because show_hidden is set; Excel hides them",
            )


def check_area(sheet: Sheet, rows: int, columns: int) -> None:
    """Refuse a layout whose grid, with the columns added for spilled text, is over the limit."""
    if sheet.max_cells is not None and rows * columns > sheet.max_cells:
        raise LimitError(
            f"{rows} rows by {columns} columns, with the columns spilled text reaches, is more "
            f"than the limit of {sheet.max_cells} cells: read a smaller range"
        )


def _edge_columns(sheet: Sheet, default: int) -> tuple[list[Column], list[Column]]:
    """Empty columns past the range that spilled text may need, at the file's widths.

    Only past the edge of the used range, where the sheet is known to be empty: a range that
    cuts through the data was not read beyond its edge, so spill stops there.
    """
    ref, used = sheet.ref, sheet.used_range
    if ref is None or used is None:
        return [], []
    longest = max((len(str(c.value)) for row in sheet.cells for c in row if c.kind == "text"),
                  default=0)  # fmt: skip
    if not longest:
        return [], []
    count = longest // default + 1
    before = after = range(0)
    if ref.min_col <= used.min_col:
        before = range(max(1, ref.min_col - count), ref.min_col)
    if ref.max_col >= used.max_col:
        after = range(ref.max_col + 1, min(_MAX_COLUMN, ref.max_col + count) + 1)
    shown = [outer_column(sheet, i) for i in before], [outer_column(sheet, i) for i in after]
    return [c for c in shown[0] if not _column_hidden(c)], [
        c for c in shown[1] if not _column_hidden(c)
    ]


def outer_column(sheet: Sheet, index: int) -> Column:
    """Column ``index`` outside ``ref`` as the file states it, else at the sheet's default width.

    The last ``<col>`` naming it wins, as inside the range (``_read._columns``); a default
    width of 0 hides every column without a width of its own.
    """
    for first, last, column in reversed(sheet._outer_columns):
        if first <= index <= last:
            return Column(index, column.width, column.hidden)
    return Column(index, 0.0 if sheet.default_column_width == 0 else None)


def outer_row(sheet: Sheet, index: int) -> Row:
    """Row ``index`` outside ``ref`` as the file states it, else a default row."""
    runs = sheet._outer_rows
    at = bisect.bisect_right(runs, (index, _LAST_ROW + 1)) - 1
    if at >= 0 and runs[at][0] <= index <= runs[at][1]:
        row = runs[at][2]
        return Row(index, row.height, row.hidden, row.listed, autofit=row.autofit)
    return Row(index)


def _column_hidden(column: Column) -> bool:
    return column.hidden or column.width == 0


def _row_hidden(row: Row, sheet: Sheet) -> bool:
    """Hidden, or 0 pt high by the sheet's format (``zeroHeight``)."""
    return row.hidden or row_height(row, sheet) == 0


def column_metrics(
    column: Column, sheet: Sheet, normal_font: xlformat.Font
) -> xlformat.ColumnMetrics:
    """A column's width as the sheet's platform has it, from the width the file gives it."""
    return xlformat.file_column_metrics(
        column.width,
        base_col_width=sheet.base_column_width,
        default_col_width=sheet.default_column_width,
        normal_font=normal_font,
        platform=sheet.platform,
    )


def block_units(
    points: list[float], sheet: Sheet, normal_font: xlformat.Font
) -> Callable[[list[int]], float | None]:
    """The width in dialog units of adjacent column positions together, whose ``points`` add up.

    The function returned gives ``None`` for a block without width.
    """
    blocks: dict[tuple[int, int], float | None] = {}

    def units(cols: list[int]) -> float | None:
        key = (cols[0], cols[-1])
        if key not in blocks:
            total = sum(points[p] for p in cols)
            blocks[key] = (
                xlformat.column_metrics_from_points(
                    total, normal_font=normal_font, platform=sheet.platform
                ).width
                if total > 0
                else None
            )
        return blocks[key]

    return units


def _characters(metrics: xlformat.ColumnMetrics, scale: float, max_width: int | None) -> int:
    """A column's width in characters: Excel's Column Width dialog number, rounded.

    The dialog number is in digits of the Normal font. It is the least a column takes: one that
    shows a number of more characters is widened to it (``_fit_columns``, ARCHITECTURE.md §2.2).
    """
    chars = min(max(1, round(metrics.width * scale)), _WIDEST_CHARACTERS)
    return min(chars, max_width) if max_width else chars


@dataclass(slots=True)
class _Shown:
    """What a cell shows at a width, before placement."""

    text: str = ""
    full_text: str = ""
    overflow: bool = False
    align: Alignment = "left"
    format_color: str | None = None

    def take(self, other: _Shown) -> None:
        """Become ``other``: every holder of this one sees it."""
        self.text, self.full_text, self.overflow = other.text, other.full_text, other.overflow
        self.align, self.format_color = other.align, other.format_color


_BLANK = _Shown()
"""What a cell with no entry in ``origins``' map shows; compared with, never changed."""


_STYLES = ((False, False), (True, False), (False, True), (True, True))


def _style_name(font: Font) -> str:
    """``regular``, ``bold``, ``italic`` or ``bold italic``, as xlformat names a style."""
    return {(False, False): "regular", (True, False): "bold", (False, True): "italic"}.get(
        (font.bold, font.italic), "bold italic"
    )


class _Fonts:
    """xlformat's font for each sheetmosaic font, built once.

    A family xlformat has no glyph table for is measured in its fallback face where
    ``xlformat.fallback_font`` names one (one ``font.fallback`` notice per name and style), else
    as Calibri at the same size and style (decided, ARCHITECTURE.md §6.2), with one warning per
    family, or per style for a family measured in some styles only, given only where the font is
    measured. A family it has glyphs for but no row metrics, or no underline metrics for a font
    that draws a line, is measured as Calibri by those functions alone, with one warning per
    family and function (§6.2). A face the platform lacks is measured in the face xlformat
    substitutes for it, as Excel measures it.
    """

    def __init__(self, notes: Collector) -> None:
        self._notes = notes
        self._platform = current()
        self._fonts: dict[Font, xlformat.Font] = {}
        self._warned: set[tuple[str, str, str]] = set()
        # By identity, since every cell of a style shares its font and hashing a font costs
        # more than the lookup. Each entry holds its font, so an id is not reused while cached.
        self._by_id: dict[int, tuple[Font, xlformat.Font, bool]] = {}
        self._heights: dict[int, tuple[Font, float]] = {}
        self._bottoms: dict[int, tuple[Font, tuple[float, float, float]]] = {}
        self._insets: dict[tuple[str, float, bool, bool], tuple[float, float]] = {}

    def get(self, font: Font, *, measured: bool = True, placed: bool = True) -> xlformat.Font:
        """The font to pass to xlformat.

        ``measured`` when its glyph widths decide the layout, ``placed`` when its rows, insets
        and lines do too: what a notice reports.
        """
        hit = self._by_id.get(id(font))
        if hit is not None and hit[0] is font and (hit[2] or not measured):
            return hit[1]
        face = font_face(font, self._platform)
        known = face is not None
        if measured:
            self._check(font, face, placed)
        found = self._fonts.get(font)
        if found is None:
            name = face or "Calibri"
            # Superscript and subscript are measured at the size they are drawn (§4.13).
            size = font.size * vert_scale(font)
            found = self._fonts[font] = xlformat.Font(name, size, font.bold, font.italic)
        # Checked for the warning once it was measured, or when it needs none.
        self._by_id[id(font)] = (font, found, measured or known)
        return found

    def _check(self, font: Font, face: str | None, placed: bool) -> None:
        """Report, once per family, style and function, what ``font`` is measured by.

        ``face`` is the face its text is measured in (``_platform.drawn_face``): ``None`` for
        Calibri, reported ``font.no_metrics``; another face than the font's name for one Excel
        draws in its stead, reported ``font.fallback``.
        """
        style = drawn_style = _style_name(font)
        measured = [covers("text_width", font.name, self._platform, b, i) for b, i in _STYLES]
        if all(measured) or not any(measured):
            style = ""  # one notice for the family, unless it is measured in some styles only
        if face is None:
            self._warn(
                font.name, style, "text_width", "has no glyph table in xlformat; measured as"
            )
            return
        if face.casefold() != font.name.casefold():
            self._fallback(font.name, drawn_style, face)
        size = font.size * vert_scale(font)
        if estimated(face, size, font.bold, font.italic, self._platform):
            self._at_size(
                font.name,
                size,
                "text_width",
                "has its widths estimated from the face's proportions; a text or a line within a "
                "pixel of its column may fit or break otherwise in Excel",
            )
        if not placed:
            return
        rows = "vertical_metrics" if self._platform.name == "windows" else "row_metrics"
        bold, italic = font.bold, font.italic
        if not covers(rows, face, self._platform, bold, italic):
            self._warn(face, style, rows, "has no row metrics in xlformat; its rows measured as")
        if not covers("text_insets", face, self._platform, bold, italic):
            self._warn(face, style, "text_insets", "has no text insets in xlformat; placed as")
        lines = font.underline is not None or font.strike
        if lines and not lines_measured(face, font.size, bold, italic, self._platform):
            # a style or a size without lines: the style is named where others have them
            ruled = [covers("rule_metrics", face, self._platform, b, i) for b, i in _STYLES]
            line_style = drawn_style if any(ruled) and not all(ruled) else style
            self._warn(
                face, line_style, "rule_metrics", "has no line metrics in xlformat; its lines as"
            )

    def unfitted(self, font: Font) -> None:
        """Report a font whose wrapped text fits its row by the lines drawn (§4.7)."""
        size = font.size * vert_scale(font)
        what = "has no captured row fit in xlformat; rows of its wrapped text hold the lines drawn"
        self._at_size(font.name, size, "wrap_lines", what)

    def _at_size(self, name: str, size: float, function: str, what: str) -> None:
        """One notice a face, size and function, for what is not measured at that size."""
        key = (name.casefold(), f"{size:g}", function)
        if key in self._warned:
            return
        self._warned.add(key)
        self._notes.add(
            "font.no_metrics",
            "approximated",
            "not_implemented",
            context={"font": name, "function": function, "size": size},
            message=f"font {name!r} at {size:g} points {what}",
        )

    def _fallback(self, name: str, style: str, face: str) -> None:
        key = (name.casefold(), style, "fallback")
        if key in self._warned:
            return
        self._warned.add(key)
        self._notes.add(
            "font.fallback",
            "substituted",
            "file",
            context={"font": name, "style": style, "drawn": face},
            message=f"font {name!r} has no glyph table in xlformat; drawn and measured in its "
            f"fallback face {face!r} at the same size",
        )

    def _warn(self, name: str, style: str, function: str, what: str) -> None:
        # one notice a face and style, however the file spells it: xlformat matches names in any
        # case, and may measure a face in some styles only
        key = (name.casefold(), style, function)
        if key in self._warned:
            return
        self._warned.add(key)
        shown = name if style in ("", "regular") else f"{name} {style}"
        context = {"font": name, "function": function} | ({"style": style} if style else {})
        self._notes.add(
            "font.no_metrics",
            "approximated",
            "not_implemented",
            context=context,
            message=f"font {shown!r} {what} Calibri at the same size",
        )

    def insets(
        self, font: Font, base: xlformat.ColumnMetrics, scale: float = 1.0
    ) -> tuple[float, float]:
        """Where a cell in ``font`` starts and ends its text, from its boundaries.

        ``xlformat.text_insets`` of the cell's font at its whole size times ``scale`` (§3.6;
        shrunk text is placed by its drawn size's), a face without a glyph table as Calibri, as
        it is measured. A size xlformat has no insets for (past 72 points) takes ``base``'s, the
        Normal font's (unverified, no capture in this repository yet).
        """
        measured = self.get(font)
        if not covers("text_insets", measured.name, self._platform, font.bold, font.italic):
            measured = replace(measured, name="Calibri")
        key = (measured.name, font.size * scale, measured.bold, measured.italic)
        hit = self._insets.get(key)
        if hit is None:
            try:
                found = xlformat.text_insets(
                    replace(measured, size=font.size * scale), platform=self._platform
                )
                hit = (found.left, found.right)
            except LookupError:
                hit = (base.left_inset, base.right_inset)
            self._insets[key] = hit
        return hit

    def row_height(self, font: Font) -> float:
        """``font_row_height``, by the font's identity."""
        hit = self._heights.get(id(font))
        if hit is None or hit[0] is not font:
            hit = self._heights[id(font)] = (font, font_row_height(font))
        return hit[1]

    def bottom(self, font: Font) -> tuple[float, float, float]:
        """(bottom offset ``B`` with its accounting addition, line inset, ascent), by identity."""
        hit = self._bottoms.get(id(font))
        if hit is None or hit[0] is not font:
            if font.vert_align is not None:  # superscript and subscript (§4.13)
                above, below, inset = script_parts(font)
                hit = self._bottoms[id(font)] = (font, (below, inset, above))
            else:
                _, ascent, below = baseline_offsets(font)
                hit = self._bottoms[id(font)] = (font, (below, line_inset(font), ascent))
        return hit[1]


_MEMO_SIZE = 1 << 16
"""Formatted results a ``_Formatter`` keeps before it starts again: most cells of a sheet repeat
another's value, format and font."""


class _Formatter:
    """Formats cells through xlformat; warns once per refused format and per failing format."""

    def __init__(
        self,
        sheet: Sheet,
        notes: Collector,
        fonts: _Fonts,
        rule_colors: set[tuple[int, int]] | None = None,
        hidden: set[tuple[int, int]] | None = None,
    ) -> None:
        self._rule_colors = rule_colors or set()
        self._hidden = hidden or set()
        self._date1904 = sheet.date1904
        self._show_zeros = sheet.view.show_zeros
        self._notes = notes
        self._fonts = fonts
        self._sheet = sheet
        self._memo: dict[tuple[object, ...], xlformat.FormattedCell] = {}
        self.placed = True
        """Whether the cells are drawn in points: their fonts' rows and insets matter too."""

    def show(
        self, cell: Cell, width: int | None = None, column_width: float | None = None
    ) -> _Shown:
        """What a cell shows at ``width`` characters, ``column_width`` dialog units, or neither.

        Only ``column_width`` (excel mode) measures text, so only then do fonts xlformat does not
        measure give a warning.
        """
        explicit = _EXPLICIT.get(cell.style.h_align)
        if cell.kind == "empty" or (cell.row, cell.column) in self._hidden:
            return _Shown(align=explicit or "left")
        fmt = cell.number_format or "General"
        measured = column_width is not None
        font = self._fonts.get(cell.font, measured=measured, placed=self.placed)
        normal = self._fonts.get(self._sheet.normal_font, measured=measured)
        value = _UNDRAWN.sub("", str(cell.value)) if cell.kind == "text" else cell.value
        try:
            try:
                formatted = self._format(value, fmt, width, column_width, font, normal)
            except xlformat.FormatError:
                self._notes.add(
                    "format.refused",
                    "approximated",
                    "file",
                    row=cell.row,
                    column=cell.column,
                    context={"format": fmt},
                    message=f"number format {fmt!r} is one Excel refuses to open; shown as General",
                )
                fmt = "General"
                formatted = self._format(value, fmt, width, column_width, font, normal)
        except (ValueError, TypeError) as error:
            # A value xlformat cannot format (an infinite number from a malformed file).
            self._notes.add(
                "value.unshowable",
                "approximated",
                "file",
                row=cell.row,
                column=cell.column,
                context={"format": fmt},
                message=f"number format {fmt!r} cannot show the value {cell.value!r} "
                f"(first: {cell.coordinate}; {error}); shown as its text",
            )
            text = str(value)
            return _Shown(text, text, False, explicit or "left")
        align: Alignment = explicit or formatted.align
        if explicit is None and cell.kind == "text" and right_to_left(str(value)):
            align = "right"  # general follows the text's first strong character (§4.13)
        color = _section_rgb(formatted.color, self._sheet.palette) if formatted.color else None
        if (cell.row, cell.column) in self._rule_colors:
            color = None  # a conditional format's font color wins (capture cf_stacking)
        return _Shown(formatted.text, formatted.full_text, formatted.overflow, align, color)

    def parts(self, cell: Cell, shown: _Shown) -> tuple[str, tuple[int, str] | None]:
        """A number's text without the copies its ``*`` fill draws, and the fill.

        The fill is its place in that text and its character, or ``None`` without one.
        """
        fmt = cell.number_format or "General"
        if "*" not in fmt:
            return shown.text, None
        font = self._fonts.get(cell.font, measured=False)
        normal = self._fonts.get(self._sheet.normal_font, measured=False)
        try:
            whole = self._format(cell.value, fmt, None, None, font, normal)
        except (xlformat.FormatError, ValueError, TypeError):  # shown as General or as its text
            return shown.text, None
        if whole.fill is None:
            return shown.text, None
        (at, char), text = whole.fill, shown.text
        head, tail = whole.text[:at], whole.text[at:]
        copies = len(text) - len(whole.text)
        if copies >= 0 and text == head + char * copies + tail:
            return whole.text, whole.fill
        # a General the column shortened: what stands on its other side of the fill is whole
        if text.startswith(head):
            return head + text[at:].lstrip(char), whole.fill
        head = text.removesuffix(tail).rstrip(char)
        return head + tail, (len(head), char)

    def _format(
        self,
        value: object,
        fmt: str,
        width: int | None,
        column_width: float | None,
        font: xlformat.Font,
        normal: xlformat.Font,
    ) -> xlformat.FormattedCell:
        """``xlformat.format_cell``, remembered: it depends on its arguments alone.

        The key holds the value's class, so ``True``, ``1`` and ``1.0`` (equal in Python) are
        told apart; a negative zero (equal to zero), a zero column width (whose sign the key
        would lose too) and a value that cannot be hashed are not remembered. Only results are
        kept: a call that raises raises again.
        """
        if column_width == 0.0 or (
            isinstance(value, float) and value == 0.0 and math.copysign(1.0, value) < 0
        ):
            return self._format_now(value, fmt, width, column_width, font, normal)
        key = (value.__class__, value, fmt, width, column_width, font, normal)
        try:
            found = self._memo.get(key)
        except TypeError:  # a value that cannot be hashed
            return self._format_now(value, fmt, width, column_width, font, normal)
        if found is None:
            found = self._format_now(value, fmt, width, column_width, font, normal)
            if len(self._memo) >= _MEMO_SIZE:
                self._memo.clear()
            self._memo[key] = found
        return found

    def _format_now(
        self,
        value: object,
        fmt: str,
        width: int | None,
        column_width: float | None,
        font: xlformat.Font,
        normal: xlformat.Font,
    ) -> xlformat.FormattedCell:
        return xlformat.format_cell(
            value,
            fmt,
            width=width,
            column_width=column_width,
            font=font,
            normal_font=normal,
            date1904=self._date1904,
            show_zeros=self._show_zeros,
            platform=self._sheet.platform,
            regional_settings=self._sheet.regional_settings,
        )


@dataclass(slots=True)
class _Origin:
    """A cell whose text is drawn: a plain cell, a merge, or a center-across-selection run."""

    cell: Cell
    shown: _Shown
    rows: list[int]  # visible row positions it occupies
    cols: list[int]  # visible column positions it occupies, contiguous
    spills: bool  # may extend into free neighbors
    lines: list[str] = field(default_factory=list)
    spill: tuple[int, int] = (0, 0)
    indent: int = 0  # characters, in characters mode

    @property
    def shrinks(self) -> bool:
        """Whether shrink to fit draws the value smaller, so that it is never ``#`` (§4.13)."""
        style, align = self.cell.style, self.shown.align
        return (
            style.shrink
            and len(self.rows) == len(self.cols) == 1  # a merge is not shrunk (§4.13)
            and not (style.stacked or style.rotation)
            and align in ("left", "right", "center")
            and not (self.cell.kind == "text" and (style.wrap or style.v_align in _SPREAD))
        )

    def show_whole(self) -> None:
        """Show the value in place of its run of ``#``."""
        self.shown.text = self.shown.full_text
        self.shown.overflow = False


class _Grid:
    def __init__(
        self,
        sheet: Sheet,
        rows: list[Any],
        columns: list[Column],
        widths: list[int | None],
        added: set[int],
        gap: int,
        characters: bool,
        formatter: _Formatter,
        display: dict[tuple[int, int], CellStyle] | None = None,
        icons: dict[tuple[int, int], IconDraw | None] | None = None,
    ) -> None:
        self.sheet = sheet
        self.display = display or {}
        """Displayed styles that are not the cells' own (``Draft.display_styles``)."""
        self.icons = icons or {}
        """The icon each cell draws (``Draft.icons``): left-aligned text starts after it."""
        self.shown_cells: dict[tuple[int, int], Cell] = {}
        self.rows = rows
        self.columns = columns
        self.added = added  # positions of the empty columns added past the range
        self.added_rows: set[int] = set()  # positions of the empty rows added past the range
        self.keep: set[int] = set()  # added columns' positions a picture reaches (excel mode)
        self.empty_style = CellStyle("General", sheet.normal_font)
        self.characters = characters
        self.gap = gap
        self.formatter = formatter
        self.set_widths([w or 0 for w in widths])
        self.col_pos = {c.index: p for p, c in enumerate(columns)}
        self.row_pos = {r.index: i for i, r in enumerate(rows)}
        # excel mode, and characters mode at its own scale: the merged or single width in dialog
        # units of visible column positions, or None for a block without width (a width-0 column
        # shown with show_hidden)
        self.units: Callable[[list[int]], float | None] | None = None
        self.widest = _WIDEST_CHARACTERS
        """The characters a column may grow to, in characters mode."""
        self.widened: set[int] = set()
        """The positions of the columns widened to the numbers they show."""
        self.merge_of: dict[tuple[int, int], CellRange] = {}
        ref = sheet.ref
        if ref is not None:
            # Only inside the range read: a merge in the file can be as large as the sheet.
            for merge in sheet.merges:
                for row in range(
                    max(merge.min_row, ref.min_row), min(merge.max_row, ref.max_row) + 1
                ):
                    for col in range(
                        max(merge.min_col, ref.min_col), min(merge.max_col, ref.max_col) + 1
                    ):
                        self.merge_of[(row, col)] = merge

    def set_widths(self, widths: list[int]) -> None:
        """Take the columns' widths in characters, and where each starts."""
        self.widths = widths
        self.starts: list[int] = []
        x = 0
        for width in widths:
            self.starts.append(x)
            x += width + self.gap
        self.total = max(x - self.gap, 0)

    def cell(self, i: int, p: int) -> Cell:
        """The cell at grid position (i, p), in its displayed style."""
        if p in self.added or i in self.added_rows:
            return Cell(self.rows[i].index, self.columns[p].index, None, "empty", self.empty_style)
        return self.at(self.rows[i].index, self.columns[p].index)

    def file_cell(self, i: int, p: int) -> Cell:
        """The cell at grid position (i, p) as the file states it."""
        if p in self.added or i in self.added_rows:
            return Cell(self.rows[i].index, self.columns[p].index, None, "empty", self.empty_style)
        return self.sheet.cell(self.rows[i].index, self.columns[p].index)

    def at(self, row: int, column: int) -> Cell:
        """The cell at a sheet position inside the range, in its displayed style."""
        cell = self.sheet.cell(row, column)
        if not self.display:
            return cell
        style = self.display.get((row, column))
        if style is None:
            return cell
        shown = self.shown_cells.get((row, column))
        if shown is None:
            shown = self.shown_cells[(row, column)] = replace(cell, style=style)
        return shown

    def block_width(self, cols: list[int]) -> int:
        return sum(self.widths[p] for p in cols) + self.gap * (len(cols) - 1)

    def show(self, cell: Cell, cols: list[int]) -> _Shown:
        """What a cell shows across visible column positions ``cols``, in the grid's mode."""
        if self.characters:
            if self.units is None or cell.kind == "empty":
                return self.formatter.show(cell, width=self.block_width(cols))
            return self.fitted(cell, cols)
        if self.units is not None:
            return self.excel_shows(cell, cols) or _Shown(align="left")  # no width, no text
        return self.formatter.show(cell)

    def excel_shows(self, cell: Cell, cols: list[int]) -> _Shown | None:
        """What Excel shows of a value: its text, or the run of ``#`` for one that does not fit.

        ``None`` in columns without width.
        """
        if cell.style.rotation:
            # Excel shows angled values in full: no # and no General shortened to the column
            # (captured, rotation suite, numbers at 45 and 90 degrees).
            return self.formatter.show(cell)
        units = self.units(cols) if self.units is not None else None
        return None if units is None else self.formatter.show(cell, column_width=units)

    def fitted(self, cell: Cell, cols: list[int]) -> _Shown:
        """What a value shows in ``characters`` mode, before its columns are widened to it.

        A number shows what Excel shows. A text is placed by the characters of its columns;
        Excel hides one only under a format whose ``*`` fill it leaves no room for.
        """
        if cell.kind == "text":
            shown = self.formatter.show(cell, width=self.block_width(cols))
            if "*" in cell.number_format:
                excel = self.excel_shows(cell, cols)
                hidden = excel is not None and excel.overflow
                if hidden and not shown.overflow:
                    shown.text, shown.overflow = "#" * self.block_width(cols), True
                elif shown.overflow and not hidden:  # clipped, as any text
                    shown = self.formatter.show(cell)
            return shown
        found = self.excel_shows(cell, cols)
        if found is None:  # a column of no width, laid out by show_hidden
            found = self.formatter.show(cell)
            found.overflow = bool(found.text)
        if found.overflow:
            found.text = "#"  # Excel draws none where not one fits; a column here holds one
        return found

    # Origins ------------------------------------------------------------------------------

    def origins(self) -> tuple[list[_Origin], dict[tuple[int, int], _Shown]]:
        """Every text source, and what each visible cell shows on its own.

        A cell that shows what ``_Shown()`` holds (no text, left-aligned), as most empty cells do,
        has no entry: each reader takes a cell's entry out as it builds that cell
        (``shown.pop(position, None)``), and a cell with none shows ``_Shown()``. An empty cell's
        own alignment (an explicit ``center``, say) keeps its entry. A sheet of styled empty
        cells would otherwise hold an entry and a key for each while the output is built.
        """
        shown: dict[tuple[int, int], _Shown] = {}

        def put(position: tuple[int, int], found: _Shown) -> None:
            if found != _BLANK:
                shown[position] = found

        origins: list[_Origin] = []
        done_merges: set[CellRange] = set()
        covered_runs: set[tuple[int, int]] = set()
        # Added columns are empty by definition, and there can be thousands of them in every row.
        read = [p for p in range(len(self.columns)) if p not in self.added]
        for i, row in enumerate(self.rows):
            for p in read:
                position = (row.index, self.columns[p].index)
                merge = self.merge_of.get(position)
                cell = self.cell(i, p)
                if merge is not None:
                    if merge in done_merges:
                        continue
                    done_merges.add(merge)
                    origin = self.merge_origin(merge)
                    if origin is not None:
                        origins.append(origin)
                        anchor = (origin.cell.row, origin.cell.column)
                        shown[anchor] = origin.shown
                    continue
                if position in covered_runs:
                    put(position, self.show(cell, [p]))
                    continue
                cols = [p]
                if cell.style.h_align == "center_across" and cell.kind != "empty":
                    while cols[-1] + 1 < len(self.columns):
                        nxt = self.cell(i, cols[-1] + 1)
                        if nxt.kind != "empty" or nxt.style.h_align != "center_across":
                            break
                        if (nxt.row, nxt.column) in self.merge_of:
                            break
                        cols.append(cols[-1] + 1)
                        covered_runs.add((nxt.row, nxt.column))
                result = self.show(cell, cols)
                put(position, result)
                if result.text:
                    # A center-across run spills like centered text; a merge does not
                    # (captured, layout rows 176 to 179).
                    # Shrunk text never spills (§4.13).
                    spills = cell.kind == "text" and not cell.style.shrink
                    origins.append(_Origin(cell, result, [i], cols, spills))
        for origin in origins:
            origin.indent = origin.cell.style.indent * _INDENT
        return origins, shown

    def merge_origin(self, merge: CellRange) -> _Origin | None:
        rows = [
            self.row_pos[r] for r in range(merge.min_row, merge.max_row + 1) if r in self.row_pos
        ]
        cols = [
            self.col_pos[c] for c in range(merge.min_col, merge.max_col + 1) if c in self.col_pos
        ]
        ref = self.sheet.ref
        if not rows or not cols or ref is None or (merge.min_row, merge.min_col) not in ref:
            return None  # nothing visible, or the anchor lies outside the range read
        anchor = self.at(merge.min_row, merge.min_col)
        return _Origin(anchor, self.show(anchor, cols), rows, cols, False)

    # Rendering ----------------------------------------------------------------------------

    def render(self) -> tuple[tuple[RenderedRow, ...], list[int]]:
        """The rows, and the positions of the columns they keep."""
        origins, shown = self.origins()
        if not self.characters:
            return self.render_none(origins, shown), list(range(len(self.columns)))
        # Left to right, top to bottom: where two spills want the same free cell, the first
        # one placed takes it (a choice for characters mode, ARCHITECTURE.md §4.1: Excel draws
        # both texts over each other).
        origins.sort(key=lambda o: (o.rows[0], o.cols[0]))
        if self.units is not None:
            self.widened = fit_columns(self, origins, self.widest)
        for origin in origins:
            origin.lines = self.content_lines(origin)
        canvas = _Canvas(self, self.heights(origins))
        claimed: set[tuple[int, int]] = set()
        for number, origin in enumerate(origins):
            self.place(canvas, number, origin, claimed)
        # Keep the added columns that spilled text reached, and those between them and the range.
        # A column is reached when text is drawn in it or in a gap beside it.
        reached = [
            p
            for p in self.added
            if canvas.used(2 * p) or canvas.used(2 * p + 1) or (p > 0 and canvas.used(2 * p - 1))
        ]
        real = [p for p in range(len(self.columns)) if p not in self.added]
        low = min([*reached, real[0]])
        high = max([*reached, real[-1]])
        kept = list(range(low, high + 1))
        check_area(self.sheet, len(self.rows), len(kept))
        return canvas.rows(origins, shown, kept), kept

    def render_none(
        self, origins: list[_Origin], shown: dict[tuple[int, int], _Shown]
    ) -> tuple[RenderedRow, ...]:
        source = {(o.cell.row, o.cell.column): o for o in origins}
        result = []
        for i, row in enumerate(self.rows):
            cells = []
            for p, column in enumerate(self.columns):
                cell = self.cell(i, p)
                position = (row.index, column.index)
                merge = self.merge_of.get(position)
                anchor = (merge.min_row, merge.min_col) if merge else position
                show = shown.pop(position, None) or _Shown()
                origin = source.get(position) if anchor == position else None
                text = origin.shown.text if origin else ""
                fill = self.anchor_fill(merge) if merge else cell.fill
                cells.append(
                    RenderedCell(
                        cell=self.file_cell(i, p),
                        text=show.text,
                        full_text=show.full_text,
                        overflow=show.overflow,
                        align=show.align,
                        format_color=show.format_color,
                        merge=merge,
                        spill=(0, 0),
                        lines=(text,),
                        source=position if origin else None,
                        fill=fill,
                        font=cell.font if origin else None,
                        color=(show.format_color or cell.font.color) if origin else None,
                        display_style=cell.style,
                    )
                )
            result.append(RenderedRow(row.index, row, 1, tuple(cells), ()))
        return tuple(result)

    def anchor_fill(self, merge: CellRange) -> str | None:
        ref = self.sheet.ref
        if ref is None or (merge.min_row, merge.min_col) not in ref:
            return None
        # A merge draws its anchor's own fill, a table's beneath it not stacked (Excel refuses a
        # merge inside a table, §4.20; the HTML fill layer does the same, fill_style).
        return self.sheet.cell(merge.min_row, merge.min_col).fill

    def content_lines(self, origin: _Origin) -> list[str]:
        text = origin.shown.text
        width = self.block_width(origin.cols)
        wraps = origin.cell.kind == "text" and (
            origin.cell.style.wrap
            or origin.shown.align in ("justify", "distributed")
            or origin.cell.style.v_align in _SPREAD  # vertical justify wraps (§4.13)
        )
        if not wraps:
            # Captured (ARCHITECTURE.md §4.1): a line break in a cell without wrapping is not drawn.
            return [text.replace("\r", "").replace("\n", "")]
        origin.spills = False
        lines: list[str] = []
        for paragraph in text.replace("\r", "").split("\n"):
            lines.extend(textwrap.wrap(paragraph, max(width, 1)) or [""])
        return lines

    def heights(self, origins: list[_Origin]) -> list[int]:
        heights = [1] * len(self.rows)
        for origin in origins:
            if len(origin.rows) == 1:
                i = origin.rows[0]
                heights[i] = max(heights[i], len(origin.lines))
        for origin in origins:
            if len(origin.rows) > 1:
                have = sum(heights[i] for i in origin.rows)
                if len(origin.lines) > have:
                    heights[origin.rows[-1]] += len(origin.lines) - have
        return heights

    def free(self, i: int, p: int, claimed: set[tuple[int, int]]) -> bool:
        """Whether spilled text may enter visible column ``p`` of row ``i``.

        Hidden columns between are crossed whatever they hold (captured, ARCHITECTURE.md §4.5).
        """
        if not 0 <= p < len(self.columns) or (i, p) in claimed:
            return False
        cell = self.cell(i, p)
        return cell.kind == "empty" and (cell.row, cell.column) not in self.merge_of

    def place(
        self, canvas: _Canvas, number: int, origin: _Origin, claimed: set[tuple[int, int]]
    ) -> None:
        first, last = origin.cols[0], origin.cols[-1]
        x0 = self.starts[first]
        x1 = self.starts[last] + self.widths[last]
        width = x1 - x0
        align = origin.shown.align
        indent = origin.indent
        lines = origin.lines
        total = sum(canvas.heights[i] for i in origin.rows)
        v_align = origin.cell.style.v_align
        top = (
            0
            if v_align in ("top", "justify") or (v_align == "distributed" and len(lines) > 1)
            else (total - len(lines)) // 2
            if v_align in ("center", "distributed")
            else total - len(lines)
        )
        # Vertically justified and distributed lines spread from the top to the bottom, in
        # whole lines here (§4.13).
        spread = v_align in _SPREAD and 1 < len(lines) < total
        spills = origin.spills and len(lines) == 1 and align in ("left", "right", "center")
        for k, text in enumerate(lines):
            n = len(text)
            if align == "fill" and n:
                text = text * max(1, width // n)  # captured: whole copies only (§4.1)
                n = len(text)
                x = x0
            elif align == "right":
                x = x1 - indent - n
            elif align == "center":
                x = x0 + (width - n) // 2
            else:
                x = x0 + indent
            low, high = x0, x1
            if spills:
                # Captured (§4.1): left-aligned text takes columns to the right and right-aligned
                # to the left, one whole column at a time, as far as it needs. Centered text
                # takes a column on each side at once while it overflows either edge.
                # Captured: once one side is blocked, the other grows only as far as its own text
                # needs.
                i = origin.rows[0]
                left = right = 0
                left_open = right_open = True
                while x < low or x + n > high:
                    left_open = left_open and self.free(i, first - left - 1, claimed)
                    right_open = right_open and self.free(i, last + right + 1, claimed)
                    centered = align == "center" and left_open and right_open
                    grow_left = left_open and (x < low or centered)
                    grow_right = right_open and (x + n > high or centered)
                    if not (grow_left or grow_right):
                        break
                    if grow_left:
                        left += 1
                        claimed.add((i, first - left))
                        low = self.starts[first - left]
                    if grow_right:
                        right += 1
                        claimed.add((i, last + right))
                        high = self.starts[last + right] + self.widths[last + right]
                origin.spill = (left, right)
                if left or right:
                    # Excel draws no gridlines across the columns a spill takes.
                    span = list(range(first - left, last + right + 1))
                    canvas.claim_gaps(origin.rows, span, number)
            line = k * (total - 1) // (len(lines) - 1) if spread else top + k
            canvas.put(origin.rows, line, x, text, number, low, high)
        if len(origin.cols) > 1:
            # A merge or a center-across run is one area: no separators inside it.
            canvas.claim_gaps(origin.rows, origin.cols, number)


class _Canvas:
    """Characters and their owners, per visible row and line."""

    def __init__(self, grid: _Grid, heights: list[int]) -> None:
        self.grid = grid
        self.heights = heights
        width = grid.total
        self.chars = [[[" "] * width for _ in range(h)] for h in heights]
        slots = 2 * len(grid.widths)
        self.owner = [[[_NOBODY] * slots for _ in range(h)] for h in heights]
        self.slot = [0] * width
        for p, start in enumerate(grid.starts):
            for x in range(start, start + grid.widths[p]):
                self.slot[x] = 2 * p
            for x in range(start + grid.widths[p], min(start + grid.widths[p] + grid.gap, width)):
                self.slot[x] = 2 * p + 1

    def put(
        self, rows: list[int], line: int, x: int, text: str, number: int, low: int, high: int
    ) -> None:
        for i in rows:  # find the row holding this line of the block
            if line < self.heights[i]:
                break
            line -= self.heights[i]
        else:
            return
        chars, owner, slot = self.chars[i][line], self.owner[i][line], self.slot
        for k, char in enumerate(text):
            at = x + k
            if low <= at < high:
                chars[at] = char
                owner[slot[at]] = number

    def claim_gaps(self, rows: list[int], cols: list[int], number: int) -> None:
        for i in rows:
            for owners in self.owner[i]:
                for p in cols[:-1]:
                    if owners[2 * p + 1] == _NOBODY:
                        owners[2 * p + 1] = number

    def used(self, slot: int) -> bool:
        """Whether any line of any row draws text in a column or gap slot."""
        return any(owners[slot] != _NOBODY for lines in self.owner for owners in lines)

    def rows(
        self, origins: list[_Origin], shown: dict[tuple[int, int], _Shown], kept: list[int]
    ) -> tuple[RenderedRow, ...]:
        grid = self.grid
        by_cell = {(o.cell.row, o.cell.column): o for o in origins}
        result = []
        for i, row in enumerate(grid.rows):
            cells: list[RenderedCell] = []
            for p in kept:
                column = grid.columns[p]
                cell = grid.cell(i, p)
                position = (row.index, column.index)
                merge = grid.merge_of.get(position)
                show = shown.pop(position, None) or _Shown()
                start, width = grid.starts[p], grid.widths[p]
                lines = tuple("".join(chars[start : start + width]) for chars in self.chars[i])
                owner = self._owner(i, 2 * p)
                origin = origins[owner] if owner != _NOBODY else None
                own = by_cell.get(position)
                cells.append(
                    RenderedCell(
                        cell=grid.file_cell(i, p),
                        text=show.text,
                        full_text=show.full_text,
                        overflow=show.overflow,
                        align=show.align,
                        format_color=show.format_color,
                        merge=merge,
                        spill=own.spill if own else (0, 0),
                        lines=lines,
                        source=(origin.cell.row, origin.cell.column) if origin else None,
                        fill=grid.anchor_fill(merge) if merge else cell.fill,
                        font=origin.cell.font if origin else None,
                        color=_ink(origin),
                        display_style=cell.style,
                    )
                )
            gaps = []
            for k in range(len(cells) - 1):
                p = kept[k]
                start = grid.starts[p] + grid.widths[p]
                owner = self._owner(i, 2 * p + 1)
                origin = origins[owner] if owner != _NOBODY else None
                gap_lines = tuple(
                    "".join(chars[start : start + grid.gap])
                    if owners[2 * p + 1] != _NOBODY
                    else None
                    for chars, owners in zip(self.chars[i], self.owner[i], strict=True)
                )
                left, right = cells[k].fill, cells[k + 1].fill
                gaps.append(
                    Gap(
                        gap_lines,
                        left if left == right else None,
                        origin.cell.font if origin else None,
                        _ink(origin),
                    )
                )
            result.append(RenderedRow(row.index, row, self.heights[i], tuple(cells), tuple(gaps)))
        return tuple(result)

    def _owner(self, i: int, slot: int) -> int:
        for owners in self.owner[i]:
            if owners[slot] != _NOBODY:
                return owners[slot]
        return _NOBODY


def _ink(origin: _Origin | None) -> str | None:
    if origin is None:
        return None
    return origin.shown.format_color or origin.cell.font.color


def _section_rgb(color: str, palette: tuple[str, ...] | None) -> str | None:
    """A number format's section color as drawn: ``[ColorN]`` from the workbook's palette."""
    try:
        return xlformat.section_rgb(color, palette)
    except (KeyError, ValueError):  # not a section color xlformat knows
        return None
