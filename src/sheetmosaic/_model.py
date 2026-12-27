"""The source model: what a worksheet says, before any layout.

Everything here is immutable. Coordinates are 1-based, as in Excel. Colors are
``RRGGBB`` strings, or ``None`` for Excel's automatic color.
"""

from __future__ import annotations

import re
import warnings
from collections.abc import Iterator, Mapping
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any, Literal, TypeAlias

import xlformat
from xlformat import ExcelError

from sheetmosaic._fill_border_model import Borders, Fill
from sheetmosaic._hyperlink import Hyperlink
from sheetmosaic._outline_model import Outline
from sheetmosaic._platform import DEFAULT_PLATFORM, DEFAULT_REGIONAL_SETTINGS, regional
from sheetmosaic._view_model import SheetView

if TYPE_CHECKING:
    from sheetmosaic._chart_model import Chart
    from sheetmosaic._comment_model import Comment, NotesOption, ThreadedComment
    from sheetmosaic._conditional_model import ConditionalRule
    from sheetmosaic._control_model import Control
    from sheetmosaic._filter_model import AutoFilter
    from sheetmosaic._notices import Notice
    from sheetmosaic._picture_model import Conversions, Picture
    from sheetmosaic._pivot_model import PivotPaint
    from sheetmosaic._rendered import Mode, RangeEdge, RenderedSheet, SpillEdge
    from sheetmosaic._runs_model import TextSpan
    from sheetmosaic._shape_model import Shape
    from sheetmosaic._slicer_model import Slicer, Timeline
    from sheetmosaic._sparkline_model import SparklineGroup
    from sheetmosaic._table_model import Table, TableStyle

CellKind: TypeAlias = Literal["empty", "number", "text", "bool", "error"]
HorizontalAlignment: TypeAlias = Literal[
    "general", "left", "center", "right", "fill", "justify", "distributed", "center_across"
]
VerticalAlignment: TypeAlias = Literal["top", "center", "bottom", "justify", "distributed"]
SheetState: TypeAlias = Literal["visible", "hidden", "very_hidden"]
VerticalTextPosition: TypeAlias = Literal["superscript", "subscript"]
ReadingOrder: TypeAlias = Literal[0, 1, 2]


_NOT_ON_A_LINE = re.compile("[\x00-\x1f\x7f-\x9f\ud800-\udfff]")


def one_line(text: str) -> str:
    """Text from a workbook, a file name or a client, safe to print on one line of a terminal.

    No control character, C0 or C1, which a terminal would take as a command, and no line break,
    which could forge a line of output. Lone surrogates go too, since they cannot be encoded.
    """
    return _NOT_ON_A_LINE.sub("", text)


CellValue: TypeAlias = bool | int | float | str | ExcelError | None
"""A cached cell value. Dates are serial numbers; an error is an :class:`xlformat.ExcelError`:
its text and Excel's ``ERROR.TYPE`` number, not a ``str`` and never equal to its text (test
``Cell.kind == "error"``; ``str()`` gives the text)."""

_REF = re.compile(r"^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$")


@dataclass(frozen=True, slots=True, order=True)
class CellRange:
    """A rectangle of cells, given by its first and last row and column (inclusive)."""

    min_row: int
    min_col: int
    max_row: int
    max_col: int

    def __post_init__(self) -> None:
        if not (1 <= self.min_row <= self.max_row and 1 <= self.min_col <= self.max_col):
            raise ValueError(f"not a cell range: {self!r}")

    @classmethod
    def parse(cls, ref: str) -> CellRange:
        """Parse an A1-style reference such as ``"B2"`` or ``"A1:H40"``.

        Raises:
            ValueError: ``ref`` is not a cell or a range of cells.
        """
        first, sep, last = ref.strip().partition(":")
        start = _parse_cell(first, ref)
        end = _parse_cell(last, ref) if sep else start
        return cls(
            min(start[0], end[0]),
            min(start[1], end[1]),
            max(start[0], end[0]),
            max(start[1], end[1]),
        )

    def __str__(self) -> str:
        first = f"{column_letter(self.min_col)}{self.min_row}"
        if (self.min_row, self.min_col) == (self.max_row, self.max_col):
            return first
        return f"{first}:{column_letter(self.max_col)}{self.max_row}"

    @property
    def rows(self) -> int:
        """Number of rows."""
        return self.max_row - self.min_row + 1

    @property
    def columns(self) -> int:
        """Number of columns."""
        return self.max_col - self.min_col + 1

    def __contains__(self, position: object) -> bool:
        if not isinstance(position, tuple) or len(position) != 2:
            return False
        row, col = position
        return bool(self.min_row <= row <= self.max_row and self.min_col <= col <= self.max_col)

    def intersects(self, other: CellRange) -> bool:
        """Whether the two ranges share at least one cell."""
        return not (
            other.max_row < self.min_row
            or other.min_row > self.max_row
            or other.max_col < self.min_col
            or other.min_col > self.max_col
        )

    def intersection(self, other: CellRange) -> CellRange | None:
        """The cells the two ranges share, or ``None``."""
        if not self.intersects(other):
            return None
        return CellRange(
            max(self.min_row, other.min_row),
            max(self.min_col, other.min_col),
            min(self.max_row, other.max_row),
            min(self.max_col, other.max_col),
        )


def column_letter(index: int) -> str:
    """The letters of a 1-based column index: 1 is ``A``, 27 is ``AA``."""
    letters = ""
    while index > 0:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def column_index(letters: str) -> int:
    """The 1-based index of a column's letters, in either case."""
    index = 0
    for char in letters.upper():
        index = index * 26 + ord(char) - 64
    return index


def _parse_cell(text: str, ref: str) -> tuple[int, int]:
    match = _REF.match(text.strip())
    if match is None:
        raise ValueError(f"not a cell reference: {ref!r}")
    row = int(match[2])
    col = column_index(match[1])
    if not (1 <= row <= 1_048_576 and 1 <= col <= 16_384):
        raise ValueError(f"outside the sheet: {ref!r}")
    return row, col


@dataclass(frozen=True, slots=True)
class Font:
    """A cell's font. ``color`` is ``RRGGBB``, or ``None`` for automatic.

    ``color`` and ``theme_color`` mirror Excel's ``Font.Color`` and ``Font.ThemeColor``: the color
    Excel draws, and the theme color the file names for it, if any.
    """

    name: str
    size: float
    bold: bool = False
    italic: bool = False
    underline: str | None = None
    """``None``, or the file's underline style: ``single``, ``double``, ``singleAccounting``,
    ``doubleAccounting``."""
    strike: bool = False
    color: str | None = None
    """The color Excel draws, ``RRGGBB`` (a theme color resolved through the workbook's theme, its
    tint applied), or ``None`` for automatic."""
    vert_align: VerticalTextPosition | None = None
    """``superscript`` or ``subscript``: the whole cell's text drawn smaller (about two thirds of
    the size), raised or lowered (``ARCHITECTURE.md`` §4.13); ``None`` on the baseline."""
    scheme: Literal["major", "minor"] | None = None
    """The font scheme the file gives, ``major`` (headings) or ``minor`` (body) for a theme font,
    whose ``name`` is then the theme's typeface (§4.14); ``None`` for a font named for itself."""
    stored_name: str | None = None
    """The name the file stores, when Excel draws another (a theme font); else ``None``."""
    theme_color: int | None = None
    """The theme color ``color`` comes from, tinted or not, by the index the file uses (0 light 1,
    1 dark 1, 2 light 2, 3 dark 2, then the accents and links); ``None`` for any other color."""
    family: int | None = None
    """The font's family class as the file gives it (``<family>``: 1 Roman, 2 Swiss, 3 Modern, 4
    Script, 5 Decorative), or ``None``. On Windows ``xlformat.fallback_font`` names the face for
    a name it has no table for by it (``ARCHITECTURE.md`` §6.2)."""
    charset: int | None = None
    """The font's character set as the file gives it (``<charset>``: 0 ANSI, 2 symbol, 128
    Shift-JIS, ...), or ``None``."""


@dataclass(frozen=True, slots=True)
class CellStyle:
    """Everything a cell's style index resolves to; shared by every cell with that style."""

    number_format: str
    font: Font
    fill: str | None = None
    fill_spec: Fill | None = None
    """The fill itself (:class:`Pattern` or :class:`Gradient`); ``fill`` is its one color."""
    borders: Borders | None = None
    """The cell's border sides and diagonals, as the file states them."""
    h_align: HorizontalAlignment = "general"
    v_align: VerticalAlignment = "bottom"
    wrap: bool = False
    indent: int = 0
    shrink: bool = False
    """Whether text too wide for the cell is drawn smaller, in steps (shrink to fit, §4.13)."""
    reading_order: ReadingOrder = 0
    """The file's ``readingOrder``, 0 from the text (context), 1 left to right, 2 right to left."""
    justify_last_line: bool = False
    """``justifyLastLine`` of distributed text; Excel draws no difference (§4.13)."""
    rotation: int = 0
    """Degrees counterclockwise from -90 to 90, read from the file's ``textRotation``, which
    stores -1 to -90 as 91 to 180 (§4.17). 0 for horizontal and for stacked text."""
    stacked: bool = False
    """Whether the text is stacked, one character a line (``textRotation`` 255, §4.17)."""


@dataclass(frozen=True, slots=True)
class Cell:
    """One cell: the value Excel shows on opening and the resolved style."""

    row: int
    column: int
    value: CellValue
    """The value Excel shows on opening, which is the cached value as Excel reads it, or the one
    xlrecalc computes where Excel recalculates (``recalc_on_load``). A number is an ``int`` when
    it is whole and below 2**53 in magnitude, else a ``float`` (Excel stores every number as a
    double); text is a ``str``, ``_xHHHH_`` escapes decoded; an error an
    :class:`xlformat.ExcelError` with the ``ERROR.TYPE`` the file's form or the computation gives
    (``#CALC!`` 14 or 15)."""
    kind: CellKind
    style: CellStyle
    hyperlink: Hyperlink | None = None
    """The cell's link, from a ``<hyperlink>`` element or a ``HYPERLINK()`` formula."""
    runs: tuple[TextSpan, ...] | None = None
    """The text's rich-text runs, each in its own font, or ``None`` when the text has none or
    every run is in the cell's font; ``value`` holds their text joined (§4.16)."""

    @property
    def number_format(self) -> str:
        """The cell's number format string."""
        return self.style.number_format

    @property
    def font(self) -> Font:
        """The cell's font."""
        return self.style.font

    @property
    def fill(self) -> str | None:
        """Background color of a pattern fill, ``RRGGBB``, or ``None``."""
        return self.style.fill

    @property
    def coordinate(self) -> str:
        """The A1-style coordinate, such as ``"C7"``."""
        return f"{column_letter(self.column)}{self.row}"


@dataclass(frozen=True, slots=True)
class Column:
    """A column's width as stored in the file, and whether it is hidden.

    ``width`` is in the file's units (ECMA-376 ``<col width>``, padding included), or ``None``
    when the column has the sheet's default width.
    """

    index: int
    width: float | None = None
    hidden: bool = False
    outline_level: int = 0
    """The column's outline level, 0 (not grouped) to 7."""
    collapsed: bool = False
    """The file marks it as the summary column of a collapsed group."""

    @property
    def letter(self) -> str:
        """The column letter, such as ``"C"``."""
        return column_letter(self.index)


@dataclass(frozen=True, slots=True)
class Row:
    """A row's height in points, or ``None`` for the sheet's default, and whether it is hidden.

    An ``autofit`` row has no ``height`` and is fitted to its cells even under a custom default.

    Raises:
        ValueError: ``autofit`` with a ``height``.
    """

    index: int
    height: float | None = None
    hidden: bool = False
    listed: bool = False
    """Whether the file has a ``<row>`` element for it, which decides its default height in some
    sheet formats (``ARCHITECTURE.md`` §4.7)."""
    outline_level: int = 0
    """The row's outline level, 0 (not grouped) to 7."""
    collapsed: bool = False
    """The file marks it as the summary row of a collapsed group."""
    autofit: bool = False
    """Excel fits the row to its cells when it opens the file (AutoFit Row Height), even when the
    sheet sets a custom default height: the file stores a height without ``customHeight``, which
    Excel ignores, so ``height`` is ``None``. A ``listed`` row with no stored height is fitted
    anyway unless the sheet sets a custom default height (``<sheetFormatPr customHeight="1">``),
    so this matters only there (``ARCHITECTURE.md`` §4.7).

    Where the fit needs a face xlformat has no row metrics for, sheetmosaic cannot compute what
    Excel shows, and lays the row out at the height the file stores, Excel's own fit when it
    was saved (the layout's ``font.no_metrics`` notice says so)."""

    def __post_init__(self) -> None:
        if self.autofit and self.height is not None:
            raise ValueError(f"an autofit row has no height: {self!r}")


@dataclass(frozen=True, slots=True)
class Sheet:
    """A worksheet as the file states it, before any layout.

    ``cells`` is a dense row-major grid over ``ref``: ``cells[i][j]`` is the cell at row
    ``ref.min_row + i`` and column ``ref.min_col + j``. ``columns`` and ``rows`` cover ``ref``
    in the same order. ``used_range`` is the bounds of the cells that draw something: a value, a
    formula, a fill, a border, a merge, or a table or conditional format over a cell the file
    has (``ARCHITECTURE.md`` §3.2); an empty cell styled only with an alignment, a number format
    or a font does not count, as Excel draws nothing for it. An empty sheet has ``ref`` and
    ``used_range`` of ``None`` and no cells.
    """

    name: str
    state: SheetState
    ref: CellRange | None
    used_range: CellRange | None
    cells: tuple[tuple[Cell, ...], ...]
    columns: tuple[Column, ...]
    rows: tuple[Row, ...]
    merges: tuple[CellRange, ...]
    normal_font: Font
    date1904: bool = False
    default_column_width: float | None = None
    """``<sheetFormatPr defaultColWidth>`` in file units, or ``None`` when the file omits it."""
    base_column_width: int = 8
    """``<sheetFormatPr baseColWidth>``: the default width in digits, before padding."""
    default_row_height: float | None = None
    """``<sheetFormatPr defaultRowHeight>``; Excel uses it only with ``custom_row_height``."""
    has_sheet_format: bool = True
    """Whether the file has ``<sheetFormatPr>``; without it an unlisted row is 16 pt."""
    custom_row_height: bool = False
    """``<sheetFormatPr customHeight>``: rows without a height take ``default_row_height``,
    except ``Row.autofit`` rows, which are fitted to their cells."""
    zero_row_height: bool = False
    """``<sheetFormatPr zeroHeight>``: rows without a ``<row>`` element are hidden."""
    thick_top: bool = False
    """``<sheetFormatPr thickTop>``: unlisted rows are 1 pt taller."""
    thick_bottom: bool = False
    """``<sheetFormatPr thickBottom>``: unlisted rows are 1 pt taller."""
    show_gridlines: bool = True
    show_headings: bool = True
    """The file's ``showRowColHeaders``: whether Excel shows row and column headings."""
    grid_color: str | None = None
    """The gridlines' color, ``RRGGBB`` from the workbook palette (``<sheetView
    defaultGridColor="0" colorId>``), or ``None`` for Excel's automatic gray (§4.14)."""
    theme_colors: tuple[str, ...] = ()
    """The workbook theme's twelve colors as ``RRGGBB``, empty without a theme.

    They are in the order of the index a color's ``theme`` names (``Font.theme_color``): 0 light
    1, 1 dark 1, 2 light 2, 3 dark 2, accents 1 to 6, the link and the followed link.
    """
    palette: tuple[str, ...] | None = None
    """The workbook's indexed palette when the file has its own (``<indexedColors>``), as its
    indexed colors are drawn: 64 ``RRGGBB`` entries, one the file lacks or cannot be read taken
    from Excel's default; ``None`` for the default palette (§4.14)."""
    outline: Outline | None = None
    """The outline's settings when any row or column has an outline level, else ``None``."""
    view: SheetView = field(default_factory=SheetView)
    """The first sheet view's zoom, zero display and frozen panes (§4.18)."""
    print_areas: tuple[CellRange, ...] = ()
    """The print area's ranges in file order (``_xlnm.Print_Area``); Excel's Normal view does
    not show them (§4.18)."""
    print_area_problem: str | None = None
    """Why some or all of a defined print area could not be used (``#REF!``, a formula, another
    sheet), else ``None``."""
    row_breaks: tuple[int, ...] = ()
    """Rows a manual page break falls below."""
    column_breaks: tuple[int, ...] = ()
    """Columns a manual page break falls right of."""
    autofilters: tuple[AutoFilter, ...] = ()
    """The sheet's filter, then each table's, that touch ``ref``; their header cells draw
    filter buttons (§4.19)."""
    tables: tuple[Table, ...] = ()
    """The sheet's tables that touch ``ref``, in file order (§4.20)."""
    conditional_formats: tuple[ConditionalRule, ...] = ()
    """The conditional formatting rules whose ranges touch ``ref``, by priority (§4.21)."""
    charts: tuple[Chart, ...] = ()
    """The sheet's charts in z-order, each with the kind drawn or why it is not (§4.27)."""
    pictures: tuple[Picture, ...] = ()
    """The sheet's pictures in z-order (§4.22). :func:`~sheetmosaic.read` reads their images with
    the sheet; a sheet from an open :class:`~sheetmosaic.Book` leaves them to
    :meth:`~sheetmosaic.Book.image`, which an output that draws pictures calls."""
    shapes: tuple[Shape, ...] = ()
    """The sheet's shapes and connectors in z-order, a group's members in its place (§4.22)."""
    sparkline_groups: tuple[SparklineGroup, ...] = ()
    """The sheet's sparkline groups in file order, their data read (§4.24)."""
    controls: tuple[Control, ...] = ()
    """The sheet's form controls in the VML part's order, each with the state Excel shows
    (§4.25)."""
    slicers: tuple[Slicer, ...] = ()
    """The sheet's slicers in file order, each with the item states Excel shows (§4.26)."""
    timelines: tuple[Timeline, ...] = ()
    """The sheet's timelines in file order, each with the selection Excel shows (§4.26)."""
    comments: tuple[Comment, ...] = ()
    """The sheet's notes in file order, each with its box (§4.23); a ``Comment`` is what Excel
    calls a note."""
    threaded_comments: tuple[ThreadedComment, ...] = ()
    """The sheet's threaded comments in file order, replies after their thread's first (§4.23).
    Each thread also has a placeholder note in ``comments``, as the file holds it."""
    table_styles: tuple[TableStyle, ...] = ()
    """The styles those tables name, the workbook's own or Excel's presets, colors resolved
    through the workbook's theme (§4.20)."""
    notices: tuple[Notice, ...] = field(default=())
    """What the file uses that sheetmosaic does not read yet (:class:`~sheetmosaic.Notice`)."""
    platform: xlformat.Platform = DEFAULT_PLATFORM
    """The Excel the sheet is shown as, read with it (``platform=`` of :func:`~sheetmosaic.read`):
    an :class:`xlformat.Platform`, imported from xlformat. Its layout and every output follow it."""
    regional_settings: xlformat.RegionalSettings = DEFAULT_REGIONAL_SETTINGS
    """The viewer's regional settings, as an :class:`xlformat.RegionalSettings` (imported from
    xlformat) with every field filled in: the platform's en-US settings unless given."""
    max_cells: int | None = field(default=None, repr=False, compare=False)
    """The largest grid its layout may build (:class:`~sheetmosaic.ReadLimits`), or ``None``."""
    _normal_color: Mapping[int, CellStyle] = field(default_factory=dict, repr=False, compare=False)
    """The cell styles whose font color is the Normal style's, as the file states it, by ``id``:
    a table style's font color shows through them (§4.20)."""
    _row_fonts: Mapping[int, Font] = field(default_factory=dict, repr=False, compare=False)
    """The font of each row's own style (``customFormat``), by row number, for the rows of
    ``ref``: the positions without a ``<c>`` take it, and it counts in the row's height and
    bottom baseline (§3.6)."""
    _column_fonts: tuple[Font, ...] = field(default=(), repr=False, compare=False)
    """The fonts of the sheet's column styles, every column's, once each: they count in the
    height and bottom baseline of every row without a style of its own (§3.6)."""
    _autofit_heights: Mapping[int, float] = field(default_factory=dict, repr=False, compare=False)
    """The height each ``Row.autofit`` row of ``ref`` stores, by row number: laid out where the
    row's fit needs a face xlformat has no row metrics for (§4.7)."""
    _lead_columns: tuple[Column, ...] = field(default=(), repr=False, compare=False)
    """The columns before ``ref``'s first, as ``columns`` holds its own, for a sheet with notes:
    a note's box placed from the sheet's corner is placed through them (§4.23)."""
    _lead_rows: tuple[tuple[int, int, Row], ...] = field(default=(), repr=False, compare=False)
    """The rows before ``ref``'s first that the file states, for a sheet with notes, as runs of
    alike rows (first, last, the row); the others are default rows (§4.23)."""
    _outer_columns: tuple[tuple[int, int, Column], ...] = field(
        default=(), repr=False, compare=False
    )
    """The columns outside ``ref`` that the file states (``<cols>``), as runs (first, last, the
    column): the columns a layout adds past the range, for spilled text or objects, take their
    widths (§4.1, §4.22)."""
    _outer_rows: tuple[tuple[int, int, Row], ...] = field(default=(), repr=False, compare=False)
    """The rows outside ``ref`` that the file states, for a sheet with drawn objects or notes, as
    runs of alike rows (first, last, the row), as ``_outer_columns``."""
    _conversions: Conversions | None = field(default=None, repr=False, compare=False)
    """The book's ``picture_converter`` and what it gave (``_picture_model.Conversions``)."""
    _pivots: tuple[PivotPaint, ...] = field(default=(), repr=False, compare=False)
    """The sheet's pivot tables that touch ``ref``, as their styles paint their cells
    (``_pivot_model.PivotPaint``, §4.20)."""

    def __post_init__(self) -> None:
        # a sheet built or changed by hand: its settings hold every field, as a read one's do
        settings = regional(self.regional_settings, self.platform)
        if settings is not self.regional_settings:
            object.__setattr__(self, "regional_settings", settings)

    @property
    def warnings(self) -> tuple[str, ...]:
        """The messages of the notices that were warnings before notices existed.

        Deprecated: use :attr:`notices`.
        """
        from sheetmosaic._notices import LEGACY

        return tuple(n.message for n in self.notices if n.code in LEGACY)

    def table_style(self, name: str) -> TableStyle | None:
        """The style of that name among :attr:`table_styles`, or ``None``."""
        for style in self.table_styles:
            if style.name == name:
                return style
        return None

    def cell(self, row: int, column: int) -> Cell:
        """The cell at a sheet position inside ``ref``.

        Raises:
            IndexError: the position is outside ``ref``.
        """
        ref = self.ref
        # CellRange.__contains__'s test, inline: this runs for every cell of every layout.
        if ref is None or not (
            ref.min_row <= row <= ref.max_row and ref.min_col <= column <= ref.max_col
        ):
            raise IndexError(f"({row}, {column}) is outside {ref}")
        return self.cells[row - ref.min_row][column - ref.min_col]

    def layout(
        self,
        mode: Mode = "characters",
        *,
        show_hidden: bool = False,
        scale: float = 1.0,
        max_width: int | None = None,
        range_edge: RangeEdge = "extend",
        spill_edge: SpillEdge | None = None,
        notes: NotesOption = "off",
    ) -> RenderedSheet:
        """Lay the sheet out for one width mode: what each visible cell shows.

        Args:
            mode: ``"excel"`` for Excel's own geometry in points (HTML and other drawn
                output): column and row positions, and each text as a
                :class:`~sheetmosaic.TextRun` with its baseline and clip window;
                ``"characters"`` for fixed-width output
                (terminals, plain text), where every column is a whole number of characters: a
                number Excel shows is shown, its column as wide as that takes, and one Excel
                hides is a run of ``#``; ``"none"`` for output without column
                widths (Markdown, CSV), where every cell shows its full text.
            show_hidden: Keep hidden rows and columns.
            scale: Multiplies every column's width in characters (``characters`` mode only). With
                another scale than 1, a number shows ``#`` where its characters do not fit.
                A column is never wider than 255 characters, Excel's own limit.
            max_width: Caps every column's width in characters (``characters`` mode only). A
                number of more characters shows ``#``.
            range_edge: What text spilling past the edge of the range, and a picture reaching
                past it, do. ``"extend"`` (the default, as Excel shows it) adds empty columns at
                the default width past the range, marked ``added``, as far as the spill reaches,
                and in ``excel`` mode empty columns and rows (``RenderedRow.added``, at the
                default height) as far as a picture reaches. They are added only past the used
                range, where the sheet is known to be empty; a range that cuts through the data
                clips the spill and cuts the picture at its edge.
            spill_edge: Deprecated: ``range_edge`` under its former name, with a
                :class:`DeprecationWarning`; to be removed in 1.0.
            notes: Which notes and threaded comments are laid out (``RenderedSheet.notes``;
                §4.23): the option covers both, a note being a :class:`~sheetmosaic.Comment`.
                ``"off"`` (the default): none, and each output reports them (``comment.off``);
                ``"shown"``: what Excel draws as the sheet opens, every note's and thread's mark
                and the boxes of the notes the file shows; ``"hover"``: those, and every other
                note's box to show on hover; ``"all"``: every note's box shown, as Excel's Show
                All Notes. A threaded comment has a mark and no box. In ``excel`` mode the marks
                and boxes are placed; in the other modes every note and thread laid out is
                there unplaced, for the text, ``rich`` and Markdown outputs to list after the
                table.

        Raises:
            ValueError: an unknown mode, a scale that is not positive, ``scale`` or
                ``max_width`` in ``excel`` mode, or an unknown ``notes``.
            LimitError: The rows times the columns, with those added for spilled text, exceed
                the ``max_cells`` the sheet was read with.
        """
        from sheetmosaic._layout import layout

        if spill_edge is not None:
            warnings.warn(
                "spill_edge is deprecated; use range_edge (spill_edge will be removed in 1.0)",
                DeprecationWarning,
                stacklevel=2,
            )
            range_edge = spill_edge
        return layout(
            self,
            mode,
            show_hidden=show_hidden,
            scale=scale,
            max_width=max_width,
            range_edge=range_edge,
            notes=notes,
        )

    def __iter__(self) -> Iterator[tuple[Cell, ...]]:
        return iter(self.cells)

    def __rich_console__(self, console: Any, options: Any) -> Iterator[Any]:
        """Draw the sheet with ``rich.print(sheet)``, laid out in ``characters`` mode."""
        from sheetmosaic.backends.rich import RichBackend

        yield from RichBackend().lines(self.layout("characters"))
