"""Render Excel workbooks as HTML, Markdown and terminal text, showing what Excel shows.

``read`` gives a :class:`Sheet`: the values Excel shows on opening, number formats, styles,
column widths, row heights and merged ranges of one worksheet. See ``ARCHITECTURE.md``.
"""

from __future__ import annotations

from sheetmosaic._census import Presence
from sheetmosaic._comment_model import Comment, NoteDraw, ThreadedComment
from sheetmosaic._conditional_model import (
    Cfvo,
    ColorScale,
    ConditionalRule,
    DataBar,
    DataBarDraw,
    IconDraw,
    IconSet,
)
from sheetmosaic._control_model import Control, ControlDraw, ControlPart
from sheetmosaic._fill_border_model import (
    Borders,
    BorderStyle,
    Diagonal,
    Fill,
    Gradient,
    Pattern,
    PatternKind,
    RenderedBorders,
    Side,
    SlantedBorders,
)
from sheetmosaic._filter_model import (
    AutoFilter,
    FilterButtonState,
    FilterColumn,
    SortBy,
    SortCondition,
)
from sheetmosaic._hyperlink import Hyperlink, LinkSource
from sheetmosaic._model import (
    Cell,
    CellKind,
    CellRange,
    CellStyle,
    CellValue,
    Column,
    Font,
    HorizontalAlignment,
    Row,
    Sheet,
    SheetState,
    VerticalAlignment,
)
from sheetmosaic._notices import (
    FEATURES,
    SHOWN,
    Feature,
    Notice,
    NotShownWarning,
    Outcome,
    Reason,
    Support,
)
from sheetmosaic._outline_model import Outline, OutlineMark, OutlineMarkKind, RenderedOutline
from sheetmosaic._package import LimitError, PackageError, ReadLimits
from sheetmosaic._picture_model import Image, Picture, PictureDraw
from sheetmosaic._read import Book, open, read  # noqa: A004 - sheetmosaic.open, like gzip.open
from sheetmosaic._rendered import (
    Alignment,
    Gap,
    Mode,
    RangeEdge,
    RenderedCell,
    RenderedColumn,
    RenderedRow,
    RenderedSheet,
    SpillEdge,
    TextRun,
)
from sheetmosaic._runs_model import TextSpan
from sheetmosaic._shape_model import (
    GlowDraw,
    GradientDraw,
    GradientStopDraw,
    LineDraw,
    LineEndDraw,
    Paint,
    PathCommand,
    ReflectionDraw,
    ShadowDraw,
    Shape,
    ShapeDraw,
)
from sheetmosaic._sheets import NotAWorksheetError, SheetInfo
from sheetmosaic._sparkline_model import (
    SparklineBar,
    SparklineDraw,
    SparklineGroup,
    SparklineMarker,
)
from sheetmosaic._table_model import (
    DifferentialFormat,
    Table,
    TableStyle,
    TableStyleElement,
    TableStyleElementType,
    TableStyleInfo,
)
from sheetmosaic._text_model import TextRule
from sheetmosaic._view_model import SheetView
from sheetmosaic.backends import Backend, notices, register_backend, render
from sheetmosaic.backends.html._workbook import render_workbook

__version__ = "0.11.0"

__all__ = [
    "FEATURES",
    "SHOWN",
    "Alignment",
    "AutoFilter",
    "Backend",
    "Book",
    "BorderStyle",
    "Borders",
    "Cell",
    "CellKind",
    "CellRange",
    "CellStyle",
    "CellValue",
    "Cfvo",
    "ColorScale",
    "Column",
    "Comment",
    "ConditionalRule",
    "Control",
    "ControlDraw",
    "ControlPart",
    "DataBar",
    "DataBarDraw",
    "Diagonal",
    "DifferentialFormat",
    "Feature",
    "Fill",
    "FilterButtonState",
    "FilterColumn",
    "Font",
    "Gap",
    "GlowDraw",
    "Gradient",
    "GradientDraw",
    "GradientStopDraw",
    "HorizontalAlignment",
    "Hyperlink",
    "IconDraw",
    "IconSet",
    "Image",
    "LimitError",
    "LineDraw",
    "LineEndDraw",
    "LinkSource",
    "Mode",
    "NotAWorksheetError",
    "NotShownWarning",
    "NoteDraw",
    "Notice",
    "Outcome",
    "Outline",
    "OutlineMark",
    "OutlineMarkKind",
    "PackageError",
    "Paint",
    "PathCommand",
    "Pattern",
    "PatternKind",
    "Picture",
    "PictureDraw",
    "Presence",
    "RangeEdge",
    "ReadLimits",
    "Reason",
    "ReflectionDraw",
    "RenderedBorders",
    "RenderedCell",
    "RenderedColumn",
    "RenderedOutline",
    "RenderedRow",
    "RenderedSheet",
    "Row",
    "ShadowDraw",
    "Shape",
    "ShapeDraw",
    "Sheet",
    "SheetInfo",
    "SheetState",
    "SheetView",
    "Side",
    "SlantedBorders",
    "SortBy",
    "SortCondition",
    "SparklineBar",
    "SparklineDraw",
    "SparklineGroup",
    "SparklineMarker",
    "SpillEdge",
    "Support",
    "Table",
    "TableStyle",
    "TableStyleElement",
    "TableStyleElementType",
    "TableStyleInfo",
    "TextRule",
    "TextRun",
    "TextSpan",
    "ThreadedComment",
    "VerticalAlignment",
    "__version__",
    "notices",
    "open",
    "read",
    "register_backend",
    "render",
    "render_workbook",
]
