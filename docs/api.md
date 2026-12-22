# API reference

Everything below is importable from `sheetmosaic`.

## Reading

```{eval-rst}
.. autofunction:: sheetmosaic.read
.. autofunction:: sheetmosaic.open
.. autoclass:: sheetmosaic.Book
   :members: sheet, image, sheet_names, sheets, date1904, notices, close
.. autoclass:: sheetmosaic.SheetInfo
   :members:
.. autoexception:: sheetmosaic.NotAWorksheetError
```

## Limits and refusals

```{eval-rst}
.. autoclass:: sheetmosaic.ReadLimits
.. autoexception:: sheetmosaic.PackageError
.. autoexception:: sheetmosaic.LimitError
```

## The sheet model

```{eval-rst}
.. autoclass:: sheetmosaic.Sheet
   :members:
.. autoclass:: sheetmosaic.Cell
   :members:
.. autoclass:: sheetmosaic.CellStyle
   :members:
.. autoclass:: sheetmosaic.Font
   :members:
.. autoclass:: sheetmosaic.Hyperlink
   :members:
.. autoclass:: sheetmosaic.Pattern
   :members:
.. autoclass:: sheetmosaic.Gradient
   :members:
.. autoclass:: sheetmosaic.Borders
   :members:
.. autoclass:: sheetmosaic.Side
   :members:
.. py:data:: sheetmosaic.Fill

   A cell's fill: a :class:`Pattern` or a :class:`Gradient`.

.. py:data:: sheetmosaic.PatternKind

   A pattern fill's ``patternType``: ``"solid"`` or one of the 17 patterns.

.. py:data:: sheetmosaic.BorderStyle

   One of the 13 border styles, as the file names them.
.. autoclass:: sheetmosaic.Column
   :members:
.. autoclass:: sheetmosaic.Row
   :members:
.. autoclass:: sheetmosaic.Outline
   :members:
.. autoclass:: sheetmosaic.AutoFilter
   :members:
.. autoclass:: sheetmosaic.FilterColumn
   :members:
.. autoclass:: sheetmosaic.SortCondition
   :members:
.. autoclass:: sheetmosaic.Table
   :members:
.. autoclass:: sheetmosaic.TableStyleInfo
   :members:
.. autoclass:: sheetmosaic.TableStyle
   :members:
.. autoclass:: sheetmosaic.TableStyleElement
   :members:
.. autoclass:: sheetmosaic.DifferentialFormat
   :members:
.. autoclass:: sheetmosaic.ConditionalRule
   :members:
.. autoclass:: sheetmosaic.ColorScale
   :members:
.. autoclass:: sheetmosaic.Cfvo
   :members:
.. autoclass:: sheetmosaic.DataBar
   :members:
.. autoclass:: sheetmosaic.DataBarDraw
   :members:
.. autoclass:: sheetmosaic.IconSet
   :members:
.. autoclass:: sheetmosaic.IconDraw
   :members:
.. autoclass:: sheetmosaic.Picture
   :members:
.. autoclass:: sheetmosaic.Image
   :members:
.. autoclass:: sheetmosaic.ConvertiblePicture
   :members:
.. autodata:: sheetmosaic.PictureConverter
.. autoclass:: sheetmosaic.PictureDraw
   :members:
.. autoclass:: sheetmosaic.Shape
   :members:
.. autoclass:: sheetmosaic.ShapeDraw
   :members:
.. autoclass:: sheetmosaic.ShapeTextDraw
   :members:
.. autoclass:: sheetmosaic.ShapeTextLine
   :members:
.. autoclass:: sheetmosaic.Paint
   :members:
.. autoclass:: sheetmosaic.LineDraw
   :members:
.. autoclass:: sheetmosaic.LineEndDraw
   :members:
.. autoclass:: sheetmosaic.ShadowDraw
   :members:
.. autoclass:: sheetmosaic.GradientDraw
   :members:
.. autoclass:: sheetmosaic.GradientStopDraw
   :members:
.. autoclass:: sheetmosaic.GlowDraw
   :members:
.. autoclass:: sheetmosaic.ReflectionDraw
   :members:
.. autoclass:: sheetmosaic.SparklineGroup
   :members:
.. autoclass:: sheetmosaic.SparklineDraw
   :members:
.. autoclass:: sheetmosaic.SparklineBar
   :members:
.. autoclass:: sheetmosaic.SparklineMarker
   :members:
.. autoclass:: sheetmosaic.Control
   :members:
.. py:data:: sheetmosaic.ControlKind

   A :class:`Control`'s kind: ``"button"``, ``"check_box"``, ``"option_button"``,
   ``"drop_down"``, ``"list_box"``, ``"spinner"``, ``"scroll_bar"``, ``"group_box"`` or
   ``"label"``.
.. autoclass:: sheetmosaic.ControlDraw
   :members:
.. autoclass:: sheetmosaic.Slicer
   :members:
.. autoclass:: sheetmosaic.SlicerItem
   :members:
.. autoclass:: sheetmosaic.SlicerDraw
   :members:
.. autoclass:: sheetmosaic.Timeline
   :members:
.. autoclass:: sheetmosaic.TimelineLevel
   :members:
.. autoclass:: sheetmosaic.TimelineDraw
   :members:
.. autoclass:: sheetmosaic.Chart
   :members:
.. py:data:: sheetmosaic.ChartKind

   The kinds of chart drawn: ``"column"``, ``"bar"``, ``"line"``, ``"pie"``, ``"scatter"``,
   ``"area"``, ``"doughnut"``, ``"radar"`` or ``"stock"``.
.. autoclass:: sheetmosaic.ChartSeriesData
   :members:
.. autoclass:: sheetmosaic.ChartDraw
   :members:
.. autoclass:: sheetmosaic.ChartTextDraw
   :members:
.. autoclass:: sheetmosaic.PathDraw
   :members:
.. autoclass:: sheetmosaic.Comment
   :members:
.. autoclass:: sheetmosaic.ThreadedComment
   :members:
.. autoclass:: sheetmosaic.NoteDraw
   :members:
.. py:data:: sheetmosaic.PathCommand

   One step of a path (``PathDraw.path``): ``("move", (x, y))``,
   ``("line", (x, y))``, ``("cubic", (x1, y1, x2, y2, x, y))``, a cubic Bézier through two
   control points, or ``("close", ())``; in points from the shape's box's center.

.. py:data:: sheetmosaic.TableStyleElementType

   Where a :class:`TableStyleElement` applies, one of the 13 types a table uses, in the order
   that stacks them.
.. py:data:: sheetmosaic.SortBy

   What a :class:`SortCondition` sorts by: ``"value"``, ``"cellColor"``, ``"fontColor"`` or
   ``"icon"``.
.. autoclass:: sheetmosaic.CellRange
   :members: parse, rows, columns, intersects, intersection
```

## Layout

```{eval-rst}
.. automethod:: sheetmosaic.Sheet.layout
   :no-index:
.. autoclass:: sheetmosaic.RenderedSheet
   :members:
.. autoclass:: sheetmosaic.RenderedRow
   :members:
.. autoclass:: sheetmosaic.RenderedCell
   :members:
.. autoclass:: sheetmosaic.RenderedColumn
   :members:
.. autoclass:: sheetmosaic.TextRun
   :members:
.. autoclass:: sheetmosaic.TextRule
   :members:
.. autoclass:: sheetmosaic.TextSpan
   :members:
.. autoclass:: sheetmosaic.Gap
   :members:
.. autoclass:: sheetmosaic.SheetView
   :members:
.. autoclass:: sheetmosaic.RenderedBorders
   :members:
.. autoclass:: sheetmosaic.Diagonal
   :members:
.. autoclass:: sheetmosaic.SlantedBorders
   :members:
.. autoclass:: sheetmosaic.RenderedOutline
   :members:
.. autoclass:: sheetmosaic.OutlineMark
   :members:
.. py:data:: sheetmosaic.OutlineMarkKind

   What an :class:`OutlineMark` draws: ``"start"``, ``"bar"``, ``"open"``, ``"closed"`` or
   ``"dot"``.
.. py:data:: sheetmosaic.FilterButtonState

   The glyph of a filter button (:attr:`RenderedCell.button`): ``"plain"``, ``"filtered"``,
   ``"ascending"``, ``"descending"``, ``"filtered_ascending"`` or ``"filtered_descending"``.
```

## Rendering

```{eval-rst}
.. autofunction:: sheetmosaic.render
.. autofunction:: sheetmosaic.render_workbook
.. autofunction:: sheetmosaic.register_backend
.. autoclass:: sheetmosaic.Backend
   :members:
.. autoclass:: sheetmosaic.backends.TextBackend
   :members: render
.. autoclass:: sheetmosaic.backends.RichBackend
   :members: render
.. autoclass:: sheetmosaic.backends.MarkdownBackend
   :members: render
.. autoclass:: sheetmosaic.backends.DelimitedBackend
   :members: render
.. autoclass:: sheetmosaic.backends.HTMLBackend
   :members: render
```

## What is not shown

```{eval-rst}
.. autofunction:: sheetmosaic.notices
.. autoclass:: sheetmosaic.Notice
   :members:
.. autoclass:: sheetmosaic.Support
   :members:
.. py:data:: sheetmosaic.SHOWN

   The :class:`Support` of a feature an output shows as Excel does.

.. py:data:: sheetmosaic.FEATURES

   Every notice code, mapped to its :class:`Feature`.

.. autoclass:: sheetmosaic.Feature
   :members:
.. autoclass:: sheetmosaic.Presence
   :members:
.. autoclass:: sheetmosaic.NotShownWarning
.. py:data:: sheetmosaic.Outcome

   ``"omitted"`` (nothing of the feature is drawn), ``"approximated"`` (something else is), or
   ``"substituted"`` (drawn in a face other than the one the file names, its fallback face; for
   information: it counts toward neither :class:`~sheetmosaic.NotShownWarning` nor ``--strict``).

.. py:data:: sheetmosaic.Reason

   ``"not_implemented"``, ``"not_representable"``, ``"needs_dependency"``, ``"option"``,
   ``"unsafe"`` or ``"file"``.
```
