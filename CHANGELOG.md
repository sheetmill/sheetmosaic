# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.14.0] - 2026-12-26

### Added
- Binary workbooks (`.xlsb`) are read, and show as the same workbook saved as `.xlsx` does in every
  output: `read`, `open`, `render`, `render_workbook`, `sheetmosaic view`, and `sheetmosaic serve`,
  which lists them. They were refused. What such a file holds that is not read is reported as the
  same content of an `.xlsx` is, and what its parts become as they are read counts against
  `ReadLimits`. `.xls` is still refused.
- `regional_settings=` takes any region xlformat has settings for and any field stated otherwise
  (`xlformat.RegionalSettings("de-DE", currency="CHF")`), and every output follows them: numbers,
  dates and names in cells, the `#` runs of dates too long for their column, chart axes, date axes
  and data labels, a timeline's months, a slicer's numbers and dates, a control's items. What a
  file states wins: a currency format written out keeps its currency and layout, and a text the
  file holds is shown as it is. A chart axis's own date or time format that is a built-in one takes
  the region's form of it, as in Excel (`d-mmm` is `01. Jan` in Germany). A formula computed on
  opening, or in a conditional format, turns numbers into text and text into numbers by them.
- Spain and Mexico (`es-ES`, `es-MX`) are regions with settings too, as xlformat gives them. A rule
  that compares texts orders `ñ` as a letter after `n` there, as Excel does.
- `sheetmosaic view` and `serve` take `--region TAG` (`--region de-DE`), and `make_server`
  `regional_settings=`. Without it the command shows the United States' settings, whatever the
  computer's locale, as its help now says. `--region system` takes the settings of the computer the
  command runs on, as its Excel takes them (on `serve`, the serving computer's), and says in one line
  why where there are none to take; on a Mac, `--platform mac` goes with it for what that Mac's Excel
  shows.
- A chart's legend too large for the chart is reported (`chart.look`): Excel leaves out the entries
  that do not fit, and every entry is drawn here.

### Changed
- Requires `xlio==0.13.*` (before, `0.12.*`), which reads `.xlsb`; `xlformat>=0.19,<1` (before,
  `>=0.18`), for any region's settings and the lines Excel fits a row to; and `xlrecalc>=0.21,<1`
  (before, `>=0.20`), for formulas and conditional formats that follow the regional settings.
- Settings are resolved for the sheet's platform where they are given, so `Sheet.regional_settings`
  has every field filled in. `render`, `notices` and `render_workbook` accept settings that mean the
  same as those a sheet or a book was read with: `RegionalSettings()` for a sheet read with none is
  no longer refused.
- A number format's language tag names its months and days in that language, in every region:
  `[$-407]mmmm` shows `März`, where it showed `March`.
- On a sheet that holds right-to-left text, wrapped, justified and distributed text no longer breaks
  and spaces its lines as Excel does, where 0.13.0 did: a known deviation. On such a sheet Excel makes
  room for the space after a line's last word, so a word whose line ends just short of its column goes
  to the next line, and a justified or distributed line broken at a space keeps a gap for it at its
  end. 0.13.0 made that room on every sheet, and this version makes it on none. On every other sheet
  it is the reverse for the same lines, those that end just short of their column and the justified
  and distributed ones broken at a space: they are Excel's now, and were not in 0.13.0 ("Fixed",
  below). Captured in Excel with a Hebrew word on the sheet; on Windows a cell whose reading order is
  right to left is enough.

### Fixed
- The row of a wrapped text whose height the file does not fix is as high as Excel makes it on
  opening where a line ends just short of its column: it was a line too high when the space after
  the line's last word did not fit, which Excel does not count, or when a line in an italic (or in
  another face whose letters lean past their widths) fitted with that overhang counted once, as Excel
  counts it, but not with it counted twice.
- Wrapped text breaks into lines where Excel breaks it when a line ends just short of its column: the
  space after a line's last word takes no room, and a text's closing spaces start no line. A word went
  to the next line for want of room for that space. Justified and distributed lines end at the right
  inset, where they left a gap for that space, and a line of one word in distributed text is centered.
  Sheets that hold right-to-left text are the exception ("Changed", above).
- A text holding a narrow no-break space (U+202F) is as wide as in Excel, which draws it about as wide as
  a space: it was counted as wide as a digit.
- On Windows a text over 24 points is as wide as in Excel at the sizes of Excel's font size list (26,
  28, 36, 48 and 72), where it was a pixel or more off in most faces.
- HTML says where a fitted row's height, or a text's width, is not Excel's own on Windows: a font over
  72 points (and Courier and MS Sans Serif at some sizes over 24) fits its row to the lines drawn, and
  a size over 24 that Excel's font size list leaves out, such as Arial 32, is estimated within a pixel.
  Both are `font.no_metrics` notices, with the size.
- The text view (`text`, `rich` and `sheetmosaic view` in a terminal) shows a number, date, time, logical
  or error value where Excel shows it, and a run of `#` where Excel hides it. It went by a count of
  characters, so a column Excel had fitted to its values often showed `########` for `1,234,567` or
  for a full date, and a value in a large font was shown where Excel hides it. A column is now
  wider than its width in Excel where a number Excel shows needs the characters; texts are cut and
  spill by the final widths, and a number that shrinks to fit is shown whole. An indented number that
  filled its column lost a digit (`2345678` for `12345678`); it is whole. `max_width` still caps
  a column, and with a `scale` other than 1 nothing changes. A font measured by another's widths is
  reported for this output too. Markdown, CSV and HTML are as they were.
- A value axis or a data label linked to its cells takes the number format of the first cell. It
  took the one the chart's cache named, and General in a file without caches (openpyxl's):
  amounts formatted `#,##0.00` had an axis of `10000`, where Excel writes `10,000.00`.
- Category labels in an axis's own number format show it in a file without caches too, and a legend
  that lists the points names them in their cells' format, as Excel does.
- A data label leaves out the blank that a format ending in `_)` adds, as Excel does, so it stands
  centered on its place.
- A date axis with wrapped labels and its categories at the plot's edges (an area chart's) leaves
  half the widest line at its right, not half the whole label.
- Number formats follow Excel in more cases: `aaaa` shows the weekday, where it showed `aaaa`; `0.##0`
  shows `0.10` for 0.1, not `0.100`; characters between two decimal points are kept (`T.J.K`). A code
  Excel refuses to open, such as `.mm` or `:0`, is shown as General and reported (`format.refused`),
  where a January date showed `.01` and any number `:0`.
- What a formula computes on opening, or in a conditional format, follows Excel in more cases,
  through xlrecalc: `VALUE("5Mar2026")` and `VALUE("2 PM")` are numbers, where they were `#VALUE!`,
  and `VALUE("0,123")` is `#VALUE!`, where it was 123; a text joined past 32,767 characters is cut
  there, where it was `#VALUE!`; `UPPER("straße")` is `STRAßE`, not `STRASSE`; and texts sort and
  compare in Excel's order beyond ASCII too, a dash before the letters and `łódź` before `z`, where
  both came after every letter.
- A sheet with form controls and a cell in one of its last rows is read. It was refused (`row 1048577 is
  off the sheet`). And the first empty rows below a sheet with form controls have the height of any other
  empty row: two for each control were taken for rows the file holds.
- In a workbook of the 1904 date system, a rule for duplicate or unique values reads a text such as
  `2/1/2026` as that system's date, as Excel's other rules do: it matched a date 1,462 days off.
- A slicer's dates are in the platform's short date on Excel for Mac too: `3/2/25`, not `3/2/2025`.
- A timeline's months were named in the language of the process's C locale.
- `HTMLBackend(font_url=...)`, and a font file in `font_faces`, could end the page's style sheet with
  a `</style>` in the URL.

## [0.13.0] - 2026-12-22

### Added
- HTML draws charts: column, bar, line, pie, scatter, area, doughnut, radar and stock charts
  (high-low lines and up-down bars included) with Excel's automatic layout or the plot area, title
  and legend placed by hand (manual layout), as SVG in the drawing's z-order, on both platforms.
  The plot area, the value scales Excel works out, gridlines (major and minor), axes with their
  tick marks, their labels (level, wrapped or turned 45 degrees) and titles, the title, the legend,
  bars clustered and stacked, lines, markers, slices and data labels, in the looks the file states
  or Excel's own; every line of text fitted to Excel's width. `Sheet.charts` lists a sheet's charts
  (`Chart`: the kind drawn as a `ChartKind`, or why not, with each series' data from its cells as
  `ChartSeriesData`), `RenderedSheet.charts` the charts placed (`ChartDraw`, each line of its text
  a `ChartTextDraw`).
- HTML draws date axes on column, line, area and stock charts: a slot for each day, month or year,
  the major unit Excel works out or the file states, and its labels level, wrapped or turned, in
  their cells' number format (the short date the platform's en-US one) or the axis's own. As in
  Excel, a category axis over dates is a date axis unless the file says it is not, whichever kind
  it writes (openpyxl's and XlsxWriter's charts over dates).
- Notices `chart` (other outputs: the charts not drawn), `chart.outside`, `chart.cut`,
  `chart.labels` (category or date labels skipped, turned in a way not measured, or wrapped or turned
  into about half the plot's room, where Excel may cut them; data labels on stacks of both signs; a
  radar chart's labels), `chart.scale` (one bound fixed, the other automatic; a radar chart's scale
  over narrow data; a date axis's unit near where Excel changes it) and `chart.look` (gradients
  drawn solid, Excel's own markers, a face not measured, a chart style's palette, up-down bars, a
  legend placed by hand, a radar chart's minor gridlines, minor tick marks, columns at the plot
  area's edges).
- HTML draws every run in a face whose widths are known and scales it horizontally to Excel's
  width: Calibri, Aptos Narrow, the other Office faces and any face sheetmosaic does not measure
  in a bundled face, Sheetmosaic Sans (Carlito, which is metric-compatible with Calibri, renamed as
  its SIL Open Font License asks; `fonts/NOTICE`, `fonts/OFL.txt`); Arial, Times New Roman,
  Verdana, Georgia and the other faces both Windows and macOS ship, in themselves. A run is scaled
  by 88 % to 112 %; one that needs less is also drawn smaller, one that needs more is left short,
  placed as its cell aligns it. Before, only Calibri text of printable ASCII was spaced to Excel's
  widths, with `letter-spacing`, and in a face the viewer might lack.
- `HTMLBackend(fonts=...)`: `"embed"` (the default) embeds the parts of the bundled face a page's
  text uses, `"link"` links its files under `font_url` (`backends.html.font_files()` gives them),
  `"none"` leaves it out and names the workbook's faces. `font_faces` maps a workbook face to a
  family list or a font file of the caller's. `sheetmosaic view --fonts`.
- The notice `font.unfitted` (approximated, HTML): text not fitted to Excel's widths, because a
  character's width in the face drawing it is not known (a character the face lacks), or because
  `fonts="none"` leaves the face to the viewer's fonts.

### Changed
- Requires `xlio==0.12.*` (before, `0.11.*`), for charts' formats, layouts and date axes;
  `xlformat>=0.18,<1` (before, `>=0.17`), for the drawing measures charts are laid out by; and
  `xlrecalc>=0.20,<1` (before, `>=0.19`), for `duplicate_counts`. Values computed on opening take
  xlrecalc 0.20's corrections: `SUBTOTAL(9,#REF!)` shows `#REF!`, not `#VALUE!`, for one.
- `drawing.chart` now reports only the charts HTML does not draw (another kind, a plot area placed
  by offsets, a date axis of a bar chart and the other features listed in ARCHITECTURE §4.27), each
  with its reason; before, every chart.
- In a file Excel did not save, a formula calling a function no Excel has (an add-in's
  `_xll.` name, say) shows `#NAME?` on opening, as Excel computes it, where before the cell kept
  its cached value and was reported uncomputed (xlrecalc's `unknown_names`). So the form Google
  Sheets exports for a function Excel lacks, `IFERROR(__xludf.DUMMYFUNCTION("..."),x)`, shows `x`.
- Shapes' text in Courier New, Cambria, Tahoma, Verdana and Georgia, regular and bold, at their
  kerning size is laid out with xlformat's kerning for them and no longer reported as
  `shape.text` (kerning).
- The HTML page is larger by the bundled face's pieces its text uses (about 29 KB of base64 for
  one style of Latin text) and by each run's horizontal scale, and the wheel by the face's files
  (0.8 MB); a page takes longer to write (0.41 s for a plain sheet of 100,000 cells, where it took
  0.32 s: `bench/results/html_size.txt`). Pages no longer name
  `sheetmosaic-calibri`; the family is `sheetmosaic-sans`.
- Faster layouts of wrapped text: a line that fits is no longer measured again character by
  character after each word, which made a long wrapped paragraph cost about its words times its
  lines' length in measurements, each an autofit measurement for text outside ASCII. The lines
  are unchanged.

### Fixed
- A `duplicateValues` or `uniqueValues` rule marks empty text as Excel does: a duplicate beside
  a blank or another empty text, where before such cells were left unmarked. The count takes
  time linear in the range (xlrecalc's `duplicate_counts`), where before every cell was compared
  with every other. A range whose
  wildcard texts (`*`, `?`, `~`) would need more than a million matches against its other texts is
  left unmarked and reported (`cf.formula`), where before it was computed, slowly.
- Excel for Mac: a row fitted to wrapped text holding a character outside ASCII (a dash, a curly
  quote, an accent) is as high as Excel fits it. Such text was not measured in whole points, as
  Excel measures it for a row, so a line near its column's width could get a row a line too low or
  too high, by its face and size (capture `wrap_past_ascii`, 642 of 642 rows; Excel for Windows'
  rows, as many, were right).
- HTML: a run in a font other than the sheet's Normal font (bold, another size or face) was
  drawn up to about 1 pt below its baseline: its `font` shorthand reset the line height its
  position was computed for. Measured against Excel's window (`fit_text`), the baselines' medians
  are now within half a point of Excel's in each face measured (ARCHITECTURE §7.3; the page's side
  in `tests/captures/fit_page.tsv`).
- Excel for Mac 2011's page layout view state, a sheet extension under the URI
  `{64002731-A6B0-56B0-2670-7721B7C09600}` or
  `http://schemas.microsoft.com/office/mac/excel/2008/main`, is no longer reported as an
  unrecognized extension: the sheet view states the same view, which is reported as before.
- A workbook without a styles part, as some writers make, is read in the default format instead
  of being refused.
- A workbook in the Strict form of the file format (ISO/IEC 29500 Strict, which Excel opens and
  can save) is read as its usual form: its sheets were refused as not worksheets, and the bold,
  italic, strikethrough, underline, color, size and superscript of a conditional format or table
  style were lost.

## [0.12.2] - 2026-12-19

### Changed
- Requires `xlio==0.11.*` (before, `0.10.*`) and `xlrecalc>=0.19,<1` (before, `>=0.18`), so that
  sheetmosaic installs beside xlrecalc 0.19, which needs xlio 0.11. What sheetmosaic shows is
  unchanged.

## [0.12.1] - 2026-12-17

### Changed
- Faster layouts of large sheets: a layout formats each distinct value once for each number
  format, width and font, and reuses the result for every cell that repeats it; looking a cell
  up in a sheet is cheaper too. What a layout shows is unchanged. While a layout is built it
  keeps those results in memory, at most 65,536 of them (it starts again past that), and lets
  them go when it is done.
- Faster reading of workbooks whose formulas are computed on opening: the values of a sheet's
  formula cells are read from xlrecalc in one pass (`Workbook.values_at`) instead of one pass
  for each cell. The values are the same, in the same order; should the pass fail, the cells
  are read one by one as before.

## [0.12.0] - 2026-12-16

Requires `xlrecalc>=0.18,<1`, `xlio==0.10.*` and `xlformat>=0.17,<1`.

### Added
- Slicers and timelines: `Sheet.slicers` (`Slicer`, `SlicerItem`) and `Sheet.timelines`
  (`Timeline`, `TimelineLevel`), each with the states its cache stores, placed by the `excel`
  layout with the other drawn objects (`RenderedSheet.slicers` of `SlicerDraw`,
  `RenderedSheet.timelines` of `TimelineDraw`, both in `RenderedSheet.objects`) and drawn in
  HTML in Excel's fourteen built-in slicer and twelve built-in timeline styles, as Excel draws
  them on each platform (`slicers`, `timelines`), and in the workbook's own styles: the whole's
  fill and border, the header's band and caption, each button's fill, border and text, what a
  style leaves unset drawing nothing of its own, and a custom timeline style's own elements (its
  selected and unselected blocks, the space after each selected block, the selection label's and
  the level name's fonts), read from the list Excel saves them in (`slicer_styles`, both
  platforms). A slicer's header buttons, a timeline's scroll position, period labels and menus,
  and what a custom style sets that is not drawn (a hovered button, a block's border, a period
  label's font) are approximated and reported (`slicer.header`, `timeline.parts`, `slicer.style`, `timeline.style`); a slicer or timeline
  that cannot be read is reported (`slicer.unread`, `timeline.unread`). The census counts them
  as drawn (`slicer`, `timeline`); the box a timeline's file holds for applications without
  timelines, which Excel does not draw, is no longer counted as a shape not shown
  (`drawing.shape`).
- Pivot tables are drawn in their style, the workbook's own or one of Excel's 84 presets: each
  cell's fill, font and lines from the elements that cover it, as xlio maps the table
  (`PivotTable.regions`), stacked as Excel stacks them (`pivot_styles`, both platforms: every
  cell and edge as Excel draws it). A pivot table's own formats show through its cells' styles, as
  Excel shows them on opening (`pivot_formats`).
- Shapes on the drawing layer: `Sheet.shapes` (`Shape`), placed by the `excel` layout in one
  z-order with the pictures (`RenderedSheet.objects`, `RenderedSheet.shapes`, `ShapeDraw`) and
  drawn in HTML as inline SVG (classes `sm-shape`, `sm-draw`, `sm-shade`, `sm-glow` and
  `sm-reflection`; `sm-control`, `sm-slicer`, `sm-timeline` and `sm-sparklines` for the other drawn
  objects, in the HTML page's class table).
  - What is drawn: every preset of Ecma's 186 from its definition, path by path, and a shape of
    its own geometry (`a:custGeom`) the same way (`ShapeDraw.parts` of `PathDraw`, each a path
    with its fill and outline; `Paint`, `LineDraw`, `LineEndDraw`, `PathCommand`): a path's fill
    mode (a cube's faces, a can's top) applied to its fill as Excel shades it, channel by channel,
    an unstroked path without an outline (`preset_shapes`: outlines within half a device pixel of
    Excel's on both platforms, boxes where Excel draws them, every shaded face Excel's color in
    eight fills). Fills solid, gradient (linear, and circle and rectangle paths about the center)
    as Excel blends them; outlines with their width in whole device pixels, dashes, caps, joins
    and arrowheads; outer and inner shadows, glow at every size and reflections (`GradientDraw`,
    `GradientStopDraw`, `ShadowDraw`, `GlowDraw`, `ReflectionDraw`; `ShapeDraw.shadow`, `glow`,
    `inner_shadow`, `reflection`; `shape_core`, `shape_effects`). Theme-styled shapes, Excel's
    default rectangle and line among them, with the fill, line and effects their style names in
    the theme under the shape's own properties, and theme colors with their luminance,
    saturation, shade and tint modifiers as Excel resolves them (`shape_theme`). A shape's text
    (`Shape.text`; `ShapeDraw.text`, `ShapeTextDraw`, its lines `ShapeTextLine` of `TextRun`s),
    its words wrapped and its lines placed as Excel lays out text in shapes on each platform,
    measured by xlformat's drawing layout and drawn where its `drawing_baselines` puts them
    (`shape_text`: every line breaks where Excel breaks it, baselines within a point, median
    0.03 on the Mac and 0.02 on Windows).
  - What is approximated or reported: an off-center path gradient, a pattern fill, soft edges and
    other effects (`shape.gradient`, `shape.pattern`, `shape.effect`); kerning in a face not
    measured, a face without measurements in shapes, line spacing other than single and justified
    text (`shape.text`); a shape whose adjust values leave its outline undefined
    (`drawing.shape`). The census counts drawn shapes as `shape`; a shape past the range laid out
    is reported as `shape.cut` or `shape.outside`.
- SmartArt diagrams are drawn from the drawing Excel saves beside a diagram's data: each of its
  shapes is a `Shape` in `Sheet.shapes`, placed in the diagram's frame at its saved size, its text
  laid out in its own text box (`smartart`: Basic Block List, Basic Process, Basic Cycle,
  Organization Chart, Basic Venn and Alternating Picture Blocks as Excel for Windows saves them,
  on both platforms). A diagram without a saved drawing is reported as before (`drawing.other`).
- Form controls: `Sheet.controls` (`Control`), each with the state Excel shows as the sheet
  opens: from its properties part where it has one, else from its VML copy with its linked
  cell's value over it, placed by its `<controls>` entry's anchor over its VML anchor
  (`controls`). A control's entry in the drawing part is no longer read as a hidden shape.
  The `excel` layout places and resolves them (`RenderedSheet.controls`, `ControlDraw`,
  `PathDraw`), in the drawing's z-order (`RenderedSheet.objects`), as Excel draws them on
  each platform, and HTML draws them; one the range cuts or leaves out is reported
  (`control.cut`, `control.outside`). A list box draws the lines its VML `Page` shows, from the
  item its value has scrolled to, its selected lines highlighted (a list box's linked cell
  selecting over its stored selection), in a flat frame where it says `noThreeD`. The census
  counts them as `control`, which is now drawn
  in HTML and left out by the other outputs; a VML control the reader does not read (an edit
  box, a dialog's frame) is reported as `drawing.other`.
- Pictures and shapes inside groups are drawn, placed in their group's box as its turn and flips
  place them (`PictureDraw` and `ShapeDraw` carry the `rotation`, `flip_h` and `flip_v` drawn),
  groups inside groups too, at any depth, a group turned a quarter inside another taking its
  parent's scales swapped as Excel does (`group_nesting`, both platforms).
  A group's member without a frame of its own is reported (`drawing.picture`, `drawing.shape`).
- Sparklines: `Sheet.sparkline_groups` (`SparklineGroup`), their data read from their own sheet or
  another worksheet of the book, laid out in their cells by the `excel` layout
  (`RenderedSheet.sparklines`, `SparklineDraw`, `SparklineBar`, `SparklineMarker`) and drawn in
  HTML: line, column and win/loss, markers and highlighted points, the axis, the scales, empty
  cells and right to left. Data that cannot be read is reported (`sparkline.data`); the census
  counts sparklines as `sparkline`, which the reader no longer reports. The range laid out
  extends to a sparkline's cell past the used range, as Excel draws it there.
- EMF pictures that only wrap a bitmap, as most metafile pictures in older workbooks do, are
  drawn in HTML as that bitmap where the metafile draws it, in place of an empty box: the `excel`
  layout follows the EMF's mapping and clip to the bitmap's place in its frame (on the Mac
  without the records that scale its extents, which Excel for Mac leaves out) and decodes the
  bitmap (1 to 32 bits a pixel, RLE4 and RLE8). Any other EMF, and WMF and TIFF images, stay
  empty boxes, reported as before (`picture.format`), unless the caller draws them: a
  `picture_converter=` on `read`, `open`, `render` and `notices` takes a `ConvertiblePicture` and returns an
  `Image` or `None`, once an image part a book, reported as `picture.converted`, its failures as
  `picture.converter_error`. `PictureDraw.image` and `PictureDraw.crop` give the image and crop
  an output draws.

### Changed
- Requires xlformat 0.17 (`xlformat>=0.17,<1`), for the text in shapes' widths and lines and
  `drawing_baselines`; xlio 0.10 (`xlio==0.10.*`), for the drawing readers (shapes, groups,
  SmartArt, form controls, slicers, timelines and their styles); and xlrecalc 0.18
  (`xlrecalc>=0.18,<1`).

### Fixed
- On Windows, a workbook whose `showObjects` is `none` lost its pictures and reported none of its
  objects: Excel for Windows draws every object under every `showObjects`. Excel for Mac shows
  none under `none`, which stays so on the Mac (captured on both platforms).
- A sheet with a hidden column inside its used range and a picture reaching past that range
  could not be laid out in `excel` mode: `layout("excel")` raised `IndexError` on the rows
  added for the picture (46 sheets of the Enron corpus; from 0.9.0).
- A wrapped cell holding one very long word took time growing with the square of its length to
  lay out in `excel` mode; it now takes time in proportion to its lines.
- A sheet holding no value laid out nothing in `excel` mode, its pictures included, where Excel
  draws them: the range laid out is now the cells the sheet's objects reach (pictures, shapes,
  sparklines, and notes under `notes=`), from A1 when one is placed absolutely. `Sheet.ref`
  stays `None`; every row and column laid out is `added`.
- The columns and rows the layout adds past a sheet's values, for spilled text or a picture,
  took the default width and height where the file gives them sizes of their own (0.11.0 and
  before): a picture anchored at D4 past a value in A1, with column C 30 characters wide, was
  drawn 144 pt from the range's left edge on Windows, where Excel draws it at 253.5 pt, and text
  spilled into a wide column as into a default one. They now take the file's sizes, and a
  column or row the file hides is not added.

## [0.11.0] - 2026-12-12

Requires `xlrecalc>=0.17,<1`, `xlio==0.9.*` and `xlformat>=0.16,<1`.

### Fixed
- A sheet with a cell turned 90 degrees whose text holds a carriage return (`_x000D_` in the file)
  could not be laid out with xlformat 0.15: it raised `ValueError`. The row is now fitted as Excel
  fits it.
- The row of a cell turned less than 90 degrees no longer counts the blanks at the end of its text,
  as Excel's does not: `0.????` over 5 turned 45 degrees fits the row of `5.`, 21 pt on the Mac
  (Excel's is 22), where it took 27. A tab, a line feed and a carriage return in a turned cell
  count in its row, though none is drawn: four line feeds between two letters at 90 degrees take
  8 pt on the Mac (captured on both platforms, the suite `turned_blanks`).

## [0.10.0] - 2026-12-07

Requires `xlrecalc>=0.16,<1`, `xlio==0.8.*` and `xlformat>=0.15,<1`. The package is renamed
`sheetmosaic`.

### Changed
- Renamed to `sheetmosaic`. Install it with `pip install sheetmosaic` and import it with
  `import sheetmosaic`; both were `sheetpeek` up to 0.9.0, and the version line continues. The
  command line is `sheetmosaic` (`sheetmosaic view`, `sheetmosaic serve`); there is no
  `sheetpeek` command. The HTML output's hooks are renamed with it, with no aliases: the wrapper's
  class `sheetpeek` is `sheetmosaic`, the custom properties `--sheetpeek-*` are
  `--sheetmosaic-*`, the classes and ids `sp-*` are `sm-*` (`sp-area` is `sm-area`, a linked
  cell's id `sp-<n>-<cell>` is `sm-<n>-<cell>`), and the fonts `sheetpeek-calibri` and
  `sheetpeek-calibri-fallback` are `sheetmosaic-calibri` and `sheetmosaic-calibri-fallback`.
  A stylesheet or script written against the old names needs the new ones.
- `recalc_on_load` (on `read`, `open`, `Book` and `make_server`) and the command line's
  `--recalc-on-load` take xlrecalc's words `"excel"`, `"full"` and `"off"`: `"full"` evaluates
  every formula, trusting no cached value; `"off"` keeps the cached values but those of
  formulas without one and of volatile ones.
- A font whose name is in none of xlformat's tables is drawn and measured in the face
  `xlformat.fallback_font` names for it (on the Mac Times New Roman regular and Helvetica bold;
  on Windows Times New Roman, Courier New or Arial by the font's family class), and reported
  `font.fallback`, where it was measured as Calibri and reported `font.no_metrics`. Italic on
  the Mac and a symbol or Shift-JIS character set on Windows keep `font.no_metrics`.
- `font.no_metrics` names the style (its context's `style`) for a face xlformat measures in
  some styles only.
- Underlines and strikethrough are drawn with xlformat's lines for the face in its style and at
  its size where it has them, else Calibri's in the style, else Calibri's regular ones, and
  reported `font.no_metrics` (function `rule_metrics`, with the style where the face has lines in
  other styles). On Windows xlformat measures lines per style, in bold and italic from 12 pixels
  per em: a style or size without lines is now reported, where Arial bold italic was drawn
  without a notice, and bold text below about 9 pt with an accounting underline
  raised `LookupError` with xlformat 0.15.
- The used range (`Sheet.used_range`, the default range shown) is the bounds of the cells that
  draw something: a value or a formula, a fill, a border side or a diagonal, a merge, or a cell
  the file has inside a table or under a conditional format that can fill or border a blank.
  An empty cell styled only with wrap, an alignment, a number format or a font no longer
  counts, as Excel draws nothing for it on either platform: pages no longer end in blank rows
  and columns of such cells, and a sheet refused by `max_cells` for such cells may now be read.
  A range given with `ref` still shows every cell in it. On the workbook
  `bench/large_workbook.py` writes (14.8 million cells, nearly all styled and empty), laying out
  every sheet takes 12.6 s at 883 MiB peak (`ARCHITECTURE.md` §5.2), where 0.9.0 took 52.7 s at
  2,040 MiB, measured together, best of three, each with the dependency versions it was published
  with.

### Added
- `ReadLimits.UNTRUSTED`: limits for files from people one does not trust, opt-in, as
  `xlio.ReadLimits.UNTRUSTED` is xlio's: 10,000 parts, 256 MiB a part, 1 GiB in all, 1,048,576
  cells (one full column) and 8 MiB of VML. `sheetmosaic serve` reads with it. The defaults do
  not change.
- `ReadLimits.max_vml_bytes`, the decompressed bytes of a legacy (VML) drawing, which holds
  notes' boxes and form controls and is read whole: 1 GiB by default, xlio's own, and passed to
  xlio, which until now kept its default whatever the limits. `view` and `serve` take
  `--max-vml-bytes`.
- `Font.family` and `Font.charset`: the font's family class and character set as the file
  gives them.
- The notice `font.fallback`: a font in none of xlformat's tables is drawn in the face
  `xlformat.fallback_font` names, given in its context (`drawn`). Its outcome is the new
  `substituted`.
- A third notice outcome, `substituted`, beside `omitted` and `approximated`: drawn in a face
  other than the one the file names, the face Excel measures a name it lacks as (its widths
  captured by xlformat on both platforms:
  [CAPTURING.md](https://github.com/sheetmill/xlformat/blob/b27bff05682fe973e2306943112bc45d4580ba48/CAPTURING.md)
  section 2 item 97; that Excel draws the glyphs in that face is unverified). It is for information: a substituted notice does not count toward
  `NotShownWarning` or the CLI's `--strict`; `on_notice`, `sheetmosaic.notices` and `--notices`
  still give it.

### Deprecated
- `recalc_on_load="always"` and `"never"` (and `--recalc-on-load always|never`): use `"full"`
  and `"off"`. They still work, with a `DeprecationWarning` naming the new word (on the command
  line, a line on standard error), and will be removed in 1.0.

### Fixed
- A cell in a style xlformat does not measure its face in (on Windows Courier bold, and with
  xlformat 0.15 MS Sans Serif bold or italic) raised `LookupError`; it is measured as Calibri and
  reported `font.no_metrics`, as a face without a glyph table is.
- A sheet whose styled empty cells reach a far corner (values in a small block, styled empty
  cells down to row 65,514 and across it to column IS) no longer lays out the whole grid of 16.6
  million cells: reading it and its notices took memory for every cell of it, and now take what
  its values need.

## [0.9.0] - 2026-11-30

Requires `xlrecalc>=0.15,<1`, `xlio==0.7.*` and `xlformat>=0.14,<1`. Conditional formatting,
pictures, and notes and threaded comments are drawn.

### Added
- `Sheet.pictures`: the sheet's pictures in z-order, each a `Picture` whose fields take xlio's
  names (its anchor xlio's `Anchor`, its alt text, crop, rotation, flips, a linked target never
  followed). A picture's image (`Image`: content type, bytes and an SVG version's) is read on
  demand from the open book with `Book.image`; `sheetpeek.read` reads the images of the sheet it
  returns before it closes the file. The `excel` layout places them as Excel does on both
  platforms (`RenderedSheet.pictures` of `PictureDraw`: the picture and its box in points). A
  picture reaching past the used range extends it as spilled text does: empty columns and rows
  at the default sizes, the rows marked by the new `RenderedRow.added`, up to 100,000 empty
  cells. A picture cut by a given range is drawn as far as its edge and reported `picture.cut`,
  one wholly outside it `picture.outside`.
- The HTML output draws pictures over the cells, in z-order, each an `<img>` with its image as a
  `data:` URI (its SVG version where it has one, as Excel draws it; the type taken from the
  image's bytes) and its alt text, cut at the edge of the range. Crop, rotation and flips are
  drawn as Excel draws them on both platforms: the crop stretches the part shown over the frame,
  which is flipped and then turned about the box's center, its sides swapped from 45 degrees. An
  outline is not drawn yet and is reported (`picture.line`). A linked picture (never
  fetched, `picture.linked`), an EMF, WMF or TIFF image (`picture.format`) and an image that
  cannot be read (its part missing, or the book closed before rendering: `picture.unread`) are
  drawn as an empty box. The other outputs draw no pictures and report them (`picture`). A
  workbook that hides its objects (`showObjects="none"`) has no pictures.
- `Sheet.comments`: the sheet's notes in file order, each a `Comment` (what Excel calls a note)
  whose fields take xlio's names: its cell, author, text in runs (`TextSpan`) and `uid`, and its
  box from the VML drawing (`anchor`, `visible`, `style`, `attributes`, `fill`, `stroke`,
  `shadow`); and `Sheet.threaded_comments`, each a `ThreadedComment` (cell, ids, person, date,
  `done`, text).
- `Sheet.layout(notes=...)`: `"off"` (the default), `"shown"`, `"hover"` or `"all"`; in `excel`
  mode `RenderedSheet.notes` holds a `NoteDraw` per note and thread of the cells laid out: its
  mark (a note's triangle or a thread's flag, open or resolved) at the platform's size in the
  cell's corner, and a note's box where the option draws it, by its anchor (an anchor pixel 1 pt
  on the Mac and 0.75 pt on Windows) or its style, with its fill, line, shadow and the line from
  the cell, as Excel draws them on both platforms. The HTML output draws them: the marks with hard
  edges, the boxes with their runs (wrapped by the browser), the line from the cell, and under
  `"hover"` the other boxes on hover with CSS alone; a thread as its mark. The text, `rich` and
  Markdown outputs list the notes and threads after the table, by cell. Under these options the
  cells of notes past the used range, and the anchored boxes drawn, extend the range as pictures
  do. A note's box is placed on the whole sheet, whatever the range laid out (one without an
  anchor, as openpyxl writes it, by its style from the sheet's corner; the columns and rows before
  the range at their own sizes), and drawn as far as the range's edge: a box the edge cuts, or one
  with no place in the range, whose mark alone is drawn, is reported `comment.cut`. A note on a
  cell outside a given range is left out with its cell. `NoteDraw` is importable from
  `sheetpeek`.
- `render_workbook(notes=...)`, the layout's `notes` for every sheet of the page.
- `sheetpeek view` and `sheetpeek serve` take `--notes off|shown|hover|all` (default `off`), the
  layout's `notes`.
- The documentation's "Notice codes" page lists every notice code, its feature and its level.
- `Sheet.conditional_formats`: the sheet's conditional formatting rules whose ranges touch the range
  read, by priority, each a `ConditionalRule` (priority, type, `ranges`, `stop_if_true`, its format,
  formulas, `cellIs` operator, `time_period`, `color_scale`, and `status`, whether sheetpeek
  computes the rule), and `ColorScale` and `Cfvo`, a color scale's stops and colors, and
  `DataBar` and `IconSet`, a data bar's and an icon set's stops and settings.
- Conditional formatting rules of the types `expression`, `cellIs`, `containsText`,
  `notContainsText`, `beginsWith`, `endsWith`, `containsBlanks`, `notContainsBlanks`,
  `containsErrors`, `notContainsErrors` and `timePeriod` are drawn (the text, blank and error types
  by their stored formula, as Excel follows it, keeping the type's own semantics where they differ:
  `notContainsBlanks` marks a cell whose formula gives an error; `timePeriod` by its period, from
  the system's date, the same clock as recalculation on opening, in Sunday-to-Saturday weeks): where a rule is true (computed by xlrecalc), its format's font, fill
  (a gradient included) and borders show in the cell's `display_style`, the higher-priority rule
  winning each property and `stopIfTrue` stopping lower rules, as in Excel. A rule sheetpeek cannot
  compute (a function xlrecalc does not compute, a reference past the range read or to another
  sheet) is reported `cf.formula`, and the properties it would hold back from lower rules
  `cf.suppressed`. A rule's font color is drawn over a number format's color section, as Excel
  draws it. A true rule's number format and horizontal alignment change the cell's text and
  its alignment in every output.
- Color scales (`colorScale` rules) are drawn: each number of a scale's range takes its color as
  its fill, from stops at the minimum, maximum, a number, a percent, a percentile or a formula, as
  Excel computes them (to the unit of each channel; a stop's formula evaluated once, at A1 with
  its references measured from the rule's corner, a percentile stop holding an operator taken as
  the lowest value), the fill competing with other rules' fills
  by priority.
- Data bars (`dataBar` rules, Excel 2007's and those joined to the Excel 2010 extension's half)
  are drawn in HTML, placed and sized as Excel draws them on the sheet's platform:
  `RenderedCell.data_bar` is a `DataBarDraw` whose geometry and colors are resolved (`start` and
  `end`, shares of the cell's bar room left to right on the page; the color and border drawn;
  the axis's place and color; `length` is `end - start`). Extension bars draw solid or fading,
  with a border, with negative values from an axis placed where zero falls (or at the middle),
  their own colors, and right to left; `DataBar` gains the extension's fields under xlio's names.
  An extension bar with lengths other than 0 and 100 is reported, not drawn. The rich output
  draws a bar as the background of its share of the cell's characters; the other outputs report
  the bars they leave out as `cf.data_bar`.
- Icon sets (`iconSet` rules of Excel 2007's 17 sets and the extension's `3Stars`, `3Triangles`
  and `5Boxes`, and icons chosen one by one, `IconSet.icons`) are computed: `RenderedCell.icon` is an
  `IconDraw` (the set and the icon's index), the icon Excel draws for each number. The HTML
  output draws each icon at the size and place Excel draws it on the sheet's platform (its side
  follows the cell's font size, its height in the cell the vertical alignment), over a data bar,
  in sheetpeek's own artwork in Excel's colors; a left-aligned value starts after its icon, as in
  Excel, in the layout every output uses. The rich output draws a character standing for each
  icon, in its color, on the cell's first blank character; the other outputs report `cf.icon`.
  `RenderedCell.value_shown` is false where a bar or icon rule
  hides the value (`showValue="0"`), and the cell then shows no text in any output.
- `top10`, `aboveAverage`, `duplicateValues` and `uniqueValues` rules are drawn, as Excel decides
  them over their whole range (capture `cf_rules`, both platforms), so that every one of Excel's
  rule types is computed; `ConditionalRule.rank`, `percent`, `bottom`, `above_average`,
  `equal_average` and `std_dev` hold their attributes.
- `DifferentialFormat.size`, `.vert_align`, `.number_format` and `.h_align`: what a conditional
  format's `<dxf>` may set besides fonts, fills and borders. A table style's leaves them `None`.

### Changed
- Requires xlrecalc 0.15 (`xlrecalc>=0.15,<1`), xlio 0.7 (`xlio==0.7.*`) and xlformat 0.14
  (`xlformat>=0.14,<1`). xlrecalc 0.15 computes the conditional formulas sheetpeek draws (the
  rule types, stop formulas and the shared clock above), and in a workbook set to precision as
  displayed (`fullPrecision="0"`) it stores a formula's result as the cell's number format shows
  it, as Excel does (xlrecalc's capture `precision`, [Mac](https://github.com/sheetmill/xlrecalc/blob/2a6f70823fc0a4023deff2e1c17ede3c289c93f2/tests/captures/precision.tsv) and
  [Windows](https://github.com/sheetmill/xlrecalc/blob/2a6f70823fc0a4023deff2e1c17ede3c289c93f2/tests/captures/windows/precision.tsv)), so such a workbook's recalculated values are the
  rounded ones its file holds. With xlio 0.7 and xlformat 0.14:
  - on the Mac, rows of text in Consolas, Haettenschweiler and Impact are fitted by xlformat's
    rows for those faces, no longer as Calibri's (no `font.no_metrics` notice for their rows);
    their underlines are still Calibri's;
  - under a Courier Normal font on Windows, columns are laid out by Courier's digit, so wrapped
    rows there fit as Excel fits them (capture `windows/wrap_steps`, every row);
  - a row fitted to 90-degree text at 5 points is 38 points, as Excel fits it (capture
    `row_bottoms`); before, 41.
- The notice `cf` now reports only conditional formatting rules of a type Excel does not know (a
  newer Excel's, or a hand-written file's), with the types' names in its context: sheetpeek leaves
  such a rule out. A rule of one of Excel's types that sheetpeek does not draw is reported by the
  layout as `cf.formula` on the cells it would draw.
- Pictures are reported by the outputs that leave them out (the census codes `picture`,
  `picture.transform`, `picture.line`, `picture.linked`, `picture.format`, `picture.unread`), no longer by the
  reader: `drawing.picture` now reports only pictures inside a group, which are not read yet, and
  `drawing.picture_linked` is gone (a linked picture is `picture.linked`, refused as `unsafe`).
- Notes and threaded comments are reported by the outputs, no longer by the reader: the census
  codes `comment` and `comment.threaded` count the notes and threads laid out under
  `Sheet.layout(notes=...)`, and `comment.off` those left out by the default `notes="off"`
  (reason `option`), every note of the sheet when it is read without a range, each notice with
  the notes' cells as before.

### Fixed
- `sheetpeek serve` pages draw their images: the pages' Content-Security-Policy allowed no images,
  so a browser left out pattern fills' tiles; it now allows `data:` images (`img-src data:`),
  which is how the page holds every image (pattern tiles, icons, pictures, note marks), and still
  nothing fetched.
- A sheet read without a range reports every note and threaded comment, those on empty cells
  past the used range too; only a range the caller gives leaves notes out. Before, notes outside
  the used range went unreported.

## [0.8.0] - 2026-11-28

### Changed
- **An error value is no longer a `str`, nor equal to its text.** `Cell.value` of an error is
  still an `xlformat.ExcelError`, now xlformat 0.13's: an immutable pair of the text Excel shows
  (`.text`) and the number `ERROR.TYPE` gives (`.error_type`), where 0.7.0 gave xlformat's `str`
  enum. `cell.value == "#N/A"` is false for an error cell, and an error and a text cell holding
  `"#N/A"` are two values in a set or a dict, where 0.7.0 merged them; Excel keeps them apart
  too (`UNIQUE` keeps both, xlrecalc's capture [`error_text`](https://github.com/sheetmill/xlrecalc/blob/0452130a71ce2555d3c9c51eaa0d647a8c5bffab/tests/captures/error_text.tsv)). In its
  place: test `cell.kind == "error"` or `isinstance(cell.value, xlformat.ExcelError)`,
  compare with a constant (`xlformat.ExcelError.NA`) or a pair (`xlformat.ExcelError("#CALC!",
  15)`), and take the text with `str(cell.value)` or `cell.value.text`. `repr` is
  `ExcelError.NA` for a constant and `ExcelError('#CALC!', 15)` for another pair, where it was
  `<ExcelError.NA: '#N/A'>`. Every output shows the same text as before.
- An error keeps the `ERROR.TYPE` the file's form or the computation gives, where 0.7.0 kept only
  the text: a rich-value `#CALC!` of `errorType` 14 is `ExcelError("#CALC!", 15)` and one of
  `errorType` 13 `ExcelError.CALC` (14), `#UNKNOWN!` of `errorType` 18 is 19, and a plain
  `#BUSY!` in a cell is 0, as Excel gives them (xlio's capture `error_kinds`, on Excel for Mac and
  for Windows). A formula xlrecalc computes from such a cell keeps its pair (`=A1` over a
  `#CALC!` 15 is `#CALC!` 15, as in Excel). Where Excel recalculates a formula whose cached error
  has the same text as the computed one but another number, the computed one replaces it (a
  cached `#CALC!` 15 recalculated to `#CALC!` 14, the number Excel gives a computed `#CALC!`,
  xlrecalc's capture [`error_pairs`](https://github.com/sheetmill/xlrecalc/blob/0452130a71ce2555d3c9c51eaa0d647a8c5bffab/tests/captures/error_pairs.tsv)), where 0.7.0 kept the cached one;
  the text shown is the same.
- Requires xlio 0.6 (`xlio==0.6.*`), xlrecalc 0.14 (`xlrecalc>=0.14,<1`) and xlformat 0.13
  (`xlformat>=0.13,<1`), whose error types are these pairs.
- With xlio 0.6, a cell font's size written as the 17 digits of a double
  (`sz="10.199999999999999"`) reads as 10.2, the twentieth of a point Excel holds, where 0.7.0
  read 10.15 (xlio's capture [`font_doubles`](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/windows/font_doubles.tsv), Excel for
  Windows); the text is measured and the row fitted at that size. Every size written as a
  twentieth reads as before.
- A workbook holding a rich-value error of `errorType` 21 is refused (`PackageError`), as Excel
  refuses it (xlio's capture [`error_kinds`](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/error_kinds.tsv), on Excel for Mac and for
  Windows), where 0.7.0 read the cell as the `#VALUE!` it caches.
- xlformat 0.12 and later (0.13 is required, above) have row metrics for more faces: on the Mac
  15 more of the families it measures (Tahoma, Book Antiqua, Verdana, Cambria and Courier among
  them), on Windows every family it measures and MS Sans Serif and Courier. Rows and baselines in
  these faces now follow the face's own metrics where they followed Calibri's, and the
  `font.no_metrics` notices for `row_metrics` (on the Mac) and `vertical_metrics` (on Windows) no
  longer appear for them. 0.7.0 accepts xlformat 0.12, so its users who have installed it
  already see these changes.
  - An autofit row (`Row.autofit`) whose fit counts such a face is fitted, where it kept the
    height it stores: a Tahoma 12 bold row storing 15 pt under a Calibri 11 Normal font shows
    15.75, and 16 with `platform="mac"`, as Excel shows it (captured, `saved_rows` and
    `windows/saved_rows`). Every row of `refit_rows`' groups `excelform`, `excel10`, `excel11`
    and `excel8` is now Excel's on both platforms, the Tahoma and Book Antiqua rows included,
    where 3 rows on Windows and 5 on the Mac differed.
  - A row fitted to a Tahoma 20 cell is 25.5 pt, and 25 with `platform="mac"`, where it was
    26.25 and 26; two wrapped lines of Verdana 11 are 29.25 and 31, where they were 30 and 32;
    an MS Sans Serif 14 cell on Windows makes its row 19.5, where it made 18.75. Under a Tahoma
    11 Normal font every default row is 14.25 pt, and 14 with `platform="mac"`, and under Book
    Antiqua 11 16.5 on Windows (the Mac's stays 15), where all were 15. Bottom-aligned Tahoma 20
    text in a 40 pt row sits at 35.25 pt, and 36 with `platform="mac"`, where it sat at 34.5 and
    35. With `platform="mac"` the Tahoma 20 row and the Tahoma 11 and Book Antiqua 11 Normal
    fonts' rows are Excel's, and on Windows the two Verdana lines, as xlformat's capture shows
    them ([item 91](https://github.com/sheetmill/xlformat/blob/a7cbe937c6a15394722e0bac10e9f276a2426424/CAPTURING.md)); the rest are xlformat's measures, unverified (no capture yet).

## [0.7.0] - 2026-11-27

### Added
- `Row.autofit`: the row's stored height has no `customHeight`, which Excel ignores, fitting the
  row to its cells when it opens the file. The reader gives such a row `height=None` and
  `autofit=True`; it matters under a custom default height (`<sheetFormatPr customHeight="1">`),
  where a row with no stored height keeps the default and an autofit row is fitted. A `Row` with
  both a `height` and `autofit=True` raises `ValueError`.

### Changed
- The defaults follow Excel for Windows at 96 dpi, where they followed Excel for Mac: a caller
  who passes no `platform` to `read`, `open`, `render`, `notices` or the HTML workbook page, the
  `view` and `serve` commands without `--platform`, and `make_server` without `platform=` get
  Excel for Windows' column widths, number formats, text, rows and borders, in whole pixels,
  and its en-US regional settings (`xlformat.RegionalSettings.EN_US_WINDOWS`). A default column
  is 48 pt (64 px) wide, where it was 53, and `1,234,567.89` in it shows `########`, where it
  showed `#########`. `Sheet`'s `platform` and `regional_settings` fields default to the same.
  To keep Excel for Mac, pass `platform="mac"` (`--platform mac` on the command line).
- A row whose stored height (`ht`) has no `customHeight` is fitted to its cells, as Excel for Mac
  and for Windows fit it when they open the file (captured, `refit_rows`), where 0.6.0 kept the
  stored height: a row storing 30 pt beside a Calibri 11 cell is 15 pt, and one storing 12 pt
  beside a Calibri 20 cell is 26 pt (26.25 with `platform="windows"`). A height of 0 without
  `customHeight` (`ht="0"` or `ht=""`) no longer hides its row, and under a custom default height
  such a row is fitted, where a row with no `ht` keeps the default. Excel writes the height it
  fits each row to this way when it saves, on both platforms (captured, `saved_rows` and
  `windows/saved_rows`), so a file Excel saved now shows sheetpeek's fit of each such row where it
  differs from the height stored. In the workbooks `capture/refit_rows.py` generates, a row with
  `spans` and `x14ac:dyDescent`, in a workbook of `AppVersion` 15.0300, storing 13.5 pt beside an
  Arial 10 cell shows at 12.75, and at 13 with `platform="mac"`, as Excel for Windows and for Mac
  show it (captured, `refit_rows` groups `excelform`, `excel10`, `excel11` and `excel8`).
- Where an autofit row's fit needs a face xlformat has no row metrics for (any font the fit
  counts, the Normal font and empty styled cells included), sheetpeek cannot compute what Excel
  shows, and keeps the height the file stores, Excel's own fit when it saved the file
  (`saved_rows`), with the `font.no_metrics` notice: our choice where the fit is unknown, not a
  rule of Excel's. A Tahoma 12 bold row storing 15 pt stays 15: Excel for Windows shows 15 under
  an Arial 10 Normal font (`refit_rows` group `excel10`) and fits 15.75 under Calibri 11
  (`windows/saved_rows`).
- A row with `customFormat` and no `s` takes style 0 for its positions without a cell, before
  its columns' style, as Excel does (captured, `refit_rows` group `excel8`): a fitted row of
  Arial 8 cells under an Arial 8 Normal font and an Arial 10 column style is 11.25 pt, and 11
  with `platform="mac"`, where 0.6.0 gave 12.75 and 13.
- A row fitted to wrapped text takes as many lines as Excel's row fitting gives it, which wraps
  the text again by autofit's measure (xlformat's `autofit_width`: advances, padding and
  long-text bonus) rather than by the lines drawn (captured, `wrap_band` on the Mac and on
  Windows). A line that is drawn whole but leaves less than autofit's padding to the column is
  fitted as two, on both platforms: on Windows "aaaa bbbb cccc dddd" distributed in a default
  column makes a 60 pt row, as in Excel, where 0.6.0 gave 45, and on the Mac "awww awww" wrapped
  in a 66 pt column a 32 pt row, where 0.6.0 gave 16. Rich text still fits the lines it draws.
- A row fitted to text turned 90 degrees is autofit's width of the text (xlformat's
  `autofit_width`), the same rows as before on the Mac and whole pixels on Windows: Calibri 11
  "Rotated text here" fits 87.75 pt (117 pixels), as Excel for Windows, where 0.6.0 gave 88.
- An empty cell styled with turned text no longer counts for where its row's bottom-aligned text
  sits: beside an empty cell styled Calibri 24 at 45 degrees, Calibri 11 text in a 32 pt row
  sits 29 pt below the row's top, where 0.6.0 put it at 26 (captured, `row_bottoms`, on both
  platforms).
- A row fitted to text turned 90 degrees in a font below 9 points takes the pad of 5 points the
  rule gives there, where it was held at 7: Calibri 7 "Rotated text here" fits 53 pt, where 0.6.0
  gave 55 (captured, `row_bottoms`, 6 to 8 points, Excel for Mac).
- With `platform="windows"`, a row height the file stores is laid out in whole pixels, as Excel
  for Windows lays it out (captured, `windows/stored_rows`): a row stored at 32 pt is 31.5 pt
  (42 pixels) and each row below it moves up with it, where 0.6.0 kept 32.
- With `platform="windows"`, superscript and subscript rows are fitted as Excel for Windows fits
  them, by the font's pixels per em (captured, `windows/row_height_fitted`): a Calibri 11
  superscript makes a 23-pixel row (17.25 pt) and a subscript a 24-pixel one (18 pt), and both at
  24 pt a 48-pixel one (36 pt), where 0.6.0 gave 15.5, 16, 35.25 and 35 pt, not whole pixels.
- Requires xlformat 0.11 (`xlformat>=0.11,<1`), whose Windows rows cover every size from 1 to 72
  points by pixels per em in Calibri, Arial, Times New Roman, Courier New and Aptos Narrow. With
  `platform="windows"`, a Times New Roman 60 pt row is 102 pixels (76.5 pt) and a Calibri 41.5 pt
  one 71 (53.25 pt), where 0.6.0 with xlformat 0.10 gave 99 and 72, the Mac's heights rounded to
  pixels (0.6.0 with xlformat 0.11 gives the same as now); only sizes above 72 points still take
  them (unverified).
- Requires xlrecalc 0.13 (`xlrecalc>=0.13,<1`), which computes 3-D references and unions of
  references as Excel does, and `LINEST` over several x columns. In a workbook openpyxl wrote (no cached values), `=SUM(Jan:Mar!A1)`
  shows the sum, `=Jan:Mar!A1+1` shows `#REF!` and `=SUM((Jan!A1,Jan!A1:A2))` the sum of its
  areas, where 0.6.0 with xlrecalc 0.11 showed them empty and reported them under "external or
  3-D reference" and "a union of ranges". A 3-D reference or a union given to a function no
  capture shows reading one keeps the file's value and is reported under a label naming the
  function as the file writes it (`a 3-D reference in _XLFN.RANK.EQ`).
  `=INDEX(LINEST(A1:A5,B1:C5),1,3)` over two x columns shows the fit's intercept, where 0.6.0
  showed it empty and reported it under "not computed".
- Requires xlio 0.5 (`xlio==0.5.*`), whose readings change where Excel shows a value other than
  the one it saves (xlio's changelog lists them): a cell font's size is cut to twentieths of a
  point, so a font of 12.34 pt reads 12.3, where 0.6.0 read 12.34, and a row with a custom height
  of 0 reads `Row.hidden` (it was already laid out 0 high, and still is).

### Fixed
- A face the file names in two cases (`Tahoma` and `tahoma`) gives one `font.no_metrics`
  notice for each function, under the spelling met first, where 0.6.0 gave one for each
  spelling.

## [0.6.0] - 2026-11-25

### Added
- `SECURITY.md`, linked from the README: what sheetpeek's code covers (output that must be
  escaped, time and memory a workbook may take), how to report a security problem privately
  through GitHub's private vulnerability reporting, where a problem in reading, formulas or number
  formats goes (xlio, xlrecalc, xlformat), and which releases receive fixes (the latest).
- A face xlformat measures for widths but not for rows, lines or insets is reported: one
  `font.no_metrics` notice for each such function, naming the face and the function in its
  context (`{"font": "Verdana", "function": "row_metrics"}`), where nothing was reported. The
  function's answer is Calibri's at the same size, as before for rows and lines. The notice
  for a face without glyph tables names `text_width` as its function (`{"font": "Segoe UI",
  "function": "text_width"}`, where the context held the face alone). The feature the code
  reports is named "fonts measured as Calibri", where it was "fonts without glyph tables".

### Changed
- Laying out a sheet of many styled empty cells takes much less memory: the layout no longer
  keeps a record of what each such cell shows while it builds the output. On a generated
  workbook of 14.8 million cells, nearly all styled and empty (`bench/large_workbook.py`),
  laying out every sheet in `excel` mode peaks at 1,977 MiB, where 0.5.0 peaked at 3,508 MiB,
  and takes 50.7 s, where it took 54.7 s (best of three, measured together). The output is
  unchanged.
- Requires xlrecalc 0.11 (`xlrecalc>=0.11,<1`). A formula Excel computes on opening is computed
  as the sheet's `platform=` and `regional_settings=` say: with `platform="windows"`,
  `=CHAR(128)` shows "€" and `=CODE("€")` 128, as Excel for Windows gives them, where they
  showed Excel for Mac's "Ä" and 219; and text is ordered and compared as Excel for Windows
  orders it (sorting, lookups, comparisons).
- On the Mac, MS Sans Serif is measured as Times New Roman, the face xlformat substitutes for
  it, as Excel measures it, where it was measured as Calibri with a `font.no_metrics` notice:
  "Hello world" in MS Sans Serif 10 is 48 points wide, where it was 44.
- A row fitted to text in a face xlformat has no row metrics for is fitted by xlformat's row
  model with Calibri at the same size, as the text is measured, where the model was left out
  for it: one wrapped line of Verdana 11 makes its row 16 points, Calibri 11's, where it made
  15 (unverified, no capture in this repository yet).
- Requires xlformat 0.10 (`xlformat>=0.10,<1`), which measures text from captures of Excel
  for Mac and of Excel for Windows. 0.5.0 runs with any xlformat from 0.8 on, so its users who
  have installed xlformat 0.10 already see these changes; what is new for them is the
  `font.no_metrics` notice for a face measured for widths only (above).

  On Excel for Windows (`platform="windows"`):
  - 25 families are measured, where Calibri, Aptos Narrow and Arial were and the others were
    measured as Calibri: "Hello world" in Times New Roman 11 is 51 points wide, where it was 54.
    A face whose insets xlformat has no Windows table for (Times New Roman among them) is
    placed between Calibri's, reported as `font.no_metrics` with `"function": "text_insets"`.
  - Rows fit fonts at more sizes as Excel for Windows fits them: Calibri at 6 to 72 points and
    every half size to 40, and Arial, Times New Roman, Courier New and Aptos Narrow at 6 to 40, in
    whole pixels (captured, `windows/row_height_fitted`): Calibri 11.5 makes a 15-point row,
    where it made 15.75, and Arial 30 a 37.5-point row, where it made 36.75.

  On Excel for Mac:
  - 24 more families are measured, 27 in all (Times New Roman, Courier New, Courier, Tahoma,
    Arial Narrow, Verdana and Impact among them), where they were measured as Calibri with a
    `font.no_metrics` notice: "Hello world" in Times New Roman 11 is 55 points wide, where it
    was 53, and a theme whose minor font is Courier New gives Excel's 61-point default column,
    where it gave 53 (captured, `theme_fonts_palette`). Their text sits between their own insets,
    where it sat between Calibri's: Verdana 20 starts 5 points into its cell and ends 4 points
    before the next gridline, where it started 4 and ended 3 (xlformat's captures).
  - Calibri, Aptos Narrow and Arial at sizes without a captured table are measured by the rule
    where they were scaled from the nearest table: a Normal font of Calibri 13 has a 7-point
    digit and a 61-point default column, where it had 6 and 53, and every row fitted to text
    turned 90 degrees at 13 to 36 points now matches Excel's (captured, `row_height_fitted`). A
    superscript in Calibri 11, drawn at 7 points, is 4 points an "H", where it was 5 (captured,
    `text_steps`).
  - Each character outside ASCII in Windows-1252 is measured by its own width, where it was
    measured as a digit: "25°C ± 0.5" in Calibri 11 is 46 points wide, where it was 49.
  - Right-aligned italic text ends further from the cell's right edge, as Excel places it: 4
    points in Calibri 11 italic, where it was 2 (xlformat's captures).
  - A Normal font of 409 points gives Excel's 1,761-point default column, where it gave 1,735
    (captured, `package_more`).
  - Italic text's overhang follows one rule per face, captured at every size from 6 to 192,
    where it was scaled from the nearest captured size: with the insets above, right-aligned
    Arial italic 54 ends 17 points before the next gridline, where it ended 8.

## [0.5.0] - 2026-11-24

### Added
- `platform=` and `regional_settings=` on `read()`, `open()`, `render()`, `render_workbook()`
  and `notices()`, and `--platform` on `sheetpeek view` and `sheetpeek serve`: `"windows"`
  shows a workbook as Excel for Windows at 96 dpi shows it, through xlformat's Windows tables:
  column widths in whole pixels (a default column is 48 pt, where the Mac's is 53), built-in
  formats from the regional settings (format 14 is `m/d/yyyy`), text measured in pixels between
  insets in pixels (3 and 2 at Calibri 11), and rows, where text sits in them and its
  underlines and strikethrough in whole pixels (three
  wrapped lines of Calibri 11 take 60 px, 45 points, where the Mac's take 48 points; an
  underline is 1 px thick). In HTML a line that reaches past its row is drawn on into the row
  below, as Windows draws it; Excel for Mac cuts it at the row. Superscript and subscript rows
  keep Excel for Mac's rules. Font sizes outside xlformat's Windows row tables (which cover
  mostly 9 to 24 points), including the sizes shrunk text is drawn at, take Excel for Mac's
  heights and baselines rounded to whole pixels: unverified on Windows. `platform` takes
  `"mac"` (the default), `"windows"` or an `xlformat.Platform`; `regional_settings` an
  `xlformat.RegionalSettings`, by default the platform's en-US settings. A sheet keeps the
  platform it was read with, as `Sheet.platform` and `Sheet.regional_settings`.
  In HTML, Excel for Windows' `slantDashDot` side borders are drawn as Windows draws them, a
  dash-dot of period 18 px whose dashes lean, and no longer reported; a `slantDashDot` diagonal
  is still drawn as `mediumDashDot` and reported.
  Shrink to fit on Excel for Windows draws text at whole-pixel "H" advances, every one below
  the unshrunk advance except 6, down to 2, as Windows draws it (Calibri 11's 9 px "H" takes
  8, 7, 5, 4, 3 and 2 px).
- A cell whose font lies at entry 1,000 or later of the workbook's font table (`styles.xml`'s
  font list, then each rich-text run's own font in cell order) is drawn and measured as Excel for
  Mac draws it, in Calibri 12 (its row fitted and its column autofitted to it), black, or a run in
  its own color, and reported as `font.cut`. With `platform="windows"` it is drawn as Excel for
  Windows draws it, in Aptos Narrow 11, from entry 1,000, or 999 when the Normal font is not the
  theme's body font (a Times New Roman Normal font under a Calibri theme).

### Changed
- Requires xlrecalc 0.10.1 (`xlrecalc>=0.10.1,<1`), whose `XIRR` finds its rate as Excel does,
  Excel's own digits where the last places differed, and finds a negative rate from a negative
  guess: -1,000 then 100 and 100 a year apart, guessed at -0.5, give -0.6293 (was `#NUM!`).
- Requires xlformat 0.8. Text sits between insets that follow the cell's font, as Excel
  places it (captured), where they were 3 and 2 points for every font: Calibri 20 text starts
  4 points into its cell and ends 3 points before the next gridline, Calibri 36 6 and 5 (Calibri
  11 keeps 3 and 2), and wrapping, shrink to fit and an accounting underline's span under text
  take the same room. Shrunk text starts by its drawn size's inset (twelve "H"s of Calibri 11
  in a default column, drawn at 4/7, start 2 points in, where they started 3), and shrink to
  fit can choose a smaller level in a large font (four "H"s of Calibri 20 in a default column,
  drawn whole before, are shrunk to an 11-point advance).
- Shrink to fit draws text at a whole-point "H" advance, every one from the unshrunk advance
  down to 1, choosing the largest at which the text, plus 3/8 of an advance, fits the cell less
  a point, as Excel draws it (captured, `text_steps`): ten "H"s in a default Calibri 11 column
  are drawn at 5/7 of their size (was 4/7) and 25 at 2/7 (was 1/7); under a Calibri 16 Normal
  font, 11 at half size (was 3/7) and 22 at 0.3 (was 1/7), where sevenths were taken at every
  size before.

### Fixed
- A merge across rows fits no row with its font, as Excel fits them on the Mac and on Windows
  (captured, `merge_rows` and `windows/merge_rows`):
  Calibri 24 merged over A1:A2 leaves both rows 15 pt (was 31 and 15). A merge across columns
  still fits its row to its font, and no merge to its wrapped lines.

## [0.4.0] - 2026-11-23

### Added
- `TextRule.thickness`: each underline and strikethrough line's thickness in points at zoom 100,
  from xlformat's `rule_metrics` (2 pt for Calibri 36, where Excel draws it 2 screen points
  thick). The HTML output draws a rule thicker than a point at its thickness.
- `TextRule.gap`: a double underline's second line's top below the first's, in points at zoom
  100, from xlformat's `rule_metrics`: two thicknesses, but 3 pt for Times New Roman at 37 to
  40 points, whose lines are 1 pt thick, and Courier New's own gap (3 pt at 20 points, 5 at
  36, 9 at 72). The HTML output draws it.

### Changed
- Requires xlformat 0.7 (`xlformat>=0.7,<1`), whose row and rule measurements cover Courier New
  and whose column budgets take a large cell font's padding (the entries below).
- Requires xlrecalc 0.9 (`xlrecalc>=0.9,<1`), whose `RATE` finds rates where 0.8.1 gave
  `#NUM!`: `RATE(120,62725.56,-5000000,0)` under a percent format shows `0.73109%`, as Excel
  does (was `#NUM!`).
- Row heights come from xlformat's row model at the font's own face and size: Arial, Times New
  Roman, Courier New, Georgia, Calibri and Aptos Narrow at every size from 1 to 72 points, half
  sizes included, where the nearest of nine measured sizes, and Calibri's heights for another
  face, were taken before. Calibri 19 is 25 pt (was 24), Calibri 40 52 pt (was 31), and a
  Times New Roman or Georgia 11 Normal font gives 14 pt rows (was 15), as Excel fits them.
  Past 72 points a row takes 72's height scaled with the size (unverified; Calibri 100 is 127
  pt, was 31), at most 409.5, Excel's tallest.
- Bottom-aligned text in a row sits on one baseline, set by the largest font in the row, empty
  styled cells and accounting underlines included: Calibri 11 beside Calibri 17 in a 60 pt row
  sits 5 pt above the bottom (was 3), plain text beside an accounting underline 6 pt (was 3),
  in fitted and fixed rows alike, and cells in hidden columns too; angled and stacked cells
  and merges across rows leave it, as Excel draws them. Wrapped text in a face with a smaller
  line inset than the row's sits that much higher. Text merged across rows sits on its first
  row's baseline, and vertically distributed or justified text on its own font's, whatever the
  row's other fonts.
- Top-aligned text has its baseline at its own size plus 1 point, and centered text is placed by
  its own font's height, at every size (the nearest measured size's before): Calibri 13 and 17
  now sit where Excel draws them. Shrunk text top and centered is placed by its drawn size.
- Underlines and strikethrough are placed by xlformat's `rule_metrics` for the face and drawn
  size: at 36 points a single underline is 4 pt below the baseline (was 3), a strikethrough
  9 pt above (was 10). Courier New is included from 6 to 72 points, where Calibri 11's
  offsets scaled with the size were taken: at Courier New 11 a single underline is 2 pt below
  the baseline (was 1).
- An accounting underline adds xlformat's points to the row (3 at Calibri 11, more at larger
  sizes, Courier New's own from 5.5 to 72 points, where 3 was taken: a Courier New 72 row
  with one is 106 pt) and to each wrapped line: three wrapped lines of Calibri 11 with one
  take 57 pt (was 48), distributed text 19 (was 18), and each line is 18 pt below the last
  (was 15).
- The fonts of a row's own style and of the sheet's column styles count in row heights and in
  the shared bottom baseline, as Excel counts them for the cells the file has no element for: a
  column styled Calibri 24 fits every row without a style of its own to 31 pt (was 15 under
  Calibri 11). A style index past the stylesheet's formats is ignored.
- Superscript and subscript follow Excel at every size (Calibri; other faces take the same
  rules, unverified): a cell acts at its size rounded up and is drawn at round(2s/3) of it,
  raised floor(s/2) or lowered floor(s/5) (was 2/3 of the size, raised round(0.48 × size),
  lowered round(0.18 × size)). A subscript lowers the row's shared baseline to l + B(d): plain
  text beside a Calibri 24 subscript sits 8 pt above the bottom (was 3). A fitted row is its
  largest part above the baseline plus its largest part below, a superscript's part above from
  Excel's rows: a Calibri 24 superscript or subscript fits 35 pt (was 37), a row with both 37
  (was 40), and a 12.5 pt superscript the 13 pt row, 20 (was 18).
- A number in a cell font whose column padding is wider than the Normal font's (a digit of 9
  points or more under a smaller Normal font, such as Calibri 18 or Arial 16 cells in a
  Calibri 11 workbook) loses the difference from its budget in Excel mode, as Excel shows it
  (xlformat 0.7): Calibri 18 `123456` in a column of width 10 shows `1E+05` (was `123456`),
  `12` at width 4 shows `#`.
- A fitted row is at least its fonts' largest ascent plus their largest descent: an accounting
  underline at Calibri 6 or 8 under Calibri 11 makes a row of 17 pt (was 15), at Calibri 10
  18 pt (was 17).
- Laying out a sheet takes as long as in 0.3.0; on the largest public workbook, at 264,432 rows,
  its peak memory is about 2 % higher (3.6 GiB, [`ARCHITECTURE.md`
  §5.2](https://github.com/sheetmill/sheetmosaic/blob/v0.4.0/ARCHITECTURE.md) at that release).

### Fixed
- An indent level is three spaces of the Normal font, as Excel draws it (captured, screen suite
  `text_steps`): 6 pt under a Calibri 9 Normal font, 9 pt under Calibri 12, 12 pt under
  Calibri 16 and 15 pt under Calibri 24, where one digit's width (5, 6, 8 and 12 pt) was taken
  before. Under Calibri 11 and Aptos Narrow 11 and 12 it stays 6 pt.

## [0.3.0] - 2026-11-22

### Added
- `recalc_on_load="excel" | "always" | "never"` on `read`, `open` and `Book`, and
  `--recalc-on-load` on `sheetpeek view` and `sheetpeek serve`: which formulas show a value
  computed by xlrecalc rather than the one the file holds, with xlrecalc's values and meaning.
  The default, `"excel"`, is Excel's rule on opening a file: a file another program wrote (such
  as openpyxl), or one an older Excel calculated, is recalculated whole; in a file Excel saved,
  only the cells it marked (volatile cells and their dependents).
- The notice `value.not_computed`: a formula xlrecalc does not compute (a function it does not
  implement, or a cell that depends on one) keeps the value the file holds, and is reported
  with xlrecalc's reason.
- `Font.theme_color`, the theme color a font color comes from (Excel's `Font.ThemeColor`), and
  `Sheet.theme_colors`, the workbook theme's twelve colors.
- Tables are read: `Sheet.tables` holds each table (`Table`: its range, header and totals rows,
  its `TableStyleInfo`) and `Sheet.table_styles` the styles they name, the workbook's own or
  Excel's presets (`TableStyle`, `TableStyleElement`), each element's `DifferentialFormat`
  holding only what the file sets, its colors resolved through the theme.
- `RenderedCell.display_style`: the style a cell is displayed in, what Excel's
  `Range.DisplayFormat` reports: the cell's own style with its table's style stacked beneath
  it (the whole table, stripes over visible rows and columns, first and last column, header and
  totals rows and their corners, and their lines), the cell's own fill, bold, italic, underline,
  strikethrough, sides, and a font color other than the Normal style's winning; `cell.style`
  itself where nothing stacks. Tested against Excel 16.115 (Microsoft 365) on all 60 presets and
  the rules around them, 2,724 cells and their edges. `RenderedCell.fill`,
  `font` and `color` follow it. HTML draws table styles; rich draws their bold and approximates
  their fills and colors; text, Markdown, CSV and TSV report them as the fills, bold, colors and
  lines they cannot show.
- Filters are read: `Sheet.autofilters` holds the sheet's filter and each table's
  (`AutoFilter`, with `FilterColumn` and `SortCondition`), and the layout marks each header cell
  that draws a filter button with its glyph (`RenderedCell.button`: `plain`, `filtered`,
  `ascending`, `descending`, `filtered_ascending`, `filtered_descending`), as Excel draws them:
  one per column, none where the file hides it or on a hidden column or row, a sort arrow on every
  sorted column. HTML draws them over the header text, at Excel's size (the row's height up to 17
  screen points) and in its six glyphs: plain, filtered, sorted up, sorted down, and filtered
  and sorted up or down; `buttons="none"` leaves them out. New HTML class `sp-fb`. `rich` and plain text put a `▾` in each header cell's last
  character, Markdown and delimited text report them.
- Notices: nothing a workbook uses is dropped silently. `Sheet.notices` and
  `RenderedSheet.notices` hold a `Notice` for each kind of thing the file uses that sheetpeek does
  not read yet, or that the layout approximates, and `sheetpeek.notices(source, to=...)` adds what
  that output cannot show, without rendering. A notice has a dotted code (`FEATURES` lists them),
  an outcome (`omitted` or `approximated`), a reason, the cells and the output. What an output
  loses nothing by leaving out is not reported: a black font color (the text an output without
  colors draws) and a white solid fill (its paper), whatever sets them, a table style included.
- Reported when a file uses them, until they are drawn: phonetic guides, row and column formats, sheet views (right to left, formulas,
  page layout, split panes), conditional formatting,
  sparklines, slicers, timelines, pictures, charts, shapes, embedded objects, form
  controls, background pictures, notes and threaded comments, tab colors (drawn only on the workbook page), dialog sheets, macro sheets, and any sheet element or extension sheetpeek
  does not recognize. A file is reported for what it uses, not what it contains: margins, page
  setup, protection and validation, which draw nothing, are never reported. A linked picture is
  reported as refused: Excel fetches the linked file, sheetpeek never does.
- `render(on_notice=...)`: a callable that receives each notice, or `"ignore"`. Without it,
  `render` issues one `NotShownWarning` when there is something to report.
- A backend may declare `support`, a mapping from feature code to `Support`; one without it has
  every feature reported as not shown. `Book.notices` lists chartsheets.
- `HTMLBackend(notices=True)` lists what the page does not show after the sheet; `sheetpeek serve`
  turns it on.
- `sheetpeek view --notices summary|full|none`, `--strict` (exit status 3 when anything is not
  shown) and `--suppress CODE`.
- `CellRange.intersection`.
- Hidden zeros: a sheet saved with "show a zero in cells that have zero value" off
  (`showZeros="0"`) shows a value equal to 0 as an empty cell under a format without a zero
  section, as Excel does; the cell still stops text spilling into it.
- Hyperlinks are drawn. HTML wraps a linked cell's text in an anchor, which adds no color or
  underline of its own, since the cell's format draws a link as in Excel; its `title` is the
  file's tooltip. A link to a cell on the page goes to that cell (the cell gets the id `sp-` and
  its coordinate). `HTMLBackend(new_tab=True)` opens external links in a new tab. `rich` draws
  terminal hyperlinks, and Markdown `[text](url)` links; plain text, CSV and TSV keep the text.
- By default only `http`, `https` and `mailto` targets become links. `javascript:`, `data:` and
  any other scheme are never linked: drawn as plain text, never written into the output, and
  reported (`link.scheme`).
- `local_links=True` on `HTMLBackend`, `RichBackend` and `MarkdownBackend` also links `file:`
  URLs and relative, UNC and drive-letter paths, which Excel follows; such links point into the
  viewer's own files and reveal the paths the workbook names, and a target starting with `//`
  resolves to a network host when a page is served, as an `http` link would. Without it they are
  drawn as text and reported by each output (`link.local`).
- A `HYPERLINK()` formula whose first argument is a string links its cell. One with a computed
  target, or in a shared or array formula, is reported (`link.computed`); a cell with both a
  hyperlink element and a `HYPERLINK()` formula takes the element's (`link.conflict`). A link on
  an empty cell is reported (`link.empty_cell`), and so is a link to another sheet or a defined
  name, which HTML shows as a link that goes nowhere (`link.elsewhere`).
- Outlines (grouped rows and columns). `Row` and `Column` carry `outline_level` and `collapsed`,
  and `Sheet.outline` an `Outline` (summaries below or above, right or left, whether the sheet
  view shows the symbols, the depths; Excel ignores `<outlinePr showOutlineSymbols>`). The layout derives the groups and gives
  `RenderedSheet.outline`, the bars, ticks, dots and buttons of each row and column
  (`RenderedOutline`, `OutlineMark`). The HTML backend draws Excel's outline gutter beside the
  headings, at Excel's screen sizes (4/3 CSS pixels a screen point, the cells' scale, so it keeps
  its proportion to the rows; its lines 1 and 2 px), in its colors in either appearance, with
  level buttons when both headings are
  drawn; `rich` and plain text draw it in characters; Markdown, CSV and TSV report it as not
  shown. A range that cuts a group reports the button it leaves out (`outline.cut`). A level is read as
  Excel reads it: modulo 8, and one that is not decimal digits as none.
- `buttons="static" | "none"` on `HTMLBackend`, `RichBackend` and `TextBackend`: whether to draw
  Excel's buttons, which do nothing in a static output: the outline gutter, and the filter
  buttons (above). New CSS custom
  properties `--sheetpeek-outline-paper`, `--sheetpeek-outline-ink`,
  `--sheetpeek-outline-button`, `--sheetpeek-outline-button-paper`,
  `--sheetpeek-outline-stroke`, and classes `sp-ol`,
  `sp-olbutton`, `sp-ollevel`.
- Pattern fills: the 17 patterns are drawn in HTML as Excel draws them, from tiles captured on
  the screen, anchored at the sheet's origin, a tile pixel a whole screen point at any zoom.
- Gradient fills: linear gradients at Excel's angle, which is taken in the unit cell, and path
  gradients in rectangular bands.
- Borders: the four sides in all 13 styles and their colors, and diagonals, drawn in HTML as a
  layer of lines in CSS px. Where two cells' sides meet, the layout keeps the one Excel draws:
  the stronger style, then of one style the lower `2R + 5G + B` of the resolved color, an exact
  tie to the larger blue. It keeps each cell's own sides around a merge, and drops the vertical
  sides that spilled text crosses. A diagonal lies over the cell's text, as
  in Excel. `slantDashDot` is drawn as `mediumDashDot`, and reported.
- `CellStyle.fill_spec` (a `Pattern` or a `Gradient`) and `CellStyle.borders` (a `Borders` of
  `Side`s), and `RenderedSheet.borders`, a `RenderedBorders` of the resolved lines in
  `excel` mode. New public types: `Pattern`, `Gradient`, `Fill`, `PatternKind`, `Borders`, `Side`,
  `BorderStyle`, `RenderedBorders`, `Diagonal`. `Gradient.drawn_stops` gives a gradient's stops
  as Excel draws them, for any output (black implied at the ends, stops at one position split
  as Excel splits them).
- Census codes `fill.pattern`, `fill.gradient`, `border`, `border.diagonal` and
  `border.slant_dash_dot`, declared by every output: `rich` shows a pattern as one blended color
  and a gradient as its midpoint color; borders are drawn only in HTML so far.
- The HTML classes `sp-fills` and `sp-borders`.
- Text styles are drawn in HTML (`excel` mode), from captures of Excel for Mac: superscript and
  subscript (two thirds of the size, raised or lowered, rows fitted taller); accounting
  underlines (under text across the cell, under a number across the number, 3 pt lower, rows 3 pt
  taller); shrink to fit (the largest seventh of the size that fits, in place of `####`; shrunk
  text never spills); vertical justify and distributed (lines spread from the top to the bottom,
  text wrapped); indent on horizontally distributed text; reading order (`general` text that
  starts right-to-left aligns right, and is drawn as a right-to-left paragraph unless the order
  is left to right).
- `Font.vert_align`; `CellStyle.shrink`, `CellStyle.reading_order` and
  `CellStyle.justify_last_line`; `TextRun.scale`, `TextRun.rules` and `TextRun.direction`; and
  `TextRule`, an underline or strikethrough of a run.
- The HTML classes `sp-rule` and `sp-double`: underlines and strikethrough.
- Census codes `font.vert_align`, `text.shrink` and `text.reading_order`, which every output
  declares: `rich` and plain text clip shrunk text at full size and keep `#` for a number too
  wide, and draw superscript and subscript at full size (`rich`) or plain (text); Markdown draws
  them as plain text.
- Theme fonts: a font of the theme's body or heading scheme is drawn in the theme's typeface,
  whatever name it stores, as Excel draws it. `Font.name` is that typeface; the new
  `Font.scheme` and `Font.stored_name` keep what the file says. The Normal font follows the theme
  too, so column widths take the theme font's digits; a theme typeface xlformat has no glyph
  table for is measured as Calibri and reported (`font.no_metrics`). Without a theme part,
  minor-scheme text is drawn in Aptos Narrow, the minor font of Excel's own default theme.
- The grid color: `Sheet.grid_color` reads `<sheetView defaultGridColor="0" colorId>` through
  the workbook palette. HTML draws the gridlines in it, one device pixel wide as Excel does;
  `rich` draws the column separators in it.
- `Sheet.palette`: the workbook's own indexed palette, `None` when it has none. A number format's
  `[ColorN]` is drawn from it, as Excel draws it, where 0.2.0 drew Excel's default palette; the
  eight named colors (`[Red]`) keep their standard colors.
- Rich-text runs are drawn, in shared and inline strings, from captures of Excel for Mac. A run
  without properties takes the cell's font, and a run with properties takes nothing from it. In `excel` mode each run is
  measured in its own font for spill, `####`, wrapping and shrink to fit, and each line takes the
  height of its largest run; a fitted row takes the cell's own font too. HTML draws a nested span per run on one baseline, superscript and
  subscript runs raised and lowered; Markdown with `emphasis=True` marks each run's bold and
  italic.
- `Cell.runs`, the runs of a cell's text, and `TextRun.spans`, each piece of a line with its
  font, width, size and baseline shift. New public type: `TextSpan`.
- Census code `text.runs`, which every output declares: `rich` draws runs in the cell's font,
  plain text, CSV and TSV leave them out, and Markdown shows bold and italic runs with
  `emphasis=True`. A cell with runs is also counted under each font feature its runs use.
- Rotated and stacked text are drawn in HTML (`excel` mode), from captures of Excel for Mac.
  Angled text is one line turned about the start of its baseline, placed in the cell by its
  turned box (general text left for positive angles below 90 and at -90, right otherwise; fill,
  justify and distributed left for positive angles and right for negative ones, distributed
  centered at 90), spilled into empty neighbors in the direction it runs (fill never), clipped at a custom-height row, with
  fitted rows grown to it (at 90 and -90 degrees as Excel fits them, a point taller every 30
  points of text past 90); an angled value shows in full, never `#` or shortened. Stacked text
  draws one character a line, each centered on one axis: the cell's middle, or for left and
  right alignment a distance from the near edge that grows with the size. `rich`, plain
  text, Markdown and CSV draw both horizontally and report them. Wrapped angled text wraps along
  the turned direction, as Excel draws it, and leaves its row as it is; wrapped stacked text is
  drawn on one line and reported (`text.stacked_wrapped`). The side borders of an angled cell slant with
  the text into a parallelogram and the text sits between them, as Excel draws them
  (`SlantedBorders`, `RenderedBorders.slanted`); a merge's borders stay upright and its text is
  placed as without borders, reported (`border.slanted`).
- `CellStyle.rotation` and `CellStyle.stacked`; `TextRun.angle`.
- Census codes `text.rotation`, `text.stacked` and `border.slanted`, which every output declares.
- `Book.sheets`: every sheet in workbook order as a `SheetInfo` (name, kind, state, tab color).
  Kinds come from the workbook's relationship types: `worksheet`, `chartsheet`, `dialogsheet`,
  `macrosheet`. Tab colors are `RRGGBB` through the palette and theme; `auto` is `None`.
- `sheetpeek.render_workbook()`: every sheet on one static HTML page, with Excel's tab strip
  below the sheets, or above them with `tabs="top"` (visible sheets in file order, tab colors as
  Excel draws them; hidden sheets with `hidden_sheets=True`, hidden rows and columns with
  `show_hidden=True`). Links to a cell of another sheet on the page go there. Chartsheets and dialog
  sheets get a tab and a line saying they are not shown.
- `sheetpeek view --all-sheets` writes that page (`-t html` only; `--hidden-sheets` for hidden
  sheets).
- `NotAWorksheetError`, a `ValueError`, raised for a chartsheet or a dialog sheet.
- The notice `sheet.hidden`: hidden sheets the workbook page leaves out.
- The sheet view and page layout are read: `Sheet.view` (a `SheetView`: the saved
  zoom, whether zeros show, a frozen pane's rows and columns), `Sheet.print_areas` (the print
  area's ranges; `Sheet.print_area_problem` says why a part was left out: `#REF!`, a formula,
  another sheet), and the manual page breaks, `Sheet.row_breaks` and `Sheet.column_breaks`.
- HTML draws the zoom saved with each sheet, as Excel opens it, a whole one past Excel's zoom
  control's 10 to 400 too (Excel opens and draws 5 and 401; sheetpeek keeps 1 to 1000, its own bound);
  `HTMLBackend(zoom=...)` (10 to 400), `sheetpeek view --zoom` and `serve`'s `?zoom=` override it. Cells, text and headings
  scale; lines, pattern tiles and outline symbols keep their screen size, as in Excel.
- HTML draws a frozen pane: the freeze lines, and on a whole page the frozen rows and columns held
  in place while the page scrolls, through CSS `position: sticky` (no script).
  `HTMLBackend(freeze="panes" | "static")` chooses; a fragment draws only the lines by default.
  Every row and column of the range is drawn; the saved scroll position is not followed.
- `render(print_area=True)`, `sheetpeek view --print-area` and `serve`'s `?print_area=1` show the
  sheet's print area instead of its used range, as Excel prints it: each of its ranges as a
  block, in the file's order, whole columns or rows cut to the used range. Off by default.
- `HTMLBackend(page_breaks=True)` and `sheetpeek view --page-breaks` mark manual page breaks
  with a solid blue line, as Excel's page break preview draws them. Off by default.

### Changed
- xlrecalc (`xlrecalc>=0.8.1,<1`) is a required dependency, for recalculation on opening. A
  formula cell shows the value Excel shows when it opens the file, where 0.2.0 showed the cached
  value: a formula written by openpyxl, which stores no value, shows its result where it showed as
  empty with the warning "formula cell(s) have no cached value", and a cached value in such a file
  is recomputed. `value.no_cached_value` and its warning now count only the formulas without a
  value that xlrecalc does not compute. A formula is computed only when a range read holds it, and
  only the sheets its evaluation reaches are read for it. Reading every sheet (best of three,
  measured together on a quiet machine; [`ARCHITECTURE.md`
  §5.7](https://github.com/sheetmill/sheetmosaic/blob/v0.3.0/ARCHITECTURE.md) at that release gives
  the run): the largest public
  workbook (15.2 million cells, 10 formulas, all recalculated on opening) in 40.3 s and 876 MiB at
  peak, against 38.0 s and 863 MiB for the same reader without recalculation and 38.6 s and 643
  MiB for 0.2.0 (whose openpyxl reader takes less memory); a workbook of 400,001 formulas openpyxl
  wrote, with no values, in 7.7 s and 314 MiB, against 2.7 s without recalculation and 3.3 s for
  0.2.0, which showed every one of them empty; the same workbook as Excel saves it, where no
  formula is recalculated, in 3.7 s and 255 MiB, against 2.8 s and 3.5 s.
- `Font.color` of a theme color 1 font ("Text 1", Excel's default font color) is its RGB, the
  theme's dark 1 (`000000` in Excel's themes), where it was `None` like automatic: `Font.color`
  is the color Excel draws, and the new `Font.theme_color` says which theme color it comes from.
  HTML draws such text in the theme's dark 1, as Excel does under a theme whose dark 1 is not
  black; rich still shows it as the terminal's default text. Automatic stays `None`.
- Workbooks are read through xlio (`xlio==0.4.*`, a new dependency), in one pass of each sheet's
  cells, where 0.2.0 read them through openpyxl's read-only mode; values are read as Excel reads
  them (the entries below), and none of openpyxl's warnings reach the caller. Reading every sheet
  of the largest public workbook without recalculation takes 38.0 s and 863 MiB at peak, against
  38.6 s and 643 MiB for 0.2.0 (the measurement in the recalculation entry above).
- openpyxl is no longer a dependency (0.2.0 required it): nothing in sheetpeek imports it. The
  README's and the documentation's examples build their workbooks with it, so they need it
  installed.
- Column widths are taken as Excel takes them: a width from 1e30 to 1e300 is one point, where
  0.2.0 hid the wider ones (1e100 and 1e300 among them); a `baseColWidth` of 255 gives columns of 10 characters, where 0.2.0 made
  them 255; and a negative width, or one past 65,536 points, wraps at the Normal font's digit
  (under a Calibri 14 Normal font a width of 1e6 is 53,184 pt, where 0.2.0 drew 42,261).
- Files Excel opens that 0.2.0 refused are read: a color whose `rgb` is not hex (read as Excel
  reads it), an unknown sheet state (visible), a `zoomScale` that is not a whole number (100,
  as Excel opens it). Of 15,935 public workbooks (the Enron spreadsheets and xlcalculator's test
  workbooks), two refused for a print titles name of `#N/A` now open.
- Files Excel refuses are refused (`PackageError`): a cell past row 1,048,576, an error code
  Excel does not read in a cell's value (`#SPILL!` there, an unknown code), a string with text
  (`<t>`) after its runs, and a border with `<left>` before `<start>` or `<right>` before
  `<end>`; 0.2.0 read them all.
- Values read as Excel reads them: a number too large for a double is `#NULL!` (0.2.0: infinity);
  `<c t="str"><v/></c>` is the empty string, which stops a spill (0.2.0: an empty cell); in shared
  strings `_x005F_` escapes an underscore (`a_x005F_x0041_b` reads `a_x0041_b`, where 0.2.0 read
  `aAb`) and a `<t>` without `xml:space="preserve"` loses its outer spaces; a cell whose value
  metadata points at an error rich value shows that error (`#CALC!`) over its cached value.
- Sheet names are looked up without case, as Excel compares them: `Book.sheet("data")` and
  `read(path, "DATA")` find a sheet named `Data` (and keep its spelling), where 0.2.0 raised
  `KeyError`.
- Requires xlformat 0.6. Through it, text under a one-section colored General format
  (`[Blue]General`) takes the section's color, runs included, as Excel draws it, where 0.2.0 drew
  it in the font's color; a workbook whose Normal font is 18 pt or more gets Excel's
  wider column padding: its columns without a stored width are wider (2 pt at Calibri 20); and
  Arial is measured, where 0.2.0 measured it as Calibri with a warning: an Arial 10 Normal font
  gives 53 pt columns and 13 pt rows, as Excel does (0.2.0: 45 and 14), and an Arial 11 number
  in a 22 pt column shows `##` (0.2.0: `###`).
- `Cell.value` of a whole number is an `int` only below 2**53 in magnitude, a `float` above:
  it comes from the stored double, not the file's digits, so `9995806932108624` (one value in
  those 15,935 workbooks) is now `9995806932108624.0`. The rendered text is the same.
- HTML draws each sheet at the zoom saved with it, as Excel opens it, where 0.2.0 drew every
  sheet at 100 %: a sheet saved at another zoom renders at another size. Pass
  `HTMLBackend(zoom=100)` (or `sheetpeek view --zoom 100`) for 0.2.0's size.
- The HTML backend's layout and output skip the features a sheet does not use: a sheet pays for
  the newer features only where it uses them.
- Tints stored as 16-bit fractions (0.6 is stored as 0.59999389...) give the colors Excel draws:
  the tinted lightness is truncated after a small tolerance. Some fills and font colors with such
  tints were a lightness level or two off.
- `Cell.hyperlink` is a `Hyperlink` (`target`, `location`, `tooltip`, `display`, `source`), or
  `None`, in place of a string that joined the target and the location with `#`. `Hyperlink` is
  exported from `sheetpeek`.
- A sheet with grouped rows or columns whose file shows outline symbols starts with the outline
  gutter in HTML, `rich` and plain text output; `buttons="none"` leaves it out.
- `sheetpeek view` reports on standard error after the output, one line per kind with its code
  first (`sheetpeek: border: borders not shown in text (3 cells): borders are drawn only in HTML
  so far`), in place of
  `sheetpeek: warning: ...` lines before it.
- `Sheet` and `RenderedSheet` take `notices` in place of their `warnings` field; `warnings` is a
  read-only property.
- Sheet extensions (conditional formatting, sparklines, slicers and others not drawn) are reported
  as notices.
- `CellStyle.fill` of a pattern fill is the blend of its two colors by the pattern's share,
  not its foreground: a `gray0625` fill, 6.25 % black dots, was shown as solid black. A
  gradient's is its midpoint color, where it was no fill.
- A fill index past the palette is black, as Excel draws it, where it was no fill.
- Underlines and strikethrough in HTML are 1 px rules at Excel's offsets, not the browser's text
  decorations, so they stay one pixel thick at any page scale; a single or double underline runs
  1 pt past its text, as Excel 16.115 draws it.
- Text whose first strong character is right-to-left (Hebrew, Arabic) with `general` alignment
  is right-aligned in every output, as Excel aligns it.
- Vertically justified text in `characters` mode is placed at the top, and distributed text
  centered or spread, instead of at the bottom; both wrap.
- HTML headings take Excel's sizes (captured, screen suite `headings_grid`): the column band
  21 pt and the row band 22 pt, from 4 digits in the last row 4 pt plus 6 pt a digit, at
  Calibri 11 and zoom 50, 100 and 150, growing with the Normal font's size (captured at Calibri
  8 to 36). At zoom 75, 200 and 400 Excel's row band is up to 6 pt narrower, a known deviation.
  Their colors are Excel's: dark `#161616`, `#ffffff` and `#565656`; light `#f7f7f7`, `#5e5e5e`
  and `#e0dfdd`.
- A workbook palette replaces the default entry by entry in fills, while a font in indexed 0 to
  7 keeps the default color, as Excel draws it; an entry that is not a color is black; a
  `<colors>` element without `indexedColors` keeps the default palette instead of drawing
  indexed colors black.
- A row fitted to a Calibri 20 cell is 26 pt, as Excel fits it, instead of Calibri 16's 21.
- Text sits where Excel's screen puts it (`excel` mode, so HTML), from xlformat's vertical
  metrics, where it followed Excel's print layout: at Calibri 11 a top-aligned line's baseline is
  12 pt below the cell's top (was 11) and wrapped lines are 15 pt apart (were 16); a centered line
  in a 60 pt row sits at 34 pt (was 33). Bottom-aligned text is where it was. Angled text keeps
  its placement.
- A row Excel fits grows to the lines of horizontally distributed text, which wraps when drawn
  (two lines of Calibri 11 take 32 pt); it was not fitted to them.
- A dialog sheet is no longer drawn as a blank worksheet: `Book.sheet()` raises
  `NotAWorksheetError` for it, as for a chartsheet, and `sheet.dialogsheet` is a workbook-level
  notice in `Book.notices`.
- The default sheet skips an active chartsheet or dialog sheet: it is the first visible worksheet
  or macro sheet.
- `sheetpeek view --list` shows each sheet's state and kind when it is not a visible worksheet
  (`Chart  (chartsheet, not shown)`, `Data  (hidden)`), where it printed the name alone.
- `serve` marks a chartsheet or dialog sheet in its sheet list instead of linking to an error.
- Wrapped text breaks where Excel breaks it (`excel` mode, so HTML and fitted rows): a word joins
  a line only if the line fits with the space after the word. "shrink and wrap both set here"
  in a default column takes 4 lines, as in Excel, where it took 3.
- Distributed and justified lines share the room among their gaps as Excel does, counting the
  space that ends a broken line: a one-word line inside distributed text sits at the left inset,
  where it was centered; a one-word last line stays centered. Distributed text with an indent
  breaks between the indents at both ends.
- Wrapped lines that do not fit their row are placed as Excel places them: bottom and center
  text places the first lines that reach the row's bottom as a block, and the rest follow,
  clipped. Three Calibri 11 lines in a 20 pt row, bottom aligned, show the end of the first
  line and the top of the second, where 0.2.0 started them at the top.

### Deprecated
- `Sheet.layout(spill_edge=...)`: use `range_edge`, the same option under a name that also covers
  objects reaching past the range. `spill_edge` still works, with a `DeprecationWarning`, and is
  removed in 1.0; `SpillEdge` is an alias of `RangeEdge`.
- `Sheet.warnings` and `RenderedSheet.warnings`, now views of the notices that were warnings
  before. Use `notices`.

### Fixed
- Automatic and system colors are drawn as Excel draws them (captured, screen suite
  `auto_colors`): a solid fill in indexed 64 is black and one in an automatic color white, where
  both were no fill; a font in indexed 65 is white, where it was the automatic black. In the
  pattern fills and borders added in this release, indexed 64 is black and 65 white too.
- Built-in number formats are Excel's (xlformat's table, captured from Excel for Mac), no
  longer openpyxl's: a typed date, which Excel stores as format 14, shows as `1/2/24` where it
  showed `01-02-24`; formats 44 and 47 are Excel's, and the built-in ids from 50 to 163, read as
  General before, are the formats Excel gives them.
- Rows in a Normal font of Calibri 18 or 24, or Aptos Narrow 18, 20 or 24, are as tall as Excel
  makes them (Calibri 18: 24 pt, 24: 31 pt, from xlformat's captured row model); they took the
  nearest smaller measured size's height (21 pt).
- Wrapped text aligned left or right with an indent breaks its lines inside the indent; justified
  text and vertically justified or distributed text fit their rows to the lines drawn, with the
  wrap flag or without it; an accounting underline under wrapped text is drawn once, under the
  last line (captured, suite `text_style_more`).
- A cell or tab color that states two kinds takes the one Excel draws: theme before rgb, rgb
  before indexed, rgb over `auto` (captured, suites `color_kinds` and `tab_strip`), where indexed
  came first.
- Rows in a Normal or cell font of Calibri or Aptos Narrow 13, 15, 17 or 22 are as tall as Excel
  makes them (captured, suite `row_height_more`: Calibri 17, 20, 23 and 29 pt, where they were
  16, 19, 21 and 21), and so are wrapped lines in them.
- A row Excel fits to wrapped text is as tall as Excel makes it: one wrapped line is a point
  taller than the row (Calibri 11: 16 pt, where it was 15), and wrapped lines beside a larger
  font add the difference of the two faces' line insets (three Calibri 11 lines beside a 20 pt
  cell: 50 pt, where it was 48), from xlformat's captured row model.
- A date cell (`t="d"`) holding 1900-02-29, a day Excel's 1900 date system has, reads as serial
  60; the workbook was refused as unreadable.

## [0.2.0] - 2026-11-04

### Added
- `ReadLimits`, and `limits=` on `read`, `open` and `render`: `max_parts`, `max_part_bytes` and
  `max_total_bytes` for the package, and `max_cells` for the grid area of what is read and laid out.
  `sheetpeek view` and `serve` take `--max-parts`, `--max-part-bytes`, `--max-total-bytes` and
  `--max-cells`.
- `PackageError`, a `ValueError`, and `LimitError`, a `PackageError`.
- `Sheet.max_cells`, which a layout of the sheet keeps to.

### Changed
- Every file is checked before anything parses it. These are now refused: a part declaring a DTD,
  in any encoding, under any part name; a stated size that is not the part's size; a compression
  method other than stored or deflate; an encrypted part; a part named twice. Excel opens none of
  those it was tried with (all but encryption).
- Requires xlformat 0.3. Merged widths come from `column_metrics_from_points`, and text widths are
  whole points, as Excel draws them.
- `Book` opens a path once, so a book is for one thread at a time.
- A file openpyxl cannot read raises `PackageError`, with openpyxl's error as its cause, in place of
  whatever openpyxl raised: `BadZipFile`, `KeyError`, `OSError`, `ParseError`,
  `InvalidFileException`. A path that cannot be opened still raises its `OSError`.
- The file's extension is no longer checked: a valid workbook reads under any name. `.xls` and
  `.xlsb` files keep their advice to convert them, recognized by their content, then their name.
- `sheetpeek serve` has limits, lower than the library's, where it had none: it refuses for example
  a sheet of more than 1,048,576 cells unless `?ref=` asks for less. A file it refuses or cannot read
  is a 422; some of those were a 404.
- The documentation names the formula engine, `xlrecalc`, now that it is published.
- The documentation and `sheetpeek serve --help` say that `serve` is not for production.
- `sheetpeek serve` reads two workbooks at a time, and answers 503 with `Retry-After` when no slot
  frees up within 2 seconds.
- Numbers 0.1.0 took as given follow Excel: a negative row height is its magnitude, and a font size
  of -1 is size 1. A font size of 0 or 410, a `baseColWidth` of 300 and a `defaultRowHeight` of NaN or
  infinity are refused, as Excel refuses them.
- Layout no longer formats the empty columns it may add for spilled text: 300 rows with one long text
  take 2.2 s and 293 MB in `excel` mode, from 5.0 s and 793 MB, and a little less in `characters` mode.

### Fixed
- A number no column, row or font can have no longer raises a raw `ValueError`, `OverflowError` or
  `ZeroDivisionError` from the layout: a column width or `defaultColWidth` of NaN, infinity, or a
  negative or enormous number; a row height, or a `defaultRowHeight` with `customHeight`, of NaN,
  infinity or an enormous number; a font size of NaN, infinity, an enormous number, or a fraction such
  as 0.5 or -0.5. Each is taken as Excel takes it, or refused where Excel refuses it.
- A column in `characters` mode is at most 255 characters, Excel's own limit. A width of 1e4 made a
  column of 9,999 characters, which cost 936 MB at 10,000 rows.
- OOXML's `_xHHHH_` escapes in text are decoded, as Excel decodes them: `a_x000D_b` holds a carriage
  return, not the literal text. Two known deviations come from openpyxl, in shared strings:
  `_x005F_x0041_` shows `A` where Excel shows `_x0041_`, and whitespace without `xml:space` stays.
- Control characters are not drawn, as in Excel, and do not count toward a text's width. `Cell.value`
  keeps them.

### Security
- A cell's text could put control characters into the output of every backend: DEL and the C1 controls
  (U+0080 to U+009F, among them U+009B, the one-character form of `ESC [`), which XML can hold. They
  are removed from what a cell shows. ESC and the other C0 controls, apart from tab and line breaks,
  could not get there: XML cannot hold them, and `_x001B_` stayed literal text. Decoding such an
  escape makes them reachable, and they are removed too.
- Markdown output shows a cell's text literally. Only `\\` and `|` were escaped, so a workbook could
  put HTML, links and images in the output through a cell such as `<SCRIPT>alert(2)</SCRIPT>` or
  `[a](javascript:alert(1))`, and a line break of its own into the table.
- A theme color is used only if it is one. Any text in a crafted theme's `srgbClr` or `sysClr` went
  into the HTML as it stood, inside a `style` attribute, so a workbook could put markup and scripts
  in the page, and it crashed the `rich` backend.
- `sheetpeek serve`, bound to a loopback address, answers only to `localhost`, `127.0.0.1`, `[::1]`
  and that address, with 403 otherwise. Any host name was answered, so DNS rebinding could let a web
  page read the folder's sheets.
- The command line prints no control characters or line breaks from a workbook, a file name or a
  client: sheet names from `--list`, file names in messages, the sheet and font names in HTML, and
  `sheetpeek serve`'s log lines, which any HTTP client could write to. `Book.sheet_names` and
  `--sheet` keep the name as the file has it.
- `sheetpeek serve` no longer shows absolute paths: the index shows the folder's name, and errors
  from openpyxl, which name the full path, drop the folder.
- A width such as `99999999999`, on a column or as `baseColWidth`, made `characters` mode allocate
  its width in spaces, and a merge as large as the sheet made any layout of the sheet walk 17 billion positions, whatever range
  was read.
- A crafted file or `?ref=` could use memory without bound; see the limits above. In particular a
  small file could ask for a dense grid of 17 billion cells, a 1 MB part stating a far smaller size
  could take over 2 GB as `ZipFile.read` decompressed it, and a large entity could expand within
  expat's limit: a 12 KB file gave one cell a string of 755 million characters.

## [0.1.0] - 2026-10-31

First release.

### Added
- **Reading.** `read` and `open` read a worksheet into a `Sheet`: cached values (dates as the
  serial numbers Excel stores, error values as `xlformat.ExcelError`), number formats, fonts,
  fills, alignment, column widths, row heights, hidden rows and columns, merged ranges and
  hyperlinks, in constant memory while the file is read. `ref=` reads part of a sheet.
- **Layout.** `Sheet.layout` lays a sheet out as Excel for Mac shows it, in one of three modes:
  - `excel`: Excel's geometry in points, with column and row positions (`x_pt`, `width_pt`,
    `y_pt`, `height_pt`), each text as a `TextRun` (position, baseline, width, clip window,
    anchor, font, color) and the boundaries text crosses (`RenderedRow.crossed`);
  - `characters`: whole-character columns, as Excel's Column Width dialog gives them for the
    workbook's Normal font, each cell recording the characters drawn in its column;
  - `none`: every value in full, without widths.

  Number formats come from xlformat, at the column's width: `#` for a number that does not fit,
  `General` reduced as Excel reduces it. Text spills into empty neighbors as Excel spills it,
  and past the last used column into added columns (`spill_edge="extend"`); merges, center
  across selection, indent, wrapping, hidden and width-0 columns, and fills follow Excel. Row
  heights follow Excel: the Normal font's height unless `<sheetFormatPr customHeight>` says
  otherwise, and a row fitted to its cells' fonts and wrapped lines when it has no height of
  its own.
- **Backends.** `render` with `text`, `rich`, `html`, `markdown`, `csv` and `tsv`;
  `register_backend`, and any object with a `render` method, for others. The text, rich and
  HTML backends take `column_headings` and `row_headings`.
- **HTML.** `HTMLBackend` writes a static page or fragment from `excel` mode: spilled text over
  its neighbors' own fills, clipping where Excel clips, competing spills overlapping, geometry in
  whole CSS pixels, every text anchored where Excel anchors it, and Calibri text spaced to
  Excel's widths from a bundled table of Carlito's advance widths. `color_scheme` (`"light"` or
  `"dark"`) colors the headings. Its CSS custom properties (`--sheetpeek-*`) and class names
  (`sheetpeek`, `sp-*`) are public interface: changes to them are listed here like API changes.
- **Command line.** `sheetpeek view` shows a sheet in any backend, and `sheetpeek serve` serves a
  folder of workbooks as HTML pages, read-only, bound to 127.0.0.1 by default and reading only
  `.xlsx` files inside the folder.
- **Captures.** The layout rules are tested against Excel 16.114 for Mac: its PDF export for
  spill, clipping, alignment, merges, fills and baselines (179 rows), its scripting interface
  for row heights (55 workbooks), theme colors with tints (96 cells), merged widths (150 cells)
  and error values (56 cells). Every test run reports the known deviations by count.

### Known limits
- Excel for Mac only: widths, glyph advances and row heights are measured there, not on Windows.
- Cached values only: a formula without a cached value shows as empty, with a warning.
  Recalculation through a formula engine, now in development, is planned.
- Calibri and Aptos Narrow are measured; other fonts are measured as Calibri at the same size,
  with a warning. Aptos Narrow text is not spaced in HTML.
- The gridline and heading colors, the heading sizes, and the text insets and baselines come
  from Excel's print layout until they are measured on screen.
- Borders, conditional formatting, charts, images and comments are not shown; rich text within
  a cell takes the cell's font.

[Unreleased]: https://github.com/sheetmill/sheetmosaic/compare/v0.14.0...HEAD
[0.14.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.13.0...v0.14.0
[0.13.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.12.2...v0.13.0
[0.12.2]: https://github.com/sheetmill/sheetmosaic/compare/v0.12.1...v0.12.2
[0.12.1]: https://github.com/sheetmill/sheetmosaic/compare/v0.12.0...v0.12.1
[0.12.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.11.0...v0.12.0
[0.11.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.10.0...v0.11.0
[0.10.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.9.0...v0.10.0
[0.9.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.8.0...v0.9.0
[0.8.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.7.0...v0.8.0
[0.7.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.6.0...v0.7.0
[0.6.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.5.0...v0.6.0
[0.5.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.3.0...v0.4.0
[0.3.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/sheetmill/sheetmosaic/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/sheetmill/sheetmosaic/releases/tag/v0.1.0
