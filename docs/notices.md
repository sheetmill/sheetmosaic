# Notice codes

Every code a {class}`~sheetmosaic.Notice` can carry, as {data}`sheetmosaic.FEATURES` registers it. A
code's area is the part before its first dot, which {meth}`~sheetmosaic.Notice.matches` and
`sheetmosaic view --suppress` take as well as a whole code. The level says what a notice counts:
cells (it names them), a sheet, or the workbook.

## What each output shows or not

Each output declares what it shows of these features (its `support`), and a sheet that uses
one is reported by the outputs that leave it out or approximate it.

| code | feature | level |
|---|---|---|
| `font.name` | font names | cells |
| `font.unfitted` | text not fitted to Excel's widths | cells |
| `font.size` | font sizes | cells |
| `font.bold` | bold text | cells |
| `font.italic` | italic text | cells |
| `text.runs` | rich-text runs | cells |
| `font.underline` | underlines | cells |
| `font.underline_accounting` | accounting underlines | cells |
| `font.strike` | strikethrough | cells |
| `font.vert_align` | superscript and subscript | cells |
| `text.shrink` | shrink to fit | cells |
| `text.reading_order` | reading order | cells |
| `text.rotation` | rotated text | cells |
| `text.stacked` | stacked text | cells |
| `font.color` | font colors | cells |
| `grid.color` | gridline colors | sheet |
| `format.color` | number-format colors | cells |
| `fill` | fills | cells |
| `fill.pattern` | pattern fills | cells |
| `fill.gradient` | gradient fills | cells |
| `cf.data_bar` | data bars | cells |
| `cf.icon` | icon sets | cells |
| `border` | borders | cells |
| `border.diagonal` | diagonal borders | cells |
| `border.slant_dash_dot` | slanted dash-dot borders | cells |
| `border.slanted` | borders of angled text in a merge | cells |
| `align.horizontal` | horizontal alignment | cells |
| `align.vertical` | vertical alignment | cells |
| `align.wrap` | wrapped text | cells |
| `align.indent` | indents | cells |
| `link` | hyperlinks | cells |
| `link.internal` | links within the rendered cells | cells |
| `link.elsewhere` | links to places outside the rendered cells | cells |
| `link.local` | links to local files and relative paths | cells |
| `merge` | merged cells | sheet |
| `column.width` | column widths | sheet |
| `row.height` | row heights | sheet |
| `gridlines.hidden` | hidden gridlines | sheet |
| `headings.hidden` | hidden row and column headings | sheet |
| `outline` | outline symbols | sheet |
| `filter.buttons` | filter buttons | sheet |
| `picture` | pictures | sheet |
| `picture.transform` | cropped, rotated and flipped pictures | sheet |
| `picture.line` | pictures' outlines | sheet |
| `picture.linked` | linked pictures | sheet |
| `picture.format` | pictures in WMF or TIFF, or an EMF that draws more than a bitmap | sheet |
| `picture.unread` | pictures whose image could not be read | sheet |
| `picture.converted` | pictures drawn by the caller's picture converter | sheet |
| `picture.converter_error` | pictures the caller's picture converter failed on | sheet |
| `shape` | shapes | sheet |
| `shape.gradient` | shapes' off-center path gradients and gradient outlines | sheet |
| `shape.pattern` | shapes' pattern fills | sheet |
| `shape.effect` | shapes' effects not drawn as Excel draws them | sheet |
| `control` | form controls | sheet |
| `slicer` | slicers | sheet |
| `timeline` | timelines | sheet |
| `chart` | charts | sheet |
| `sparkline` | sparklines | sheet |
| `comment` | notes | cells |
| `comment.threaded` | threaded comments | cells |
| `comment.off` | notes and threaded comments not laid out | cells |

## What the file uses that sheetmosaic does not read or show

The reader reports these, whatever the output.

| code | feature | level |
|---|---|---|
| `value.no_cached_value` | formulas without a cached value | cells |
| `value.not_computed` | formulas not computed on opening | cells |
| `text.phonetic` | phonetic guides | cells |
| `link.scheme` | link targets | cells |
| `link.empty_cell` | links on empty cells | cells |
| `link.computed` | HYPERLINK() formulas | cells |
| `link.conflict` | cells with two links | cells |
| `style.row_column` | row and column formats | sheet |
| `view.right_to_left` | right-to-left sheets | sheet |
| `view.formulas` | formulas shown in cells | sheet |
| `view.page_layout` | page layout and page break views | sheet |
| `view.panes` | split panes | sheet |
| `cf` | conditional formatting rules of a type Excel does not know | sheet |
| `sparkline.data` | sparklines whose data could not be read | sheet |
| `slicer.unread` | slicers whose cache, field or frame could not be read | sheet |
| `timeline.unread` | timelines whose cache or frame could not be read | sheet |
| `drawing.picture` | pictures in groups without a frame of their own | sheet |
| `drawing.chart` | charts of a kind or with a feature not drawn | sheet |
| `drawing.shape` | shapes that cannot be drawn | sheet |
| `drawing.other` | other drawn objects | sheet |
| `drawing.ole` | embedded objects | sheet |
| `picture.background` | background pictures | sheet |
| `font.cut` | fonts past Excel's font table | cells |
| `sheet.tab_color` | tab colors | sheet |
| `print.area_unusable` | parts of print areas | sheet |
| `sheet.chartsheet` | chartsheets | workbook |
| `sheet.dialogsheet` | dialog sheets | workbook |
| `sheet.macrosheet` | macro sheets | sheet |
| `sheet.hidden` | hidden sheets | workbook |
| `sheet.unknown_element` | unrecognized sheet elements | sheet |
| `sheet.unknown_extension` | unrecognized sheet extensions | sheet |

## What the layout approximates

The layout reports these, in every output.

| code | feature | level |
|---|---|---|
| `font.no_metrics` | fonts measured as Calibri | sheet |
| `font.fallback` | fonts drawn in a fallback face | sheet |
| `format.refused` | number formats Excel refuses | cells |
| `value.unshowable` | values no format can show | cells |
| `rows.hidden_shown` | hidden rows | sheet |
| `columns.hidden_shown` | hidden columns | sheet |
| `outline.cut` | outline groups cut by the range | sheet |
| `text.stacked_wrapped` | wrapped stacked text | cells |
| `cf.formula` | conditional format rules not computed | cells |
| `picture.outside` | pictures anchored outside the range laid out | sheet |
| `picture.cut` | pictures reaching past the range laid out | sheet |
| `shape.outside` | shapes anchored outside the range laid out | sheet |
| `shape.cut` | shapes reaching past the range laid out | sheet |
| `shape.text` | shapes' text placed by approximate measurements | sheet |
| `control.outside` | form controls anchored outside the range laid out | sheet |
| `control.cut` | form controls reaching past the range laid out | sheet |
| `chart.outside` | charts anchored outside the range laid out | sheet |
| `chart.cut` | charts reaching past the range laid out | sheet |
| `chart.labels` | chart labels Excel sets in ways not measured | sheet |
| `chart.scale` | chart scales with one end fixed and the other automatic | sheet |
| `chart.look` | parts of charts' looks drawn approximately | sheet |
| `slicer.outside` | slicers anchored outside the range laid out | sheet |
| `slicer.cut` | slicers reaching past the range laid out | sheet |
| `slicer.style` | parts of slicers' custom styles not drawn | sheet |
| `slicer.header` | slicers' header buttons (select several, clear filter) | sheet |
| `timeline.outside` | timelines anchored outside the range laid out | sheet |
| `timeline.cut` | timelines reaching past the range laid out | sheet |
| `timeline.style` | parts of timelines' custom styles not drawn | sheet |
| `timeline.parts` | timelines' period labels, scroll position, level menu and clear-filter button | sheet |
| `comment.cut` | note boxes reaching past the range laid out | cells |
| `cf.suppressed` | conditional format properties not drawn | cells |

