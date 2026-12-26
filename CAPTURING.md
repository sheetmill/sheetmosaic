# Capturing how Excel lays out a sheet

Expected layouts are captured from Excel (Microsoft 365) for Mac and for Windows, never written
from memory. A Mac capture builds a workbook with openpyxl, has Excel open it through AppleScript,
and reads back what Excel produced; a Windows capture is a job in the public capture-job format
(the Windows table below). The number formats themselves are xlformat's concern and are captured there; this
project captures layout: spill, alignment, merges, overflow, indent.

## Rules for every capture

- Workbooks are written inside Excel's sandbox container
  (`~/Library/Containers/com.microsoft.Excel/Data/Documents/sheetmosaic/`). Opened from anywhere
  else, macOS asks for access to each file.
- A script does nothing to Excel without an explicit action (`run`, or `build` and `read`, which
  need no Excel): its arguments are parsed by `capture/cli.py`, so `--help` prints its usage and
  exits, and a missing action or an unknown argument is an error. A script's usage is its
  docstring, which `--help` prints.
- Scripts are non-interactive. `display alerts` is switched off while a script runs and restored
  on every exit path, errors included. Left off, Excel would afterwards fail to show its dialogs.
- A script opens only the workbook it built, and closes it without saving unless saving is the
  point. It stops before opening anything when a workbook of the same name is already open in
  Excel: that workbook is not the script's (it may have been left open to compare), and
  Excel would hand the script that copy instead of the file just built. It never touches another open workbook, and never runs an application-wide command such
  as `calculate`.
- Two captures never run at once.
- No sweep of crafted or extreme input runs during a capture, and a capture starts only when
  Excel answers: a machine out of memory pauses Excel, which then looks like a hang.
- A case that hangs ends the run and is reported, not retried: a retry hides what made Excel
  hang, and a hang that comes from Excel's state comes back.
- Anything that feeds crafted or extreme input to the package runs in a child process under a memory
  watchdog that samples its size and kills it at 4 GB (`tests/watchdog.py`): a time limit alone
  does not bound memory, and `ulimit -v` is not a limit on macOS. A killed run, a missing result or
  an exit status of 137 is a finding, not noise to rerun past: the same input does the same again.
- The page setup a capture needs (orientation, scale, gridlines, margins) is written into the
  workbook by openpyxl, not set through AppleScript.

## Route A: the web page export

`capture/html_probe.py` with `capture/html_export.applescript`
(`uv run --group capture python -m capture.html_probe run`). Excel's "save as web page" writes a
single-file MIME web archive whose sheet part is HTML 4 with `mso-` styles. It records:
- column widths (`mso-width-alt` is the file width × 256);
- hidden rows and columns;
- merges as `colspan`, and right spill as `colspan` marked `mso-ignore:colspan`;
- each cell's displayed text, the same as AppleScript's `string value`.

It does not record left or centered spill. It treats a neighbor holding only a fill as stopping
a spill, which the screen shows is wrong. It cuts clipped text at a word boundary. Route A is
therefore used for structure only.

## Route B: the PDF export

`capture/layout.py` with `capture/pdf_export.applescript`
(`uv run --group capture python -m capture.layout run`), read with pdfminer.six (the `capture`
dependency group; never a dependency of the package). Facts the method relies on, measured with
`capture/pdf_probe.py`:

- With the workbook's page setup at 100 % scale, one PDF point is one sheet point. A default
  column in Calibri 11 is 53 pt, and a digit is 6 pt. A row 15 pt high in the file prints 14 pt
  apart.
- Glyphs sit on whole points. Left-aligned text starts 3 pt after the column's left gridline, and
  right-aligned text ends 2 pt before its right one.
- Excel prints each gridline as a 1 pt filled rectangle, **and leaves a vertical one out wherever
  text crosses it**. So the missing gridlines of a row show exactly which column boundaries its
  text spans: the most direct evidence of spill.
- The PDF holds the full text of every cell, and clips it with clip paths that text extraction
  does not report. Clipping is therefore read from the rendered page, not from the text runs.
- Each character carries its fill color, which gives the color of a `#` run. Cell fills are
  filled rectangles with their own color.
- A filled cell hides the gridlines on its edges, so a missing gridline beside a fill is not
  evidence of spill; the text runs and the boundaries beyond the fill are.
- A row with a custom height shows only the lines that fit, so a spacer row follows each
  multi-line case.

The capture writes `tests/captures/layout.tsv`, one record per sheet row, after a header that
records the Excel version, font, column widths, date and method:
- `missing`: the boundaries without a gridline, numbered between visible columns (1 is A|B);
- `runs`: each run of text, as `'text'@x0-x1#RRGGBB` in PDF points;
- `fills`: each filled area other than white, as `x0-x1#RRGGBB`;
- `baselines`: per run, its baseline in points below the top edge of the row's top gridline,
  from the glyph's text matrix.

A column of width 0 is written into the XML after openpyxl saves, because openpyxl drops a zero
width. A second run of the capture reproduced the earlier rows exactly.

## Row heights

`capture/row_height.py` with `capture/row_height.applescript`
(`uv run --group capture python -m capture.row_height run`) reads AppleScript's `row height` and
the worksheet's `standard height`, in points, from one workbook per case. Each has a measured
font as its Normal style, a number in A1, an empty cell element in row 3, an empty `<row r="5"/>`,
no element for rows 2 and 100, and `<sheetFormatPr>` written into the XML exactly as the case
gives it, or left out. It also reads back the font Excel applied to A1, which shows that Excel
did not substitute the theme font. The capture writes `tests/captures/row_height.tsv`; three runs
reproduced every common row. Facts from it (Excel 16.115, `tests/captures/row_height.tsv`):

- **The font height.** A row without `ht` takes the Normal font's height: Calibri 9 to 16 give
  12, 14, 15, 16, 19 and 21 pt; Aptos Narrow gives 13, 14, 15, 16, 19 and 22 pt.
- **`defaultRowHeight` counts only with `customHeight="1"`.** Without it, Excel ignores the
  stored value (15, 20 and 30 all give the font height, at Calibri 11 and 14). With it, every row
  without `ht` takes the stored value exactly, rows with cells included (12.75 stays 12.75).
- **A `<row>` element matters, not a value.** Rows with an element (a value, an empty cell, or
  none) and rows without one differ in three cases; otherwise all rows are equal:
  - without `<sheetFormatPr>`, a row with an element has the font height, and a row without one
    the `standard height`, 16 pt for every font: Excel for Mac's own default, from the
    application's standard font (Aptos Narrow 12 under Microsoft 365, ARCHITECTURE §4.7), which
    the capture does not vary;
  - with `thickTop` or `thickBottom`, a row without an element is 1 pt taller per attribute;
  - with `zeroHeight`, a row without an element is hidden (0 pt), and a row with one has the font
    height, even when `customHeight="1"` stores another.
- **A row is fitted to its cells when Excel opens the file** (A1 in another font, wrapped or
  merged, in a Calibri 11 workbook): a 14 pt cell makes its row 19 pt, bold or not, even when
  the cell is empty but styled; a 9 pt one leaves it at 15; wrapped text gives 16 pt per line
  (three lines 48, six lines 96); in a merge over A:C the 14 pt font still counts, the wrapped
  lines do not; a stored `ht` of 15 stays 15.

## Route C: the screen

The PDF is Excel's print layout; the screen is the truth, and the two differ in places (a row 15
pt high in the file prints 14 pt apart). `capture/screen/` captures Excel's window:

- **Requests** go through `capture/screen/excel.applescript`, one request a call (count, open,
  close, view, scroll, window, maximize, geometry, save, read, follow), so each call does one visible thing and can
  be inspected on its own: `scroll` sets the window's top row and returns its visible range,
  `window` reads the window's zoom, view, freeze and split state without setting anything, and
  `follow` follows a cell's first hyperlink and reads where it lands. The suites that read
  Excel's own answers without a window (`package`, `package_more`, `odd_values`, `row_height`,
  `row_height_more`, `theme_colors`, `theme_colors_more`) have scripts of their own.
  A request past its time limit is killed (`osascript` waiting on Excel ignores SIGTERM) and
  evidence is saved: a `sample` of Excel and whether it still answers.
- **Safeguards:** a screen suite starts only when Excel answers, holds no workbook and shows no
  window of its own, since any other window spoils a window capture (`layout` and the suites with
  scripts of their own, above, only refuse a workbook of their own name). It opens only the workbook it built, inside Excel's sandbox
  container, keeps the display awake, and on every exit path closes it without saving, turns
  display alerts back on and deletes it.
- **The window** is found through CoreGraphics by its title (`capture/screen/windows.js`) and
  captured with `screencapture -l` at the display's scale (2 px a point on a 2x display) once it
  has settled, since Excel may still be redrawing after a zoom change (`window.settle`): shots
  back to back (about 0.2 s each), compared as bytes (a still window gives identical files); the
  window is settled when its picture has held for 0.4 s, and a run ends when it has not after
  8 s. Each capture records how it settled (`settle.<zoom>`: shots, when the last change was
  seen, how long the picture held, the longest stillness a change interrupted, and `near` when
  that came within 0.1 s of 0.4). A run's first capture is shot again 1 s later and must be
  unchanged; with `SHEETMOSAIC_CAPTURE_AUDIT=1` every capture is watched for 2 s after settling,
  for a suite's first run and after an update of Excel or macOS. The shots compared are of the
  window less 16 pt at its right and 72 pt at its bottom (`screencapture -R`): macOS's overlay
  scroll bars, which a view's scroll shows and which fade about a second later, lie there
  (measured in a macOS virtual machine: the window's only change after settling, a 14 px strip down its
  right edge and one above the sheet tabs). That keeps the headings and nearly every cell; the
  window is then captured whole.
- **The window's geometry:** where a dash or a tile starts follows Excel's window on the screen
  (a dash's phase moved with the window at zoom 200), so each machine captures in one geometry,
  recorded once outside the repository (`capture/screen/geometry.py`:
  `$SHEETMOSAIC_CAPTURE_GEOMETRY`, else `~/.sheetmosaic-capture/geometry.json`, written by `python
  -m capture.screen geometry record`): the main screen's size in points and its backing scale,
  Excel's window maximized (bounds and window state) and its usable width and height. Before its
  first view a capture maximizes the window, reads the geometry, records it in its header
  (`geometry`) and refuses to run when it differs from the recorded one in any field, or when none
  is recorded.
- **Colors:** each capture is converted from the display's profile to sRGB (`sips --matchTo`),
  so pixel colors compare with the file's. From a wide-gamut display the conversion leaves
  saturated colors a few units off: on a Mac with a P3 display, `border_conflicts.tsv` reads
  `00FF00` as `03FF00`, `FF8000` as `FF8002` and `A00000` as `A00001` (32 of its 484 window
  rows, at most 3 units in one channel), where the same suite run in a macOS virtual machine,
  whose display is sRGB, reads every color exactly. A test comparing a captured color allows
  for it (within 24 of the expected color, and nearer it than the other candidate).
- **In a macOS virtual machine** the suites run as on the host. A suite's first run there is
  compared with its committed capture: `border_conflicts` (16.115, all four groups) gave the
  same data lines, but for the colors above in `colors` (28 rows) and `black_white` (4 rows);
  every drawn style, offset, pattern and distance the same.
- **Markers:** two cells (B2 and one below and right of the cases) are filled magenta; their pixel
  boxes, against Excel's own `left position`, `top`, `width` and `height` of the cells, give the
  origin and the scale per axis. A marker must be a cell's full height, which keeps out the
  floating Copilot button of Microsoft 365 (a 15 × 10 px magenta-ish disk, when it is on).
- **One marker, on a small screen:** where only B2 shows, its box gives the origin and the zoom's
  nominal scale the rest: screen pixels per point at zoom 100 (1 on the Mac, 96/72 on Windows)
  times the display's scale (recorded in the header as `display_scale`) and the zoom. Wherever
  both markers show, the nominal scale is checked against them (`nominal_off`). On the Mac, at
  zoom 100 and 200, it matched every saved capture exactly, and measuring every suite's saved
  captures from one marker gave the same results; at other zooms Excel rounds rows and columns
  to whole pixels (zoom 150: 3.008 across and 3.060 down against 3.0), so a one-marker grid holds
  only where a two-marker run's check shows the nominal scale holds.
- **Gridlines** are `#D4D4D4` on the Mac and `#E0E0E0` on Windows (`windows/borders`,
  `windows/fills`). A control that finds a gridline takes its run's platform's gray
  (`window.GRIDLINE`, from the header's `platform`, `mac` for runs before the field).
- **Reads:** for every cell measured, its display format (with conditional formatting and table
  styles), its own format, its own borders and its geometry, each property in its own `try`.
- **Headers** record Excel's version and build, the edition (stated in `EXCEL_EDITION`, which
  Excel's dictionary does not give), the update channel, macOS, the appearance, the zoom, the
  color conversion, the date, the suite, the platform, the display's scale and the window's
  geometry. The headers of
  `layout` and of the suites with scripts of their own record version, build, edition and
  channel too.

Units: lengths are reported in sheet points at the capture's zoom (image pixels divided by the
scale), with image pixels beside them where a suite keeps them. Lines, dashes, pattern tiles and
outline symbols are fixed in screen units, so they are reported in screen points.

`python -m capture.screen run SUITE ...` runs suites one at a time (one Excel, never two
captures at once); `read SUITE ...` measures saved captures again from `capture/build/<suite>/`
without Excel. Each suite writes `tests/captures/<suite>.tsv`, gzipped as `<suite>.tsv.gz` when
it is large (`tables`). Every suite is in the table under **Suites** below; among the screen
suites:
- the cell-style suites `borders`, `fills` and `text_style`;
- `rotation`: angled and stacked text (which borders slant, where general text is anchored,
  fitted heights over lengths and sizes; cases measured by row height alone are read without a
  capture);
- `filters`: filter and sort buttons;
- `tables`: table styles (each table cell's display format, read exactly, and the device pixels
  across each of its edges), one workbook and window per group; its groups `unknown` and `merge`
  may be refused by Excel and run on their own (`python -m capture.tables run unknown`).

Cases added to a suite after it was captured go where the captured ones stay as they were: a
group of their own (`text_style`'s `wrap` and `lone`, run with
`python -m capture.text_style run wrap lone`), or windows of their own (`rotation`'s second set,
`python -m capture.rotation run more`). `read` leaves out what is not captured yet.

## Saving a copy

`capture/excel_saved.py` with `capture/save_copy.applescript` has Excel open a workbook of
formulas written by openpyxl, which carries no cached values, and save a copy as `.xlsx`. The copy
holds Excel's own cached results and Excel's own XML. It is kept as `tests/files/excel_formulas.xlsx`.

## What Excel does with a doubtful package

`capture/package_probe.py` with `capture/package_open.applescript`
(`uv run --group capture python -m capture.package_probe run`) opens one small workbook per case,
holding 111 in A1, each in its own `osascript` under `gtimeout`; a stopped run has its alerts
restored by `capture/restore_alerts.applescript`. A control opens first and last, and an outcome
counts only between two that open. The only DTD ever given to Excel is a minimal
`<!DOCTYPE worksheet>`, with no entity and no external reference. With alerts off, error -50 means
Excel would refuse the file or offer to repair it. Facts from it (Excel 16.115, `tests/captures/package.tsv`): both controls open
and read 111; a `<!DOCTYPE>`, a bzip2 or LZMA worksheet part, a worksheet part named twice, and a
central-directory size that is too small, too large, or that of the part's XML with its CRC, with
spaces following, all give -50.

The same run holds the numbers no column, row or font can have, read back with `column width`,
`row height` and `font size`, for columns A and B and rows 1 and 2; `ARCHITECTURE.md` §5.5 has what
Excel makes of them. A case that hangs ends the run and nothing is written.

## Suites

| suite | rows | what it covers |
|---|---|---|
| `layout` | 200 | spill reach by alignment (digits 6 to 40), centered placement, glyph text, clipping, competing spills, hidden and width-0 columns, `#` color, numbers under `@`, indent, merged text placement and fill, `fill`, `justify`, `distributed` and wrapped cells, line breaks, fills under spill, merged and center-across text wider than its area, `_xHHHH_` escapes, line feeds and control characters |
| `theme_colors` | 96 | theme indices 0 to 11 with eight tints, as fill and font color, read with AppleScript per cell |
| `merge_width` | 150 | numbers in merges of one to four columns, one with a hidden column, at six widths, read with `string value` |
| `error_width` | 56 | seven error values at eight widths, read with `string value` |
| `row_height` | 55 | row heights of rows without `ht`, per Normal font and size (Calibri and Aptos Narrow at 9 to 16 pt), without `<sheetFormatPr>`, with openpyxl's, and with `customHeight`, other stored heights, `zeroHeight`, `thickTop` and `thickBottom`; rows fitted to a cell font, a styled empty cell, wrapped text and merges |
| `borders` | 352 | route C, the screen: the 13 border line styles on four sides: device rows, dash runs, darkest ink, at zoom 100 and 200 |
| `filters` | 30 | route C, the screen: filter and sort buttons on the sheet's filter and two tables: box, gaps, glyph (bitmap id), at zoom 100 and 200 |
| `fills` | 82 | route C, the screen: the 19 pattern types in two color pairs: tile, share, extent, gridlines between patterned cells, at zoom 100 and 200 |
| `fit_text` | 36 | route C, the screen: a budget table in Aptos Narrow, notes in Times New Roman wrapped, Calibri text with accents and Greek letters (`text_style`'s measures, group `fit`); the text's ink box and baseline, a wrapped cell's lines |
| `fit_page` | 72 | not Excel: sheetmosaic's own HTML page of `fit_text`'s sheet, laid out for each platform, drawn by the WebKit macOS ships (`capture/fit_page.py`, `capture/page_picture.swift`) and measured as `fit_text` is, for comparison with it and `windows/fit_text` (§7.3) |
| `chart_lines` | 418 | the gridlines and tick marks of small charts of four kinds over texts and dates, a color a role, in Excel's window at zoom 100 (`capture/chart_lines.py`): each line's center in points from the chart's border |
| `charts` | 13,725 | the charts of `capture/charts.py` (`tests/captures/charts/`, 721 charts of nine kinds built as Insert > Chart builds them, and by openpyxl and XlsxWriter, some placed by hand), read by Excel for Mac's object model: chart area, plot area and its inside box, title, legend and entries, each axis's box and scale, each point's box and its data label's |
| `regional_cells_de` | 588 | read from Excel, no window, in Germany's region (`de`) and the United States' (`en`), the display language English in both (`capture/regional.py`): the text of values under built-in formats named by id, codes the file states and codes stated beside an id, in columns of 40, 10, 9 and 7 characters, and the displayed fill of cells under rules that read numbers and texts by the region, color scales and the week's periods |
| `regional_cells_en` | 588 | the same as `regional_cells_de`, read in the United States' region: the control |
| `regional_charts_de` | 711 | 31 charts openpyxl wrote, without caches, read as `charts` is, in both regions: decimals, amounts and dates linked to their cells and in an axis's own format |
| `regional_charts_en` | 711 | the same as `regional_charts_de`, read in the United States' region: the control |
| `regional_window_de` | 12 | route C, the screen: formatted cells beside a chart over dates in Germany's region (`text_style`'s measures, group `regional`) |
| `charts_de` | 7,703 | 464 charts of `charts`, those whose labels hold decimals or dates, read again in Germany's region |
| `regional_rules_de` | 77 | route C, the screen: the rules of `regional_cells` that read numbers and texts, in a window of their own in Germany's region: the fill the window draws beside the one Excel's scripting reads |
| `regional_rules_de_opened` | 77 | the same, the workbook opened by the system as a double click does. Both windows draw the same; the scripting's read differs from its window on 9 cells here and on none in `regional_rules_de`, and `regional_cells_de`'s reads are the United States' marks: under another region the window is the evidence, not the read |
| `regional_rules_en` | 77 | the same as `regional_rules_de`, in the United States' region: the control, read and window alike |
| `regional_cells_es` | 588 | the same as `regional_cells_de`, in Spain's region |
| `regional_charts_es` | 711 | the same as `regional_charts_de`, in Spain's region |
| `regional_window_es` | 12 | the same as `regional_window_de`, in Spain's region |
| `regional_rules_es` | 77 | the same as `regional_rules_de`, in Spain's region |
| `regional_cells_mx` | 588 | the same as `regional_cells_de`, in Mexico's region |
| `regional_charts_mx` | 711 | the same as `regional_charts_de`, in Mexico's region |
| `regional_window_mx` | 12 | the same as `regional_window_de`, in Mexico's region |
| `regional_rules_mx` | 77 | the same as `regional_rules_de`, in Mexico's region |
| `regional_texts_en` | 273 | route C, the screen: conditional formats that compare or search texts, over 21 words a language may order in its own way (`ñ`, `ch`, `ll`, accents), in the United States' region: the fill read and the one drawn |
| `regional_texts_es` | 273 | route C, the screen: conditional formats that compare or search texts, over 21 words a language may order in its own way (`ñ`, `ch`, `ll`, accents), in Spain's region: the fill read and the one drawn |
| `regional_texts_mx` | 273 | route C, the screen: conditional formats that compare or search texts, over 21 words a language may order in its own way (`ñ`, `ch`, `ll`, accents), in Mexico's region: the fill read and the one drawn |
| `regional_pivots_en` | 36 | read from Excel, no window: the texts of three pivot tables' cells, amounts and dates, in the United States' region |
| `regional_pivots_es` | 36 | read from Excel, no window: the texts of three pivot tables' cells, amounts and dates, in Spain's region |
| `regional_pivots_mx` | 36 | read from Excel, no window: the texts of three pivot tables' cells, amounts and dates, in Mexico's region |
| `regional_axes_en` | 8 | route C, the screen: where the plots of four charts start and end in the window, in points from the chart's frame, in the United States' region: decimals and an amount in a stated code, months, and times in an axis's own format, each without a cache and with one (`capture/regional.py`) |
| `regional_axes_de` | 8 | the same as `regional_axes_en`, in Germany's region |
| `regional_axes_de_opened` | 8 | the same, the workbook opened by the system as a double click does |
| `regional_axes_es` | 8 | the same as `regional_axes_en`, in Spain's region |
| `regional_axes_es_opened` | 8 | the same, the workbook opened by the system as a double click does |
| `regional_axes_mx` | 8 | the same as `regional_axes_en`, in Mexico's region |
| `regional_objects` | 32 | the texts of a timeline and two slicers in the four regions on both platforms, read by eye from window pictures |
| `text_style` | 234 | route C, the screen: vertical and horizontal alignment, distributed included, indent, reading order; shrink to fit; underlines, strike, super- and subscript; the width a wrapped line may take; lone distributed words |
| `text_style_lone` | 12 | the group `lone` of `text_style` again, its workbook the only one the session opened: without right-to-left text opened before it, the space at a break takes no room and is no gap (`ARCHITECTURE.md` §4.7) |
| `line_spaces` | 80 | route C, the screen, zoom 100: the lines Excel draws of three words, the first two a few units narrower than the column, and of two words with a space after them, wrapped, shrunk to fit, indented, justified and distributed, in rows of 62 points (`capture/line_spaces.py`): the lines and the ink box |
| `line_spaces_after_plain` | 80 | the texts of `line_spaces` in an Excel started for them, after a workbook that holds a Latin word: the control (`ARCHITECTURE.md` §4.7) |
| `line_spaces_after_hebrew` | 80 | the texts of `line_spaces` in an Excel started for them, after a workbook that holds a Hebrew word (`ARCHITECTURE.md` §4.7) |
| `line_spaces_after_order` | 80 | the texts of `line_spaces` in an Excel started for them, after a workbook that holds a Latin word read right to left (`ARCHITECTURE.md` §4.7) |
| `line_spaces_holds_hebrew` | 80 | the texts of `line_spaces` in an Excel started for them, in a workbook that holds a Hebrew word in a cell below them (`ARCHITECTURE.md` §4.7) |
| `line_spaces_holds_order` | 80 | the texts of `line_spaces` in an Excel started for them, in a workbook that holds a Latin word read right to left below them (`ARCHITECTURE.md` §4.7) |
| `line_spaces_holds_hebrew_elsewhere` | 80 | the texts of `line_spaces` in an Excel started for them, in a workbook that holds a Hebrew word on a second sheet, never shown (`ARCHITECTURE.md` §4.7) |
| `tables` | 2,726 | route C, the screen: table styles, all 60 presets and the rules around them: each table cell's display format, read exactly, and the device pixels across each of its edges, at zoom 100; Excel's refusal of a merge inside a table |
| `theme_colors_more` | 76 | read from Excel: stored 16-bit tints on themes 0 to 9 against their round values, and tints of a third on black and on theme 3, as fill and font color |
| `auto_colors` | 37 | route C, the screen: automatic, system and missing colors (indexed 64, 65 and 81, `auto`, no element, an element without attributes) in solid and `lightGrid` fills, fonts and medium borders: interior colors and shares, gridlines, ink, edge runs and Excel's display format, at zoom 100; Excel's refusal of a border in indexed 81 |
| `headings_grid` | 174 | route C, the screen: the grid color by `colorId` (palette entries, 64, 65, past the palette, malformed) and the edges a fill covers; the heading bands by the last row's digits (2 to 7) at zoom 50, 75, 100, 150, 200 and 400 and by Normal font (Calibri 8 to 36, Aptos Narrow 11); the headings' colors in the dark and light appearances; Excel's refusals of `colorId` 65 and 99999 |
| `spill_neighbors` | 70 | route C, the screen: the neighbors that stop a text's spill (a number, a saved `""`, a space, `=0`, a zero the sheet hides) and numbers of 7 to 12 digits in Calibri 9, 11 bold, 14 and 20 and Arial 11 at two widths: Excel's text, ink extent and row height, at zoom 100 |
| `filters_more` | 45 | route C, the screen: filter buttons on a header merged across and down, an empty header, a hidden column and a hidden table header row, criteria not applied on opening, a sort beside the sheet's filter: box and glyph at zoom 100 and 200, row heights and the hidden column's width; Excel's refusals of a left-to-right sort in the sheet's filter and in a table |
| `extensions` | 29 | route C and saves: sparklines, validation, protected ranges and ignored errors under their exact sheet extension URIs and each in lower case: the sparkline's ink, error triangles at zoom 100, and where Excel puts each extension when it saves the file |
| `freeze_view` | 90 | route C, the screen: the Normal view at manual breaks and print-area edges, the freeze line at zoom 100 and 200 in the dark and light appearances with text spilling across it, page break preview's break marks, and the zoom Excel opens and draws crafted `zoomScale` values at (window state and visible range) |
| `links` | 18 | route C, the screen: linked cells in the Normal, Hyperlink and Followed Hyperlink styles, with and without a link, `display` unlike the value, empty cells and merges, `HYPERLINK()`: text, ink color, underline rules and Excel's display format, at zoom 100; where Excel goes when it follows each link (a location with and without a sheet, from its own sheet and another, an element beside `HYPERLINK()`) |
| `merges_spill` | 140 | route C, the screen: a merge's outline from its edge cells' sides, the anchor's sides alone, neighbors competing per segment, a merge's and a covered cell's diagonals, and spilled text across borders and fills: what each edge shows and the diagonals' coverage, at zoom 100 and 200 |
| `border_conflicts` | 500 | route C, the screen: every pair of the 13 border styles meeting, both orders and orientations; pairs of colors that darkness measures order differently, equal Rec. 601 luma, theme, tinted and indexed colors, black and white against six colors; sides across hidden rows and columns; `start` and `end` with and without `left` and `right` |
| `gradients` | 72 | route C, the screen: linear gradients at degrees around the circle in wide and square cells, path gradients, first stops past 0, duplicate stop positions, degrees out of range or not finite, gradients without stops: an 8 by 3 grid and profiles across and down each cell, at zoom 100 and 200 |
| `theme_fonts_palette` | 47 | route C, the screen, and reads: scheme fonts under a Courier New and Georgia theme with Hiragino script fonts, no theme part, an empty typeface; a workbook palette recolored at 3, 10, 12 and 17 in fills, fonts and number-format colors, short, long and non-color lists: Excel's display format, ink and fill colors, widths, at zoom 100; Excel's refusals among the crafted files |
| `odd_values` | 8 | read from Excel: `textRotation` 181, 254, 256 and 1000, and `numFmtId` 170 and 300 left undefined, between two controls: the orientation, number format and text Excel shows |
| `rotation` | 157 | route C, the screen: slanted borders and the text between them, anchoring, alignment, fitted heights, turned wrapping, upright widths at 9 to 20 pt |
| `package` | 68 | a control, a minimal `<!DOCTYPE>`, bzip2 and LZMA parts, a part named twice, three kinds of false size, widths, heights, font sizes and sheet defaults no sheet can have, a control |
| `package_more` | 26 | read from Excel, between two controls: widths of 1e100, 1e200 and 1e300, `defaultColWidth` and `baseColWidth` at 255, 256, 299 and 300, font sizes 409, 409.5, 410, -2 and -10, and Normal fonts Arial 10 and Calibri 14 with widths of -1, 1e6 and 1e30: whether Excel opens each, and the widths, heights and font it shows |
| `color_kinds` | 7 | read from Excel: a fill, font and border color stating two kinds (theme with rgb, rgb with indexed, theme with indexed, auto with rgb) beside one of each kind alone: the color Excel shows |
| `runs` | 31 | route C, the screen: rich-text runs in shared strings: which font and color each word is drawn in (a run without properties, one of only bold, missing name and size under an Arial 14 Normal font, section colors, a text section adding characters, a `<t>` beside runs), widths added per run, rows and baselines of mixed sizes, wrapped and not, superscript and subscript runs, at zoom 100 |
| `tab_strip` | 106 | route C, the screen, dark and light: the tab strip's items left to right (tabs, separators, scroll arrows, new-sheet button) with each tab's size, fill and text color: visible sheets in file order, every kind of tab color inactive and active, `auto`, and tab colors carrying two kinds at once |
| `outline` | 432 | route C, the screen, dark and light: the outline gutter's bars, ticks, dots, minus and plus buttons and level buttons, per row and column, with summaries below and right and above and left, rows of 15, 30 and 60 pt, at zoom 100 and 200; `showOutlineSymbols` on the view and on `<outlinePr>`, declared depths, and a flag of `yes` |
| `text_style_more` | 547 | route C, the screen, zoom 100 and 200: superscript and subscript at 9 to 36 pt, rules at 9 to 36 pt and in merges, wrapped and distributed text, accounting baselines in fixed rows, shrink steps and baselines at other sizes and faces, overfull blocks, an indent on wrapped left and right text, justify and the vertical spreads in fitting, baselines of sizes and faces xlformat has not measured; wrapped lines that overflow rows of 15 to 32 pt, a line taller than its row, and vertical justify and distributed overflowing |
| `text_steps` | 256 | route C, the screen, zoom 100: "HHHH" at indent 0 to 5, left and right aligned, under Normal fonts Calibri 9, 11, 12, 16 and 24 and Aptos Narrow 11 and 12, and in Calibri 16 and Aptos Narrow 12 cells under Calibri 11; "H" repeated 4 to 30 times with shrink to fit in a default column beside its unshrunk reference, and unshrunk text at 1 to 11 pt in half points; under Normal fonts Calibri 16 and Aptos Narrow 11, "H" repeated 4 to 51 times shrunk beside two unshrunk references |
| `row_bottoms` | 312 | route C, the screen, zoom 100: "HHH" in Calibri 11, bottom aligned in rows fixed at 32 pt, beside a Calibri 24 cell of each kind (a value, an empty styled cell, a hidden column, 45 and 90 degrees, stacked, a merge across rows, superscript, subscript, a rich-text run) and under a row's and a column's own Calibri 24 style; the same text merged across two rows beside a neighbor in its first or last row; three lines vertically distributed and justified in 70 pt rows, beside the neighbor and alone; each with the baseline each candidate rule gives, written before the run; and a Calibri 11 probe beside superscript or subscript "HHH" at every whole and half size from 6 to 40 in 64 pt rows (the shared bottom and the glyph's baseline); group `labels`: a merge across columns counts for the row's bottom and an empty cell styled turned does not, a 90-degree row below 9 pt takes the pad 5, and turned text in a merge leaves a fitted row at 15 pt (§3.6, §4.17) |
| `diagonals` | 238 | route C, the screen, zoom 100 and 200: diagonal borders of each style up, down and both, in small and large cells, with text under them, without a style or a direction: where each line lies, its thickness, its dashes along it and what shows where it crosses the text |
| `rotation_more` | 43 | route C, the screen: angled text between slanted sides at other alignments (top, negative angles, vertical spreads), fill, justify and distributed at angles, merges, stacked text in each alignment, an angled accounting underline, the sides of slanted cells and their neighbors: ink extents, sides and rows |
| `rotation_placement` | 73 | route C, the screen, zoom 100: fill, justify, distributed and left at 30, 60, 85, -15, -75 and -90 degrees; top alignment without sides in 90 and 30 pt rows and between four sides at more angles and rows; "Abc" stacked left, right and center at 9 to 36 pt and "WiW" at 11 and 20, in a 20-character column |
| `row_height_more` | 72 | read from Excel: row heights under Normal fonts Arial, Times New Roman, Courier New and Georgia at 11 and 14, and Calibri and Aptos Narrow at 13, 15, 17 and 22 (a listed row, a row without `<row>`, three wrapped lines); under Calibri 11, a number in each of those fonts and three wrapped lines in Calibri 11, 14, 20, Aptos Narrow 11 and the four faces |
| `row_height_fitted` | 1016 | read from Excel, under Calibri 11: the rows Excel fits to text at 90 degrees at every size from 9 to 36 (three texts) and to runs of one glyph, 1 to 40, at 11, 14 and 20 and short runs at 16 to 36, and the three texts at 88, 89 and -90 at 20; and to "HHH" in Calibri at every half size from 6 to 40 and to 72, superscript, subscript, both side by side and accounting at 6 to 40, and Arial, Times New Roman, Courier New and Aptos Narrow at 6 to 40; superscript, subscript and both at every half size from 6.5 to 39.5 (group `scripts`) |
| `merge_rows` | 22 | read from Excel, under Calibri 11: the rows Excel fits around merges across rows, wrapped text (2, 3 and 6 lines over 2 and 3 rows, 14 pt, a 14 pt neighbor, a merge two columns wide) and one "H" in 14 and 20 pt over 2 and 3 rows, with one wrapped cell and a horizontal merge as controls; predictions in the module before the run, of which sheetmosaic's (which then counted a merge's font in its first row) held for 18 rows: a merge's font fits no row either |
| `wrap_rows` | 96 | read from Excel, under Calibri 11: the rows Excel fits to text of one to six lines, wrapped, justified, distributed and distributed with wrap off, as a word a line or broken by line feeds, in Calibri 11, Calibri 16 and Arial 11: the alignment does not change the row, which is the lines' (k lines of Calibri 11 take 16k pt) |
| `wrap_band` | 628 | read from Excel, under Calibri 11, a workbook per column width (14 in whole Windows pixels, 10 in whole Mac points): two-word texts whose width steps by one unit up to the column's last units, wrapped, and in two columns also justified, distributed, with indent 1, as one word and in Arial 10; each row's height and column A's width as laid out: Excel fits a row to a second wrap by autofit's measure (the column less 7 and the long-text bonus), a line taller than drawn where a line lies between that and the column less the insets (§4.7) |
| `wrap_steps` | 388 | read from Excel, as `wrap_band`: under Calibri 11, columns where a line on autofit's second or third long-text step (Windows 112 and 140 px, Mac 120 and 150 pt) fits only if its bonus is taken past the step; under a Courier 10 Normal font, Arial 10 cells with lines on both sides of the gap between their drawn and their autofit width: row fitting takes the bonus past each step, under either Normal font (§4.7) |
| `wrap_past_ascii` | 642 | read from Excel, as `wrap_band`: texts ending in a character outside ASCII (an en dash, an ellipsis, a curly apostrophe) and the same texts in ASCII, their lines from the column less 14 to the column plus 2, in Carlito 11 (under a Carlito Normal font), Times New Roman 11, Calibri 11 and Arial 10, a column per face and platform: on the Mac a row's lines are measured in whole points for every character, where autofit sums such a text unrounded, so a line autofit's measure keeps within the column takes a second row line; four columns more, in Arial 8, Times New Roman 12 and Calibri 10 and 14, of accented letters and texts with an en dash, where whole points sum to less and the row is the lower one (§4.7) |
| `wrap_spaces` | 413 | read from Excel, as `wrap_band`: three-word texts whose first two words end from 14 to 3 units short of their line, so that the row tells whether the space after them counts, wrapped, shrunk to fit too, indented, justified and distributed, in stated and default columns; and two texts of `text_style` in a workbook of their own (`w_again`) |
| `turned_blanks` | 328 | read from Excel, under Calibri 11: the rows Excel fits to cells turned 90 degrees in Calibri 11 and 20, Arial, Verdana and Courier New 11, at -90 in Calibri and at 45 in Calibri and Arial: numbers and zeros under the accounting formats, `?` digits before and after the point and in fractions, `_x` pads, and texts holding a tab, a line feed or a carriage return, with the same texts without them as controls (§4.17) |
| `refit_rows` | 58 | read from Excel: rows storing an `ht` without `customHeight` below, at and above the height their Calibri 11, 20 or 28 cell (or no cell) fits, a sheet as Excel for Mac saves it, heights of 0 (`ht="0"`, `ht=""`), sheets with a custom default height or `zeroHeight`, and rows with `spans` and `x14ac:dyDescent` in a workbook of `AppVersion` 15.0300 under Arial 10, 11 and 8 Normal fonts, one to three cells a row, a column style and `customFormat` without `s`: Excel ignores the stored height and fits the row (§4.7) |
| `saved_rows` | 7 | the rows of a copy Excel saves: a cell a row in Calibri 11, 20 and 28, Arial 20, `arial` 20 and Tahoma 12 bold, without `customHeight`, with and without an `ht`, and one row with `customHeight`: Excel writes each fitted row's height as its `ht` without `customHeight`, none for a row at the default height, keeps the custom row, and fits `arial` as Arial (§4.7) |
| `rules_below` | 63 | route C, the screen, zoom 100: "HHH" under double accounting (11, 20, 36 pt), single accounting and single (36 pt) underlines and plain controls in rows fixed at 12, 15 and 20 pt, bottom, center and top aligned, each over an empty 60 pt row: whether a line past its row is drawn on into the row below (`below`, the ink bands under the cell's bottom edge) |
| `font_cut` | 50 | route C, the screen, zoom 100: Arial 24 "Hxg" probes, each a red of its own, at font-list entries 990 to 1,009 and as rich-text runs at font-table entries 995 to 1,004 (after the list, in cell order), behind filler fonts on a second sheet, under Calibri 11 Normal and theme fonts; and at list entries 995 to 1,004 under a theme of Arial body and Aptos Narrow heading fonts with a Times New Roman 10 or 16 Normal font: the fitted row, the font Excel reports, the ink's height, color and glyph starts, and Excel's standard font (`standard_font`, recorded with the theme groups) |
| `empty_styles` | 40 | route C, the screen, the file's zoom (100): empty cells (no value, no formula) styled with one property each, against an unstyled control in rows of the same height: wrap, every horizontal and vertical alignment, an indent, shrink to fit, 45 and 90 degrees and stacked, three number formats (one a literal in every section, one a fill character), a font color, bold, italic, each underline, strikethrough, a size, a face, and all text styles at once; a solid and a pattern fill, a bottom and a four-sided border, a diagonal, and `containsBlanks`, `TRUE` and `cellIs` equal to 0 rules with a fill as controls; a rule setting only the font; an empty 36 pt cell in a row without a height: only the fills, borders, diagonal and the three filling rules draw anything (pixels differing from the control), and the 36 pt cell's row grows to fit its font (§3.2) |
| `cf_rules` | 639 | read from Excel, no window: one conditional formatting rule a row, drawing a red fill, over numbers, text, logicals, blanks, errors and dates around the day of the run: the `cellIs` operators, expression results and references, a rule over two areas in both orders, the text, blank and error types, the ten time periods, `top10`, `aboveAverage`, duplicate and unique values: each value cell's display format fill and font color and its text |
| `cf_stacking` | 39 | read from Excel, no window: cells under several rules of constant formulas: priority per property, `stopIfTrue`, un-bold, a rule over the cell's own fill, pattern, font, number format, alignment and sides and over a table style, the dxf fill forms and each font property: the display format's fill, pattern, font, alignment and text (borders on Windows only: the Mac's display format holds none) |
| `cf_scales` | 162 | read from Excel, no window: one color scale a row, two and three colors, `min`, `max`, `num` (in and out of order), `percent`, `percentile` and `formula` stops, a stop holding a reference, a channel stepping by sevenths, a theme color, text, logicals, blanks and errors among the numbers, equal values, two areas, a scale above and below a fill rule: each value cell's display format fill and its text |
| `cf_bars` | 42 | route C, the screen, zoom 100: Excel 2007 data bars over blocks of values (min to max, equal values, negatives, `num`, `percent` and `percentile` stops, `minLength`/`maxLength` 0 to 100 and 20 to 80, text and a blank, one number, a red bar), values hidden by `;;;`: each bar's ends, top and bottom inside its cell and its colors at both ends |
| `cf_bars_ext` | 67 | route C, the screen, zoom 100: data bars with the Excel 2010 extension (solid and gradient fills, lengths, borders, right to left, negative values with each axis position and color option), and a 2007 bar with `showValue="0"` beside one showing its values: each run along the middle row, edge color, axis and text ink |
| `cf_icons` | 102 | route C, the screen, zoom 100: every Excel 2007 icon set, one cell per icon with the value hidden; `3TrafficLights1` under the default percent thresholds, `num` thresholds with `gte="0"`, `percentile` thresholds, `reverse`, text and a blank; an icon beside a number and beside text, in 11 and 20 pt, and `showValue="0"`: each cell's icon box and three most common colors and its text's extent |
| `cf_icons_ext` | 23 | route C, the screen, zoom 100: the Excel 2010 extension's icon sets `3Stars`, `3Triangles` and `5Boxes`, and icons chosen one by one (a mix, one with `NoIcons`, the mix reversed, the mix with `showValue="0"`), measured as `cf_icons` |
| `cf_icon_size` | 29 | route C, the screen, zoom 100: an icon beside the number 10 in Calibri 6 to 48 pt, at 11 pt in rows of 12 to 60 pt and at 20 pt in a 15 pt row (each short row under an empty one, where an icon drawn past its row shows), in each vertical and horizontal alignment, and in three faces at 20 pt: the icon's box and colors, the text's run, and the overflow above a short row |
| `cf_package` | 10 | route C, the screen, zoom 100, a workbook a group: an extension-only expression rule with a red fill under the conditional formatting extension's URI as Excel writes it, with `407D` in upper case (its only lower-case letter), in lower case and without braces; a 2007 data bar joined by `x14:id` to a solid, full-length extension bar, the id as written and in another case: the display fill, and the bar's run and end colors; a group Excel refuses is one row, `refused:` and its message |
| `sparkline_reach` | 2 | route C, the screen, zoom 100: a sparkline on a sheet of no value and one past the sheet's values, each role's box in its cell, as `sparklines` measures |
| `shape_core` | 27 | route C, the screen, zoom 100: one shape a case, its fill, outline and shadow each in a role color: a rectangle, rounded rectangles, an ellipse, a line and a straight connector, outlines from 0.25 to 6 points, preset dashes, arrowheads of each kind and size, outer shadows in four directions and three blurs, a half-opaque fill and turned shapes; each role's box and area, a pixel counting where it blends the paper with the color at least a third of the way |
| `objects_reach` | 2 | route C, the screen, zoom 100: a picture, a rectangle and an absolutely placed rectangle on a sheet of no value, and a picture, a one-cell and a two-cell rectangle past a sheet's values, over a wide column, a tall row and a hidden column: each object's box and area in the region, as `shape_core` measures |
| `shape_effects` | 87 | route C, the screen, zoom 100: one shape a case in three windows: two-color linear gradients over five color pairs, 45 degrees unscaled and scaled, three-color gradients, centered circle and rectangle path gradients, glow of 5 to 30 pt, inner shadows in four directions, reflections under a rectangle, an ellipse and a rounded rectangle, soft edges and off-center path gradients: colors at 1 pt steps along three lines through each region (gzipped) |
| `shape_text` | 30 | route C, the screen, zoom 100: a rectangle of no fill a case, its text black capitals: one line in each anchor and alignment, insets of 0 and the default, wrapped, unwrapped, clipped and spilling text, two paragraphs, vertical text both ways, text fitted and shrunk, a paragraph in five fonts at two sizes: each line of ink's box |
| `shape_theme` | 162 | route C, the screen, zoom 100: the same 18 cases under three themes (Office 2007's, the current Office format scheme, and that scheme with other accents): Excel's default rectangle and line, each fill, line, effect and background style reference, and solid fills of scheme colors with luminance, shade, tint and saturation modifiers: colors at 1 pt steps along three lines through each region (gzipped) |
| `controls` | 25,544 | route C, the screen, zoom 100: form controls in seven windows (each kind in each state at two sizes as VML only; spinners, scroll bars, linked cells that disagree with the stored state and controls over a hidden row; properties parts and anchors that disagree with the VML copy; list boxes from the suite's form to Excel's saved form, and controls between two rectangles in the drawing part's order; a list box and a drop-down Excel itself added by script, `capture/excel_made_controls.py`; list boxes as Excel wrote that one, each with one field changed: `Max`, `Page`, the flat look, the properties part, the selection, the value, the height, the linked cell): each case's region whole, a row of device pixels a record, run-length encoded (gzipped) |
| `sparklines` | 42 | route C, the screen, zoom 100: one sparkline group a case, its data on a second sheet: line, column and win/loss over positive, mixed and blank-holding data, markers and each highlighted point, the axis, custom and group scales, right to left, line weights, empty cells as gaps, zeros and spans, two cell widths and heights; each role in a color of its own, its box and area in the cell, a pixel counting where it blends the paper with the color at least a third of the way, and the series' extent in each column of device pixels |
| `drawing_layers` | 102 | route C, the screen, zoom 100: rectangles of one solid fill, one-color pictures and groups of both, each object in a color of its own, in three workbooks, one for each `showObjects`: overlaps in z-order across kinds and anchor kinds, each anchor kind over a hidden row and column, hidden shapes, groups and members, groups turned, flipped, nested and scaled, and shapes turned 30 to 150 degrees; each object's box and drawn area in points, from its region's gridlines on screen and Excel's geometry, and each case's other ink |
| `picture_place` | 25 | route C, the screen, zoom 100: a picture of a solid color a case under two-cell, one-cell and absolute anchors, offsets on and past their cells and of a quarter point, fractional-width columns, a zero-size anchor, `editAs`, and each anchor kind spanning, starting in, ending in and wholly in a hidden row or column: each picture's box in points, from its region's gridlines on screen and Excel's geometry |
| `picture_content` | 160 | route C, the screen, zoom 100: a picture of four colored quadrants a case, one-cell, 72 by 36 pt: PNG, BMP, an SVG over a fallback in other colors, a half-opaque PNG, a hidden picture, a square image; crops of 25 % and -25 %, one with a rotation; rotations of 30 to 330 degrees; flips alone, rotated and cropped; solid lines of 1 and 6 pt; three overlapping anchors of each kind in two file orders; alternate content whose choice Excel knows and one it does not: per color, its pixels' bounding box, centroid and count in points from its region's gridlines on screen and Excel's geometry, and the ink that is neither paper nor gridline with its median color |
| `picture_metafile` | 148 | route C, the screen, zoom 100: EMF pictures that wrap one bitmap of four colored quadrants, beside it as a PNG: the bitmap as 1, 4, 8, 24 and 32 bits and RLE8; its place in the frame, the header's bounds unlike the frame, the bitmap past the frame's edge, mirrored; a clip rectangle, a clip region, a source rectangle, a bitmap shrunk and stretched, the mapping most such files use; each mapping record alone (the mapping modes, extents scaled, world transform, origins, saved state, comment); measured as `picture_content` |
| `pivot_styles` | 2,160 | route C, the screen and the displayed format, zoom 100: pivot tables built by xlio's pivot writer (rows Region and City, column Product, a sum) in sixteen built-in styles, in compact, outline and tabular form, and with each style option alone, none and both stripes; each cell of a 12 by 6 box at each table's corner: its displayed fill, font color, bold, italic, underline, strikethrough and font, and the device pixels across its edges (gzipped) |
| `pivot_formats` | 50 | route C, the screen and the displayed format, zoom 100: a pivot table built as `pivot_styles` builds its tables, with a format of its own filling its values red that its cells' styles do not carry, a value cell green of its own, a row label green of its own, no refresh on opening: every cell of its box, the displayed format, the color at the cell's middle three device pixels below its top gridline, and its edges (gzipped) |
| `slicers` | 7,680 | route C, the screen, zoom 100, gridlines shown: slicers of a pivot table's field, each on a table of its own, its cache holding one item in each state (chosen, not chosen, chosen without data, not chosen and without data), in Excel's fourteen built-in slicer styles and in one to three columns of buttons: each slicer's region whole, its box and 6 pt around it, a row of device pixels a record as `RRGGBB` runs, with the box's corner from the gridline nearest it (gzipped) |
| `timelines` | 4,800 | route C, as `slicers`: timelines of a pivot table's date field, a selection stored in each cache, in Excel's twelve built-in timeline styles and showing years, quarters, months and days, in boxes of Excel's own size (gzipped) |
| `group_nesting` | 16 | route C, the screen, zoom 100: groups nested up to three deep, turned, flipped and scaled at each level, a member turned in a group scaled unevenly, an inner group whose child space starts away from zero and a picture in a turned inner group; measured as `drawing_layers` |
| `smartart` | 34 | route C, the screen, zoom 100: six SmartArt diagrams (Basic Block List, Basic Process, Basic Cycle, Organization Chart, Basic Venn, Alternating Picture Blocks) as Excel for Windows inserted and saved them (`tests/files/excel_smartart.xlsx`, made by the job `windows/smartart`), opened in place of the built workbook; each shape of the saved drawing measured as the box of its fill's color (seeded inside the shape, the drawing centered in its frame) and its text's lines of ink, a shape without a fill recorded without a box |
| `slicer_styles` | 3,840 | route C, as `slicers` and `timelines`: slicers and timelines in custom styles of the workbook's own, written as Excel saves one (the whole and the header in a table style, the rest in the extension's style), each element set alone or all together, none set, and a style name no style holds, and slicers with their headers hidden; a window Excel refuses is one row, `refused:` and its message (gzipped) |
| `timeline_styles` | 1,441 | `slicer_styles`' timelines: the windows `timelines`, `timelines_items` (refused), `timelines_missing` and `timelines_saved` (the timeline's own elements written as Excel saves them, in `x15:dxfs`) (gzipped) |
| `preset_shapes` | 103,936 | route C, the screen, zoom 100, gridlines shown: every preset shape (Ecma's 186) at its default adjust values in a box of 80 by 100 pt, filled black and outlined in 2 pt black, 28 presets at other adjust values, and six presets whose paths darken or lighten the fill in eight fills: each shape's region whole, its box and 8 pt around it, a row of device pixels a record as luma in 16 levels (and `RRGGBB` for the colored fills), run-length encoded, with the box's corner from the gridline nearest it on screen, the region's gridline pixels and the grid's scale (gzipped) |
| `picture_zoom` | 8 | route C, the screen, zooms 100 and 200: a picture of a solid color a case under a two-cell anchor on cell corners and one with offsets, a one-cell anchor with offsets of 1.5 pt and an absolute anchor: each picture's box in sheet points at each zoom, as `picture_place` measures |
| `note_marks` | 72 | route C, the screen, zooms 100 and 200: a note (its box hidden) in a plain cell, a filled one, one whose right-aligned number reaches its edge, one inside thick borders and one in a 30 pt row, and an open thread, a resolved one and one with a reply, written as Excel writes them: per mark color (red, the threads' purple and gray) inside the cell, its pixels' bounding box, centroid and count, and the ink with its median color |
| `note_boxes` | 42 | route C, the screen, zoom 100: a shown note in Excel's look, a custom look, a style size far from its anchor's, no anchor, an anchor across a hidden row, and a thread whose placeholder says `x:Visible`: per color in each region, its pixels' bounding box, centroid and count, and the ink with its median color |

**Captures from Excel for Windows** (`tests/captures/windows/`), each read from a capture job in
[sheetmill's job format](https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md) by `capture/job.py` (`python -m capture.job write GROUP JOB_ID OUT`
makes the job; `read GROUP JOB_DIR RESULT_DIR` writes the suite files from its result). Each file
has its Mac suite's schema, under a header of sheetmosaic's own lines (`suite`, `platform`,
`excel_build`, `job`, `job_id`, `captured`, and `zooms` and `gridline` where the suite has them)
and the result's header whole as one line (`job_header`), whose fields that page defines; the
job's manifest lies beside it as `<group>.job.json`. Excel 16.0.20527.20196 (Microsoft 365), Windows at 96 dpi, en-US.

| file | rows | what |
|---|---|---|
| `windows/cells` | | the job of the group `cells`: `capture/cell_text.py`'s workbook opened, and each cell's displayed text read (`read` of `text`) |
| `windows/font_cut` | 50 | as the Mac's `font_cut`, all four groups, by the job of the same name (themes rewritten before the copy, the displayed font and its color read; a rich-text cell's font, which Windows returns as nothing, an empty field) |
| `windows/font_aptos` | 11 | `font_cut`'s group `faces_aptos` by the job `font_aptos`: the references and probes of `windows/font_faces` under a theme of Aptos Narrow body and Aptos Display heading fonts with an Aptos Narrow 11 Normal font |
| `windows/merge_rows` | 22 | the suite `merge_rows`'s workbook by the job of the same name: each case row's height and column A's applied font, read from Excel (`read` of `row_height`, `read_format` of `font.name` and `font.size`), in the Mac suite's columns |
| `windows/row_height_fitted` | 483 | `row_height_fitted`'s groups `styled` and `scripts` by the job `fitted_rows`: each case row's height and column A's applied font |
| `windows/wrap_rows` | 96 | the suite `wrap_rows`'s workbook by the job `fitted_rows`: each case row's height and column A's applied font |
| `windows/fitted_rows` | | the job of the group `fitted_rows`: the workbooks of `row_height_fitted`'s groups `styled` and `scripts` and of `wrap_rows`, each opened, and each case row's height and column A's applied font read (`read` of `row_height`, `read_format` of `font.name` and `font.size`) |
| `windows/wrap_band` | 628 | the suite `wrap_band`'s workbooks by the job of the same name: each case row's height, column A's width (`read` of `row_height`, `column_width` and `width`) and applied font |
| `windows/wrap_steps` | 388 | the suite `wrap_steps`'s workbooks by the job of the same name, as `windows/wrap_band`: Excel lays a Courier 10 Normal font's columns out by Courier's 8 px digit |
| `windows/wrap_past_ascii` | 642 | the suite `wrap_past_ascii`'s workbooks by the job of the same name, as `windows/wrap_band` |
| `windows/wrap_spaces` | 413 | the suite `wrap_spaces`'s workbooks by the job of the same name, as `windows/wrap_band` |
| `windows/turned_blanks` | 328 | the suite `turned_blanks`'s workbook by the job of the same name: each case row's height and column A's applied font |
| `windows/row_labels` | 15 | `row_bottoms`' group `labels` by the job `row_labels`, a window picture at zoom 100 measured with the suite's own code: the row's bottom and the merges as on the Mac; the 90-degree rows autofit's width in pixels from 8 pt; 5 to 7 pt and the 45-degree row known deviations (§4.17) |
| `windows/stored_rows` | 100 | the job `stored_rows`: rows stored at 15 to 16 pt by tenths and other heights to 409, as a row's `ht` with `customHeight` and without it and as the sheet's `defaultRowHeight` with `customHeight`; each row's reported height, height and top: stored heights in whole pixels, `floor(4s/3 + c)`, `c` between 1/15 and 1/5 px; a row's `ht` without `customHeight` ignored (§4.7) |
| `windows/refit_rows` | 58 | the suite `refit_rows` by the job of the same name: each row's reported height, height and top: every row whose `ht` has no `customHeight` is refitted (§4.7) |
| `windows/saved_rows` | 7 | the suite `saved_rows` by the job of the same name (`save_as`): the rows of the copy Excel for Windows saves, each fitted row's height written as its `ht` without `customHeight`, and `arial` fitted as Arial (§4.7) |
| `windows/font_faces` | 22 | `font_cut`'s groups `faces_calibri` and `faces_times` by the job `font_faces`: "Hxg" in Arial, Aptos Narrow, Segoe UI, Tahoma and Calibri 11 at font-list entries 1 to 5 beside Arial 24 probes at entries 997 to 1,002, under a Calibri 11 or Times New Roman 10 Normal font and openpyxl's theme |
| `windows/fit_text` | 36 | the Mac's `fit_text`, captured at zoom 100 by the job of the same name |
| `windows/chart_lines` | 418 | the windows of `capture/chart_lines.py` in the job `chart_lines` ([sheetmill's job format](https://github.com/sheetmill/sheetmill/blob/c6ba29cd1bae486c66b8e44bbdc5616b698ca1e8/docs/capture-jobs.md)), measured as on the Mac; Excel for Windows draws a line in the pixel its place falls in, so each place is its pixel's middle |
| `windows/charts` | 12,716 | the charts of `capture/charts.py` (`tests/captures/charts/`), each read by `read_chart` (of [sheetmill's job format at the version that defines it](https://github.com/sheetmill/sheetmill/blob/c6ba29cd1bae486c66b8e44bbdc5616b698ca1e8/docs/capture-jobs.md)) in the job `charts`: chart area, plot area and its inside box, title, legend and entries, each axis's box and scale, each point's box and its data label's |
| `windows/regional_cells_de`, `windows/regional_cells_en` | 588 each | the suites `regional_cells_*` by the jobs `regional_de` and `regional_en` (`windows/regional_de`, `windows/regional_en`), the first in the region the job asks for (`region` of [sheetmill's job format at the version that defines it](https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md)): `read` of `text`, `read_format` with `display` |
| `windows/regional_charts_de`, `windows/regional_charts_en` | 649 each | the suites `regional_charts_*` by the same jobs (`read_chart`) |
| `windows/regional_window_de` | 12 | the suite `regional_window_de` by the job `regional_de` |
| `windows/regional_texts_en` | 273 | the suite `regional_texts_en` by the job `regional_more_en` (`windows/regional_more_en`) |
| `windows/regional_pivots_en` | 36 | the suite `regional_pivots_en` by the job `regional_more_en` |
| `windows/regional_cells_es` | 588 | the suite `regional_cells_es` by the job `regional_es` (`windows/regional_es`), in the region it asks for (`region` of [sheetmill's job format at the version that defines it](https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md)) |
| `windows/regional_charts_es` | 649 | the suite `regional_charts_es` by the job `regional_es` |
| `windows/regional_window_es` | 12 | the suite `regional_window_es` by the job `regional_es` |
| `windows/regional_texts_es` | 273 | the suite `regional_texts_es` by the job `regional_es` |
| `windows/regional_pivots_es` | 36 | the suite `regional_pivots_es` by the job `regional_es` |
| `windows/regional_cells_mx` | 588 | the suite `regional_cells_mx` by the job `regional_mx` (`windows/regional_mx`), in the region it asks for (`region` of [sheetmill's job format at the version that defines it](https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md)) |
| `windows/regional_charts_mx` | 649 | the suite `regional_charts_mx` by the job `regional_mx` |
| `windows/regional_window_mx` | 12 | the suite `regional_window_mx` by the job `regional_mx` |
| `windows/regional_texts_mx` | 273 | the suite `regional_texts_mx` by the job `regional_mx` |
| `windows/regional_pivots_mx` | 36 | the suite `regional_pivots_mx` by the job `regional_mx` |
| `windows/charts_de` | 7,257 | the suite `charts_de` by the job of the same name, in the region it asks for (`region` of [sheetmill's job format at the version that defines it](https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md)) |
| `windows/chart_ink` | 1,174 | the text in Excel for Windows' windows of the job `charts` (`capture/build/charts/windows/`, not committed), measured by `capture/chart_ink.py`: each line's ink box in points from the chart frame, its bottom at half coverage and its last character's bottom |
| `windows/line_budget` | 136 | `text_style`'s group `line_budget` alone, captured at zoom 100 by the job of the same name: two words the cell less 6, 5 and 4 px; an "i"'s dots on Windows are a line band of their own (1 or 2 px), left out when lines are counted |
| `windows/line_spaces` | 80 | as the Mac's `line_spaces`, by the job of the same name |
| `windows/line_spaces_after_plain` | 80 | as the Mac's `line_spaces_after_plain`, by the job of the same name |
| `windows/line_spaces_after_hebrew` | 80 | as the Mac's `line_spaces_after_hebrew`, by the job of the same name |
| `windows/line_spaces_after_order` | 80 | as the Mac's `line_spaces_after_order`, by the job of the same name |
| `windows/line_spaces_holds_hebrew` | 80 | as the Mac's `line_spaces_holds_hebrew`, by the job of the same name |
| `windows/line_spaces_holds_order` | 80 | as the Mac's `line_spaces_holds_order`, by the job of the same name |
| `windows/line_spaces_holds_hebrew_elsewhere` | 80 | as the Mac's `line_spaces_holds_hebrew_elsewhere`, by the job of the same name |
| `windows/merge_width` | 150 | as the Mac's `merge_width`: numbers alone and merged across two to four columns, one hidden, at six widths |
| `windows/error_width` | 56 | as the Mac's `error_width`: the seven error values at eight widths |
| `windows/borders_fills` | | the job of the group `borders_fills`: the windows of `borders` and `fills`, each opened, its cells' geometry and displayed fill read, and Excel's window captured at zoom 100 and 200 (`capture_window`) |
| `windows/borders` | 176 | as the Mac's `borders`, measured on the job's pictures at their device pixels a point; the header's `gridline` is the gray measured on the control cell |
| `windows/fills` | 82 | as the Mac's `fills`; tiles in device pixels (`tile_unit` `device_px`), `display_pattern` Windows' `XlPattern` number |
| `windows/text_steps` | 256 | as the Mac's `text_steps`: a workbook a group under its Normal font, captured at zoom 100 by the job of the same name; the gray measured on D1 |
| `windows/shrink_fonts` | 65 | `text_steps`'s group `shrink_fonts` alone, captured at zoom 100 by the job of the same name: shrink to fit under five cell fonts, with each font's unshrunk references |
| `windows/text_style` | 226 | as the Mac's `text_style`: a workbook a group at its zooms, captured by the job of the same name with the displayed font and alignment read (`underline`, `h_align` and `v_align` Windows' numbers); cells outside the window at zoom 200 left out |
| `windows/cf_rules` | 639 | the suite `cf_rules` by the job of the same name: each value cell's displayed fill and font color (`read_format` with `display`) and its text (`read` of `text`), and whether the fill is the rule's red, in the Mac suite's columns |
| `windows/cf_stacking` | 39 | the suite `cf_stacking` by the job of the same name: each case cell's displayed fill, pattern, font color, bold, italic, underline, strikethrough, font name and size, horizontal alignment and four borders (`read_format` with `display`; pattern, underline, alignment and border style and weight Windows' numbers) and its text |
| `windows/cf_scales` | 162 | the suite `cf_scales` by the job of the same name: each value cell's displayed fill and pattern (`read_format` with `display`) and its text |
| `windows/cf_bars` | 42 | as the Mac's `cf_bars`, measured on the job's picture at its device pixels a point; the gray measured on C2 |
| `windows/cf_bars_ext` | 67 | as the Mac's `cf_bars_ext`, by the job of the same name |
| `windows/cf_icons` | 102 | as the Mac's `cf_icons`, measured on the job's picture; Excel for Windows draws each icon in flat colors where the Mac shades them |
| `windows/cf_icons_ext` | 23 | as the Mac's `cf_icons_ext`, by the job of the same name |
| `windows/cf_icon_size` | 29 | as the Mac's `cf_icon_size`, by the job of the same name |
| `windows/cf_package` | 10 | as the Mac's `cf_package`, a window a group; a refused workbook is its group's one row (the job also ran `uri_upper`, byte for byte `uri_407D`'s workbook; its row is left out) |
| `windows/picture_place` | 25 | as the Mac's `picture_place`, by the job of the same name |
| `windows/picture_content` | 160 | as the Mac's `picture_content`, by the job of the same name |
| `windows/picture_metafile` | 148 | as the Mac's `picture_metafile`, by the job of the same name |
| `windows/pivot_styles` | 2,160 | as the Mac's `pivot_styles`, by the job of the same name (gzipped) |
| `windows/pivot_formats` | 50 | as the Mac's `pivot_formats`, by the job of the same name (gzipped) |
| `windows/slicers` | 5,120 | as the Mac's `slicers`, by the job of the same name (gzipped) |
| `windows/timelines` | 3,200 | as the Mac's `timelines`, by the job of the same name (gzipped) |
| `windows/group_nesting` | 16 | as the Mac's `group_nesting`, by the job of the same name |
| `windows/smartart` | 34 | as the Mac's `smartart`, by the job of the same name, which inserts the diagrams (`add_smartart` of [sheetmill's job format at the version that defines it](https://github.com/sheetmill/sheetmill/blob/dda138fddfd5e341e7f3853ac60876f0c3386413/docs/capture-jobs.md)), saves a copy and reopens it before the view; the copy, without the personal items Excel saves, is `tests/files/excel_smartart.xlsx` |
| `windows/slicer_styles` | 2,560 | as the Mac's `slicer_styles`, by the job of the same name (gzipped) |
| `windows/timeline_styles` | 961 | as the Mac's `timeline_styles`, by the job `slicer_styles` (gzipped) |
| `windows/preset_shapes` | 69,440 | as the Mac's `preset_shapes`, by the job of the same name (gzipped) |
| `windows/picture_zoom` | 8 | as the Mac's `picture_zoom`, by the job of the same name |
| `windows/note_marks` | 72 | as the Mac's `note_marks`, by the job of the same name |
| `windows/note_boxes` | 42 | as the Mac's `note_boxes`, by the job of the same name |
| `windows/empty_styles` | 40 | as the Mac's `empty_styles`, by the job of the same name; the gray measured on C4 |
| `windows/sparkline_reach` | 2 | as the Mac's `sparkline_reach`, by the job of the same name |
| `windows/shape_core` | 27 | as the Mac's `shape_core`, by the job of the same name |
| `windows/objects_reach` | 2 | as the Mac's `objects_reach`, by the job of the same name |
| `windows/shape_effects` | 87 | as the Mac's `shape_effects`, by the job of the same name (gzipped) |
| `windows/shape_text` | 30 | as the Mac's `shape_text`, by the job of the same name |
| `windows/shape_theme` | 162 | as the Mac's `shape_theme`, by the job of the same name (gzipped) |
| `windows/controls` | 17,101 | as the Mac's `controls`, by the job of the same name (gzipped) |
| `windows/sparklines` | 42 | as the Mac's `sparklines`, by the job of the same name |
| `windows/drawing_layers` | 102 | as the Mac's `drawing_layers`, by the job of the same name: rectangles of one solid fill, one-color pictures and groups of both, each object in a color of its own, in three workbooks, one for each `showObjects`: overlaps in z-order across kinds and anchor kinds, each anchor kind over a hidden row and column, hidden shapes, groups and members, groups turned, flipped, nested and scaled, and shapes turned 30 to 150 degrees; each object's box and drawn area in points, and each case's other ink |
