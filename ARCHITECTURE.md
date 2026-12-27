# Architecture

Rules about Excel's layout cite the capture that covers them (§4); a rule no capture covers yet
is marked **unverified**. A choice of sheetmosaic's own, where Excel has nothing to copy (an output
that cannot draw what Excel draws, or the shape of the API), is marked **decided**. The reader's
figures (§5) were measured on Python 3.11, macOS, Apple
M4 Pro, with the scripts in `bench/` (`load_modes.py`, `date_fidelity.py`), which rerun them;
`bench/html_size.py` measures the HTML output (§7.3).

## 1. Scope and principles

sheetmosaic reads an xlsx through xlio (§5) and shows a sheet the way Excel shows it, in four output
formats: HTML, Markdown, `rich` (terminal) and plain text (fixed-width and delimited). A small
CLI views a file and serves a folder of workbooks as HTML.

- **One model, thin backends.** Reading and layout produce a public, immutable render model.
  Backends only translate it. Anything Excel decides is decided once, in the model: what text a
  cell shows, where it is aligned, how far text spills, which cells a merge covers.
- **Values on opening.** A formula cell shows what Excel shows when it opens the file: the cached
  value where Excel keeps it, the value `xlrecalc` (a required dependency) computes where Excel
  recalculates (§5.7). A formula xlrecalc does not compute keeps its cached value and is reported.
- **Excel's number formats through xlformat**, a required dependency. It is pure Python with no
  dependencies of its own, and the package's purpose is showing what Excel shows.
- **Degrade, never fail, never silently.** A backend that cannot show a feature leaves it out or
  approximates it, as Markdown does with merges and delimited text with widths, and says so: every
  feature a file uses and an output does not show is reported as a notice (§3.7). A number format
  Excel would refuse falls back to `General`. A Normal font without glyph tables is approximated.
  The exception is a package refused as unsafe or a request over a limit (§5.5): those raise
  `PackageError` or `LimitError`, since nothing can be shown of a file that may not be read.
- **Excel is the reference.** Correct means what Excel (Microsoft 365) shows on the chosen
  platform, Excel for Windows by default or Excel for Mac (`platform=`); each capture records
  its platform, build and update channel. ECMA-376 is secondary; LibreOffice is a
  lower-trust secondary reference.
- **Scope grows by feature groups.** Each group is read, drawn in Excel-mode HTML, and given a
  stated judgment per other output, with notices for the rest. In scope and built: cell styles
  (fonts, fills, borders, alignment, rich-text runs), hyperlinks, outlines, theme fonts and the
  workbook palette, gridline colors and headings, sheet kinds, states and tab colors, rotated and
  stacked text, the zoom, frozen panes, hidden zeros, the print area and manual page breaks
  (§4.18), filter and sort buttons (§4.19), table and pivot table styles (§4.20), conditional
  formatting (§4.21), pictures, shapes and their text, groups and SmartArt diagrams (§4.22), notes
  and threaded comments (§4.23), sparklines (§4.24), form controls (§4.25), slicers and timelines
  (§4.26), charts (§4.27). In scope and not built yet: the other sheet-view parts, the other print
  settings, pivot tables' field buttons and conditional formats, and the chart features §4.27
  lists as not drawn. Out of scope: editing and any interactive UI.

## 2. Pipeline

```
xlsx ──read──▶ Sheet ──layout(mode)──▶ RenderedSheet ──backend──▶ text stream
   xlio: one pass of     source facts,      display text, overflow,     HTML, Markdown,
   the cell stream        layout-free        spill, visibility           rich, text
```

A **`Sheet`** holds what the file says, independent of how it will be shown: the values Excel shows
on opening (cached or computed, §5.7),
number formats, resolved styles and geometry. **Layout** turns a `Sheet` into a `RenderedSheet`
for one width mode (§2.1): it calls xlformat, applies Excel's layout rules (§4) and computes
spill. A `RenderedSheet` keeps a reference to its `Sheet`, so a backend that wants a different
mode re-runs only the layout. Layout costs microseconds per cell. Reading the file is the
expensive step (§5).

### 2.1 Width modes

Each backend declares the width mode it needs, and the mode decides what a cell's `text` is.

| mode | width of a column | a number that does not fit | backends |
|---|---|---|---|
| `excel` | Excel's column width, measured in points with xlformat's glyph tables | as many `#` as Excel shows | HTML |
| `characters` | a whole number of characters, at least what its numbers need (§2.2) | hidden where Excel hides it: `#` across the column | `rich`, fixed-width text |
| `none` | none | never overflows: `full_text` | Markdown, delimited text |

`none` gives what copy and paste from Excel gives. That is the right content for formats whose
columns have no fixed width.

**Geometry in `excel` mode** (§3.6). The `excel` render model exposes absolute geometry in
points: each visible column's x position and width, each row's y position and height, and each
text as a `TextRun` with its position, baseline, width and clip window, as Excel lays them out.
Geometry backends (PDF, SVG, images) and other libraries can draw from the model without
measuring anything themselves. `characters` mode keeps its whole-character grid.

### 2.2 Column widths in characters

A terminal column holds whole characters. Excel's width is in units of one digit of the Normal font,
the number its Column Width dialog shows. xlformat's `file_column_metrics` turns the file's `<col
width>` into that number for the sheet's platform, given the Normal font: a column without `<col>`
takes `defaultColWidth` as a file width, and without that `baseColWidth` (8): 8 units, 53 pt, at
Calibri 11 on the Mac, and 8.43 units, 48 pt, on Windows. A column gets at least `round(units ×
scale)` characters, minimum 1 and at most 255, Excel's own limit, capped by `max_width`
(`Sheet.layout` takes both). At Calibri 11, units and points on each platform, and that least width:

| file width | Mac units | Mac points | Windows units | Windows points | characters |
|---|---|---|---|---|---|
| none | 8 | 53 | 8.43 | 48 | 8 |
| 20 | 19.17 | 120 | 19.29 | 105 | 19 |
| 9.140625 | 8.33 | 55 | 8.43 | 48 | 8 |
| 12.71 | 11.83 | 76 | 12 | 66.75 | 12 |
| 3.71 | 2.83 | 22 | 3 | 19.5 | 3 |

**The text view shows what Excel shows** (decided). A column of `w` units holds `w` digits of the
Normal font, but separators, signs and letters have other widths, and a cell may have another font
or size: a count of characters hides `1,234,567` in the column Excel fits to it, and shows in full
what a cell at 20 points hides. So the two questions are answered apart:

1. *What a number shows* (its text, a General's digits, or `####`) is `excel` mode's own decision,
   the same code (`_Grid.excel_shows`): glyph widths at the column's real width, in the cell's font,
   on the sheet's platform, by its regional settings. A number here is every value Excel hides when
   it does not fit: numbers, dates, times, `TRUE` and `FALSE`, and errors.
2. *How wide the column is* follows (`_fit_columns.py`): the least width above, or the characters
   the longest number shown in it needs, its indent included. Texts never widen a column: they are
   clipped and spill by its final width. Nor does a run of `#`, which fills the final width, so its
   length may differ from `excel` mode's.

The widths look at the cells laid out, so a range (`ref`) may give a column another width than the
whole sheet does. The parts with rules of their own:
- **A merge, or a number centered across a selection,** is decided at its whole width. Its columns
  first take what their own numbers need, then share evenly what it still lacks, narrower blocks
  first.
- **A `*` fill** is no part of what a number needs, and fills the final width. The blanks of an
  accounting format (`_(* #,##0.00_)`) are: they keep a column's digits aligned.
- **An angled number** is shown in full, as in Excel, and drawn level here. A number **shrink to
  fit** draws small (§4.13) is shown in full, at full size. **A wrapped number** is not wrapped, as
  in Excel.
- **A text whose format has a `*` fill** is the one text Excel hides (`@*.`): it is a run of `#`
  where Excel's is, and otherwise clipped like any text.
- **A hidden column** laid out by `show_hidden` is decided at the width the file keeps for it; with
  none (0), its numbers are `#`.
- **`max_width` wins:** a number of more characters than its column may have shows `####`.
- **With a `scale` other than 1**, the widths are the caller's, not Excel's, and a count of
  characters decides (xlformat's character mode, `_Formatter.show` with `width`): no column is
  widened. The two decisions are separate, so that an option for column widths (§9) can use either.

The notice `column.width` counts the columns whose width the file states and those widened: their
widths are in whole characters, and, where any was widened, wider where a number Excel shows needs
it. The fonts of the numbers are measured here too, so a face xlformat does not measure is reported
as in `excel` mode (§6.2), its widths only.

Text holds more in Excel, because most letters are narrower than a digit. A Normal font
xlformat does not measure is measured in the face `xlformat.fallback_font` names for it (§6.2), or, where it names none, as Calibri at the same size, with a
`font.no_metrics` notice (§6.2).

## 3. The render model

All classes are frozen dataclasses with slots, importable from `sheetmosaic`. Coordinates are
1-based, as in Excel.

### 3.1 What a cell carries

Read into `Cell` (in `Sheet`) and kept in `RenderedCell` (in `RenderedSheet`), which adds the
layout fields marked *layout*. The style fields (`number_format` to `indent`) live in one
`CellStyle` per distinct style in the file, shared by every cell that has it, and resolved once.

| field | type | source | notes |
|---|---|---|---|
| `row`, `column` | `int` | the cell's position | |
| `value` | `None \| bool \| int \| float \| str \| ExcelError` | xlio's `Sheet.cells(ref, rich=True)`: the value as Excel reads it; a whole number below 2**53 is an `int` | the value Excel shows on opening: the cached value, or xlrecalc's where Excel recalculates (§5.7); dates stay serial numbers; an error is `xlformat.ExcelError`, its text and `ERROR.TYPE` number, never equal to its text (§6.3), for a cell of xlio's type `e` or an `xlio.ErrorCode` (a rich-value error); a workbook whose error cell holds a text Excel does not read as an error is refused, as Excel refuses it (xlio's capture [`errors`](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/errors.tsv): `#UNHEARD!` or `#field!` in a plain error cell; xlio's `PackageError`) |
| `kind` | `"empty" \| "number" \| "text" \| "bool" \| "error"` | xlio's `Cell.type` and value | a date is a `number` whose format is a date format; `d` cells (ISO 8601, rare) become serials |
| `number_format` | `str` | `cell.number_format` | |
| `font` | `Font(name, size, bold, italic, underline, strike, color, ..., theme_color)` | the cell format's font (xlio); a missing name or size inherits the Normal style's | `color` is resolved `RRGGBB`, or `None` for automatic; `theme_color` the theme index it comes from (§3.3) |
| `fill` | `str \| None` | `fgColor` of a `solid` pattern fill, resolved | one representative color for outputs that show one: a pattern's two colors blended by the foreground's share of the tile, a gradient's color at its midpoint (§4.12) |
| `fill_spec` | `Pattern \| Gradient \| None` | `cell.fill` (§4.12) | the fill itself: a pattern's kind and two colors, or a gradient's kind, angle, rectangle and stops; `fill` is its one color |
| `borders` | `Borders \| None` | `cell.border` (§4.12) | four `Side`s (style, color) and the diagonal with its two flags; `start` and `end` read as `left` and `right`, over them where both are given |
| `h_align` | `"general" \| "left" \| "center" \| "right" \| "fill" \| "justify" \| "distributed" \| "center_across"` | `cell.alignment.horizontal` | as stored; `centerContinuous` is `center_across` |
| `v_align` | `"top" \| "center" \| "bottom" \| "justify" \| "distributed"` | `cell.alignment.vertical`, default `bottom` | |
| `wrap` | `bool` | `cell.alignment.wrap_text` | |
| `indent` | `int` | `cell.alignment.indent` | one indent level is three spaces of the Normal font, 6 pt at Calibri 11 (§4.6) |
| `shrink`, `reading_order`, `justify_last_line` | `bool`, `0 \| 1 \| 2`, `bool` | `cell.alignment.shrinkToFit`, `readingOrder` (anything but 1 or 2 is 0), `justifyLastLine` | §4.13 |
| `rotation`, `stacked` | `int` (−90 to 90), `bool` | `cell.alignment.textRotation`: 0 to 90 as stored, 91 to 180 as 90 − value, 255 stacked | §4.17 |
| `font.vert_align` | `"superscript" \| "subscript" \| None` | `cell.font.vertAlign` | drawn at 2/3 size, raised or lowered (§4.13) |
| `runs` | `tuple[TextSpan, ...] \| None` | the shared string's runs (§4.16) | each run's text and resolved `Font`; `None` without runs or when every run is in the cell's font; `value` is their text joined |
| `hyperlink` | `Hyperlink \| None` | xlio's `<hyperlinks>` and the `HYPERLINK()` formulas in xlio's cell stream (§4.10) | `target`, `location`, `tooltip`, `display` (never drawn), `source` (`element` or `formula`) |
| *layout* `text` | `str` | xlformat `FormattedCell.text` at the mode's width | what the cell itself shows: `####`, reduced `General`, `*` fills applied; never clipped or spilled |
| *layout* `full_text` | `str` | `FormattedCell.full_text` | width-less; what copy and paste gives |
| *layout* `overflow` | `bool` | `FormattedCell.overflow` | `text` is a run of `#` |
| *layout* `align` | `"left" \| "center" \| "right" \| "fill" \| "justify" \| "distributed"` | `h_align`, with `general` resolved (§4.3) | the effective alignment |
| *layout* `format_color` | `str \| None` | `FormattedCell.color` through `DEFAULT_PALETTE` | the number format's section color; it replaces the font color, as in Excel |
| *layout* `merge` | `CellRange \| None` | §4.4 | the merged range the cell belongs to; `is_merge_anchor` tells the anchor |
| *layout* `spill` | `tuple[int, int]` | §4.1 | visible columns the cell's own text reaches to the left and to the right |
| *layout* `lines` | `tuple[str, ...]` | §3.5 | what is drawn **in this column**: one string of the column's width per line of the row (`characters`), or the cell's text (`none`) |
| *layout* `source` | `(row, column) \| None` | §3.5 | the cell whose text `lines` shows: this cell, a spilling neighbor, or a merge anchor |
| *layout* `button` | `FilterButtonState \| None` | `Sheet.autofilters` (§4.19) | the glyph of the filter button on a header cell; each output sizes it |
| *layout* `fill` | `str \| None` | the cell's displayed fill; the anchor's own for a merged cell | the background of this column, also under text spilled into it |
| *layout* `font`, `color` | | the source cell's font, and its section color else its font color | the style of the text drawn here |
| *layout* `display_style` | `CellStyle` | the cell's own style over a table's (§4.20) | the style the cell is displayed in; `cell.style` itself where nothing stacks |

**Borders and fills** are read into `CellStyle.borders` and `CellStyle.fill_spec` (§4.12), and
text styles into `Font` and `CellStyle` (§4.13). Rich-text runs inside one cell are read into
`Cell.runs` (§4.16).

### 3.2 What a sheet carries

| field | source |
|---|---|
| `name`, `state` (`visible`, `hidden`, `very_hidden`) | xlio: the workbook's `<sheet name state>` |
| `used_range` | the cell stream: bounding box of the cells that draw something (positions inferred when `r` is omitted, as the schema allows): a value or a formula (an empty string's too), or a style with a fill, a border side or a diagonal with a direction. Excel draws nothing for an empty cell whose style sets only wrap, an alignment, an indent, shrink, a rotation, a number format or a font (captured on both platforms, `empty_styles`), so such a cell counts only where a table covers it or a conditional format that can be true on a blank draws a fill or a side there (`_extent.NEVER_ON_BLANK` lists the rule types that cannot; a rule setting only the font draws nothing, captured). Widened to cover every merged range, since a merge occupies its cells even where the file has no `<c>` for them. Only cells with an element count: a rule's or a table's range alone, a row's or a column's style, a link or a note on a cell without one, page breaks and the print area do not. Inside the range an empty styled cell still fits its row (an empty 36 pt cell grows a row stored without a height, captured); `<dimension>` is never trusted |
| `ref` | the requested range, or `used_range` |
| `merges` | xlio: `<mergeCells>` |
| `columns`: per column `width`, `hidden`, `outline_level`, `collapsed` | xlio: `<cols>` (each `<col>` covers `min` to `max`) |
| `rows`: per row `height` in points, `hidden`, `outline_level`, `collapsed`, `autofit` | xlio: `ht` with `customHeight`, `hidden`, `outlineLevel`, `collapsed` of `<row>`; an `ht` without `customHeight` is no height and `autofit` (§4.7) |
| `outline` (`Outline`, or `None` when no row or column has a level) | xlio: `<outlinePr summaryBelow summaryRight>`, `showOutlineSymbols` of the first `<sheetView>` when it states one, else of `<outlinePr>`; the deepest row and column levels in the sheet; the levels of the rows and columns just outside `ref` (§4.11) |
| `default_column_width`, `default_row_height` | xlio: `<sheetFormatPr>` (`defaultColWidth`, `baseColWidth`, `defaultRowHeight`) |
| `show_gridlines` | xlio: `<sheetView showGridLines>` |
| `grid_color` | xlio: `<sheetView defaultGridColor colorId>`, through the workbook palette (§4.14) |
| `autofilters` (`AutoFilter`s, the sheet's then each table's, that touch `ref`) | xlio: the sheet's `<autoFilter>` and each table's, their `filterColumn` flags and criteria, and the `sortState` inside them, and a table's beside its `autoFilter` (§4.19) |
| `conditional_formats` (`ConditionalRule`s whose ranges touch `ref`, by priority) | xlio: `<conditionalFormatting>` and its Excel 2010 extension's half, each rule's `<dxf>` as a `DifferentialFormat` (§4.21) |
| `pictures` (`Picture`s in z-order) | xlio: the sheet's drawing, its `xdr:pic` objects; the images on demand (§4.22) |
| `comments` (`Comment`s, Excel's notes) and `threaded_comments` (`ThreadedComment`s) | xlio: the comments part with each note's VML box, the threaded comments part and the persons part (§4.23) |
| `tables` (`Table`s that touch `ref`) and `table_styles` (the `TableStyle`s they name) | xlio: each `<tablePart>`'s range, header and totals row counts and `tableStyleInfo`; the styles from the workbook's own, then Excel's 60 presets, each element's `<dxf>` as a `DifferentialFormat` of only what it sets (§4.20) |
| `theme_colors` | xlio: the theme's `clrScheme`, twelve `RRGGBB` by the index a color's `theme` names, empty without a readable theme (§3.3) |
| `palette` | xlio: `<indexedColors>` as the indexed colors take it (64 entries, the default's for an entry missing or not a color), `None` without it (§4.14) |
| `normal_font` | the font of xlio's `Normal` cell style, else the workbook's first font |
| `date1904` | xlio: `<workbookPr date1904>` |
| `platform`, `regional_settings` | the reader's `platform=` and `regional_settings=`, resolved to xlformat's `Platform` and `RegionalSettings` (`_platform.py`), every field of the settings filled in where they enter (so two that mean the same compare equal), Excel for Windows and its en-US settings unless given (`_platform.DEFAULT_PLATFORM`, the one default every entry point takes); the reader's built-in formats and the Normal font's digit, the layout's column widths, formats, text measurement and insets, rows, vertical placement and rules follow them |
| `notices` | what the file uses that sheetmosaic does not read yet, as `Notice`s (§3.7) |
| `cells` | a dense row-major grid over `ref` |

Column widths are kept as the file states them (file units, §6.4). Hidden rows and columns stay in
the model, marked hidden, with their cells, because spill and merges cross them (§4.5). Backends
leave them out by default and show them with an option.

### 3.3 Colors

xlio returns a font, fill or border color as a `Color` holding every attribute the file states
(`rgb`, `theme`, `indexed`, `auto`, `tint`). Where a file states more than one, the reader takes
the one Excel draws: theme before rgb, rgb before indexed, theme before indexed, and rgb over
`auto`, in a fill, a font and a border (`color_kinds`) as on a tab (`tab_strip`); `auto` against
theme or indexed is not captured and comes last (`_sheets.from_xlio`). A color element without
attributes is read as `00000000`: black in a font, a border and a fill's foreground, and a fill's
background in it is white (`auto_colors`).

- `rgb`: `ARGB`, alpha ignored.
- `indexed`: the workbook's custom palette if `styles.xml` has one, else the default 64-entry
  palette (`_colors.DEFAULT_PALETTE`), entry by entry (§4.14). Index 64 is the system foreground
  (black), 65 the system background (white) (§4.12, §4.14).
- `theme`: the `clrScheme` of the theme part, as xlio reads it, six hex digits or the
  theme is treated as unreadable, since its text would reach CSS as it stands, then `tint` applied
  as ECMA-376 §18.8.19 describes. **Captured** (suite `theme_colors`: theme indices 0 to 11 with
  tints from −0.5 to +0.8 as fills and font colors, 96 cells read back through AppleScript's
  `color of interior object` and `color of font object`): Excel's indices swap the first two
  pairs relative to the XML order (0 is `lt1`, 1 `dk1`, 2 `lt2`, 3 `dk2`), and the tint works on
  the lightness in Windows' integer HLS on a scale of 240 (`ColorRGBToHLS`), the result
  truncated, with grays rounded back. Floating-point HLS was off by one or two in a channel in 43
  of the 96 cells; the integer arithmetic reproduces all of them.
- `auto` or missing: `None`, the backend's default foreground (black on the HTML page).
- A font's theme color is also kept as `Font.theme_color`, tinted or not, so `Font.color` and
  `Font.theme_color` mirror Excel's `Font.Color` and `Font.ThemeColor`. Theme color 1 ("Text
  1", what Excel's own default font is stored as) is the theme's dark 1 as the theme defines it:
  black in Excel's themes (a `sysClr` such as `windowText` resolves to its `lastClr`), `1F3864`
  under the `tables` suite's second theme, where HTML draws it so (§4.20). **rich** keeps it as
  the terminal's default text, its approximation: a font of `theme_color` 1 whose color is the
  theme's dark 1 (`Sheet.theme_colors[1]`, so untinted) follows the terminal, and a dark
  terminal shows it light, because Excel's default text is ordinary text there, not a chosen
  black. HTML writes no color for black run text, the page's ink (`--sheetmosaic-ink`).

The number format's `[ColorN]` is drawn from the workbook's palette (`Sheet.palette`, §4.14), as
Excel draws it.

### 3.4 What each backend shows

| feature | HTML | rich | fixed-width text | Markdown | delimited |
|---|---|---|---|---|---|
| width mode | `excel` | `characters` | `characters` | `none` | `none` |
| column widths | `<col>` widths, `table-layout: fixed` | column widths | padded columns | ignored | ignored |
| `####` | yes | yes | yes | no (full text) | no (full text) |
| merges | `colspan`/`rowspan` | anchor text across the merged area, placed by its alignments, on the anchor's fill; no separators inside | as rich | anchor in its cell, covered cells empty | anchor value, covered cells empty |
| spill | runs positioned from the model's geometry over the neighbors' own fills (§7.3) | text drawn across the empty neighbors, each on its own fill | as rich, across the separators | no | no |
| alignment | each run anchored where the model puts it (§7.3) | horizontal and vertical, per cell | as rich | per column in the separator row, from the first body row | no |
| font, colors, fill | CSS | `Style` | no | `**`/`*` for bold and italic, off by default | no |
| hidden rows and columns | omitted (option to show) | omitted | omitted | omitted | omitted |
| row heights | `height` on `<tr>` | lines as wrapped text needs | as rich | no | no |
| headings (row numbers, column letters) | `column_headings`, `row_headings` | the same | the same | `header="letters"` | no |
| pattern and gradient fills (§4.12) | SVG tiles and CSS or SVG gradients, in a layer under the text | one color: the pattern's blend, the gradient's midpoint | no | no | no |
| borders (§4.12) | a layer of lines in CSS px, conflicts resolved in the layout | no | no | no | no |
| hyperlinks (§4.10) | `<a>` around the cell's runs; links to shown cells go to their id | terminal hyperlinks (OSC 8), external targets only | text only | `[text](url)`, external targets only | text only |
| outline symbols (§4.11) | gutter cells beside the headings, `buttons` | a gutter of characters, `buttons` | as rich | no | no |
| superscript, subscript, shrink to fit (§4.13) | drawn | full size, shrunk text clipped | as rich | plain | no |
| underline kinds, strikethrough (§4.13) | rules at Excel's offsets and thickness (1 px for a 1 pt rule) | the terminal's underlines | no | no | no |
| rich-text runs (§4.16) | a nested span per run | the cell's font | no | bold and italic per run, with `emphasis` | no |
| conditional formats (§4.21) | the rules' fonts, fills and borders, as the cell's own | as the cell's own | text, number format and alignment only | as the cell's own | text only |
| data bars and icon sets (§4.21) | background images at Excel's size and place | a bar as the background of its share of the characters; an icon as a character | no | no | no |
| pictures (§4.22) | `<img>` from a `data:` URI, crop, rotation and flips by CSS | no | no | no | no |
| notes and threaded comments (§4.23), under `notes=` | marks, boxes, the line to the cell, hover by CSS | listed after the table | as rich | a list after the table | no |

Spill in HTML is computed in the model, not left to the browser, and the browser's font must not
draw past it. Whatever the technique, the HTML backend shows the same spill as every other
backend.

### 3.5 Spill is recorded per column

Spilled text is drawn over each neighbor's own fill, and the spilling cell's fill stays in its
own column (`layout` rows 174 and 175, §4.1). So the model does not record a spill as one span. In
`characters` mode the layout places every text on a character canvas per row, then cuts the
canvas back into columns.

- Each `RenderedCell` gets the characters drawn in its column (`lines`), the cell they come from
  (`source`), that cell's `font` and `color`, and its own `fill`.
- Between two visible columns, a `Gap` records the characters of any text crossing it, or
  `None` where the backend draws its separator. Its fill is the fill both neighbors share, so a
  filled header row stays continuous.

Any backend can then draw column by column: the background from the column, the text style from
the source. The `rich` backend does this per character run. HTML cannot use a single `colspan`
for spilled text, because a `colspan` cell has one background; it draws `excel` mode's runs
instead (§7.3).

A `RenderedRow` holds its visible cells, the gaps between them and its `height` in lines (more
than 1 when wrapped text needs it). `RenderedSheet` holds the visible `columns` (with their width
in characters), the rows, and the sheet's notices followed by the layout's.

### 3.6 Geometry in `excel` mode

Everything is in points, in **sheet coordinates**: x to the right of the first visible column's
left gridline, y down from the first visible row's top gridline.

- **A gridline is the first point of its column or row.** Column `p` covers `[x, x + width)`;
  its gridline is `[x, x + 1)` and its interior `[x + 1, x + width)`. x positions are running
  sums of `width_pt` (captured: the `layout` gridlines are 53 pt apart for 53 pt columns, and the
  runs of rows 130 to 136 put the 22 pt column N right after the 53 pt column M).
- **Text edges:** left text starts at `x + left_inset` plus three Normal-font spaces per indent
  level; right text ends `right_inset` before the next gridline; centered text sits at
  `x + 1 + ceil((interior − width) / 2)`, the odd point going to its right. The insets are
  xlformat's `text_insets` of the cell's font: the gridline and `ceil(D / 4)` screen units on the
  left, `ceil(D / 4)` on the right, `D` the cell font's digit width at its screen size (Calibri
  11: 3 and 2 pt on the Mac, 3 and 2 px on Windows; Calibri 24 on the Mac: 4 and 3 pt). Wrapping
  and shrink to fit fit the cell less them; shrunk text is placed by its drawn size's (Calibri 11
  drawn at 3/7 starts 2 pt in). Captured: `text_steps`, `text_style`, `text_style_more` and
  `runs`, the ink starting a glyph's side bearing after the inset at Calibri 1 to 36 pt on the
  Mac, and `windows/text_steps`, `windows/line_budget`. Faces xlformat has no tables for take
  Calibri's at the same size; sizes past 72 pt the Normal font's (unverified).
- **A fill covers its cell and its far gridlines**, `[x, x + width + 1) × [y, y + height + 1)`
  (captured from the PDF's fill rectangles).
- **Rows** are laid out by §4.7; **columns** by `file_column_metrics` with the Normal font.

| field | in `excel` mode | elsewhere |
|---|---|---|
| `RenderedColumn.x_pt`, `width_pt` | x of the column's gridline, its width in points (0 for a hidden column shown with `show_hidden`) | `None` |
| `RenderedColumn.width` | `None` | characters |
| `RenderedRow.y_pt`, `height_pt` | y of the row's top gridline, its height in points | `None` |
| `RenderedRow.height` | lines of text the row needs | the same |
| `RenderedRow.runs` | every text drawn from the row's cells (a merge's from its first visible row) | `()` |
| `RenderedRow.crossed` | per boundary between two visible cells, whether text or a merge crosses it (no vertical gridline there) | `()` |
| `RenderedRow.gaps` | `()` | characters mode's gaps |
| `RenderedCell.lines`, `source`, `font`, `color` | empty or `None`: the runs carry what is drawn | as §3.1 |

A **`TextRun`** is one line of a cell's text: `text`, `x` (the first glyph's advance), `y` (the
**baseline**), `width` (`xlformat.text_width`), `clip` (left, top, right, bottom of what shows;
text outside is cut through a glyph), `align` (the point a different font keeps fixed: `left`,
`center` or `right`), `source`, `font` and `color` (the section color, else the font color).
An angled run has an `angle` (degrees counterclockwise) and is turned about `(x, y)`, the start
of its baseline, with its rules; its `clip` stays upright (§4.17).

- **Baselines** (the screen). A face's height `F` at its size `S` is xlformat's row model
  (`row_metrics`, each face it measures at every size from 1 to 72 pt); its bottom offset is
  `B = F - ceil(S) - 1`, plus `A`, the points an accounting underline adds (xlformat's, 3 at
  Calibri 11), and its line inset `I = B - 2`.
  - Top-aligned text has its first baseline `ceil(S) + 1` below the row's top, its own font's.
  - Bottom-aligned text in a row shares one last baseline, `B_row` above the row's bottom:
    the largest `B` over the Normal font and the fonts of the row's cells, in fitted and fixed
    rows alike. Counted: cells with values, empty styled cells, cells in hidden columns,
    superscript, subscript and accounting fonts (at the font's size), and other cells'
    rich-text runs, and a row's own style and the sheet's column styles, whose fonts the
    positions without a `<c>` take (a column style also fits a row to its font: 31 pt for
    Calibri 24; a row with a style of its own takes it, not the columns', unverified). Not
    counted: angled and stacked cells with values, at any angle, and the
    cells of a merge across rows, in each of its rows. Wrapped text in a face whose `I` is
    smaller than the row's largest sits that difference higher. A rich-text cell's last line
    sits on its own line's bottom, not on a larger run of another of its lines. Text merged
    across rows takes its first row's `B_row`.
  - Centered text has its first baseline `ceil(S) + 1 + trunc((H - k·F)/2)` below the top,
    `H` the row's height and `k` its lines, its own font's: the row's other fonts do not move it.
  - Wrapped lines are `F` apart, `F + A` with an accounting underline. Vertical justify and
    distributed lines go evenly from the top position to the bottom one, their own font's `B`
    above the bottom: the row's other fonts do not move them.
  - Shrunk text is placed by its drawn size's metrics.

  Captured: `text_style`, group `align` (Calibri 11 in 60 pt rows: 12 pt below the top, 3 above
  the bottom, lines 15 apart); `text_style_more` group `faces` (Calibri 11, 13 and 17, Arial,
  Times New Roman and Courier New 11, one and three lines in 60 and 90 pt rows; every bottom line
  of a row on its largest font's `B`, the wrapped lines of smaller insets higher), `rules` (plain
  text beside an accounting underline 6 pt above the bottom in rows fixed at 15, 20 and 30 pt;
  three wrapped accounting lines 18 pt apart), `shrunk` (rows 10 to 16: shrunk text beside a
  larger neighbor; top and centered text at 4/7 and 6/7 by the drawn size) and `runs` (C8, C10
  and C12), and `row_bottoms` (which cells count, text merged across rows and the vertical
  spreads beside a Calibri 24 cell in 32 and 70 pt rows; 21 cases, written as candidates before
  the run), and its group `labels` with `windows/row_labels`: a merge across columns counts, an
  empty cell styled turned 45 or 90 degrees does not (an empty stacked cell counts, unverified),
  on both platforms. Known deviations: a Calibri 24 subscript puts the
  row's bottom line 8 pt above the bottom, where sheetmosaic counts its 6; text shrunk to 2/7
  sits top and centered as about 6 pt would; small runs in a cell of a larger font sit higher
  in Excel (`runs` C14).

  Print differs: a top-aligned baseline 11 pt below the top, lines 16 pt apart (`layout` rows 1
  and 152 to 154); `_rows.print_baseline_offsets` keeps those for a print output, and angled
  text keeps them, since its insets were fitted with them (§4.17). When the lines do not fit the
  row, bottom and center text places the first `k = min(n, ceil(H/F))` lines as a block of
  their own, and the rest follow, clipped; top text starts at the top. A Calibri 11 row of 15 pt
  shows its first line either way (captured, rows 161 to 168); three lines in a 20 pt row show
  the end of the first and the top of the second, bottom aligned, and the first and the top of
  the second, centered (`text_style_more`, groups `shrunk` and `overflow`: two and three lines
  in rows of 15 to 32 pt, every visible line within half a point). A line taller than its row is
  placed so: Calibri 14 and 20 in a 15 pt row sit 4 and 5 pt above the bottom, bottom aligned;
  vertical justify and distributed lines that do not fit start at the top (`overflow`).
- **Glyphs** sit at `x` plus the running sum of `xlformat.glyph_widths`, in whole points, as Excel
  draws them: outside the competing spills, all 3,480 glyphs of 185 `layout` runs are within
  0.02 pt of the PDF's. (The other 35 runs have nothing to compare: lines a fixed row height hides,
  and clipped text the PDF interleaves with a neighbor's.) Layout decisions (fit, spill, placement)
  use `text_width` and match the capture.
- **Spill** (§4.1) is a run whose clip reaches past its own column; the origin cell's `spill`
  counts the columns. **Competing spills** are both recorded, with overlapping clips (decided),
  as Excel draws both; `characters` mode keeps first-wins.
- **Merges:** the anchor is formatted at the merged width, one column of the sum of the visible
  columns' points (`xlformat.column_metrics_from_points`), and its runs clip to the merged
  interior.
- **Wrapped, `justify` and `distributed` text** is broken at spaces by `text_width`, one run per
  line: a word joins a line if the line up to the word fits (§4.7). `justify` spreads every line
  but the last, `distributed` every line, each sharing the room among the gaps between its words
  (§4.13). `fill` repeats whole copies of the text that fit
  between the insets (row 159).
- **Text styles** (§4.13): a run's `scale` is its drawn size over `font.size` (superscript,
  subscript, shrink to fit), its `rules` its underlines and strikethrough, its `direction` `rtl`
  for a right-to-left paragraph. Vertically justified and distributed lines are spread.
- **Rich text** (§4.16): a cell with runs is measured run by run, and its `TextRun`s carry
  `spans`, each piece of the line in its own font with its width, size and shift.
- `scale` and `max_width` raise `ValueError` in `excel` mode.

`tests/test_captures.py` lays the `layout` workbook out in `excel` mode too: every row's crossed
and fill-covered boundaries against the missing gridlines, every captured run's start (exact) and
end (within a point), color and baseline.

### 3.7 Notices: what is not shown

Nothing a workbook uses is dropped silently. What a rendering leaves out or approximates is a
`Notice` (`_notices.py`): a dotted code registered in `FEATURES`, an outcome (`omitted`,
`approximated` or `substituted`, which is for information and counts toward neither
`NotShownWarning` nor `--strict`), a reason (`not_implemented`, `not_representable`, `needs_dependency`, `option`,
`unsafe`, `file`), the sheet (or `None` for the workbook), the cells as at most 1,000 coalesced
ranges with an exact count, the output that decided it (or `None` for the model), and a context
mapping holding the message's values. Notices are aggregated: one per code, sheet, output, outcome,
reason and context, never one per cell.

Three producers, one for each stage:
1. **The reader** (`Sheet.notices`, `_detect.py`) reports what the file uses that the model does
   not carry. Styles are checked once per style, by each aspect in `_style/` (section colors
   against the workbook palette, rotation); the cell stream marks rich-text and phonetic
   cells, uncached formulas, row and column styles, and links no
   output can follow (§4.10); the sheet's other children, its drawing and VML parts, and the
   workbook's sheet kinds and print names give the rest. Pictures and notes are not the
   reader's: the outputs report them (3).
   Notices on cells a layout hides are dropped there (`_notices.visible`).
2. **The layout** (`RenderedSheet.notices`) adds what every output approximates: fonts measured
   as Calibri, wholly (no glyph tables) or by the functions that have no metrics for them (§6.2),
   refused formats, unshowable values,
   hidden rows and columns kept by `show_hidden`, outline groups whose summary the range cuts
   off (§4.11), conditional format rules not computed and the properties they hold back (§4.21),
   pictures a given range cuts or leaves out (§4.22), and note boxes it cuts (§4.23).
3. **Each output**: the layout's census (`RenderedSheet.features`, `_census.py`) records the
   features the model carries that the laid-out cells use; each backend declares a `Support` per
   census code (`backends/_support.py`, the six tables side by side), and its notices are the
   census filtered through that table. A code a backend does not declare is reported as omitted,
   so a third-party backend without a table reports everything. The census counts the displayed
   style (§4.20), and leaves out what an output without colors draws anyway: a black font color
   and a white solid fill are not counted, whatever sets them. Data bars, icons, pictures (§4.22)
   and notes and threaded comments (§4.23) are census features too, the notes counted as
   `comment.off` under the default `notes="off"`.

**A file is reported for what it uses, not what it contains.** A detector fires only when the
element states something Excel draws differently from its default:
- a style counts only through a cell that uses it, and only for what differs from the default
  (a border with a side style; a diagonal only with its flags; a row or column style only with a
  fill or a border);
- children that draw nothing on the sheet are never reported: `dimension`, `sheetCalcPr`,
  `sheetProtection`, `protectedRanges`, `scenarios`, `dataConsolidate`,
  `customSheetViews`, `phoneticPr`, `dataValidations`, `printOptions`, `pageMargins`, `pageSetup`,
  `headerFooter`, `customProperties`, `cellWatches`, `ignoredErrors`, `smartTags`,
  `webPublishItems`, `legacyDrawingHF`, `drawingHF`;
- window state that only chooses which part of the sheet is seen (zoom, `topLeftCell`, the
  selection, the active tab) is not reported: a page shows the whole range;
- `autoFilter` counts with a `ref`, `conditionalFormatting` with a `cfRule`, `tableParts` with a
  `tablePart`, page breaks only manual ones, outline symbols only while the file shows them, a pane
  only when split (a frozen pane is drawn, §4.18), a tab color other than automatic; drawings,
  embedded objects and controls are not reported under `workbookPr showObjects="none"` on the
  Mac, where Excel shows none of them, and are on Windows, where Excel shows every object under
  every `showObjects` (captured, `drawing_layers` and `windows/drawing_layers`);
- a linked picture (`r:link` without `r:embed`) is reported as `unsafe`: Excel fetches the linked
  file on open, and sheetmosaic never fetches;
- conditional formatting's sheet extension URI is compared as Excel compares it, exactly
  (captured): Excel reads the extension only under `{78C0D931-6437-407d-A8EE-F0AAD7539E65}` and
  ignores the upper-case form printed in [MS-XLSX], so that form is not reported. The other known
  URIs (sparklines, slicers, timelines; and validation, protected ranges, ignored errors and web
  extensions, which are not reported) are matched ignoring case (unverified), so that none is
  missed. The suite `extensions` does not settle them: Excel 16.115 read none of its extensions
  even under their exact URIs (the sparkline drew nothing, the extension's exemption of ignored
  errors left the cells marked) and saved each block back byte for byte, read or not;
- anything else among a sheet's children, or an unknown extension URI, is reported as
  `sheet.unknown_element` or `sheet.unknown_extension`;
- dialog sheets and macro sheets are told apart by their relationship type from the workbook
  and reported.
- a chartsheet or dialog sheet is reported once for the workbook (`Book.notices`), and the
  workbook page reports the hidden sheets it leaves out (`sheet.hidden`, §4.15).

`tests/test_notices.py` holds a workbook using every registered feature and checks that each
output shows or reports each one, that every built-in output declares every census code, and that
plain workbooks from openpyxl, XlsxWriter and Excel give no notice.

**Delivery.** `sheetmosaic.notices(source, to=...)` gives the three producers' notices without
rendering. `render` issues one `NotShownWarning` per call when there is something to report,
unless `on_notice` takes each notice or is `"ignore"`. The precedents: Python's `warnings`
categories and filters, docutils' report and halt levels, pandoc's "Not rendering" messages and
`--fail-if-warnings`, Sphinx's typed warnings and `suppress_warnings`, pydantic's error codes and
locations, and pandas' `on_bad_lines` callable. `sheetmosaic view` writes one line per notice to
standard error after the output, the code first; `--notices`, `--suppress` and `--strict` (exit
status 3) control it. `HTMLBackend(notices=True)` lists them in a collapsed
`<details class="sm-notices">` after the sheet; `serve` turns it on.

## 4. Excel layout rules the model reproduces

The evidence comes from Excel for Mac and, through capture jobs, Excel for Windows; §4.9 lists
every capture with the build it comes from, and `CAPTURING.md` describes the methods and lists
every suite. The sources:

- **Route A** (`capture/html_probe.py`, 2026-10-27): Excel's "save as web page" export plus
  `string value` of the cells. The export records the cell structure: merges and right spill as
  `colspan`, hidden rows and columns, each cell's displayed text. It does not record left spill or
  what is painted, and its clip points are simplified.
- **Checked by eye** (the route A workbook open in Excel, 2026-10-28).
- **Route B** (`capture/layout.py`, suite `layout`, 200 rows; later runs reproduced the earlier
  rows exactly): Excel's PDF export,
  read with pdfminer.six. Excel prints each gridline as a 1 pt rectangle and leaves a vertical
  one out wherever text crosses it, so the missing gridlines of a row show exactly which
  boundaries its text spans; the text runs give where the glyphs sit and their color. Clipping
  is done with clip paths that the text runs do not show, so clipped text was checked on the
  rendered page.
- **Route C** (`capture/screen/`, the screen suites of `CAPTURING.md`): a screenshot of Excel's
  window, measured against cells whose positions Excel reports, at zoom 100 (and 200 where a
  suite says so). It is the screen itself, so it settles what print cannot: line dashes, pattern
  tiles, ink positions, slanted borders.
- **Reads from Excel** (AppleScript on the Mac): what Excel reports of a cell, row or column, such
  as its displayed text, a row's height or a color, and the rows of a copy Excel saves.
- **Capture jobs** (`capture/job.py`): the same reads and window pictures from Excel for Windows.

Route A's export and the checks by eye are not kept in this repository, so a rule resting on them
alone is marked unverified; the rules below cite the committed suite that covers them.

`tests/test_captures.py` lays the `layout` workbook out in `characters` mode, compares the
reach of every spill of digits with the capture, checks the other captured facts, and reports
the known deviations by count on every run. It compares `excel` mode with every row (§3.6).

**The PDF is a stepping stone:** it is Excel's print layout, and the screen is the truth
(`CAPTURING.md`, "Route C: the screen").

### 4.1 Text spills into empty neighbors

**Captured** (`layout`, rows 1 to 119; a default column is 53 pt, a digit 6 pt):
- Left-aligned text starts 3 pt after the column's left gridline and spills into the next column
  only when its end passes that column's gridline: 8 digits stay in A, 9 reach B, and 17 digits,
  ending exactly at C's gridline, still stop there. **A spill extends one whole column at a time,
  only as far as the text needs.**
- Right-aligned text ends 2 pt before the right gridline and spills left by the same rule, with a
  one-point asymmetry: text that would start exactly at the far edge of a gridline already counts
  as spilling (26 digits right-aligned reach three columns where 26 left-aligned reach two).
- Centered text is centered on the cell's interior; an odd remainder puts the extra point on the
  right (`LONG`, 215 pt, starts 107 pt left of the center and ends 108 pt right of it). **When it
  spills, it takes a column on both sides at once**: 9 to 26 digits span one column each way, 27
  or more two each way, even where the characters on one side would fit.
- Text of other glyphs follows the same rules by glyph width (rows 114 to 119).
- **A hidden column is crossed whatever it holds** (rows 127 to 129: a value in the hidden column
  changes nothing).
- **Two spills competing for one empty cell both take it**, and Excel draws the two texts over
  each other (rows 123 to 126, rendered page). Each still stops at a cell holding a value.
- **Clipping** (rows 120 to 122, rendered page): text blocked by a value is cut at the cell's
  edge, through a glyph. Left text keeps its start, right text its end, centered text its middle.
  There is no ellipsis.

Also:
- A number in the neighbor stops the spill (`layout` rows 120 to 122); a formula returning `""`,
  a single space or a formula returning `0` stops it too, and so does a zero the sheet hides
  (`showZeros="0"`) (`spill_neighbors`). A neighbor holding only a
  fill does not: the text is drawn over the neighbor's own fill, and the spilling cell's fill
  stays in its own column (rows 174 and 175).
- Wrapped text does not spill (rows 156 to 175); the height Excel fits such a row to is §4.7's.
  A cell in a hidden row still spills (decided: Excel draws no hidden row, so this shapes only
  what `show_hidden` shows).

**How the `characters` layout follows this:** a spill takes whole columns as far as the text needs,
centered text takes a column on each side at once, and hidden columns are crossed. Excel's points
and characters differ in three of the 105 captured digit rows, listed in `tests/test_captures.py`:
a 53 pt column holds 8.83 digits, not 8, and the one-point asymmetry has no counterpart in
characters. Where two spills compete, characters cannot be drawn over each other, so the first
spill placed, left to right, takes the cell (an alternative is in §9). Text is clipped at a
character.

**Captured as well** (`layout` rows 156 to 175, rendered page):
- **A centered text blocked on one side** is clipped at that side; the other side takes only what
  its own text needs (12 centered digits blocked on the left take one column to the right).
- **`fill`, `justify`, `distributed` and wrapped cells do not spill.** `fill` repeats whole copies
  of the text (`ab` four times in a default column) and clips a text longer than the column.
  `justify`, `distributed` and wrapped text wrap at spaces; `distributed` also spreads the words
  across the width, which the `characters` layout does not (it places them as `left`).
- **A line break in a cell without wrapping is not drawn**: the lines are joined without a space
  (`first linesecond line`), and the joined text spills like any other.
- **Spilled text is drawn over a filled neighbor's fill, and a filled cell's fill stays in its
  own column** (rows 174 and 175).
- A filled cell hides the gridlines on its edges, so a missing gridline next to a fill is not
  evidence of spill.

**Captured** (`layout` rows 180 to 200): **OOXML's `_xHHHH_` escapes are text** (§5.6), and:
- **A lone carriage return is not a line break.** It draws nothing, in wrapped text too, where
  `first_x000D_second` wraps as the one word `firstsecond`, broken by width (row 182). A line feed
  breaks a wrapped line, with or without a carriage return before it (rows 186, 188).
- **No control character is drawn**: ESC, tab and BEL between two letters leave `ab` (rows 198
  to 200). The layout removes them, and the C1 controls, from what a cell shows; `Cell.value` keeps
  them. They must not reach a terminal, where they would be commands.
- **Known deviation:** a line feed counts in the width that decides spill. Rows 180 and 184 draw
  the same text, and only the one holding a line feed spills. On the Mac it counts as a space, 2 pt
  in Calibri 11, as autofit and the `*` fills count it (xlformat's captures): the 50 pt text with
  one is 52 pt and spills, and the 48 pt digits of rows 195 and 197 with one are 50 pt and do not.
  On Windows those count a box of the face's own, 6 pt in Calibri 11; what spill counts there has
  no capture in this repository yet. The layout drops the line feed without measuring it, so a
  text that ends within that width of a gridline crosses one gridline fewer than in Excel.

**Captured** (`layout` rows 176 to 179): **merged text does not spill**, left, right or centered;
it is cut at the merge's edge. **A center-across run spills like centered text**, from the run's
area to both sides, a blocked side cut.

**Past the edge of the range**, spilled text runs on into empty columns that the layout adds at
the file's widths (the default width where the file gives none; a column the file hides is not
added) and marks `added` (`range_edge="extend"`, the default; the alternatives are in
§9). Columns are added only past the used range, where the sheet is known to be empty; where an
explicit `ref` cuts through the data, the spill is clipped at the edge, because the cells beyond
it were not read. A picture reaching past the range extends it the same way, by columns and
rows (`RenderedRow.added`, at the file's heights; §4.22).

Layout computes spill in the mode's units: points with xlformat's glyph measure in `excel` mode
(§3.6), characters in `characters` mode.

### 4.2 `####` for values that do not fit

**Captured** (`layout` rows 130 to 136, suite `error_width`):
- **Every error value overflows to `#` like a number** at every width from 1 to 8 (suite
  `error_width`, 56 cells, no deviation in `excel` mode). At width 3, `#DIV/0!`,
  `#N/A`, `TRUE` and `1234567` all show `##`, as xlformat formats an
  `ExcelError`.
- **A `#` run has the section's color** (`[Red]` gives red `###`, `[Blue]General` blue); an
  error's run has the font's color. xlformat returns the section color with an overflowed text,
  so the layout already draws it so.
- **A `#` run is centered in its cell**, whatever the value's alignment: `###` in the 22 pt
  column N starts at its interior plus 3 pt for numbers and the error alike (rows 130 to 136).
- **12345 under `@` overflows to `###`** in a 22 pt column, as xlformat renders it. 1234567890
  under `@` in a default column shows `1.23E+09`, left-aligned: General's reduction applies.
- A General number reduces before it overflows (`1.23E+12` at the default width), and
  `#,##0.00` of 123456789 shows nine `#`.

**How the `characters` layout follows this:** what overflows is decided as in `excel` mode, and the
run of `#` fills the column's characters (§2.2).

Unverified: cells whose font differs from the Normal font (bold, other size). xlformat
measures them in their own font against the Normal font's column (§6.4); the layout capture has
none.

### 4.3 Default alignment by value type

**Captured** (`layout` rows 137 and 138): numbers right, text left, `TRUE` center,
`#DIV/0!` center, as xlformat aligns them.

**12345 stored as a number with the `@` format is left-aligned** (`layout` row 137
puts it 3 pt from the left gridline). xlformat's `FormattedCell.align` is `left` for a number
under any format with only a text section, such as `@` or `@" units"`, and the layout takes it
as it is (§6.4).

Explicit alignments override the default. `center_across` centers the text across the following
empty cells that share that alignment (`layout` row 179; row 155 for a centered merge).

### 4.4 Merged cells

**Captured:**
- **Width-dependent formatting uses the merged width.** 123456789 under `#,##0.00` shows
  `#########` in one default column but `123,456,789.00` merged over A:C (suite `merge_width`).
- A merge across a hidden column (D13:F13 with E hidden) spans the visible columns (suite
  `merge_width`).
- **The anchor's text sits by its vertical alignment**: top, center and bottom as set, and **at the
  bottom by default** (`layout` rows 152 to 154). Horizontally it is placed across the whole merge
  (row 155).
- A value the file gives a covered cell is read but not drawn: the layout draws the anchor only.

The merged width for xlformat is the sum of the merge's visible columns; with a `scale`, their
characters and the gaps between them (§2.2). **Captured** (suite `merge_width`, 150 cells: five
numbers alone and merged over two to four columns, or over three with the middle one hidden, at six
column widths, read with `string value`): `excel` mode shows what Excel shows in every cell.

**Captured** (`layout` rows 172 and 173): **the whole merged area shows the anchor's fill, and a
covered cell's own fill is ignored**, also when the anchor has none. The reader keeps a covered
cell's style, and the layout ignores it.

**Decided:** a merge whose anchor lies outside the range read shows no text (there is nothing to
capture: the anchor is in the sheet, only not read). Wrapped text in a vertical merge flows over
the merged rows, and no fitted row grows for it, nor for the merge's font (captured, suite
`merge_rows`, §4.7).

### 4.5 Hidden columns and rows

**Captured:** hidden columns take no width; spill and merges cross them, and a value in a hidden
column does not stop a spill (`layout` rows 127 to 129). Hidden rows are not shown.

**Captured** (`layout` rows 169 to 171; the width written into the XML, since openpyxl drops a
0): **a column of width 0 without the hidden flag behaves as hidden**. Its own text is not shown,
and spill crosses it whatever it holds.

### 4.6 Indent

**Captured** (`layout` rows 139 to 151; `text_steps`, groups `indent_*`): **one indent level is three
spaces of the Normal font**, for left and right alignment alike, whatever the cell's own font:
6 pt under Calibri 9 and 11 and Aptos Narrow 11 and 12, 9 pt under Calibri 12, 12 pt under Calibri 16,
15 pt under Calibri 24, and 6 pt for Calibri 16 and Aptos Narrow 12 cells under a Calibri 11 Normal
font (indents 0 to 5, every step exact). At Calibri 11 that is one digit's width. Indented text
spills as usual. The `characters` layout uses one character per level. On Excel for Windows the
rule is the same in device pixels, three spaces of the Normal font at 96 dpi (`windows/text_steps`:
all 108 steps within a pixel of sheetmosaic's with `platform="windows"`; 9 px a level at
Calibri 11).

### 4.7 Wrapped text and row heights

**Captured** (`layout` rows 161 to 168): wrapped, `justify` and `distributed` text is broken at
spaces, and an explicit line break starts a new line. **A row with a custom height
(`customHeight`) shows only the lines that fit**; the capture's rows are 15 pt, so only the first
line shows.

**Known deviation:** the `characters` layout ignores row heights and grows every row to the most
lines any cell needs, as Excel's row autofit would. `excel` mode follows the custom height; in
characters it would mean turning points into lines, a choice listed in §9.

**Captured** (suite `row_height`, `CAPTURING.md`): **a row without `ht` takes the Normal font's
height, and `defaultRowHeight` counts only with `customHeight="1"`.** `excel` mode lays a row out
at, in order:

1. its `ht` when the file stores one with `customHeight`, as Excel reports it (suites `row_height`
   and `windows/stored_rows`, read from Excel; on Windows in whole pixels, below). An `ht` without
   `customHeight` is no height: the row is fitted to its cells (below). Only the PDF export prints
   rows of 15 pt 14 pt apart (`CAPTURING.md`);
2. `0` when `<sheetFormatPr zeroHeight="1">` and the row has no `<row>` element;
3. `defaultRowHeight` when `<sheetFormatPr customHeight="1">`, `zeroHeight` is not set and the
   default is not 0, except for a row whose `ht` has no `customHeight`, which is fitted (below);
4. 16 pt when the file has no `<sheetFormatPr>` and the row has no `<row>` element (the height
   of Excel's application standard font, which is Aptos Narrow 12 under Microsoft 365 and was
   Calibri 12 under Office 2021: both give 16 pt in the table below, so the captures cannot tell
   which font the rule follows; a workbook opened where the standard font differs is a stated
   limitation, since that font is an Excel preference outside the file);
5. otherwise the Normal font's height from xlformat's row model at the font's face and size
   (`row_metrics` on the Mac, `vertical_metrics` in whole pixels on Windows), for each face
   xlformat has rows for on the platform; a face without them takes Calibri's height at its
   size. This repository's captures cover six faces, Calibri, Aptos Narrow, Arial, Times New
   Roman, Courier New and Georgia, at every size from 1 to 72 pt, half sizes taking the next
   whole one (Calibri 12, 14, 15, 16, 19, 21, 24, 26, 31 pt at 9, 10, 11, 12, 14, 16, 18, 20,
   24; Times New Roman and Georgia 14 and 18 at 11 and 14). Suites `row_height` (9 to 16),
   `row_height_more` (the six faces at 11 and 14, Calibri and Aptos Narrow at 13, 15, 17 and 22:
   all 72 rows) and `row_height_fitted` (as a cell font: 241 of 241 rows, every face to 40 pt,
   Calibri every half size to 40 and every size to 72) agree. Past 72 pt, on the Mac 72's height
   scaled with the size, on Windows the Mac's height in whole pixels (both unverified), at most
   Excel's tallest row, 409.5 pt (`package_more`: a 409 pt Normal font). Plus 1 pt each for
   `thickTop` and `thickBottom` when the row has no `<row>` element.

**Stored heights on Windows** are laid out in whole pixels, `floor(4s/3 + c)` for a height of
`s` points, `c` between 1/15 and 1/5 of a pixel (captured, `windows/stored_rows`, a row's `ht`
with `customHeight` and the sheet's `defaultRowHeight` with `customHeight`, 15 to 16 pt by tenths
and up to 409: every row and every row's top; sheetmosaic takes `c` = 1/8, the exact threshold
unverified). A row's `ht` without `customHeight` Excel ignores, on both platforms, and fits the row
(captured, `refit_rows` and `windows/refit_rows`: rows storing heights below, at and above the
fit of a Calibri 11, 20 or 28 cell or of no cell, and a sheet as Excel for Mac saves it, opened
on Windows: every row at the height it fits, 17 of 17 on each platform). A height of 0 without
`customHeight` (`ht="0"`, or `ht=""`, which reads as 0) does not hide the row: it is fitted too,
where with `customHeight` the row is hidden. Under a custom default height
(`<sheetFormatPr defaultRowHeight="20" customHeight="1">`) such a row is fitted as well, where a
row with no `ht` takes the default, and under `zeroHeight` it is fitted as a row with no `ht` is
(the same suites, groups `zero`, `customsheet` and `zerosheet`: 11 of 11 such rows on each platform,
beside rows with `customHeight`, without `ht` and unlisted). Rows with `spans` and
`x14ac:dyDescent`, in a workbook whose `AppVersion` is 15.0300, are refitted alike on both
platforms, whatever they store
(groups `excelform`, `excel10`, `excel11` and `excel8`, under Arial 10, 11 and 8 Normal fonts, 25
rows of one to three cells with values or empty and styled): an Arial 10 row stored at 13.5 is 13
on the Mac and 12.75 on Windows, an Arial 11 bold one stored at 15.75 is 15 on Windows.
sheetmosaic's fit is Excel's in each, the rows in Tahoma and Book Antiqua included.

**An autofit row whose fit needs a face xlformat does not measure keeps its stored height.** Where
sheetmosaic cannot compute the fit Excel shows, it lays out the height the file stores, which in a
file Excel saved is Excel's own fit when the file was saved (captured, `saved_rows` and
`windows/saved_rows`: Excel for Mac and for Windows write the height they fit each row to as its
`ht` without `customHeight`, none for a row at the default height, and keep a custom row's), and reports the face (`font.no_metrics`): a choice where
the fit is unknown, not a rule of Excel's. The fit needs a face when it reads the row metrics of
any font in that face: the Normal font, the font and rich-text runs of each cell the fit counts
(values and empty styled cells; not a hidden column's, text turned 90 degrees, which fits by its
width, or a merge across rows), and the row's or the columns' style for the positions without a
`<c>`. Under a Calibri 11 Normal font Excel fits a Tahoma 12 bold row stored at 15 to 16 on the
Mac and 15.75 on Windows (`saved_rows`), as sheetmosaic does. A face name matches without
regard to case: Excel fits `arial` as Arial on both platforms (`saved_rows`), and xlformat folds
the case.
sheetmosaic reads such a row as `Row.autofit` with no height and fits it in every sheet format,
as Excel does (every row of `refit_rows` on both platforms, and the rows without `customHeight`
in `windows/stored_rows`).

A row's positions without a `<c>` take the row's own style when it has `customFormat`, before
their columns' style, and style 0 when it has no `s` (captured, `refit_rows` group `excel8`, both
platforms: Arial 8 rows under an Arial 10 column style fit 11 on the Mac and 11.25 on Windows with
`customFormat` and no `s`, and 13 and 12.75 without `customFormat`).

**Rows are fitted to their cells** when Excel opens a file (captured, suite `row_height`): a row
with a `<row>` element and no `ht`, in a sheet without `customHeight`, or with an `ht` without
`customHeight` (`Row.autofit`) in any sheet, takes the largest of those
heights and of each cell font's height and of its wrapped text; in a horizontal merge the font
counts and the wrapped lines do not (a merge over A1:C1), and a merge across rows counts in no
row, neither its font nor its wrapped lines (`merge_rows`, and on Windows `windows/merge_rows`,
22 of 22 rows as sheetmosaic's in pixels: wrapped text, and Calibri 14 and 20, over two and three
rows leave every row at 15 pt; superscript and subscript in such a merge are
left out likewise, unverified). It is at least the largest ascent `ceil(S) + 1` plus the largest
bottom offset `B + A` of its fonts (xlformat's row model), so faces that split their heights
differently make a taller row (Arial 11 beside Calibri 10: 15 pt), and an accounting underline adds
its `A` (`row_height_fitted`, group `styled`: Calibri 6 to 40 pt under Calibri 11). Wrapped text
follows xlformat's row model (`row_metrics`, from the heights Excel gives one to six wrapped lines
in each face under each Normal font, measured by xlformat's `capture/row_heights.py`): k lines in a
face of height F take k(F + 1 + A) points, so even one wrapped line is a point taller than the row,
plus max(0, P - p), p the face's line inset and P the largest of the Normal font's and the row's
other cell fonts' (Calibri 11 has 1, Calibri 20 has 3); Calibri 11 gives 16 pt a line (suite
`row_height`: 48 and 96 pt for three and six lines), 19 with an accounting underline
(`text_style_more`, group `rules`: three lines take 57 pt; distributed text fits as wrapped, 19 pt
for one line). Several wrapped cells in one row take the tallest (not captured); rich-text runs and
faces xlformat has not measured keep the line height plus 1 a line, without the inset. `thickTop`
or `thickBottom` together with `customHeight` was not captured. Times New Roman, Georgia and Arial
follow xlformat's model: three lines of Times New Roman 11 are 45 pt under its own Normal font and
46 under Calibri 11, as captured (`row_height_more`).

Excel ignores a stored `defaultRowHeight` without `customHeight` (15, 20 and 30 captured): with
openpyxl's 15, a Calibri 14 workbook shows 19 pt rows and a Calibri 9 one 12 pt rows, so that
default would be right only for Calibri or Aptos Narrow 11. The reader therefore records
which rows have a `<row>` element, whether the sheet has `<sheetFormatPr>`, and its
`customHeight`, `zeroHeight`, `thickTop` and `thickBottom` attributes.

In `characters` mode the break uses Python's `textwrap` (long words broken), by characters; `excel`
mode breaks by `text_width` (§3.6). A line may take the column less the insets (48 pt in a default
column, 115 in one of 20 characters; `text_style` group `wrap`: "aaaa aaaaii", 48 pt, fits), and
**the space at a break takes no room**: a word joins a line if the line up to the word fits, and
spaces at a text's end start no line (captured, `line_spaces` and `windows/line_spaces`: 80 of 80
cells on each platform, wrapped, shrunk to fit, indented, justified and distributed, in rows high
enough for every line). Excel wraps narrower at zoom 200 (47 pt breaks there); the layout is zoom
100. An indent narrows the lines of wrapped left or right text by its width, at the one end
(`text_style_more`: "aaaa iii", 31 pt, wraps at indent 3, 18 pt, and not at 2).

**Once Excel has drawn right-to-left text it counts that space**, until it is closed, in every
workbook: a word joins a line only if the line fits with the space after the word, and justified and
distributed lines leave that space as a last gap (captured, `line_spaces_after_hebrew` and
`windows/line_spaces_after_hebrew`: the texts of `line_spaces` opened after a workbook with one
Hebrew word, 10 of 80 cells on more lines on the Mac and 15 on Windows; after a workbook with a
Latin word, `line_spaces_after_plain`, every cell as in `line_spaces`). On Windows a Latin word in a
cell read right to left (`CellStyle.reading_order` 2) is enough; on the Mac it changes nothing
(`line_spaces_after_order` and `windows/line_spaces_after_order`). `text_style` and
`windows/text_style` open such a group first (`align`), so their groups `shrink` and `lone` break
and fit with the space counted, where the same texts in a session of their own do not
(`text_style_lone`; `windows/wrap_spaces`, column `w_again`).

**Known deviation: a sheet that itself holds right-to-left text.** Opened first in a fresh Excel,
its wrapped texts are drawn with the space counted, by the same rule (captured,
`line_spaces_holds_hebrew` and `windows/line_spaces_holds_hebrew`, a Hebrew word in a cell below the
texts: 10 and 15 of 80 cells; `windows/line_spaces_holds_order`, a cell read right to left, 15, and
none in `line_spaces_holds_order` on the Mac). On a second sheet that is not shown the word changes
nothing (`line_spaces_holds_hebrew_elsewhere`, both platforms). sheetmosaic draws every sheet as a
session without right-to-left text does. Only Hebrew is captured. Unverified (no capture in this
repository yet): Arabic and other right-to-left scripts, whether such a sheet's own fitted rows
count the space, and what a word scrolled out of view, or in a shape or a chart, does.

Superscript, subscript and accounting underlines grow a fitted row, and shrunk text fits it at its
unshrunk size (§4.13).

**On Windows** (`platform="windows"`) the same rules run in whole pixels on xlformat's Windows
tables (`vertical_metrics`, `row_metrics`): a face's height `H` and descent `D` at its ppem, the
top-aligned baseline `H - D + 1` px below the row's top, the bottom-aligned one `D - 1` px above
its bottom, centered text `floor((R - H) / 2)` px below the top-aligned place in a row of `R` px,
and wrapped lines `H` apart with nothing added (three lines of Calibri 11 take 60 px). Captured:
`windows/text_style`, every row (§4.9), and its first lines' ink tops; and
`windows/row_height_fitted`, every row of Calibri at 6 to 72 points and the half sizes to 40, and
of Arial, Times New Roman, Courier New and Aptos Narrow at 6 to 40, plain or with an accounting
underline. xlformat's Windows rows cover every size from 1 to 72 points by ppem in those five
faces and in every other face it measures, MS Sans Serif and Courier included (of the others,
this repository's captures hold the Tahoma and Book Antiqua rows of `windows/refit_rows` and
`windows/saved_rows`, each as sheetmosaic fits it); a size above 72 points takes the Mac's height and bottom offset rounded to whole pixels,
and a face xlformat has none for Calibri's (unverified, no capture in this repository yet). An accounting
underline adds three of its thicknesses (23 px rows at
Calibri 11, captured). Superscript and subscript take the Mac's rules in pixels by ppem
(§4.13).

### 4.8 How Excel saves formula results

**Captured** (`capture/excel_saved.py`; the saved file is `tests/files/excel_formulas.xlsx`):
Excel writes a formula returning `""` as `<c t="str"><f>""</f><v/></c>`, `t="str"` with an empty
value element. xlio reads that form as the empty string, which stops a spill. A formula without
a cached value (as openpyxl writes it) has no `t`. The same file confirms Excel stores
`=DATE(1900,2,29)` as serial 60, which the reader keeps (§5.3).

### 4.9 Captures

Captured so far, in `tests/captures/`: by print (route B) `layout` (§3.6, §4.1 to §4.7); read from
Excel `theme_colors` and `theme_colors_more` (§3.3), `merge_width` and `error_width` (§4.2, §4.4, no
deviation), `row_height`, `row_height_more`, `row_height_fitted`, `merge_rows`, `wrap_rows`,
`wrap_band`, `wrap_steps`, `wrap_spaces`, `wrap_past_ascii`, `turned_blanks` and `refit_rows` (§4.7,
§4.16, §4.17), `color_kinds` (§3.3), `package` and `package_more` (§5.5) and `odd_values` (§4.17,
§5); from the display format, no window, `cf_rules`, `cf_stacking` and `cf_scales` (§4.21); from a
copy Excel saves `saved_rows` (§4.7); on the screen (route C) `borders` and `fills` (§4.12),
`auto_colors` (§3.3, §4.12, §4.14), `theme_fonts_palette` and `headings_grid` (§4.14),
`spill_neighbors` (§4.1, §4.2), `extensions` (§3.7), `cf_bars`, `cf_bars_ext`, `cf_icons`,
`cf_icons_ext`, `cf_icon_size` and `cf_package` (§4.21), `picture_place`, `picture_content`,
`picture_metafile`, `pivot_styles` (pivot table styles, §4.20), `pivot_formats` (a pivot table's own
formats, §4.20), `slicers`, `timelines`, `slicer_styles` and `timeline_styles` (§4.26),
`preset_shapes` (every preset's outline and fill modes, and where its box lands), `picture_zoom`,
`drawing_layers`, `group_nesting`, `shape_core`, `shape_effects`, `shape_text`, `shape_theme`,
`smartart` (SmartArt diagrams from the drawing Excel saves) and `objects_reach` (§4.22),
`sparklines` and `sparkline_reach` (§4.24), `note_marks` and `note_boxes` (§4.23), `controls` (form
controls, placed from VML as note boxes, §4.25), `freeze_view` (§4.18), `links` (§4.10),
`merges_spill`, `border_conflicts`, `gradients` and `diagonals` (§4.12), `text_style`,
`text_style_lone`, `line_spaces` and its sessions (`line_spaces_after_plain`,
`line_spaces_after_hebrew`, `line_spaces_after_order`, `line_spaces_holds_hebrew`,
`line_spaces_holds_order`, `line_spaces_holds_hebrew_elsewhere`), `text_style_more`, `text_steps`
and `rules_below` (§4.6, §4.7, §4.13), `font_cut` (§4.13), `row_bottoms` (§3.6, §4.17), `runs`
(§4.16), `tab_strip` (§4.15), `outline` (§4.11), `rotation`, `rotation_more` and
`rotation_placement` (§4.17), `fit_text` (§7.3), `charts` and `chart_lines` (§4.27), the
`regional_*` suites and `charts_de` (Excel in other regions, and in the United States' as the
control: §4.9.1 names them), `filters` and `filters_more` (§4.19), `tables` (§4.20) and
`empty_styles` (§3.2). All of these are Excel for Mac 16.115 (Microsoft 365). `fit_page` is not
Excel but sheetmosaic's own page of `fit_text`'s sheet, drawn by WebKit (§7.3). Every section here
rests on one of them; what no capture covers is marked unverified where it is stated, as are the
parts of §4.12, §4.14 and §4.18 that say so. What still waits for the screen: the baselines of
angled text, which come from print, and the 15 pt rows that print 14 pt apart.

From Excel for Windows (Excel 16.0.20527.20196, Microsoft 365, 96 dpi, en-US), read from capture
jobs (`capture/job.py`, `CAPTURING.md`): `windows/merge_width` and `windows/error_width`, every cell
as sheetmosaic shows it with `platform="windows"` (§3.2): merged widths, `#` runs and General in
whole pixels. The lines and tiles of `windows/borders` and `windows/fills`: §4.12; the indents and
shrink levels of `windows/text_steps`: §4.6, §4.13. `windows/text_style` (zoom 100): every cell's
width and every line count as sheetmosaic's, and every row: rows, baselines and rules on Windows
come from xlformat's Windows `vertical_metrics` and `rule_metrics` in whole pixels (§4.7, §4.13),
the first line's ink top and every underline's and strikethrough's offset and thickness (1 px at
Calibri 11) as captured, superscript and subscript rows included (§4.13). Rows
of horizontally distributed or justified wrapped text, which Excel for Windows fits a line taller
than its lines (three lines of Calibri 11 in 80 px, nine in 200 px) hold a line in the band
`wrap_band` shows (§4.7), and sheetmosaic fits them so. Vertical justify and distributed text keeps "bbbb cccc", 59 px, on one line of a 64
px cell, between its font's insets of 3 and 2 px. `windows/line_budget`: Excel for Windows keeps a
line of any of the four alignments the cell less its font's insets wide, 3 px left and 2 px right
under cell fonts to 12 points, larger for Calibri 14 (136 of 136 cells as sheetmosaic breaks them).
`windows/shrink_fonts`: the shrink levels on fonts of their own (§4.13); `windows/font_cut`,
`windows/font_faces` and `windows/font_aptos`: the font table's cut (§4.13); `windows/merge_rows`:
a merge across rows fits no row, as on the Mac (§4.7). `windows/row_height_fitted` (groups
`styled` and `scripts`) and `windows/wrap_rows`, by the job `fitted_rows`: rows fitted to a font
at sizes from 6 to 72 points and to superscript and subscript, every row at a size in xlformat's
Windows tables as sheetmosaic's, 483 of 483 (§4.7, §4.13). Wrapped, justified and
distributed text of one to six lines fits the rows of its lines, 20 px a line of Calibri 11,
with the wrap flag or without it (96 of 96 rows as sheetmosaic's): the alignment alone adds no
line: `windows/text_style`'s distributed and justified rows a line taller hold a line in the band
`wrap_band` shows (above). `windows/wrap_band` and `windows/wrap_steps`: rows fitted by autofit's
measure, as on the Mac (§4.7), under a Courier 10 Normal font too, every row as sheetmosaic
fits it, and so in `windows/wrap_past_ascii`, whose texts hold a character outside ASCII, and
`windows/wrap_spaces`. `windows/line_spaces` and its sessions (`windows/line_spaces_after_plain`,
`windows/line_spaces_after_hebrew`, `windows/line_spaces_after_order`,
`windows/line_spaces_holds_hebrew`, `windows/line_spaces_holds_order`,
`windows/line_spaces_holds_hebrew_elsewhere`): the space at a break (§4.7). `windows/row_labels`:
the bottoms of rows beside labels, as `row_bottoms` (§4.17). `windows/stored_rows`: stored heights
in whole pixels; `windows/refit_rows`: rows whose `ht` has no `customHeight` refitted;
`windows/saved_rows`: the rows of a copy Excel for Windows saves (§4.7). `windows/cf_rules`,
`windows/cf_stacking`, `windows/cf_scales`, `windows/cf_bars`, `windows/cf_bars_ext`,
`windows/cf_icons`, `windows/cf_icons_ext`, `windows/cf_icon_size`, `windows/cf_package`,
`windows/picture_place`, `windows/picture_content`, `windows/picture_metafile`,
`windows/pivot_styles`, `windows/preset_shapes`, `windows/picture_zoom`, `windows/drawing_layers`,
`windows/shape_core`, `windows/shape_effects`, `windows/shape_text`, `windows/shape_theme`,
`windows/controls`, `windows/objects_reach`, `windows/sparklines`, `windows/sparkline_reach`,
`windows/note_marks`, `windows/note_boxes`, `windows/pivot_formats`, `windows/slicers`,
`windows/timelines`, `windows/slicer_styles`, `windows/timeline_styles`, `windows/group_nesting` and
`windows/smartart`: conditional formats, pictures, shapes, notes, pivot tables, slicers and
timelines, the same as on the Mac but for `showObjects="none"`, under which Windows draws every
object (§4.22), and for notes' marks and their anchor's pixel (§4.23), borders read on Windows only
(§4.21). In other regions, and in the United States' as the control: the `windows/regional_*` suites
and `windows/charts_de` (§4.9.1 names them). `windows/empty_styles`: an empty cell draws nothing for
its alignment, number format or font, as on the Mac (§3.2). `windows/charts`: the charts of
`charts`, laid out as on the Mac (§4.27).

#### 4.9.1 Another region

The suites are the `regional_*` ones and `charts_de`. In Germany's region: `regional_cells_de`,
`regional_charts_de`, `regional_window_de` and `charts_de` (the charts of `charts` whose labels hold
decimals or dates), `windows/regional_cells_de`, `windows/regional_charts_de`,
`windows/regional_window_de` and `windows/charts_de`; in the United States' as the control:
`regional_cells_en`, `regional_charts_en`, `regional_rules_en`, `windows/regional_cells_en` and
`windows/regional_charts_en`; `regional_objects`, a timeline's and slicers' texts in all four
regions on both platforms. The others are named below.

Excel in Germany's region, its display language English, shows every formatted cell of
`regional_cells_de` as sheetmosaic does under those settings, on both platforms: separators, names,
the region's form of a format named by id alone, and `#` runs in the narrow columns. What the file
states wins: a code under an id of its own or beside a built-in one keeps its currency and layout,
`d-mmm` its dashes. Rules that turn a number into text or a text into a number follow the region
too, through xlrecalc: every cell of the suite is marked as Excel for Windows marks it. Both
platforms' windows draw those rules alike (`regional_rules_de`, `regional_rules_de_opened`), though
Excel for Mac's scripting may read them as in the United States. A threshold a file writes as a
number is read as one, whatever the region, and one written as a quoted text draws no scale. The
week of a period rule starts on Sunday (§4.21). A chart's part names a format by its code alone, and
an axis's own code that is a built-in date's or time's takes the region's form (§4.27). A slicer
shows its dates in the short date and its decimals with the region's separator; a timeline
abbreviates the region's months, and names its level in the region's language, which sheetmosaic
does not (§4.26).

**Spain and Mexico** take no code of their own: xlformat's settings for them give every cell, rule
and window text of the suites on Excel for Windows, and what the Mac's window draws of the rules
(`regional_cells_es`, `regional_cells_mx`, `regional_window_es`, `regional_window_mx`,
`regional_rules_es`, `regional_rules_mx`, and `windows/regional_cells_es`,
`windows/regional_cells_mx`, `windows/regional_window_es`, `windows/regional_window_mx`), the
charts on Windows (`windows/regional_charts_es`, `windows/regional_charts_mx`) and the pivot tables'
cells on both (`regional_pivots_en`, `regional_pivots_es`, `regional_pivots_mx`,
`windows/regional_pivots_en`, `windows/regional_pivots_es`, `windows/regional_pivots_mx`). An axis's
own `h:mm AM/PM` is the region's form of number format 18 (`06:00 a. m.` in Mexico). A known
deviation: on the Mac an axis's `h:mm AM/PM` in Mexico writes `a. m.`, with a space, where a cell
writes `a.m.` and so does an axis here (`time_own_2`).

Rules that compare texts order them by the region's language, through xlrecalc: in Spanish `ñ` is a
letter after `n`, and `ch` and `ll` are two letters (`regional_texts_en`, `regional_texts_es`,
`regional_texts_mx`, `windows/regional_texts_en`, `windows/regional_texts_es`,
`windows/regional_texts_mx`). A rule for duplicate values reads a text as a number or a date by the
region too, as xlrecalc's `duplicate_counts` does: unverified (no capture in this repository yet).

For a chart on the Mac the window is the evidence, not the boxes Excel's scripting gives. In Spanish
those are of a stated code read in the region's own notation (`60%` for `60,0%`, `febrero yyyy`:
three charts of `regional_charts_es`, one of `regional_charts_mx`), while the window draws what is
drawn here, however the workbook was opened (`regional_axes_de`, `regional_axes_de_opened`,
`regional_axes_en`, `regional_axes_es`, `regional_axes_es_opened`, `regional_axes_mx`).

The settings are the United States' unless the caller states others; the computer's own are read
only when asked for, `RegionalSettings.from_system()` in Python and `--region system` on the command
line. They come with every field stated, so they need no preset, and do not choose the platform.

### 4.10 Hyperlinks

The look and where a link goes are captured (`links`, Excel 16.115, zoom 100; the places through
Excel's scripting `follow` of the hyperlink it holds on the cell, not a click).

- **A link has no look of its own.** A linked cell in the Normal style is drawn as plain text;
  one in the Hyperlink or Followed Hyperlink cell style takes that style's font color (the file's
  theme `hlink` or `folHlink`) and single underline. A cell in the Hyperlink style without a
  link looks the same. So the cell's format draws a link, and every output adds nothing for it.
- **The text is the cell's value.** `display` is not drawn, and an empty linked cell shows
  nothing; it gets no anchor and is reported (`link.empty_cell`). A merge's covered cells are not.
- **`HYPERLINK()` from a file** is drawn as the value it shows on opening (§5.7), in the cell's
  own format: Excel adds no style when it loads a file.

What sheetmosaic decides (not Excel's behavior):
- **Reading.** A `<hyperlink>` gives its `ref` range, the target of its relationship, `location`,
  `tooltip` and `display`; a relationship that is not `External` points into the package and is
  refused (`link.scheme`). A `HYPERLINK()` cell is linked only when the formula is one call whose
  first argument is a string literal (doubled quotes undone); a computed target, a shared or an
  array formula is reported (`link.computed`). An element and a formula on one cell: the element
  wins and the conflict is reported (`link.conflict`). Excel holds the element as the cell's one
  hyperlink and goes to its place (`links`); which one a click follows is not captured.
- **Schemes:** an allow-list, `http`, `https` and `mailto`, compared lower-cased after what a
  browser drops (C0 controls and spaces at the ends, tabs and line breaks anywhere, so
  `java\tscript:` is `javascript:`), with `urllib.parse.urlsplit`. Local targets, which Excel
  follows (`file:` URLs, relative paths, UNC names and drive-letter paths), are drawn as text and
  reported per output (`link.local`) unless the backend's `local_links=True`, which links them as
  the file writes them. Anything else (`javascript:`, `data:`, `vbscript:`, unparseable text) is
  drawn as plain text and reported once by the reader (`link.scheme`, `unsafe`), never per output,
  and the refused target is never written into any output. Controls left in an allowed URL are
  percent-encoded, so none reaches a terminal.
- **Places in the workbook.** `location` names a cell (`A1`, `Sheet!A1`, `'My sheet'!B2:C3`,
  first cell taken; sheet names compared ignoring case) or a defined name. A reference without a
  sheet is the link's own sheet, whichever sheet is active, as in Excel (`links`). A link to a cell that is laid out goes
  there in HTML (`link.internal`); a link to another sheet, a defined name or a cell not laid out
  is an anchor that goes nowhere (`link.elsewhere`, approximated). Defined names are not resolved.
- **The census** (§3.7) counts `link` (an allowed URL), `link.internal` and `link.elsewhere` on
  cells that show text; each output declares what it does with them (`backends/_support.py`).
- **On the workbook page** (§4.15) a link to a cell of another sheet on the page goes there, and
  counts as `link.internal`.

### 4.11 Outlines

The rules here are captured by the suite `outline` (Excel 16.115, the screen, dark and light, zoom
100 and 200): a sheet with rows 4 to 17 grouped up to level 3 and columns D to J up to level 2,
summaries above and left, rows of 15, 30 and 60 pt, and `showOutlineSymbols` on the view and on
`<outlinePr>`; the row and column numbers below refer to its first sheet.

**Groups from levels** (`_pass_outline.py`). For each level `L` from 1 to the deepest, a group is
a maximal run of rows whose `outline_level` is at least `L`; its summary row is the row after the
run (`summaryBelow`, the default) or the row before it. Its button is − while any of its detail
rows is visible, and + when all are hidden or the summary row has `collapsed` (rows 11 and 17 show
only a +, rows 7, 8 and 12 a −). Hidden detail rows draw nothing. Each visible
detail row gets a dot in the lane after its own level, unless a button is there (rows 4, 5
and 6). Columns follow the same rule with `summaryRight`, mirrored for summaries on the left: the
button on the summary column, the tick at the far end of the last detail column. Summary rows
above are mirrored the same way. The result is
`RenderedSheet.outline`, a `RenderedOutline` of `OutlineMark`s (index, lane, kind) for the rows
and columns laid out.

**What the reader takes from the file.** `outlineLevel` and `collapsed` of `<row>` and `<col>`;
`summaryBelow` and `summaryRight` of `<outlinePr>`; `showOutlineSymbols` of the first
`<sheetView>`, shown when it states none: Excel ignores `<outlinePr showOutlineSymbols>`, off or
on. **The depth is the deepest level found in the whole sheet** (without `outlineLevelRow` Excel
draws the same gutter as with it, and with one declared smaller too), so the
declared `outlineLevelRow` and `outlineLevelCol` are not read, though Excel refuses a file that
declares 8 to 255 (xlio refuses it too). Office allows levels 0 to 7; xlio reads a level as Excel
does (captured in xlio): modulo 8, and one that is not decimal digits as none. With
`showOutlineSymbols="0"` nothing is drawn and nothing is reported. xlio reads all of it, and tells
a stated `showOutlineSymbols` from one left out; a stated value other than `0`, `1`, `false` and
`true` reads as shown, as xlio reads every flag, and as Excel draws `yes`.

**A range that cuts a group** still draws the bars of its rows inside the range. The model keeps
the levels of the row and column just outside the range (`Outline.rows_beyond`,
`columns_beyond`), so a run that continues past the edge draws no tick there, and a summary just
inside the edge gets its button. A group whose summary is outside the range draws no button,
reported as `outline.cut` (decided).

**Geometry** (drawn by the HTML backend, `backends/html/_outline.py`). **Every size is
screen-fixed**: identical at zoom 100 and 200, in Excel's screen points (spt). HTML draws a screen
point as 4/3 CSS px, rounded to whole px: the cells' scale at zoom 100, at which Excel for Mac
shows one sheet point as one screen point, so the gutter keeps its proportion to the
rows. **The rule for everything Excel draws at a fixed screen size:** objects Excel sizes against
the grid, which a reader compares with the cells (the gutter's lanes and buttons, the filter
buttons, §4.19), take 4/3 CSS px a screen point; line widths (bars, borders, strokes, gridlines,
underlines, dashes) and textures (pattern tiles, §4.12) take 1 CSS px a screen point. Excel draws
tiles and dashes on whole screen points, and a tile is a texture of single-point dots: scaled by
4/3 it could not be drawn crisply, and its period is not measured against a cell.
- The row gutter is left of the row headings, `2 + 12 × (depth + 1) + 3` spt wide (53 at depth
  3; 71 px); the column gutter is above the column headings, by the same rule (41 at depth 2;
  55 px). Lane `n` starts at `2 + 12 × (n − 1)` spt.
- A bar is 2 px wide, 3 spt into its lane, and starts 2 spt below the first detail row's top (or
  past the first detail column's left edge), at any row height, with a 6 spt tick toward the
  headings, 2 px thick; it runs into the summary's button. With summaries above or left, it ends
  2 spt short of the last detail row's far edge, and the tick fills those 2 spt.
- − and + buttons are 12 × 12 spt, filling the lane, rounded, white, with a 1 px border; their
  strokes are 6 spt long and 1 px thick. **A button is centered on its row**, its top at
  `1 + ⌈(h − 1 − b) / 2⌉` for a row `h` high and a button `b` (in spt: 2 in 15, 10 in 30, 25 in
  60; the 1 is the row's gridline), so it does not follow the row height.
- A dot is 2 × 2 spt, centered on its row at the bar's x.
- The level buttons are 12 × 12 spt, one per lane: the row levels across the column-heading band,
  centered in its height; the column levels down the row-heading column, centered in its width,
  with no gridline term: their top at `⌈(h − b) / 2⌉` (5 in bands of 21 and 22).
- Colors (gray levels): the gutter 85 in the dark appearance and 230 in the light one; bars,
  ticks and dots 153 in both; a button's border 51 dark and 138 light, its paper white and its
  stroke 51 in both.

Not captured: the gutter with the headings off.

**Other outputs.** `rich` and plain text draw a gutter of characters, one per lane before each
row and one line per lane above the columns: `│` and `─` for bars, `┌`, `└` or `┐` for a bar's
tick end, `-` and `+` for the buttons, `·` for dots; no level buttons (approximated). Their
`buttons="none"` leaves it out, as in HTML. Markdown, CSV and TSV report the outline as not
shown.

### 4.12 Fills and borders

**Captures:** the pattern tiles and colors and the line styles' geometry are captured on Excel
16.115 (Microsoft 365) by the screen suites `fills` and `borders` (`tests/captures/fills.tsv`,
`borders.tsv`); gradients, automatic colors, conflicts and ties, merges and spill, and
diagonals by the suites `gradients`, `auto_colors`, `border_conflicts`, `merges_spill` and
`diagonals`. What none of them covers is marked unverified where it is stated. The model is in
`_fill_border_model.py`, the reading in `_style/fill.py` and `_style/border.py`, the layout in
`_pass_borders.py`, the drawing in `backends/html/_patterns.py` and `backends/html/_borders.py`.

**Pattern fills.** `CellStyle.fill_spec` is a `Pattern` (`solid` or one of 17 patterns, `fg`,
`bg`) or a `Gradient`; `CellStyle.fill` stays one representative color for outputs that show
one.
- Each pattern is a bitmap tile in two colors only: `fgColor` draws the set pixels, `bgColor` the
  rest (`TILES`, one tile pixel a whole screen point; `gray0625` is 8 × 4 with two set pixels).
  The tiles are fixed in screen points, the same at zoom 100 and 200, and anchored at the sheet's
  origin, not at each cell (Excel 16.115, screen suite `fills`).
- Colors (`auto_colors`): `solid` draws `fgColor`; a missing `fgColor` is black, so `solid` with
  only `bgColor` draws black; an automatic `fgColor` draws a `solid` fill white and a pattern's
  foreground black; an automatic or missing `bgColor` is white. Indexed 64 is black and 65 white,
  as foreground and background (a pattern in 64 on 65 is black on white, in 65 on 64 white on
  black); a fill index past the palette (81) is black. A color element without attributes reads
  as a missing one. `patternType="none"` or none at all draws nothing, whatever its colors. The
  alpha byte is ignored.
- **The representative color** of a pattern is the blend of its two colors by the foreground's
  share of the tile (6.25 % for `gray0625`, 43.75 % for `lightGrid`); of a gradient, its color at
  the midpoint.

**Gradient fills.** `linear` runs along `degree`, clockwise from left to right, **taken in the
unit cell**: on a `w × h` box the drawn angle is `90° + atan2(w sin d, h cos d)` in CSS terms, and
the corners take the end stops, as CSS `linear-gradient` normalizes them; colors interpolate
linearly in sRGB (`gradients`, zoom 100 and 200). A first stop past 0 is reached from black at
0, and a last stop before 1 runs to black at 1 (`Gradient.drawn_stops`). `path` draws rectangular bands
from the rectangle `left`, `right`, `top`, `bottom` (in the first color drawn) out to the cell's
edges; all four 0 put the first stop at the top-left corner. A degree that is not finite is 0,
rectangle values are clamped to 0 to 1, stops are sorted by position, and a gradient without
stops is solid black. Stops at one position keep the file's order: the last of them ends the
stretch before it and the first starts the stretch after (red then blue at 0 runs red to black;
white 0, red 0.5, blue 0.5 runs white to blue, then red to black).

**Fills against gridlines.** A pattern or gradient covers its cell and the gridlines after its
right and bottom edges, like a solid fill (§3.6); the cell to the right or below paints over that
gridline with its own fill. A pattern shows its pattern on the gridlines it covers.

**Borders.** `CellStyle.borders` is a `Borders` of four `Side`s (13 styles, a color or `None`
for automatic, which is black), and a diagonal with its `diagonal_up` and `diagonal_down` flags.
`start` and `end` are read as `left` and `right`, over a `left` or `right` the border also has,
as Excel draws them (`border_conflicts`; xlio). A diagonal is read only with a style and a
direction; Excel draws nothing otherwise.
- **Lines are fixed in screen points**, the same at every zoom (CSS px in HTML): thin 1 on the
  gridline; medium 2 from 1 before it; thick 3 from 1 before it; double 1, a white 1, 1, from 1
  before it; hair 1 on 1 off; dotted 2 on 2 off; dashed 3 on 1 off, all in whole screen points with
  no stagger between device rows (Excel 16.115, screen suite `borders`); dashDot 9, 3, 3, 3;
  dashDotDot 9, 3, 3, 3, 3, 3; the medium dashes the same at 2 wide; slantDashDot 2 wide, 11, 1, 5,
  1 with slanted antialiased gaps. **Every gap is white**, also over a fill: no gridline shows under
  any border. Sides of one cell meet square.
- **Conflicts:** where two cells' sides meet, one is drawn whole, in its own style and color,
  never both and never mixed. The stronger style wins: **double > thick > medium > mediumDashed >
  mediumDashDot > slantDashDot > mediumDashDotDot > thin > dashed > dotted > dashDot > dashDotDot >
  hair** (`border_conflicts`: every pair, both orders and orientations; a hair bottom side over a
  slantDashDot top side draws a line that is neither, the one exception). Of one style, never the
  position, **the lower `2R + 5G + B` wins** (the 8-bit channels of the color resolved to RGB, so
  theme, tinted and indexed colors compare by what they draw), compared exactly, and **of an
  exact tie the larger blue** (`_fill_border_model.conflict_key`). Captured in
  `border_conflicts`: every case of `color_rule` (60 pairs far apart, 40 of them ordered the other
  way by Rec. 601 luma; 28 pairs whose sums differ by 1 to 7; 24 exact ties; theme, tinted theme
  and indexed colors 3 below, 3 above and level with an `rgb` color; each in both orders, the
  ties in both orientations: 300 cases), every case of `colors` (17 pairs, 68 cases) and of
  `black_white` (black wins over six colors and white loses to them, 48 cases).
- **Merges:** borders stay per cell. The merge's outline is the outer sides of its edge cells,
  each on its own segment, the anchor's only on its own; sides inside the merge are not drawn;
  a neighbor's side competes with each segment by the rule above. A merge's diagonals are its
  anchor's, across the whole merge; a covered cell's diagonal is not drawn (`merges_spill`; at
  zoom 200 Excel drew only the left half of a 3 by 2 merge's diagonals, from its left corners to
  its center, in the one window captured: not modeled).
- **Spilled text removes every vertical border it crosses**, over the whole row height, on
  either cell, while the horizontal sides of the cells it crosses stay. Where the spill stops at
  a value, that cell's left side is drawn. So the borders pass runs after the cells and reads
  `RenderedRow.crossed` (§3.6).
- **Hidden rows and columns** contribute no sides; the visible neighbors' facing sides meet on
  the one edge and compete.
- Diagonals run corner to corner of the cell or merge, antialiased, over the cell's text; hair
  diagonals are drawn as thin, dashed ones as short blocks (`diagonals`). Two known deviations:
  Excel's dashes along a diagonal step with its raster (mediumDashed 10 on and 2 off in screen
  points, where sheetmosaic draws 9 and 3 along the line), and its medium dashed down lines lie
  about 1.2 screen points below the corner-to-corner line, 2 thick, where sheetmosaic centers them.

**The layout** (`excel` mode only) resolves one side per edge of the laid-out grid into
`RenderedSheet.borders`, a `RenderedBorders` of horizontal and vertical lines and the
diagonals; no output compares two cells' sides. A range read cuts off the sides of the cells
beyond it (not read).

**HTML** draws two layers of absolutely positioned boxes before the table's text, and the
diagonals in a third after it, in sheet coordinates: the fill layer (`sm-fills`: SVG tiles drawn `pixelated` and anchored at the sheet's
origin, CSS linear gradients, SVG path gradients in four bands) and the border layer
(`sm-borders`: one box per run of equal sides along a line, reaching over the bands of the lines
across its ends; dashes as SVG tiles on white; diagonals as SVG lines, after the text). Both stay in CSS px at any
page scale. Tiles and dashes are in whole screen points, one to a CSS px, so a 1× display draws
them exactly too. Every dashed side of `borders` (zoom 100 and 200) has the tiles' dash and gap
lengths (captured); where Excel starts a dash period is not modeled, and a run starts its own.
**slantDashDot is drawn as mediumDashDot with square gaps** and reported
(`border.slant_dash_dot`), except a side on Excel for Windows, drawn as captured below.

On Excel for Windows (`windows/borders`, `windows/fills`, zoom 100 and 200) every line and tile is
the Mac's in the same counts of the platform's unit, the device pixel at 96 dpi where the Mac's
is the screen point, unscaled by zoom: dash and gap lengths, line widths and where they sit
against the gridline, every pattern's tile up to where it starts. The gridline gray is `#E0E0E0`
(the Mac's `#D4D4D4`). slantDashDot reads as a dash-dot of period 18 px along every edge (4, 2,
10, 2 or 5, 1, 11, 1 by device row). HTML draws Windows' lines and tiles with the Mac's tiles, a
Windows device pixel a CSS px, and its slantDashDot sides as captured: the row before the
gridline 11 on, 1 off, 5 on, 1 off, the row on it 10, 2, 4, 2, both starting together; a
slantDashDot diagonal as on the Mac.

Not captured: a dash's phase, the light and dark appearances' effect (none expected), double
lines meeting at a corner (drawn crossing), what Excel does with a gradient without stops, and
the zoom-200 oddities (a 3 × 1 merge's diagonal stopping at its middle; two linear gradients
ending 1 pt short of the right gridline).

**Other outputs.** `rich` shows a pattern as its blended color and a gradient as its midpoint
color (approximated) and no borders (`not_implemented`: an option could later draw box lines);
plain text, Markdown, CSV and TSV show neither fills nor borders.

### 4.13 Text styles

**Captures:** the screen suites `text_style` (Calibri 11 at zoom 100 and 200), `text_style_more`
(rules at 9, 11, 14, 20 and 36 pt, wrapped and distributed text, accounting underlines),
`row_bottoms` and `row_height_fitted` (where text sits in a row and the row it fits, superscript
and subscript at Calibri 6 to 40 included), all Excel 16.115, Microsoft 365. Where rules sit and
how thick they are comes from xlformat's `rule_metrics` (§6.4); what no capture covers is marked
unverified below. The rules live in `_text_styles.py`, `_rows.py` and `_excel.py`.

**Superscript and subscript** (`Font.vert_align`). A superscript or subscript cell acts at its
size rounded up, `s = ceil(S)`; its text is drawn at `d = round(2s/3)`, raised `r = floor(s/2)`
or lowered `l = floor(s/5)` from the row's baseline (5 and 2 pt at 11 pt, 12 and 4 at 24). It
is measured at the drawn size, for wrapping, `####` and spill as for its runs (unverified for
`####`). In the row (§3.6, §4.7) it has a part above the shared baseline and a part below:
- a superscript: below, its whole size's `B`; above, a table by whole size (its fitted rows from
  10 to 40 pt less that `B`: 14 at 11 pt, 29 at 24), which the raise plus the drawn size's
  ascent gives from 16 to 31 pt and misses by a point at 10 to 15 and 32 to 40;
- a subscript: below, `l + B(d)`, which is also what it sets the row's shared bottom to (8 pt
  for 24 pt, where its own `B` is 6); above, its ascent plus the same growth `l + B(d) - B(s)`.

A fitted row is the largest part above plus the largest part below, so a row holding both kinds
is the superscript's row plus the subscript's growth. Captured: `row_height_fitted` (groups
`styled`, every whole size from 6 to 40, and `scripts`, every half size: 102 of 102 half sizes
fit the row of the whole size above) and `row_bottoms` (groups `scripts_1` to `scripts_11`: the
shared bottom and the glyph's baseline beside a superscript or subscript at every whole and half
size from 6 to 40, 266 of 276 as these rules give, written as candidates before the run). Known
deviations: a subscript at 6 to 8 pt (Excel's bottom is the Normal font's 3, the rule gives 4,
so its fitted rows are a point taller in sheetmosaic) and a 6 pt superscript (raised 4, not 3).
Unverified (no capture in this repository yet): every face but Calibri, which takes the same
rules with its own metrics and, for a superscript's part above, the raise plus the drawn size's
ascent; sizes past 40 pt; and top-aligned or centered script text. `TextRun.scale` carries the
drawn size over `font.size`.

**On Excel for Windows** the rows follow the same rules in pixels, with the font's ppem
`p = round(4S/3)` in place of `s`: drawn at `round(2p/3)` ppem, raised `floor(p/2)` and lowered
`floor(p/5)` px, with Windows' faces at those ppems, and a Calibri superscript's part above is the
Mac's table read in pixels by ppem (19 px at ppem 15, the Mac's 19 pt at 15 pt), carried on to
ppem 53 (40 pt) from Windows' own rows; sizes that share a ppem share a row (11 and 11.5 pt).
Captured: `windows/row_height_fitted` (groups `styled` and `scripts`, Calibri at every whole and
half size from 6 to 40: 207 of 207 rows by these rules, a subscript at ppem 15 taken from the
capture: its part below is 6 px, where the rule gives 5, at Calibri 11 and 11.5 and in
`windows/text_style`'s "subscript alone"), each drawn ppem measured through xlformat's Windows
tables (207 of 207 as sheetmosaic's). Faces but
Calibri and sizes past 40 pt are unverified (no capture in this repository yet); the drawn text's
place on Windows keeps the Mac's rules in points.

**Underlines and strikethrough** are placed and sized by xlformat's `rule_metrics` for the face
at the drawn size, at zoom 100: each run's `TextRule`s (`TextRun.rules`) give where a line starts
and ends, the top of its first line, its `thickness` and, for a double underline, its `gap`,
the second line's top below the first's: two thicknesses, 3 pt for Times New Roman at 37 to 40
pt (xlformat's). A 1 pt rule is drawn 1 screen pt thick at any
zoom, as gridlines and outline symbols are: one CSS pixel at any page scale (decided); a thicker
one scales with the zoom (unverified past zoom 100). Captured (`text_style_more`, group `rules`,
at 9, 11, 14, 20 and 36 pt, zoom 100): every rule's top and thickness (1 pt to 20 pt, 2 pt at
36, a double's lines 4 pt apart there), a double underline at 9 pt included, which starts a
point above the baseline. At zoom 200 the model keeps
zoom 100's rules, a known deviation. Sizes past 72 pt, and Courier New below 6 pt, where
xlformat has no rules, keep Calibri 11's offsets scaled with the size, 1 pt thick (unverified).
- Single: 1 pt below the baseline at 11 pt; double: 0 pt, and a second line. Both run from the
  text's start to 1 pt past its end (Excel 16.115, screen suite `text_style`, Calibri 11; the
  text, and so the rule, starts after the cell font's left inset, 6 pt into the cell at 36 pt,
  §3.6). Accounting underlines and strikethrough end as below.
- Single accounting: 3 pt below the baseline at 11 pt; double accounting a second line. **On text
  they span the cell** less the cell font's insets (§3.6), from 3 pt after its left gridline to
  2 pt before the next one at Calibri 11 (4 and 3 at 20 pt, 6 and 5 at 36), even under two
  letters in a 213 pt cell; a merge spans the merge (captured, `text_style_more`). Under turned
  text they span the text less 3 and 2 pt (unverified). Wrapped
  text and distributed words get one rule, under the last line (`text_style_more`, group `rules`:
  three wrapped lines draw one). **On a number, boolean or error they span the value**, like a
  single underline (captured on the Mac; unverified on Windows). They add xlformat's `A` under the text and to each wrapped line
  (3 pt at Calibri 11: a fitted row is 18 pt, not 15, and three wrapped lines 57), and a
  bottom-aligned baseline sits `B + A` above the cell's bottom, also in a row of fixed height,
  where plain bottom-aligned text beside it sits on the same baseline (§3.6; captured,
  `text_style_more` group `rules`, rows fixed at 15, 20 and 30 pt).
- **The font table's cut** (captured, `font_cut`, Excel 16.115 for Mac): Excel keeps one font table
  per workbook, `styles.xml`'s font list and then each rich-text run's inline font in cell order;
  a cell or run at entry 1,000 or later is drawn and measured in Calibri 12, a list font in black
  and a run in its own color, while Excel's object model reports the cell's own font. Calibri 12
  whatever the theme and the Normal font: under a theme of Arial body and Aptos Narrow heading fonts
  and a Times New Roman 10 or 16 Normal font too, with Excel's standard font Aptos Narrow 12; its
  row fits the larger of Calibri 12's 16 pt and the Normal font's row. Whether the 12 is fixed or
  Excel's standard size (12 here) is not told apart; runs spread over several sheets and runs in
  `sharedStrings.xml` are unverified; a sheet's runs are counted from the font list's end, its own
  in cell order, as if no other sheet had runs before it. sheetmosaic draws and measures such a cell
  as Excel for Mac does, its rows fitted and its column autofitted to Calibri 12
  (`_read.CUT_FONT`, `_read.FONT_TABLE_CUT`), and reports it (`font.cut`: observed at Excel's
  default settings). Excel for Windows (`windows/font_cut`)
  draws a cut cell in Aptos Narrow 11, its standard font (`windows/font_faces`: glyphs and ink equal
  to an Aptos Narrow 11 reference's, and to no Arial, Segoe UI, Tahoma or Calibri 11 one), black for
  a list font and in a run's own color, its row the larger of 15 pt and the Normal font's; it cuts
  at entry 1,000, and at 999 when the Normal font is not the theme's body font (`windows/font_cut`,
  `font_faces`, `font_aptos`: 1,000 under Calibri 11 and a Calibri theme and under Aptos Narrow 11
  and an Aptos Narrow theme, 999 under Times New Roman under either theme; whether "the theme's
  body font" is the Normal font's `scheme` or its name is not told apart, as they coincide in every
  capture).
  The two platforms differ (observed at Excel's default settings): Excel for Windows draws a cut
  cell in its standard font, Aptos Narrow 11, and Excel for Mac in Calibri 12, not its standard
  font, Aptos Narrow 12. With `platform="windows"` sheetmosaic draws and measures such a cell as
  Excel for Windows does, in Aptos Narrow 11 (`_read.CUT_FONT`), from entry 1,000, or 999 when the
  Normal font's name is not the theme's minor typeface (the name taken for "the theme's body
  font", unverified), and reports it (`font.cut`); every captured row matches but eight, under
  faces xlformat has no Windows tables for (Times New Roman 16 as the Normal font, a Segoe UI 11
  reference), measured as Calibri.
- **A line past its row** (center or top aligned, or a font too large for its row): Excel for Mac
  draws nothing past the row in 62 of 63 cases (`rules_below`: underlines at 11 to 36 pt in rows
  of 12, 15 and 20 pt), and sheetmosaic clips every line at the row. The one exception, a double
  accounting underline at 11 pt at the top of a 15 pt row, draws its second line 2 pt into the
  row below, its first under that row's gridline, as Excel for Windows does (xlformat's capture),
  where the same lines in a 12 pt row, centered, fall as far past the row and are not drawn: not
  modeled, a known deviation. Where Excel places such lines in the row also differs from
  sheetmosaic's placement of center and top aligned text in a short row (unverified beyond these).
  With `platform="windows"` the HTML output draws a line past its row on into the row below,
  under that row's top gridline, as Excel for Windows does (xlformat's `RuleMetrics`; no capture
  in this repository yet). An angled run's lines are cut at the row on both platforms.
- **On Windows** underlines and strikethrough come from xlformat's Windows `rule_metrics`, whole
  pixels at the ppem (captured, `windows/text_style` group `fonts`: every offset and thickness
  at Calibri 11, single 2 px below the baseline, double 1 and 3 px, accounting 4 px and 6 px,
  strikethrough 4 px above, each 1 px thick); a face without Windows tables takes Calibri's.
- Strikethrough: 3 pt above the baseline at 11 pt, the text's width.

**Outline, shadow, condense and extend** are drawn as plain text by Excel for Mac (the same ink
at both zooms): they are not read, and nothing is reported.

**Shrink to fit** (`CellStyle.shrink`). Text too wide for its cell is drawn at a level: a whole-point
"H" advance `a`, every one from the unshrunk advance `F` down to 1 (captured, `text_steps` groups
`shrink`, `shrink_calibri16` and `shrink_aptos_narrow11`, and `text_style_more` group `steps`: under
Calibri 11 7 pt down to 1, which are sevenths of the size; under Calibri 16 10 down to 1), drawn at
`a/F` of its size. Text that fits between the insets, less the indent, is not shrunk; otherwise the
level is the largest `a` below `F` at which the text's unshrunk width scaled by `a/F`, plus `0.375 a`,
fits the cell less 1 pt and the indent: for `n` "H"s, `(n + 0.375)·a <= W − 1` (`SHRINK_PADDING`,
`SHRINK_MARGIN`). The 0.375 and the 1 pt are fitted, not derived: the test charges about 3/8 of an
advance more per level than the text's own width. Every captured length in the three `text_steps`
groups takes Excel's level; in `text_style_more`'s `steps`, where the cell font differs from the
Calibri 11 Normal font, four lengths take a level one above Excel's (Calibri 9, 10 "H"s; Calibri 16
and 20, 7 "H"s) and Calibri 20's 4 "H"s, exactly the budget, are shrunk by Excel and not by
sheetmosaic, a known deviation (the margin seems to depend on the fonts). Long runs at levels 2 and
1 in wider columns are unverified. When even the smallest level does not fit, the text is clipped
(decided). **It replaces
`####`**: a value whose format overflows shows its full text, shrunk (`RenderedCell.text` is that
text). **Wrap overrides it**, as do horizontal and vertical justify and distributed, which wrap: the
text keeps its size and breaks where wrap alone breaks it (captured, `text_style` group `wrap`: 28
pairs of cases, identical). On Excel for Windows the levels are whole device pixels where the
Mac's are whole points: every one below the unshrunk advance except 6, down to 2 (`windows/text_steps`,
the three shrink groups: Calibri 11's "H" 9 px takes 8, 7, 5, 4, 3 and 2; a text that does not fit
at 2 px is clipped), as sheetmosaic draws them with `platform="windows"` (`shrink_levels`; the fit
test as the Mac's, its margin a pixel): all 123 lengths. On five cell fonts no other group holds
(`windows/shrink_fonts`: Calibri 14 and 20, Arial 11, Aptos Narrow 12 and 16) every level is a
whole pixel, none 6, and 53 of 55 lengths take sheetmosaic's; two take a level lower than its fit
test gives (Calibri 20, 4 "H"s at 13 px; Arial 11, 7 at 7 px), a known deviation. **Shrunk text never spills**, in every mode. **Rows fit the unshrunk
size** (captured at 20 pt). A merge with the flag on its anchor is not shrunk, clipped at the
merge's edge (captured once, doubtful). Bottom-aligned shrunk text sits on its row's shared
baseline, top and centered text where its drawn size's metrics put it (§3.6; `text_style_more`,
group `shrunk`); the text drawn at level 3 (4.7 pt) Excel places a point lower at zoom 100, a known
deviation.

**Vertical justify and distributed** wrap text whose wrap flag is off (captured: the file still
says it does not wrap). One line sits at the top (justify) or the center (distributed). Several
lines spread from the top position to the bottom one with an even pitch, each a whole number of
points below the first: the first baseline 12 pt below the top, the last 3 pt above the bottom at
Calibri 11, and the middle one of three in a 60 pt row at 34 (suite `text_style`). Lines that do
not fit start at the top (captured, `text_style_more` group `overflow`), where other wrapped
text places its first lines as a block (§3.6). Characters mode spreads them in whole lines, and does what Excel does
with one line.

**Horizontal distributed** spreads the words between the insets, a single word centered (§3.6), and
wraps. The room left is shared by the gaps between a line's words, so that its last word ends at the
right inset, and a line of one word is centered, wherever it stands (captured, `line_spaces`,
`windows/line_spaces`, `text_style_lone` and `layout` row 162). Justify shares the room the same
way, and leaves its last line and a line of one word at the left. With an indent, distributed lines
break between the indents at both ends (captured: 8 lines for indent 1; Excel fits that row to 144
pt, nine lines' height, by the wrap described below). **Indent moves both ends in** (captured: 12 pt
for indent 2). `justifyLastLine` is read (`CellStyle.justify_last_line`) and changes nothing:
distributed already spreads the last line (captured). A row Excel fits grows to the lines
distributed text draws, with the wrap flag or without it: two lines of Calibri 11 take 32 pt (Excel
16.115, screen suite `text_style`). Justify and the vertical spreads wrap and fit the row the same
way, with the wrap flag or without it (`text_style_more`: six lines take 96 pt). On Excel for Mac
the alignment never changes the row: one to six lines, wrapped, justified and distributed with the
wrap flag or without it, fit the rows wrapped text of as many lines fits, in Calibri 11, Calibri 16
and Arial 11 (captured, `wrap_rows`).

**Row fitting wraps by autofit's measure, not by the drawn lines** (captured, `wrap_band` on the
Mac and `windows/wrap_band`, Calibri 11 Normal, the same on both platforms in each one's unit:
points on the Mac, pixels on Windows). Excel draws a wrapped line while it is at most the column
less the font's insets, but fits the row to a second wrap, in which a line stays whole only while
its whole-advance width `W` plus autofit's padding of 7 and its long-text bonus `b(W)` is at most
the column, and a word wider than that is broken. A line between the two is drawn whole and
fitted as two: in a 64 px column on Windows, `W` of 58 and 59 px. The bonus is 0 up to 90 pt and
1 from 91 on the Mac, 0 up to 84 px and 1 from 85 on Windows, at least 2 at 120 px on Windows and
3 at 151 on both. Alignment changes nothing (wrap, justify, distributed), and Arial 10 cells take the same
budget. An indent narrows the budget by one indent (6 pt, 9 px) for left-aligned text and by two
for distributed text (38 of 38 rows each, both platforms). sheetmosaic fits a row so (628 of 628
rows on each platform): the lines are xlformat's `wrap_lines`, given the column less the
indents and the face the text is measured in (§6.2). The bonus counts only past a step, where
autofit takes it at the step: `wrap_band` shows that at the first step on each platform (W of 90 pt
on the Mac, 84 px on Windows) and `wrap_steps` at the second and third (Mac 120 and 150 pt, Windows
112 and 140 px: 168 of 168 rows on each platform). Under a Courier 10 Normal font with Arial 10
cells the rule holds too (220 of 220 rows on each platform, the column laid out by Courier's digit,
8 px on Windows). A line's advances are whole points on the Mac for every character, where autofit
sums a text holding one outside ASCII unrounded (`wrap_past_ascii`: 642 of 642 rows on each
platform, in Carlito, Times New Roman, Calibri and Arial).

**The space at a break takes no room in this wrap** either: a
word joins a line when the line up to the word fits (`wrap_spaces` and `windows/wrap_spaces`: 413 of
413 rows on each platform as sheetmosaic's, wrapped, shrunk to fit, indented, justified and
distributed, in stated and in default columns). Two rows of `windows/text_style` are a line higher
and one of its texts is drawn on a line more, a known deviation, for its session opened
right-to-left text first (above): `shrink` 4 at 75 pt and `lone` 4 at 150, where the same texts in a
session without any fit 60 and 135 (`windows/wrap_spaces`, column `w_again`), as sheetmosaic has
them.

**Where `wrap_lines` has no answer** (on Windows a font over 72 points, and Courier and MS Sans
Serif between the sizes xlformat holds over 24), the row holds the lines drawn, reported by a
`font.no_metrics` notice naming the function `wrap_lines` and the size (§6.2). Letters xlformat has
no advance for (Cyrillic, Greek) are estimated. A line in an italic, or in another face with an
overhang, counts it once (xlformat's captures `wrap_held`, both platforms: [its
CAPTURING.md](https://github.com/sheetmill/xlformat/blob/95237b05b2634adfbbe0e3c930ea3ed5bc0b1121/CAPTURING.md)
section 2 item 110). A rich-text cell, which fits the lines it draws, is unverified. xlformat's Mac
autofit departs from Excel's at 1 to 5 and 383 to 409 points, and these rows with it (no capture of
their own).

**Indent** is three spaces of the Normal font a level (§4.6), 6 pt under Calibri 11, on the side
the alignment resolves to, `general` included: under Calibri 11 right-aligned text and numbers end
`2 + 6n` pt before the next gridline (captured as ink 3, 9 and 21 pt for indents 0, 1 and 3, and
15 pt for a `general` number with indent 2).

**Reading order** (`CellStyle.reading_order`: 0 context, 1 left to right, 2 right to left).
**`general` text whose first strong character is right-to-left aligns right whatever the
order**, in every mode (captured: Hebrew with order 0 and with order 1). Its runs are a
right-to-left paragraph (`TextRun.direction`, `rtl`), unless the order is 1, which makes the
paragraph left to right: the "!" after Hebrew moves to the right end (captured). Order 2 on Latin
text changed nothing (captured once, doubtful), so it is not applied. A file's value other than
0, 1 or 2 is read as 0.

**Drawn in HTML** (`backends/html/_text.py`): a run's `font` size is `font.size × scale`; its
rules are `<i class="sm-rule">` elements beside it in its clip window, `TextRule.thickness` high
(1 px for a 1 pt rule at any page scale), a double underline one `sm-double` element with a top
and a bottom border, its lines `TextRule.gap` apart (3 px high for 1 pt lines); a right-to-left run
has `direction: rtl`.

**Other outputs** (decided; each declared in `backends/_support.py`):

| feature | `rich` | text | Markdown | CSV, TSV |
|---|---|---|---|---|
| superscript, subscript | approximated: full size on the baseline | omitted, as other font styles | approximated: plain text | omitted |
| accounting underlines | approximated: the terminal's underline | omitted | omitted | omitted |
| shrink to fit | approximated: at full size, a text too long clipped, a number shown whole | the same | shown: the full text, nothing to shrink | shown |
| vertical justify, distributed | spread in whole lines (as `align.vertical`) | the same | omitted (as `align.vertical`) | omitted |
| reading order | approximated: the terminal's own text direction | the same | omitted | omitted |

### 4.14 Theme fonts, palette, grid color and headings

Captured (Excel 16.115): the theme fonts and the palette (`theme_fonts_palette`), the grid
color and the headings (`headings_grid`), the theme's colors and tints (`theme_colors`, §3.3).
The figures below are for the dark appearance at zoom 100 and 200 unless they say otherwise.

**Theme fonts.** A font with `scheme="minor"` or `"major"` is drawn in the theme's Latin typeface
(`a:minorFont/a:latin`, `a:majorFont/a:latin`) whatever name it stores: Calibri-minor and
Times-New-Roman-minor both draw the theme's Courier New, at its width, and Calibri-major draws
Georgia; a font without a scheme keeps its own name. The reader resolves this when it reads the
font (`_style/font.py`): `Font.name` is the typeface Excel draws, `Font.scheme` and
`Font.stored_name` keep what the file says. **The Normal font follows the theme too**, so the
default column takes the theme font's digits (61 pt for Courier New, against 53 pt for Calibri
11), and so does every width in `excel` mode. A typeface without xlformat glyph tables is
measured in its fallback face where xlformat names one (`font.fallback`), else as Calibri at the
same size, with `font.no_metrics` (§6.2), so such a theme's widths may be approximate; Courier New is measured, and its default column is Excel's 61 pt. Without a
theme, minor-scheme text, the Normal style's included, is drawn in Excel's own default theme's
minor font, Aptos Narrow (the major font is not captured: its stored name); with an empty
typeface the stored name is drawn.
- **Other scripts:** East Asian text in a minor or major font is drawn in the theme's script
  font (`Jpan`: Hiragino Mincho ProN and Hiragino Maru Gothic ProN in the suite), not the system
  fallback (a known deviation). sheetmosaic reads the Latin typeface only, so a page draws
  such text in the browser's fallback for that typeface. A `@font-face` family per theme
  collection with a `unicode-range` per script would draw it exactly (measured equal to a
  fallback list in WebKit); it needs the theme's script fonts in the model and a table from ISO
  15924 codes to ranges, and is not built.

**The workbook palette** (`_colors.workbook_palette`). `styles.xml`'s `indexedColors` replaces
the default palette entry by entry: indices 0 to 7 no longer repeat 8 to 15 (a written palette
that recolors index 10 leaves fill index 2 red). Fill and font colors follow it at 10 and 17; a
font in 0 to 7 keeps the default palette's color (captured at 3, recolored: the fill draws the
workbook's entry, the font the default's, though Excel's display format reports the workbook's;
0 to 7 taken alike, unverified). Excel ignores entries past 64 (a fill in 66 of a list of 70
drew 646464, neither the entry nor sheetmosaic's black: a known deviation); a shorter list keeps
the default for the rest, and an entry that is not a color is black. A `<colors>` without
`indexedColors` keeps the default palette.
Automatic colors (`auto_colors`): indexed 64 is black and 65 white, in a fill, a font and a
border; a font or a border in `auto`, in 64 or without a color is black. An index past the
palette (81) is black in a fill and a font; Excel refuses a file with a border in it, which
sheetmosaic draws black (a named deviation, as a merge inside a table).

**Number-format colors.** `[ColorN]` draws the workbook palette's index `N + 7`; the eight named
colors (`[Red]`, `[Blue]`) draw their default colors whatever the palette (captured,
`theme_fonts_palette`; Excel's `display format` reports palette indices 2 and 4 for `[Red]` and
`[Blue]` instead, so the screen is taken as the truth). The reader gives the sheet the workbook's palette (`Sheet.palette`, the
same palette its indexed fill, font and border colors are drawn in, `None` when the file has none)
and the layout draws a section color through `xlformat.section_rgb` with it. Quoted text and
escaped characters are not section colors.

**The grid color** (`Sheet.grid_color`). `<sheetView defaultGridColor="0" colorId>` draws the
gridlines in the workbook palette's entry `colorId` (teal for index 10 of a palette that makes it
teal); 64, the default, is the automatic gray, and so is a malformed one (`x`). Excel refuses a
file whose `colorId` is 65 or past the palette (99999) (`headings_grid`). The colored gridline is **one
device pixel's worth** of the color, half the default line's 2: Excel anti-aliases it over two
pixels, 0.4 and 0.6 of the color over white (the heavier second at zoom 100, first at 200). A
fill covers it as it covers the gray one; the headings keep their colors. The first
`<sheetView>` is read, as for gridlines.
- **HTML:** a generated class `sm-g-RRGGBB` on the wrapper sets `--sheetmosaic-grid` and draws the
  cells' gridlines 0.5 CSS px wide: one device pixel on a 2× display, as Excel draws it; a 1×
  display rounds it (decided). Measured in WebKit's snapshots: at 2× the line is one device pixel
  in the full color, against the gray line's two; at 1× both are one pixel; over 30 columns every
  line stays within one device pixel of the gray grid's, with no drift. WebKit draws it on the
  first of the gray line's two pixels; Excel's heavier pixel is the second at zoom 100. A sheet
  that hides its
  gridlines draws no grid color.

**Headings.** Excel's heading bands are sheet units at zoom 50, 100 and 150: they scale with the
zoom there, so the page draws them in points like the cells (`backends/html/_headings.py`;
`headings_grid`, Calibri 11 at zoom 50, 75, 100, 150, 200 and 400).
- At Calibri 11 the column band is 21 pt high and the row band `max(22, 4 + 6 × digits)` pt
  wide, the digits of the last row in the window (2 to 7 digits: 22, 22, 28, 34 and 46 pt for 2,
  3, 4, 5 and 7). The page uses the last row it draws (decided: a page shows every row).
- At zoom 75, 200 and 400 Excel's bands have the same shape, `max(minimum, pad + advance ×
  digits)` in screen points, but its digit advance is not a fixed share of the zoom (3, 4, 6, 9,
  11 and 22 screen points at 50, 75, 100, 150, 200 and 400): the row band is up to 6 pt narrower
  in sheet points than sheetmosaic's at 75 and 4.5 pt at 200 and 400 (7 digits; 0.5 pt at 2 and
  3), the column band within 0.75 pt. A known deviation: sheetmosaic scales the zoom-100 bands.
- The bands grow with the Normal font (2 digits, zoom 100): the row band 21, 22, 25, 36, 50 and
  64 pt and the column band 21, 21, 21, 25, 36 and 46 pt for Calibri 8, 11, 14, 20, 28 and 36;
  Aptos Narrow 11 as Calibri 11. Sizes between follow the line through the two nearest, beyond
  them the last segment's, and the digit term scales with the size (all three unverified); the
  bands stay positive at every size Excel accepts (1 to 409 pt).
- Colors: the dark appearance's paper 22, text 255, separators 86; the light appearance's paper
  247 next to the cells (a gradient from 253 at the band's outer edge), text 94 (the darkest
  pixel of its glyphs), separators fading in from the paper to 224,223,221 next to the cells,
  drawn in that color. The size of the headings' text is not captured.
- The headings options do not follow the file's `showRowColHeaders` (`headings.hidden`, §3.7).

**Other outputs** (decided; each declared in `backends/_support.py`):

| feature | `rich` | text | Markdown | CSV, TSV |
|---|---|---|---|---|
| theme fonts | as any font name: omitted | omitted | omitted | omitted |
| grid color | approximated: the column separators in the grid color | omitted | omitted | omitted |

### 4.15 Sheets and the workbook page

Which tabs the strip shows and how a tab color is drawn are captured by the suite `tab_strip`
(Excel 16.115, both appearances, zoom 100). The rules live in `_sheets.py` and
`backends/html/_workbook.py`.

**The sheet list** (`Book.sheets`, a `SheetInfo` per sheet, in workbook order):
- **Kind** from the relationship type of the workbook's `<sheet>`: `worksheet`,
  `chartsheet`, `dialogsheet`, or `macrosheet` (Microsoft's `xlMacrosheet` and
  `xlIntlMacrosheet`). A type that names none is a worksheet.
- **State** from `sheet@state`: `visible`, `hidden`, `very_hidden`; anything else is visible.
- **Tab color** from `sheetPr/tabColor` (xlio's sheet properties), so no cell is read for it.
  Resolved like any color (§3.3); `auto` and no color are `None`, since `auto` draws an
  uncolored tab. When several kinds are given, the one Excel draws, as for any color (§3.3).
  An index or theme number is an `unsignedInt` (`[0-9]{1,9}`, else none); a tint that is not
  a finite number is 0, and one past ±1 is clamped.
- Sheets whose part is missing are left out (xlio does not list them), so `Book.sheets` and
  `Book.sheet_names` agree; a second sheet of one name is left out too.

**Which sheets read.** Worksheets and macro sheets; a macro sheet's cells are cells, and it is
reported (`sheet.macrosheet`, approximated). A chartsheet or dialog sheet raises
`NotAWorksheetError` (a `ValueError`) and is reported at workbook level in `Book.notices`
(`sheet.chartsheet`, `sheet.dialogsheet`). Hidden and very hidden sheets read by name.
**The default sheet** is the active one (the first `workbookView`'s `activeTab`, an index into
the workbook's own `<sheet>` list) when it is a visible worksheet or macro sheet; else the first
visible one; else the first readable one, hidden or not; with none, `NotAWorksheetError`.

**The tab strip:** Excel shows the visible sheets only, in file order; hidden and very hidden
sheets have no tab. An inactive colored tab is filled solid with the color, its name white on a
dark color and black on a light one: white up to a Rec. 601 luma of 113, black from 170, and
sheetmosaic's edge at 128 is unverified between. The active tab is a vertical gradient from near white to a light tint of the color (two
samples fit 10 % and 40 % of the color mixed with white, an inference), with bold text in
Excel's own green (`#278452`), not the file's color. Each inactive tab is 72 × 20 pt, 7 pt apart,
the active one 78 × 22 (21 in the light appearance).
`showSheetTabs`, `firstSheet` and a tab's platform shape are window chrome with no counterpart
on a page and are not read.

**The workbook page** (`render_workbook`, `sheetmosaic view --all-sheets`): one HTML page, an
option; one sheet per page stays the default everywhere.
- A `<section>` per tab, then a `<nav>` of tabs, one per visible sheet in workbook order (with
  `hidden_sheets=True` hidden and very hidden ones too, in italics, titled with their state). A
  worksheet's section is the `html` backend's sheet; a chartsheet's or dialog sheet's says that
  it is not shown. The strip is below the sheets, as in Excel's window; `tabs="top"` draws it
  above them.
- **Ids by position, not by name:** a sheet's section is `sm-<n>`, its position in the workbook
  from 1, and a cell a link goes to is `sm-<n>-<cell>`, so ids are unique on the page and no
  file string reaches an id or an `href`. A one-sheet page keeps `sm-<cell>`.
- **Without script.** A tab is a link to its section. In a browser with CSS's `:has()`, a
  section shows when it is the URL's target or holds it, and the active sheet's when none is;
  the shown section's tab takes the active style. Elsewhere every section shows, one after
  another, and the active sheet's tab is the active one. The page's first section is the active
  sheet's (`activeTab`) when it is a visible sheet on the page, else the first tab's.
- **Links across sheets work:** a `location` naming a cell of another sheet on the page, drawn
  there (not in a hidden row or column, inside the used range), goes to `#sm-<n>-<cell>` (a
  merge's first visible cell), and the census counts it as `link.internal`. A link to a sheet
  not on the page, a cell not drawn or a defined name stays `link.elsewhere`.
- **Generated classes** (`sm-f-`, `sm-b-`) carry a per-sheet tag (`sm-f-a-`, `sm-f-b-`, ...), so
  two sheets' rules do not collide in the one stylesheet.
- **Notices:** each sheet's as for `render`, without `sheet.tab_color` (drawn); then the
  workbook's: the chartsheets and dialog sheets on the page, and `sheet.hidden` (omitted, option)
  for the hidden sheets left out, with how many are very hidden. The default is one
  `NotShownWarning` per sheet with something to report and one for the workbook.
- **Cost:** every sheet is read and laid out before the page is written, since a link gives an
  id to a cell of another sheet; `max_cells` bounds the page's cells, every sheet's together.
- **Options stay orthogonal:** `hidden_sheets` (`--hidden-sheets`) is about sheets, and
  `show_hidden` (`--hidden`) about rows and columns, as for `Sheet.layout`.

**Other outputs** (decided): text, `rich`, Markdown, CSV and TSV have no workbook page and draw
one sheet; `--all-sheets` refuses any `-t` other than `html`. In a one-sheet render of any
output a tab color is `sheet.tab_color`, omitted with reason `option`: only the workbook page
draws tabs. `sheetmosaic view --list` prints each sheet's name, and its state and kind when it is
not a visible worksheet; `serve` stays one sheet per page and marks a chartsheet or dialog sheet
in its sheet list instead of linking it.

### 4.16 Rich-text runs

The rules here are captured by the suite `runs` (Excel 16.115, zoom 100), except where marked;
its known deviations are named below. The code is `_read.py`
(reading),
`_runs.py` and `_excel.py` (layout), `backends/html/_text.py` and `backends/markdown.py`.

**Reading.** A cell's string can hold runs, each with its own font (`<r>` with `<rPr>`), in a
shared string (where Excel writes them) or an inline one (what openpyxl writes). xlio gives both
with `Sheet.cells(rich=True)`: each run's text and its `xlio.Font`, or no font for a run without
properties. A string holding a `<t>` before runs, which the schema allows and Excel does not
write, reads as Excel keeps it: the `<t>` a first run in the cell's font, each run with its own
(`runs`); xlio refuses a `<t>` after a run, as Excel refuses the file.

**The model.** `Cell.runs` holds the runs as `TextSpan`s (text and fully resolved `Font`), and
`Cell.value` their text joined; escapes (§5.6) are decoded in each run. Adjacent runs in one font
are joined, empty ones dropped, and a text whose every run is in the cell's font has no runs
(`None`). **A run without properties takes the cell's font; a run with properties takes nothing
from it** (in a 16 pt red cell, a run whose properties hold only bold is drawn 11 pt and
black): what its properties leave out is the default, and a missing name or size the Normal
font's (captured under an Arial 14 Normal font).

**Layout** (`excel` mode). The text is measured run by run, each in its own font at its drawn
size, for spill, `####`, wrapping, shrink to fit and alignment:
- **Widths add per run** (a bold 16 pt run in an 11 pt text ends 15 pt further,
  166 pt past the cell's right edge against 151, and spills one column more).
- **Each line takes the height of its largest run** (one 20 pt run in an 11 pt cell fits
  the row to 26 pt, as a 20 pt cell, and the small runs sit on the large run's baseline). Wrapped
  lines are each their largest run's row height plus 1 ("aaa" / "BBB" / "ccc ddd" with "BBB" at
  20 pt is 16 + 27 + 16 = 59 pt; at 28 pt, 70 pt, as captured). The baseline at 20 pt is 5 pt
  above the cell's bottom, as for a 20 pt cell (§3.6); the last of wrapped lines sits on its own
  line's bottom, not on a larger run of an earlier line (`runs` C8, C10 and C12). Wrapped lines are drawn their largest
  run's line pitch apart, the point each adds to a fitted row lying below the last.
- A fitted row counts its runs' fonts and the cell's own, even when every run is smaller: 9 pt
  runs in a 20 pt cell fit the row to 26 pt. Where Excel places the small runs in that row is not
  modeled, a known deviation (`runs`, C14): their baseline is 8 pt above the bottom, sheetmosaic's 5
  (the cell font's).
- **Superscript and subscript runs** follow §4.13 (rows of 17 pt, as whole cells),
  each run raised or lowered on its own; the cell's own font counts only through the runs that
  take it.
- Underlines and strikethrough are drawn per run; an accounting underline under text spans the
  cell once, under its last line, whichever runs have it (`text_style_more`: three wrapped lines
  draw one rule).
- `fill` repeats the runs; justified and distributed words keep the runs they cut.
- The number format's section color replaces each run's color, as it replaces a cell's (`[Red]@`).
  Under a one-section format such as `[Blue]General`, text takes the section's color too, runs
  included, as Excel draws it (`runs`, case J28). A text section that adds characters (`@" more"`) shows other text, which is drawn
  in the cell's font.

A `TextRun` of a cell with runs carries `spans`: each piece of its line as a `TextSpan` with its
width, drawn size (`scale`) and baseline shift; the run's own `scale` is then the level of shrink
to fit alone.

**HTML.** A run with spans is the positioned run of §7.3, in the font of its largest span, with a
nested span per run. **Each nested span has `line-height: 0`**: measured in WebKit, a 20 pt nested
span in the default way grows the line box and moves the baseline down 10 px, and with `line-height:
0` the baseline stays where §7.3 puts it, which is what Excel draws (the 20 pt run case).
Superscript and subscript spans are moved by a relative offset in whole pixels, never
`vertical-align`, which moves the baseline too. The run is fitted as a whole (§7.3): one horizontal
scale from the spans' own widths, each in its drawn face, to Excel's width for the run; past the
squeeze limit every span is made smaller by the same ratio. A rule takes its run's color. A run with spans always keeps its
clip window.

**Other outputs** (decided; each declared in `backends/_support.py`). The census counts a cell
with runs as `text.runs` and under each font feature its runs use, so an output that leaves out
bold reports a bold run too.

| `rich` | text | Markdown | CSV, TSV |
|---|---|---|---|
| approximated: drawn in the cell's font, since characters mode keeps one font for each cell's text | omitted | with `emphasis=True` each run's bold and italic as `**` and `*` (shown); otherwise omitted | omitted |

**Phonetic guides** (`rPh`, `phoneticPr`) stay out of scope and reported (`text.phonetic`).

### 4.17 Rotated and stacked text

`textRotation` is 0 to 90 degrees counterclockwise, 91 to 180 for −1 to −90 (stored as
90 − angle), and 255 for stacked text (ECMA-376 §18.8.1). It is read into `CellStyle.rotation`
(−90 to 90) and `CellStyle.stacked`. The rules are captured by the screen suite `rotation`
(`tests/captures/rotation.tsv`, Excel 16.115; Calibri 11 unless a case sets a size, zoom 100,
"Rotated text here" 77 pt wide upright, 53 pt columns).

**Angled text** is one line turned about the start of its baseline (`TextRun.angle`). Excel's ink
boxes match a rigid rotation of the upright box (captured: 45°, 58.5 × 57.5 pt against 59.7 ×
59.7 computed).
- **Placement:** the line's box (its width, from the descent to the ascent of the line metrics of
  §3.6), turned, is placed by its upright bounding box. General text goes left for 1 to 89
  degrees and −90, and right for −1 to −89 and 90 (captured at 15, 30, 45, 60, 75, 80, 85, 89 and
  their negatives, 90 and −90: the switch is exactly at ±90). Left and right use insets of 3 and 4
  pt, fitted to the capture: every captured ink edge is within 1.1 pt. Center centers the box on
  the cell (captured at 45°); right puts it against the right inset (captured at 45°). An indent
  moves the box in by one indent a level, three spaces of the Normal font (captured under
  Calibri 11: 12 pt for 2, left and right). Fill, justify and distributed do not switch sides at
  ±90° as general does: they are placed as left at positive angles, 90° included, and as right
  at negative ones, −90° included, but distributed text at 90° and −90° is centered (captured, `rotation` at 45°, `rotation_more` at 15°, 75°, −45° and 90°,
  `rotation_placement` at 30°, 60°, 85°, −15°, −75° and −90°: across within 1.5 pt but for fill
  and justify at ±90°, 1.55 pt, distributed at 90°, 2.0 pt, and right placement at −15°, 1.9 pt,
  known deviations). Bottom-aligned angled text sits 1.2 to 4.4 pt higher in Excel at 30° to 85°
  and −75° to −90°, as for a merge across at 45°: a known deviation without a rule yet.
- **Vertical:** bottom puts the box's lowest corner on the cell's bottom, top its highest 3 pt
  below the top (`TOP_DROP`, less where the row has less room), center centers it (captured in a
  90 pt row at 45°). The drop is captured between slanted sides, where the text's height moves
  it across (`rotation` at 45°, `rotation_more` at 30°, 60°, 75° and −45°: within 1.5 pt, where
  without it they were 2.5 to 19 pt off), and without borders (`rotation_placement`: 15° to 75°
  in 90 pt rows and 10° in a 30 pt row, within 1.4 pt in height). Between sides at 15° to 20°
  and at 50° it lies 1.5 to 2.1 pt across from sheetmosaic's, a known deviation. A box taller than its row
  stays bottom-aligned and is clipped at the row; nothing is drawn in the row above (captured,
  a 15 pt row at 45° and 90°).
- **Spill:** angled text spills into empty neighbors as horizontal text does (§4.1), by its box's
  extent: right for positive angles, left for negative ones, both when centered (captured).
  Fill does not spill: its line stops at the cell's edge (captured, `rotation_more` at 15° and
  −45°, where Excel's ink ends about 2 pt past the edge, a known deviation).
- **Fitted rows:** a row Excel fits grows to `W·|sin θ| + S·|cos θ| + 7` pt, to the nearest
  point, with `W` the text's width and `S` its font size. Captured over three lengths, four angles
  and four sizes: with xlformat's tables measured at each size, rows at 15 to 75° are within 2 pt
  at every size (the median 2 pt short at 20 pt), and upright text's ink ends within 0.8 pt.
  Exactly 90° is a path of its own: the row is `W + max(0, ⌊W/30⌋ − 2) + 7 + 2·⌊(S − 9)/8⌋` pt,
  `W` in whole advances, at most 409.5. Past 90 points of text the row gains a point every 30,
  though the 90° ink equals the upright ink (captured, `upright`). −90° takes the same path. The
  row is at least the Normal font's (15 pt at Calibri 11), not the cell font's: "i" at 20 pt
  fits 15. Captured (`row_height_fitted`, group `turned`, and `rotation`): at every size
  xlformat measures (9 to 12, 14, 16, 18, 20, 24), three texts and one-glyph runs of 1 to 40,
  every row at 90° and −90° matches exactly, where `W·|sin θ| + S·|cos θ| + 7` was short by up
  to 9 pt, and so does every row at the other sizes from 13 to 36, where xlformat measures `W` by
  its per-glyph rule. Below 9 pt the pad is 5, as the formula gives (`row_bottoms` group
  `labels`: 5 to 8 pt, 38 pt at 5). Turned text in a merge does not count for a fitted row, merged
  across columns or rows, wrapped or not (`labels` and `windows/row_labels`: the Normal font's
  15 pt on both platforms). The 90-degree row is autofit's width of the text, xlformat's
  `autofit_width` under the Normal font, on both platforms: on the Mac it equals the formula
  above (`row_height_fitted` group `turned`, 527 of 527 rows), on Windows it is in whole pixels
  (`windows/row_labels`: 8, 9 and 11 pt exactly; 5 to 7 pt, below the 11 ppem where xlformat
  measures Windows widths, and the 45-degree row, whose rule runs in points, are known
  deviations).
  Which text a turned row counts is captured too (`turned_blanks`, 328 rows a platform): the text
  the cell shows, the blanks of `?` digits and of `_x` pads as spaces, so not
  `FormattedCell.autofit_text`, by which a column's autofit counts them as the digits and
  characters they stand for (it misses more than half of the rows at 90°, by up to 39 pt). Below
  90° the blanks at the text's end are left out: `0.????` over 5 at 45° fits as `5.`. A tab, a line
  feed and a carriage return are not drawn but count, each by its width in the face (xlformat's
  `text_width`: a space on the Mac, a box of the face's own on Windows). At 90° and −90° every row
  matches on the Mac and all but three on Windows, a pixel short (a long text whose undrawn
  character takes it past one more step of autofit's bonus); at 45° the rows are within 2 pt on the
  Mac and 3 pt on Windows. Rich text takes the same rule (unverified, no capture in this repository
  yet).
- **Wrapped angled text** (wrap, justify or distributed) wraps along the turned direction: a line
  holds what a fitted row of this height would, `W·|sin θ| + S·|cos θ| + 7 ≤ h`, with a word joining
  a line only if the space after it fits too (§4.7); the lines step one font line (15 pt at Calibri
  11) toward the descent side, each placed in height on its own by the vertical alignment, so
  bottom-aligned lines all end on the bottom inset and at 45° stand `pitch / sin θ` apart across the
  row; the whole is placed across the cell as one box, or between slanted sides by its first line;
  the row is not fitted (captured, `turned`: 45° in 30, 60 and 120 pt rows, 15°, 75°, −45° and 90°
  in 60 pt, justify, distributed and inside four borders; ink edges within 1.5 pt, median 0.4, but
  1.7 at a second line's end at −45°). Justified and distributed lines are not spread (their ink
  matches plain wrap at 45°), and distributed is placed as left (captured at 45°). At 45° in a 15 pt
  row every line holds one character, about 21 pt apart; Excel also gives a space its own line
  there, which sheetmosaic drops (a known deviation). Stacked text is still drawn on one line when
  wrapped, and reported (`text.stacked_wrapped`).
- **Values show in full:** an angled number is neither `#` nor General shortened to the column
  (captured: 12345678901 at 45° and 90° in a 53 pt column); the layout formats an angled cell
  without its column's width.

**Stacked text** draws one upright character a line, a font line apart (captured: 15 pt at
Calibri 11). Each character is centered on one vertical axis: for left and right alignment
`1.43 + 0.758·S` pt from the near edge (`STACKED_AXIS`), for center and general the cell's
middle. Captured (`rotation_placement`: "Abc" at 9 to 36 pt and "WiW" at 11 and 20, left,
right and center; `rotation_more` at 11 pt): every line's ink center within 1.3 pt of its
character's center (96 lines, median 0.3). Calibri in a 120 pt column only; other faces and
column widths are unverified (no capture in this repository yet). The lines are placed by the vertical alignment as wrapped lines are, clipped at
the cell. A fitted row grows to a line a character plus 2 pt (captured: nine cases of 3 to 8
characters at 9, 14 and 20 pt, all exact).

**Borders of angled text slant.** Excel slants the left and right borders at the text's angle
into a parallelogram whose bottom edge is the cell's: at a height `y` above the bottom, a border
lies `y·cot θ` right of its upright place (captured at 15°, 45° and −45°, at 25 % and 75 % of the
row; 90° and −90° stay upright). Any side border makes the text move as with all four, top and
bottom alone included; a fill alone does not (captured).

**Text between slanted sides** is laid out as in an upright cell turned with it: the sides run along
the baseline, the side the text's ascent faces is that cell's top and the other its bottom
(captured, 46 cases: 5° to 85° and −15° to −75°, rows of 15 to 120 pt, columns of 4 to 20
characters, three lengths, left, center and right, top and center, 20 pt, indent 2). Text aligned
toward the ascent side (left at positive angles, general included; right at negative ones) keeps its
ascent 2 pt inside that side, measured across the line; text aligned toward the other side keeps its
descent 1.5 pt inside it; centered text centers its line box between them; an indent moves the text
horizontally by `n` indents of three spaces of the Normal font (6 pt each under Calibri 11). How high the text sits is as without borders. None of row
height, column width and length changes it. Against the capture, with each end letter's own height,
the ink edges lie within 1.5 pt across the line (median 0.6) but for three cases: top alignment at
15° in a 45 pt row (2.1, `rotation_more`, a known deviation), −60° (1.9; the
unbordered placement is 1 pt off at that angle) and 20 pt (1.7; the insets are fitted at 11 pt). At
20 pt Excel's wider text (xlformat's tables, the `upright` cases) puts the far edge up to 4.7 pt
further. At negative angles left, center and right are the mirror of the positive angles at −45°
(`rotation_more`); left at −75° is placed elsewhere in Excel, a known deviation. The right side lies one
column width right of the left side (the measured gaps, 56.5, 54.5 and 54 pt at 15°, 45° and 90° in
a 53 pt column, are that width plus a 1 pt line's run across a row, `1/|sin θ|`); the top border
lies along the cell's top edge, shifted `h·cot θ` with the box, over the neighbors' cells, and the
gridlines stay (seen in the captured window).

The layout records each unmerged angled cell's own sides as `SlantedBorders` (`shift_pt` is `h·cot
θ`), takes them out of the upright grid, where a neighbor's own side on a shared edge is still drawn
(a known deviation: Excel does not draw a neighbor's thick side there as sheetmosaic does,
`rotation_more`), and keeps the columns the box reaches, as for spill, within the columns the layout
adds for spill; HTML draws the four sides as lines in one SVG, clipped to the sheet, and the text
between them as above. Against the capture, each side's center lies within 1.05 pt of Excel's,
measured across the line (at 15°; 39 cases from 5° to 85° and −15° to −75°, rows of 15 to 120 pt,
columns of 4 to 20 characters, every alignment and size captured). A merge's borders stay upright
and its text is placed as without borders, a known deviation (`rotation_more`: Excel places it
elsewhere, across and down), reported as `border.slanted` (approximated);
an unmerged cell is drawn as captured and not reported.

**HTML** turns the run with `transform: rotate()` about the start of its baseline, and its
underlines and strikethrough with it; the clip window stays upright. Measured in WebKit with neither
Calibri nor Carlito installed, the captured cases' ink lies within 2.5 pt of Excel's at both ends;
the larger differences are at the far end, where the fallback font's width differs (§7.3). **Other
outputs** draw angled and stacked text horizontally (`text.rotation`, `text.stacked`, approximated
in `rich` and text, omitted in Markdown and CSV, which show the full text).

### 4.18 Sheet view and page layout

**Read.** The first `<sheetView>` gives `Sheet.view` (`SheetView`, `_read_view.py`):
the saved zoom (`zoomScale`, 100 when absent; a value not whole, or not a number, is 100, as
Excel opens it; a whole one is kept past Excel's zoom control's 10 to 400, as Excel opens and
draws a sheet at 5 and 401, `freeze_view`, within 1 to 1000, a bound of sheetmosaic's own against
crafted files (wider zooms not captured), 100 past it;
the `zoom=` override keeps 10 to 400, the range of Excel's zoom control), `showZeros`, and a frozen pane's rows and columns (`ySplit`, `xSplit` of a pane
whose state is `frozen` or `frozenSplit`) from the view's top-left cell; a `split` pane is kept
as its state only. The sheet's defined name `Print_Area` (reserved, local to the sheet) gives
`Sheet.print_areas`,
its ranges in file order (`_page.py`): parts split at commas outside quoted sheet names, each
`sheet!range` with `$A$1:$C$5`, `$A:$C`, `$1:$5` or one cell; a part with `#REF!`, on another
sheet, or not a plain range (a formula) is left out and named in `Sheet.print_area_problem`.
`rowBreaks` and `colBreaks` give `Sheet.row_breaks` and `Sheet.column_breaks`: a `brk id` counts
boundaries from zero, so `id="10"` falls below row 10; only manual breaks (`man="1"`) are kept.

**What Excel's Normal view draws** (`freeze_view`, zoom 100 and 200, dark and light):
neither the print area nor page breaks; a frozen pane as a line one screen point wide, gray 155,
over borders and fills, with the frozen rows and columns kept in place while the rest scrolls;
with `showZeros="0"`, an empty cell where a value shows as zero, which still blocks spill. So a
print area, print titles and page breaks are not reported: a sheet with them is shown as Excel's
Normal view shows it, and `--strict` passes.

**Hidden zeros.** Under `showZeros="0"` the layout formats with xlformat's `show_zeros=False`: a
value equal to 0 under a format of fewer than three sections shows nothing, a format with a zero
section shows it, and only the stored value counts (0.4 under `0` shows `0`); captured by
xlformat on Excel 16.115 under Microsoft 365. The cell stays a number, so it still blocks spill.

**The zoom** (HTML; `backends/html/_table.py`, `Page.zoom`). The default is the zoom saved with
the sheet, as Excel opens it (decided); `HTMLBackend(zoom=)` overrides it with any whole percent
Excel's zoom box takes, 10 to 400. A sheet point is `4/3 × zoom/100` CSS px: cells, text, fills,
borders' positions and the headings' bands scale, and so do font sizes (the headings' through
`--sheetmosaic-zoom`). What Excel keeps in screen points stays in CSS px: gridlines (§4.14), border
lines and pattern tiles (§4.12), underlines (§4.13) and the outline's gutter and symbols (§4.11),
each captured identical at zoom 100 and 200. Excel lays out every zoom in whole screen pixels
(at 200 % it wraps at 47 pt where 100 % holds 48, §4.7); the page scales the zoom-100 layout
instead, so such differences are not reproduced (decided; zooms 75 to 125 are to be captured to
measure them). The other outputs have no zoom; the zoom is window state and never reported.

**Frozen panes** (HTML; `backends/html/_panes.py`). A `frozen` or `frozenSplit` pane splits the
sheet before row `top_left + frozen_rows` and column `top_left + frozen_columns`. **The saved
scroll position is not followed** (decided): the view's and the pane's top-left cells say where
the window was scrolled, which is the viewer's state like the window's size, not content, and
sheetmosaic does not start an unfrozen sheet at its saved top-left cell either; so every row and
column of the range is drawn, and those before the split are frozen. A split outside the drawn
range freezes nothing. The freeze line is one CSS px of `#9B9B9B` over fills, borders and text,
across the sheet below the frozen rows and down it after the frozen columns. With `freeze="panes"`
(the default on a whole page) the sheet is drawn once and its frozen rows, columns and corner again
as copies holding only their own rows or columns, the runs of later cells that reach into them
and the fill and border boxes that start in them, stacked over it in one grid cell and held by
`position: sticky`; copies carry no ids. On `bench/html_size.py`'s `features` sheet frozen at
B2 (`... features frozen`), the page is 7 % larger (36.2 against 33.8 MB). This
is CSS layout, not interactivity (no script, no hover; a browser without sticky positioning shows
the static drawing), measured in WebKit: scrolled by (600, 900), the row copy stays at the top and
follows the sheet sideways, the column copy stays at the left, the corner stays put. With
`"static"` (the default in a fragment, whose host decides how it scrolls) only the lines are
drawn. A frozen pane is not reported; the other outputs have nothing to draw for it, as a printed
sheet has none (a choice). A split pane is reported (`view.panes`).

**The print area** (every output; `render(print_area=True)`, `view --print-area`, `serve`'s
`?print_area=1`; `Book._print_area_sheets`). Off by default, since the Normal view shows the whole
sheet (decided). When on, each range of the print area is read as a sheet of its own, in the
file's order, as Excel prints each on its own pages (decided: one block per range, not their
bounding range); a range of whole columns or rows is cut to the used range before `max_cells` is
checked (a `$A:$C` area is otherwise 3 million cells). Blocks are separated by a blank line, an
empty record in CSV and TSV; HTML draws them in one page, each a `<div class="sm-area">` with its
own fill and border classes. The blocks' notices are merged (`_notices.merge`): equal ones
kept once, those of one kind about cells joined into one with their counts added; the page lists
them after the last block. A sheet without a print area is shown whole, without a notice; a
part left out (`print_area_problem`) is reported only with the option (`print.area_unusable`).

**Page-break marks** (HTML; `HTMLBackend(page_breaks=True)`, `view --page-breaks`). Off by
default, as in the Normal view (decided). When on, each manual break inside the drawn range is a
solid line 3 CSS px wide of `#0000D0`, centered on the gridline before the first drawn row or
column after it (a break below a hidden row falls before the next drawn one), screen-sized like
the freeze line and drawn with it over everything else, in the frozen copies too. The look is
that of Excel's page break preview (`freeze_view`). The other outputs draw nothing
and report nothing for breaks.

### 4.19 Filter and sort buttons

**Read** (`_read_filters.py`, from xlio): the sheet's `autoFilter` and each table's (a table
with a header row), as `Sheet.autofilters` (`AutoFilter`, `FilterColumn`, `SortCondition`).
Excel does not apply the criteria on opening: the rows the file saved as hidden are what shows
(`filters_more`), so the criteria matter only for the button. A column's `colId` counts from the
range's first column; one past the range is left out.

**Drawn** (the screen suites `filters` and `filters_more`, Microsoft 365 16.115, zoom 100 and
200, capture the glyphs, the hidden buttons, merged, empty and hidden headers and the sizes,
`tests/test_filters.py`, `tests/test_suite_filters_more.py`):
- one button per column of the range's first row, merged or empty header cells included, each at
  its own column's cell (a header merged down into the data keeps it on the header row); none
  where the column's `hiddenButton` or `showButton="0"` is set (they draw alike), none for a
  table without `autoFilter`, none on a hidden column or header row;
- a range read that cuts the header row keeps the buttons of the header cells inside it; one
  without the header row draws none, as `range_edge` cuts the rest;
- six glyphs, one for each state: plain; filtered, whatever the criteria; sorted up and sorted
  down, an arrow on every sorted column; filtered and sorted up, and filtered and sorted down,
  the arrow with the funnel (captured). A sort by cell color, font color or icon draws the arrow its
  order gives (captured: cell color descending, font color and icon ascending). A left-to-right
  sort (`columnSort`) draws no arrow, though Excel refuses the file, inside the sheet's
  `autoFilter` or in a table (`filters_more`; a named deviation, as a merge inside a table). The
  sheet's `sortState` counts inside its `autoFilter`, not beside it; a table's counts beside its
  `autoFilter` (`filters_more`, `filters`);
- a square of min(row height × zoom, 17) screen points, its right edge on the cell's right
  boundary, filling the row down to its bottom gridline, or 1 screen point above it when the row
  is taller (captured: top 12 in a 30 point row); drawn over the header text; screen-sized, so it
  does not scale with the zoom (HTML: 4/3 CSS px a screen point, as the outline gutter, §4.11);
  face a gradient from 254 to 245 gray, outline 1 screen point of black at 40 % over whatever is
  behind it.

The layout marks each header cell with its glyph (`RenderedCell.button`, `_pass_buttons.py`);
each output draws it at its own size.

### 4.20 Tables and table styles

**Read** (`_read_tables.py`, from xlio): each table part as a `Table` (`ref`, header and totals
row counts, its `TableStyleInfo`), and the styles the tables name as `TableStyle`s, the
workbook's own first and then Excel's 60 presets, which xlio ships with Ecma's notice. Each
element's `DifferentialFormat` keeps only what its `<dxf>` sets; its colors are resolved through
the workbook's theme, and a solid fill takes the `bgColor`.

**Captures:** the screen suite `tables` (`tests/captures/tables.tsv.gz`, Excel 16.115, Microsoft
365, zoom 100; `tests/test_table_captures.py`): each table cell's display format, read exactly,
and the device pixels across its edges, for Excel's 60 presets under the default theme, eight
under a second theme, a workbook style of all 13 elements in order, thin later lines against a
thick earlier one, stripe sizes, a hidden row and a hidden column inside stripes, each style
option alone, a table without a header row, and the cell's own fills, fonts, font colors and
sides over a table, with the Normal style's font in eight colors. 2,724 cells and their edges
agree with the rules below; one file Excel refuses, a merge inside a table, is shown (below).

**Stacking** (`_dxf.py`): the formats that apply to a cell stack in order, a later one's
property winning (fill, font color, bold, italic, underline, strikethrough); the cell's own style
lies over them property by property, winning where it differs from the Normal style: a fill, a
font color other than the Normal style's font color as the file states it (so with Excel's
default Normal font, theme 1, an automatic color or a font without a color is the cell's own and
draws black over a white header, while a Normal font without a color, automatic, tinted or red
lets the table's color through cells in that font), bold, italic, underline or strikethrough
set. Its own border sides replace the formats' sides one side at a time; the font
name and size are always its own. A cell with nothing beneath it keeps its style object.

**The layout pass** (`_pass_tables.py`, before the cells, since a table's bold changes text
widths and spill). Each table with a
style found among `Sheet.table_styles` lays its elements over their regions, in ECMA-376's order:
the whole table; column stripes over the data rows, banded from the first column; row stripes
over the data rows, banded from the first data row; **both count visible rows and columns
only**, `size` rows
of the first stripe and then of the second (one row when the second has no element); the last
and the first column whole; the header and totals rows by their counts; the corner cells only
with their column's flag. Each stripe band is a region: a region's outer sides lie on its
outline and its `horizontal` and `vertical` sides on its inner boundaries. **A later element
wins per edge segment, whatever the line's weight**; a cell's own side facing a segment, from
either of the two cells, replaces the table's line there, and between the cells the borders pass
then applies §4.12's rule. A table without style info, without a name, or naming a style that is
neither the workbook's nor a preset draws nothing, as Excel draws it (group `unknown`). Which
font colors count as the cell's own is decided from the file's font records: the reader keeps
the styles whose font color is the Normal style's, and a position without a `<c>`, which shows
the Normal style, counts as one of them.

The result is `RenderedCell.display_style`, what Excel's `Range.DisplayFormat` reports: the
cell's own style with the table's stacked beneath it, the very `cell.style` object where nothing
stacks, and one shared object for every cell with the same style, formats and sides. The cell
pass lays out from it (fonts, fills) and the borders pass, the HTML fill layer and the census
read it; `RenderedCell.fill`, `font` and `color` follow it. A merge inside a table makes Excel
refuse the file (group `merge`); sheetmosaic shows it, the merge in its anchor's own fill, a
table's beneath it not stacked. A sheet without tables pays one empty check.

**Outputs.** No output has code of its own for tables: each draws `display_style` through what
it already draws, and the census counts the displayed style, so what an output cannot show of a
table is reported under the codes of what it draws (`fill`, `font.bold`, `font.color`,
`border`). HTML draws all of it; rich draws the bold and approximates the fills and colors;
text, Markdown, CSV and TSV report them. There is no `table` notice: a table's filter buttons
are `filter.buttons` (§4.19).

**Pivot tables.** A pivot table's style is painted the same way, in the same pass
(`_pass_tables`), from xlio's map of the table as stored (`PivotTable.regions`: each cell of its
location and page fields, the style's elements that cover it, lowest first) and its style, the
workbook's own or one of Excel's 84 presets, read as a table style's (`_read_tables.read_pivots`,
kept privately on the sheet as `_pivot_model.PivotPaint`). Each element's cells are split into
rectangles, each a region whose outer sides draw on its outline and whose inner sides draw
between its cells; the elements are laid in xlio's order (`PivotCellRegion.ORDER`, captured on
Windows), which differs from ECMA-376's in three places (column stripes under row stripes,
stripes under `firstColumn` and `headerRow`, `firstColumn` under `headerRow`): where two
regions meet, the later one's side wins. A side an element sets to no line (`style="none"`)
takes away the line an element below drew there (a header row's `none` verticals over the
whole table's). Against `pivot_styles` (eight tables in each of four windows, both platforms
identical): every cell's fill, font color and bold and every edge no text crosses as Excel
draws them. xlio maps no further than the lines a table stores and refuses header offsets past
its location (a table it refuses paints nothing); what its stored lines one way times the other
could still ask for is bounded here: no larger than the range read or a million cells
(`_read_tables._mapped`), else the table paints nothing. A pivot table's
own formats (`<formats>`, pivot areas) are laid into its cells' styles by a refresh, and Excel
shows the cells' styles on opening, whatever the formats say, on both platforms
(`pivot_formats`: a format filling the values red, which no cell carries, draws no red; a value
cell with a green fill of its own draws green): the layout reads the cells' styles and leaves
the formats out. A pivot table's conditional formats are not applied yet, and its field buttons
are not drawn.

### 4.21 Conditional formats

The reader gives a sheet's rules as `Sheet.conditional_formats`: each `ConditionalRule` with its
priority (lower wins; a rule the file gives none comes after the others, in file order), type,
`ranges` (whole columns and rows included), `stopIfTrue`, formulas, `cellIs` operator and format, a
`DifferentialFormat` holding only what the rule's `<dxf>` sets, font size, sub- and superscript,
number format and horizontal alignment included. Rules come from xlio, which joins a rule with its
Excel 2010 (`x14`) half and reads that extension only under the URI Excel reads, compared exactly.
Only the rules whose areas touch the range read are kept. `status` says whether sheetmosaic computes
the rule: `cellIs` rules, with their operators as the file spells them, and the types whose
stored formula decides where they apply are computed through xlrecalc's
`ConditionalFormula.from_rule`, which follows that formula and keeps the type's own semantics
where they differ: `expression`, and the text (`containsText`, `notContainsText`, `beginsWith`,
`endsWith`), blank and error rules, whose
attributes Excel does not follow (a `containsText` rule whose formula is `TRUE` marks every cell);
then `applies` on each cell, with the platform and regional settings the sheet is read with.

A `timePeriod` rule is decided by its period (`ConditionalRule.time_period`), not its formula
(`today` with the formula `FALSE` marks today), in `_cf_period`: a number's whole days against
today, the system's date as `_cf_period.now` reads it, the clock recalculation on opening is given
too (`xlrecalc.Loader(now=)`); weeks Sunday to Saturday whatever the region (captured in Germany's,
whose settings start the week on Monday: `regional_cells_de`), `last7Days` today and the six
days before; text, logicals, blanks and errors never in a period.

A `colorScale` rule (`ConditionalRule.color_scale`, a `ColorScale` of `Cfvo` stops and their colors)
is computed in `_cf_scale` over the numbers of its areas, all of them read together (text, logicals,
blanks and errors take no color and change nothing): stops at the minimum, the maximum, a `num`, a
`percent` of the way between them, a `percentile` (`PERCENTILE.INC`) or a `formula`; a stop's
formula is evaluated once for the rule by xlrecalc's `ConditionalFormula.cfvo`, at A1 with its
relative references measured from the rule's top-left corner, a text, error or logical result
drawing no scale, and a `percentile` stop whose formula holds an operator drawn as the lowest value
(xlrecalc's capture
[`cf_cfvo`](https://github.com/sheetmill/xlrecalc/blob/514b837ef2bbcbf52c4a3e8423ac56c50d2a608a/tests/captures/cf_cfvo.tsv),
both platforms); the stops' values sorted, the colors keeping their places; a number at or past an
end stop in its color, equal numbers all in the last; between two stops each channel `a + trunc((b −
a)·t)`, `t` the share of the segment taken from the number's share of the whole scale, in floating
point (`cf_scales`: 0.6 of a three-color scale's way gives `t` = 0.19999999999999996, and a channel
stepping by 45 moves 8). The color is the cell's fill property, competing with a format's fill by
priority. A scale whose areas reach past the range read is not computed unless the range read holds
the used range.

A `dataBar` rule (`ConditionalRule.data_bar`, a `DataBar`) of Excel 2007's form, without the
extension's half, is computed the same way, its two stops as a scale's: a number's place between
them, clipped to them and half way when they are equal, takes the bar from `min_length` to
`max_length` percent of the cell's bar room (`RenderedCell.data_bar`, a `DataBarDraw` of that share,
its color, gradient and priority); text, logicals and blanks take none, and only the
highest-priority bar on a cell is drawn. `_conditional_model.bar_box` places a bar as Excel does on
each platform (`cf_bars`, both platforms): two units in from the cell's left and top edges, a unit a
point on the Mac and a device pixel on Windows, in a room the cell's width less three units, its
length rounded to a whole unit (a half rounded up), the cell's height less four units tall. HTML
draws it with that box, fading toward white; rich draws a bar as the background of its share of the
cell's characters (`cf.data_bar` approximated), the other outputs report `cf.data_bar`. A bar joined
to the extension's half (`DataBar.extension`; its stops, lengths and options then the extension's)
is computed by `_cf_scale.bar_draw` into resolved shares (`DataBarDraw.start` and `.end`, left to
right on the page) as Excel draws it on both platforms (`cf_bars_ext`): `autoMin` and `autoMax` take
zero in; with numbers on both sides of zero an axis lies at zero's place (`automatic`) or the middle
(`middle`), and a bar runs from it by the number's share of its side; numbers all at or below zero
run from the room's right; `rightToLeft` mirrors; a negative bar takes the negative fill and border
unless they are the positive's, and then the axis takes the negative fill's color (one case).
`bar_box` rounds as Excel does: a bar from an end by whole units, a half up; the axis after the
whole units of its share of the room less a unit, rounded down, one unit wide (`axis_box`), each
side's bar its share of that side's units. HTML draws a border a unit wide inside the box and the
axis dashed (three units on, one off: its pattern is not captured). Unverified (no capture in this
repository yet): a fading negative bar's direction (HTML fades it left to right), `middle` with
numbers on one side of zero, and lengths other than 0 and 100, which stay not computed. Excel for
Mac drew one 90 % 2007 bar 3 pt short of the same bar in `cf_bars` (pinned in the test with its
reason).

An `iconSet` rule of one of Excel 2007's 17 sets (`ConditionalRule.icon_set`, an `IconSet`) gives
each number the icon of the highest threshold it reaches (at or past it, past it where `gte` is
false; the first threshold always counts), its thresholds computed as a scale's stops but kept in
their order, `reverse` turning the icons; text, logicals and blanks take none (`cf_icons`, both
platforms, 102 cells as sheetmosaic gives them). `RenderedCell.icon` is an `IconDraw` (the set, the
icon's index in the set's order, the rule's priority); only the highest-priority icon on a cell is
drawn. Where the rule that draws a cell's bar or icon has `showValue="0"`, the cell shows no text
(`RenderedCell.value_shown` false) in every output (captured for an icon set, `cf_icons`, and for a
data bar, `cf_bars_ext`, both platforms). The HTML output draws icons (`backends/html/_icons.py`),
as an SVG background layer over the data bar and beneath the text, in sheetmosaic's own artwork in
the colors Excel draws (`cf_icons`: Windows' flat colors as measured, each Mac icon's median color
for its shading); rich draws a character standing for the icon in its color on the cell's first
blank character (`cf.icon` approximated); the other outputs report `cf.icon`.
`_conditional_model.icon_box` places it as Excel does (`cf_icon_size`, both platforms): a square at
the cell's left whose side follows the cell's font size, about the size itself on the Mac (6.5 pt at
6 pt, 47 at 48) and in whole-pixel steps on Windows (9 pt for 8 to 10 pt, 12 for 11 and 12, 42.75 at
48), whatever the row's height or the font's face (a known deviation: at 20 pt the icon is a point
higher in Times New Roman and Arial than in Calibri on the Mac, and a pixel higher in Arial on
Windows; three faces give no rule); placed by the cell's vertical alignment, and at the left in
every horizontal alignment, left-aligned text starting after it (the layout places such text there,
within the digit's side bearing). A row shorter than its icon clips it on Windows; the Mac draws it
whole, past the row's top, where the HTML output clips it to the row. Excel for Mac draws its own,
shaded artwork, Excel for Windows flat icons in one color each. The extension's sets (`3Stars`,
`3Triangles`, `5Boxes`) are computed as Excel 2007's, and icons chosen one by one (`IconSet.custom`,
`IconSet.icons`) give each cell the chosen set's icon, `NoIcons` none, with `reverse` leaving them
in their order (`cf_icons_ext`, both platforms).

`top10`, `aboveAverage`, `duplicateValues` and `uniqueValues` rules are decided by the values of
their whole range, all of its areas together, in `_cf_scale.statistic_marks`: `top10` marks the
numbers at or past the Nth largest (smallest with `bottom`), ties in, N with `percent` the
percentage of the numbers' count rounded down and at least 1; `aboveAverage` the numbers past the
mean (at it too with `equal_average`), or `std_dev` population standard deviations past it;
`duplicateValues` and `uniqueValues` the cells whose count of their kind over the range
(`xlrecalc.duplicate_counts`, themselves included) is more than one or at most one, blanks neither,
and empty text counting the blanks beside it as its kind (`cf_rules`, both platforms, all 114 cells;
xlrecalc's `cf_duplicate_ranges`, both platforms). The count takes time linear in the cells; a range
whose wildcard texts would make more than `_cf_scale.DUPLICATE_MATCHES` matches against its other texts (a
million) is held back with the rule's notice.

Excel reads a sheet's conditional formatting extension only under its URI exactly as Excel writes it
(another case, or no braces, and its rules are not read), as xlio reads it; and it joins a base rule
with its extension rule by `x14:id` whatever the ids' case, as xlio joins them (`cf_package`, both
platforms). Every one of Excel's 18 types (`_read_conditional.TYPES`) is computed; a rule
sheetmosaic cannot compute (a `top10` rule without a rank, a bar or icon set of a form not drawn, a
formula xlrecalc does not compute) is "not computed by sheetmosaic yet", and the layout reports it
under `cf.formula` on each cell it would draw. A rule of a type Excel does not know (a newer
Excel's, or a hand-written file's) xlio reads with no type and sheetmosaic leaves out; the detector,
reading the sheet's XML, reports it under `cf` with the type's name.

The layout's conditional pass (`_pass_conditional`, after the tables pass) takes the rules by
priority on each cell of their areas in the range laid out. A computed rule that is true there
sets each property of its format that no higher true rule has set; a true `stopIfTrue` rule ends
the walk. The properties set are laid over the cell's displayed style (`_dxf.overlay`): font
parts, sides one at a time, a solid fill over an own pattern replacing only its background, any
other fill the whole fill. A formula's values come from the sheet read; a reference past the range
read is blank only when that range holds the sheet's whole used range, and a reference to another
sheet is not read: either makes the rule not computed on that cell. A formula rule is asked once
for all its cells (xlrecalc's `applies_many`, one moment for every cell), and cell by cell only
where that call fails, so that one cell's failure holds back only that cell. A range a formula reads is
read once for the pass, and only as far as the range read when what lies past it is blank (a
whole column is the cells read, not 1,048,576 rows). **How sheetmosaic handles a rule it
does not compute is its own choice, since Excel always computes its rules:** lower rules do not draw the
properties its format sets where it applies, and with `stopIfTrue` none of them draws there; the
rule is reported `cf.formula`, each property held back `cf.suppressed`. A rule's number format and
horizontal alignment are part of the displayed style, so they change the cell's text and its
placement in every output, as the cell's own would.

Captured on both platforms, which agree cell for cell (`cf_rules`, `cf_stacking`, §4.9): the cells
`cellIs` and `expression` rules mark over numbers, numbers as text, text, logicals, blanks and
errors, a rule's relative references measured from the top-left of the box around all its areas
whatever their order (all 280 cells as sheetmosaic marks them, `COUNTIF` with a number criterion
counting that number stored as text too, as Excel's does), and the cells the text,
blank and error rules mark (all 92 cells as sheetmosaic marks them, `notContainsBlanks` marking an
error cell where its formula `LEN(TRIM(c))>0` gives an error, as xlrecalc's `from_rule` does), and
the dates the ten time periods
mark around the day of the capture (143 cells as sheetmosaic marks them), and every color scale's
colors (162 cells exactly as sheetmosaic colors them); each property taken from
the highest true rule that sets it, `stopIfTrue` ending the walk only where its rule is true, a
`<b val="0"/>` un-bolding a lower rule's bold and the cell's own, a rule's font, fill, number
format, alignment and sides laid over the cell's own and over a table style's, a solid fill over an
own pattern replacing only the pattern's background, and sides taken one at a time (on Windows; the
Mac's display format holds no borders). A rule's gradient fill is drawn, read as a cell's (a table
style's is not drawn yet); its font name is not: Excel shows the cell's. A rule's font color is
drawn over the color a number format's section gives (`[Blue]`), where the section's color alone
still shows. Known deviation:
Excel gives two cells size 16 whose rules set no size, the size of a rule on the row above (not
explained yet).

### 4.22 Pictures

`Sheet.pictures` holds the sheet's pictures (`xdr:pic` objects of its drawing) in z-order, each a
`Picture` whose fields take xlio's names (`xlio.DrawingObject`, `xlio.Picture`), its anchor
xlio's own `Anchor` in EMU as written (`_read_pictures`), and `Sheet.shapes` its shapes and
connectors (`xdr:sp`, `xdr:cxnSp`), each a `Shape` with xlio's names; a group's members are
read in its place, each carrying the group's anchor. The drawing's other objects are read by
modules of their own (charts, `_read_charts`, §4.27; controls, slicers and timelines) or reported;
a group's member without a frame (no `a:xfrm` of its own, or a group of no child extent) is
reported, not read (`drawing.picture`, `drawing.shape`). A picture's image (`Image`: the part's content type and bytes,
and an SVG version's bytes where there is one) is read on demand from the open book
(`Book.image`), since only an output that draws pictures needs it; `sheetmosaic.read`, which closes
the book before it returns, reads the images of the sheet it returns first. The bytes are bounded
by `ReadLimits.max_part_bytes` (an image is a part) and `max_total_bytes`, so pictures need no
limit of their own. A linked picture's target is given, never followed. Under
`showObjects="none"` Excel for Mac shows no object and Excel for Windows every object, as under
`all`; under `placeholders` both draw every object as under `all` (captured, `drawing_layers`
and its Windows twin): read for the Mac, a workbook that hides its objects has none (§3.7).

The `excel` layout places the pictures the range shows (`_pass_pictures`, `RenderedSheet.pictures`
of `PictureDraw`: the picture and its box in points from the range's corner), as Excel places them
on both platforms (`picture_place`): a two-cell picture's corners on the cell grid plus their
offsets, each offset clamped to its cell (an offset past its cell lands on the cell's far edge,
one into a hidden row or column, which has no size, is dropped), a box of no width or height not
drawn (a two-cell anchor of no size, or one wholly in hidden rows or columns); a one-cell picture
at its corner at its own size (from the next visible row or column where its cell is hidden); an
absolute one at its position from the sheet's corner, whatever is hidden; `editAs` changes nothing
on loading; a hidden picture is not drawn. Excel snaps each edge to a device pixel (half a point
on the Mac, three quarters on Windows); measured against the cells' gridlines on screen, a row's
top being the first pixel row of the gridline above it (where Excel draws the row's fill and a
shape anchored at the row's top: xlformat's [CAPTURING item 159](https://github.com/sheetmill/xlformat/blob/650b885f94aaa909006900c245e386fa16bb6901/CAPTURING.md); the Mac's gridline is two device
pixels, Windows' one), a box's edges lie at the layout's on both platforms (the median of each),
a quarter-point offset on the Mac a quarter point below; the layout
keeps exact points, and an output snaps them to its own pixels. A picture reaching past the used
range extends the range, as spilled text does (`range_edge`, §4.1): empty columns and rows
(`RenderedRow.added`) at the file's sizes, the defaults where it states none and none for a
column or row it hides (`_layout.outer_column`, `_layout.outer_row`), are added as far as the
picture reaches (`_pass_pictures.reach`, walking a one-cell picture's size and an absolute one's
place over the range's sizes and the file's beyond, clamped to the sheet's grid), at most
`_excel.PICTURE_CELLS` empty cells, so that a picture anchored far from the data costs nothing.
Where a given range cuts through the data, or past that bound, a corner past the range lies on
the columns and rows beyond it at the file's sizes, the picture is drawn as far as the range's
edge and reported `picture.cut`; one wholly outside it (or an absolute one in a range that does not
start at A1) is reported `picture.outside`. On a sheet of no value the range laid out is the
cells its objects reach (pictures, drawn shapes, sparklines, and notes under `notes=`), from A1
when one is placed absolutely, every column and row of it added; past the bound its objects are
reported `picture.outside` or `shape.outside`. Captured on both platforms: Excel draws a
sparkline there (`sparkline_reach`), and pictures and rectangles on a sheet of no value and past
a sheet's values over a wide column, a tall row and a hidden column where the layout places them
(`objects_reach`: each box within the `drawing_layers` tolerances). A picture scales with the sheet's zoom on both
platforms (`picture_zoom`): at zoom 200 each edge lies where it does at 100 in sheet points, within
a device pixel of the layout's box, so an output draws the box at its own zoom (HTML's `zoom`).

What a box holds, as Excel draws it on both platforms (`picture_content`, its Windows twin): the
image's crop (`a:srcRect`) selects the part drawn and stretches it over the frame, a negative crop
leaving a transparent margin; the frame is flipped, then turned clockwise about the box's center,
and from 45 degrees it is the box with its width and height swapped, so that at 90 the turned image
fills the box (30 and 330 are not swapped; 45, 90 and 270 are; 180 is not; the upper ends of the
swap, 135 and 315, are unverified, no capture in this repository yet). `_pass_pictures.frame`
holds the rule and `_pass_pictures.point` maps an image's point through it: each quadrant's
centroid lies within 1 pt of the capture's (median 0.52 pt on the Mac, 0.375 on Windows), the
first region pinned (its top gridline is hidden by the marker's fill above it, so it measures a
device pixel high). A solid line lies wholly outside the box, around it whatever the crop (a 6 pt
line reaches 6 pt out). An SVG version is drawn, not its fallback; a half-opaque image blends with
the paper; a hidden picture draws nothing; z-order is the file's order across anchor kinds; of
`mc:AlternateContent`, the choice is drawn when Excel knows its `Requires` namespace (`a14`) and
the fallback when it does not, as xlio chooses.

The HTML output draws each placed picture after the cells and their borders, in z-order
(`backends/html/_pictures.py`): an absolutely placed `<img>` whose source is a `data:` URI, its
alt text the picture's `description`, inside a box over the cells that cuts what lies past the
range, so that a frozen pane's copy draws the pictures that start inside it. The SVG version is
drawn where there is one, as Excel draws it (an SVG in `<img>` runs no script); otherwise the
image's type is taken from its bytes (PNG, JPEG, GIF, BMP), else from its declared content type
when a browser draws that type, the URI stating one of sheetmosaic's own type names, never the
file's text. A cropped, rotated or flipped picture is drawn in its frame: a box cutting the image,
moved and stretched by the crop, turned by a CSS transform (`rotate` after `scale` for the flips,
as CSS applies the last function first); a test reads the frames back from the page and finds each
quadrant within the captures' tolerance. A picture's outline is not drawn yet: xlio gives it raw,
and it is reported (`picture.line`) unless it is an `a:ln` of `a:noFill` (what Excel draws for an
`a:ln` without a fill, or for a style's `lnRef`, is unverified). Most metafile pictures in older
workbooks are not drawings but one bitmap wrapped in an EMF: a single `EMR_STRETCHDIBITS` copying
the bitmap (`SRCCOPY`), every other record state. The `excel` layout unwraps such an EMF
(`_metafile`): a bounded walk of its records follows the mapping (the mapping mode, window and
viewport origins and extents, their scaling, the world transform, saved and restored states) and
the clip (clip rectangles, clip regions of one rectangle) to where the bitmap lies on the
metafile's reference device; the bitmap (1, 4, 8, 16, 24 or 32 bits a pixel, RLE4 or RLE8) is
decoded to a PNG of the part shown, cut at whole pixels of the bitmap at the clip and at the
frame; and its place in the frame (`rclFrame`, which Excel maps onto the picture's box) becomes a
crop of that PNG, composed with the picture's own crop (`PictureDraw._crop`), so that it is drawn
by the frames of cropped pictures. As captured on both platforms (`picture_metafile`, beside the
same bitmap as a PNG): every bitmap form draws alike; the frame, not the header's bounds, is
what fills the box; the bitmap's place in it, its mirroring, the clip rectangle and region and
the source rectangle hold; what lies past the frame is cut; each color within 2 pt of where the
layout puts it (Excel blends an EMF's bitmap over more pixels than a PNG's). Each mapping record
taken alone (the groups `mapping` and `mapping more`) draws as the layout follows it on Windows;
Excel for Mac leaves out the records that scale the window's and the viewport's extents
(`EMR_SCALEWINDOWEXTEX`, `EMR_SCALEVIEWPORTEXTEX`), so that the mapping many such files use, a
viewport scaled to its size, draws there at another size, and the layout leaves them out under
`platform="mac"`. Each image part
is unwrapped once a book. A picture still not drawn is given to the caller's converter where there
is one (`picture_converter=` on `read`, `open` and `render`; `ConvertiblePicture` in, an `Image`
or `None` out), once an image part a book (`_picture_model.Conversions`, which the book's sheets
share), at the largest box the sheet first laid out draws it in; its image is checked by its bytes
(PNG, JPEG, GIF, BMP, or an SVG declared and holding an `<svg` element) and drawn through the same
frame as a picture's own (`PictureDraw.image`, `PictureDraw.crop`, the crop always resolved),
reported as approximated (`picture.converted`); a converter that raises or gives anything else
leaves the empty box, reported (`picture.converter_error`), never raised through the layout. Any other EMF (a
record that draws, a second bitmap, another raster operation, EMF+ records, a mapping turned by
the world transform, a clip region of several rectangles, a malformed record) is refused by
reason and stays a placeholder; the file's counts, offsets and sizes are checked against its
bytes and the bitmap is bounded at 16 million pixels before anything is decoded. What a browser
cannot draw is an empty box of the picture's size: a linked picture, never fetched
(`picture.linked`, refused as `unsafe`), any other EMF, a WMF or TIFF image (`picture.format`), an
image part missing or a book closed before rendering (`picture.unread`). These are census
features (§3.7), told without reading an image but an EMF's, which the layout unwraps (the book's
loader knows whether the book is closed and whether there is an SVG version); the other outputs draw no pictures and report each sheet's count as `picture`.
Shapes are placed as pictures are, in one z-order with them: the file's order, across pictures
and shapes and across anchor kinds, each object over the ones before (`RenderedSheet.objects`,
of `PictureDraw` and `ShapeDraw`; `RenderedSheet.shapes` the shapes alone). A turned shape's
frame is swapped as a picture's is (60 and 90 degrees swapped, 30 and 150 not). A hidden
shape, a hidden group and a group's hidden member draw nothing. A group's member lies at its
frame's fractions of its group's frame (xlio's `DrawingObject.frame`): the outermost group's
frame is its anchor's box, swapped as a turned picture's is, so that a group turned 90 degrees
fills its box; a member's center is flipped and turned about its group's center as the group
is, and its own turn and flips compose with the group's (a single flip mirrors a turn inside
it); the group's own offset and size count for nothing, and a child extent twice its size halves
its members (`_pass_pictures._member`; captured on both platforms, `drawing_layers`, each
object's box and visible area). A draw's `rotation`, `flip_h` and `flip_v` are those drawn,
a member's its groups' too. Nested groups compose so, and a group inside a group turned 45 to 135
or 225 to 315 degrees takes its parent's scales swapped (points per unit of child space across
and down), as a turned object's anchor holds its box swapped: so a member of a group turned 90
degrees in a group drawn wider than its child space keeps its place (captured on both platforms,
`group_nesting`: groups three deep, turns, flips and uneven scaling at each level, a child space
away from zero; every member within 1.2 pt of Excel's, `tests/test_suite_group_nesting.py`). The
parent's child space enters by its width over its height, which no capture varies under a
turned inner group (unverified). On the Mac a member of a group scaled unevenly inside a group
scaled the other way draws shorter than on Windows and in the layout (a named outlier, no rule
yet).

The layout draws a shape of any preset Ecma defines whose guides evaluate, with its text
(`_shape_draw.drawable`); any other shape is reported (`drawing.shape`) and not placed, and
so is one whose fill or outline neither the file nor its theme style names (Excel's defaults
for either are not captured here), a style reference the theme lacks, a custom dash, a compound
or inside outline, or a color the reader does not resolve: a preset, HSL or scRGB color, a
modifier other than those below, or a slot the theme lacks.

A shape's theme style (`xdr:style`) and its colors are resolved as the sheet is read
(`_shape_theme.styled`), as captured on both platforms (`shape_theme`: Office 2007's theme, the
current Office format scheme, and that scheme with other accents; colors along three lines
through each case, `tests/test_suite_shape_theme.py`). What the shape's own properties leave
out, its style gives: the fill its `fillRef` names in the theme's format scheme (counted from 1,
from 1001 in the background fills; 0 is none), the line its `lnRef` names with each of the
shape's own outline settings over it (a width of its own keeps the style's color), and the
effects its `effectRef` names unless the shape lists effects of its own, an empty list included;
a style's placeholder color (`phClr`) is the reference's color, the style's modifiers applied
after the reference's. A scheme color is the theme's (text 1 dark 1, background 1 light 1, as
the default color map has them), a system color its last color; then the modifiers in the
file's order: `lumMod`, `lumOff`, `satMod` and `satOff` in HSL, the saturation not capped until
the color is back in RGB (the 2007 theme's accent 6 doubled is FF8D00), `shade` and `tint`
toward black and white in linear RGB (accent 1 shaded 15% is 1C334E, the default rectangle's
outline), `alpha` the opacity; a channel exactly half way between two levels takes the lower
(text 1 lightened 50% is 7F7F7F) (`_shape_theme.color`). Excel for Mac draws a diagonal connector
about a device pixel below and right of where Excel for Windows and the layout draw it (the
suite's default line; its color and width match). The reader keeps the resolved records on the
shape, privately; the layout resolves them into the draw
(`_shape_draw.resolve`): `ShapeDraw.parts`, each a `PathDraw` (a path, its fill and its line),
back to front, the only description of what a shape draws. Every preset is drawn from Ecma's
definition, which xlio ships (`_preset_geometry`: its guides evaluated for the box and the
shape's adjust values, each path a part, in points from the box's center before the flips and
the turn, arcs as cubic curves), with its fill (a `Paint`: `RRGGBB` and an opacity from `alpha`),
its line (`LineDraw`) and `ShadowDraw`; a line and a straight connector take no fill. A path
starts where Ecma's does; where a dash starts on an ellipse or a rounded rectangle is unverified
(no capture in this repository yet: the shape suites dash only a rectangle). A path whose
definition gives a fill mode takes the fill darkened or lightened by it, channel by channel in
sRGB, rounded to the nearest level (`_shape_draw.SHADES`): `darken` keeps 153/255 of each channel
(0.6), `darkenLess` 205/255, `lighten` moves it 102/255 of the way to white (0.4), `lightenLess`
50/255; a path of no fill draws none, and one not stroked no line; the effects take the parts'
silhouette. As captured on both platforms (`preset_shapes`, gridlines shown, each box measured
from the gridline beside it): every preset's outline within half a device pixel of Excel's
(median 0.02 on the Mac, 0.05 on Windows), its box where the layout places it once Excel has
snapped each edge to a device pixel (each window's median within 0.01 device pixel on both:
a shape lands where a picture does across, and on the layout's top and bottom on the Mac too),
and every face of six shaded presets in eight fills, a theme accent among them, exactly the
layout's color; a callout whose only stroked path is its leader is not measured (the leader
lies past the region the suite keeps). As captured on
both platforms (`shape_core` and its Windows twin, each role in a color of its own): an outline
is centered on the path and drawn in whole device pixels of the platform, at least one (on
Windows 0.25, 0.75 and 1 pt draw one, 1.5 pt two, 3 pt four; on the Mac 0.25 pt one, 0.75 and 1
pt two), which `LineDraw.width` holds; its ends are flat and its corners round where the file
names neither; a preset dash is its dashes and gaps in widths of the drawn line, as Ecma
defines them (`dash` 4 and 3, `sysDot` 1 and 1, `lgDashDot` 8, 3, 1 and 3); an arrowhead is 2, 3
or 5 widths of the drawn line across and along (`sm`, `med`, `lg`), a triangle's or stealth
arrow's tip on the line's end, a diamond or oval centered on it, an open arrow's two mitered
strokes reaching it (`_shape_draw.ends`, which every output calls, also stops the stroke half a
head short of a triangle's or stealth arrow's tip); a closed shape draws no ends. An outer
shadow is the shape's fill and outline in its color, moved its distance along its direction
(clockwise from the right, not turned with the shape) and blurred by a Gaussian whose standard
deviation is 0.30 of the blur radius on the Mac and 0.42 on Windows, under the shape. A
half-opaque fill blends with what lies under it.

Gradients and effects, as captured on both platforms (`shape_effects`: colors along three lines
through each case, 24 cases each within a mean error of 0.54 levels of 255 and no sample off by
more than 32, `tests/test_suite_shape_effects.py`): a gradient fill (`GradientDraw`) is linear at
`a:lin`'s angle, from the box's corner furthest back along it to the one furthest on, the angle
stretched with the box under `scaled`, or a circle or rectangle about the center
(`a:path` with even `a:fillToRect` insets), the circle reaching the farthest corner; a gradient
of two colors moves each channel along Excel's curve, `1 - u^1.86` from its higher end (black to
white is BABABA at its middle on both platforms, not 808080), so the layout gives it as 33 stops
along the curve, and one of three colors or more blends them evenly (`_shape_draw.gradient`). A
glow (`GlowDraw`), at every size the capture holds (5 to 30 pt), is the shape's silhouette blurred by a Gaussian of 0.4 of its radius, the
coverage multiplied by 4 and capped, in its color, under the shape; an inner shadow (the second
`ShadowDraw`) darkens the side its direction points to: the shape's outside moved against it,
blurred by half the radius, kept inside the shape, over the fill; a reflection (`ReflectionDraw`)
is the shape mirrored about its frame's bottom, its gap below, blurred by half the radius, faded
from its start opacity to its end opacity at its end share of the height. The same on both
platforms. Approximated and reported: a path gradient whose focus is off the center (drawn about
it as about the center) or of the `shape` kind, and a gradient outline (its middle color)
(`shape.gradient`); a pattern fill, its two colors half and half (`shape.pattern`); a
soft edge and any other effect, a reflection other than Excel's own, a shadow's scale or skew,
and 3-D, not drawn (`shape.effect`). What the shadow and the effects do under a turned shape, and
the head size on a line under a device pixel, are unverified (no capture in this repository
yet). HTML draws a gradient as an SVG gradient (a rectangle's as four triangles from the focus),
a glow, an inner shadow and a reflection with SVG filters, a mask and a clip, each id unique on
the page.

Measured as the capture measures Excel's window (`tests/shape_raster.py` draws each region in
device pixels, gridlines included, since a light shadow over a gridline reads as shadow), each
role's box lies within 0.97 pt of Excel's on the Mac (median 0.05) and 0.84 on Windows (median
0.03), its area within 7% (median 0.1%).
Known deviations: on Windows a line with an end draws about a sixth of a device pixel wider
along its length (its area 6% over), and the open arrow's lower arm reaches two device pixels
lower; a thin outline that is curved or turned covers up to 31% less or 12% more area, as the
platforms anti-alias it (`tests/test_suite_shape_core.py` names each). The HTML output draws a
shape as an inline SVG over its box, after the objects under it (`backends/html/_pictures.py`):
its path flipped and turned about the box's center, filled and stroked as the draw says, its
ends from `ends`, and its shadow as a second SVG under it, moved and blurred by a CSS filter;
the other outputs draw no shapes and report each sheet's count as `shape`.

A shape's text is read with its fonts resolved (`_read_shape_text`: a run's own properties, its
paragraph's defaults, the list style's level, the style's `fontRef` for the theme's headings or
body face and the text color, then the theme's body face at 11 points in text 1) and laid out by
`_shape_text.lay_out` into `ShapeDraw.text` (`ShapeTextDraw`, its lines `ShapeTextLine`, each
of `TextRun`s), in a frame whose origin is the box's center, turned with the shape and by the
text's own rotation (90 degrees for `vert`, 270 for `vert270`) and never flipped. The text box is
the shape's box less its insets (7.2 points at the sides and 3.6 above and below by default).
Each paragraph's words wrap to its width with the cells' routine (`_wrap.wrap`, §4.7), measured
as Excel lays out text in shapes: xlformat's `text_width(..., layout="drawing")`, each glyph's
advance unrounded at the run's size and kerned from its `kern` size up, and the space at a break
taking no room, where a cell counts it. A line is laid out by its tallest font's layout values
(xlformat's `vertical_metrics(..., layout="drawing")`: the first baseline
`layout_baseline_from_top` and the line height `layout_line_pitch`); the block of lines sits at
the text box's top, middle or bottom and spills out unless the text is clipped, then cut at the
text box (of nine lines Excel shows six whole ones and none of the seventh, whose top lies below
the bottom inset). At zoom 100 each level line is drawn where xlformat's `drawing_baselines`
puts it on the screen, the one copy of the rule: the text box's top to the nearest device pixel,
then each baseline on the line grid's nearest step (a whole point on the Mac, a pixel on Windows), so
that over nine lines of Calibri 11 the Mac's lines are 14 and 13 points apart in turn and
Windows' 13.5 with one 12.75, as captured. A run of lines in one font at single spacing is one
call from the top of its first line; a line after a change of font or spacing, or after a
paragraph's space, starts a run at its laid-out place, `drawing_baselines` taking one font and a
count. Its `top` is in the sheet's frame, where a row's top is the first pixel row of the
gridline above it (where Excel draws the row's fill and a shape anchored at the row's top, on
both platforms; xlformat's CAPTURING item 159), the frame this repository's captures measure
from (§4.22, `picture_place`). `normAutofit` scales each
size by its font scale to the nearest half point (14 points at 62.5% draw as 9; a half or a whole
point is not captured in this repository yet) and each line by its spacing reduction, the first
baseline with it. As captured on both platforms (`shape_text`, 30 cases each: every anchor and
alignment, insets of 0, text wrapped, unwrapped, clipped, spilling, in two paragraphs, turned,
fitted and shrunk, and five faces at 9 and 14 points, `tests/test_suite_shape_text.py`): every
line breaks where Excel breaks it, its ends within 1.4 points of the ink (a capital's side
bearing), its baseline within a device pixel on the Mac (median 0.03) and 0.1 points on Windows
(median 0.02), but for named cases: the shrunk text, whose spaced lines `drawing_baselines` does
not take (up to a point off); text turned 90 or 270 degrees, which the layout does not put on the
grid (up to a point); and on Windows one line of the nine-line text, a pixel above, a miss of
the rule itself. Approximated and reported (`shape.text`, with the fallback in the notice's
`context`): kerning in a face xlformat has not measured it in, measured unkerned; a face without
measurements in shapes, measured as Calibri; line spacing other than single, and justified
paragraphs (drawn left-aligned), neither captured. Italic and bold lines place as regular, as
xlformat measures them. The layout is zoom 100's,
for shapes as for cells. HTML draws each run as SVG text at its place, fitted to its measured
width, clipped to the text box when the shape cuts its text.

A shape of its own geometry (`a:custGeom`) is drawn as a preset is: its guides and paths are
evaluated by the same code (`_preset_geometry.custom`), a path without a size of its own having
its points in the shape's units (EMU). A SmartArt diagram (a graphic frame of `dgm:relIds`) is
drawn from the drawing Excel saves beside its data (`dsp:drawing`, read by xlio as the frame's
`Diagram`): each of its shapes is a `Shape` (`_read_pictures.diagram_shapes`), carrying the
frame's anchor, its box at its saved size in points from the frame's top left
(`Shape._diagram`), its text in its own text box (`dsp:txXfrm`, `Shape._text_box`), the whole
drawing centered in the frame (`_pass_pictures._in_frame`). Its colors carry SmartArt's color
offsets, taken at zero only (`hueOff`, `alphaOff`; another value is reported, `drawing.shape`).
As captured (`smartart`, Basic Block List, Basic Process, Basic Cycle, Organization Chart, Basic
Venn and Alternating Picture Blocks, as Excel for Windows saves them,
`tests/test_suite_smartart.py`): Excel for Windows draws the saved drawing as saved, every filled
shape's edges within 0.9 points of the layout's (median 0.47) but the process's arrowheads'
points, 1.14; Excel for Mac, whose wider columns make the frame wider (264 points against 240),
lays each diagram out again for its frame, drawing a cycle, an org chart, a Venn diagram and
picture blocks at their size and centered, within 0.95 points of the layout (median 0.19), and
stretching a list or a process across the frame (shapes 1.1 times as wide and spread), which the
layout does not do. Text is spaced at 90% of a line (`spacing`, reported): baselines within 0.71
points on Windows, 1.46 on the Mac. A diagram without a saved drawing, or a frame without its
parts' ids, is reported (`drawing.other`).

### 4.23 Notes and threaded comments

A note (the comments part, its box in the legacy VML drawing) and a threaded comment (the
threaded comments part, its persons in the workbook's persons part, and a placeholder note of
author `tc={id}` beside it for older Excel) are read into `Sheet.comments` of `Comment` (what
Excel calls a note) and `Sheet.threaded_comments` of `ThreadedComment`, the fields under xlio's
names (`_read_comments`). A `Comment` joins xlio's `Comment` and its box's `VmlShape`, as `Picture`
joins its drawing object and picture: the box is the VML shape of object type `Note` at the note's
row and column, its `anchor`, `visible`, `style`, `attributes` (where `fillcolor` is), `fill`,
`stroke` and `shadow` as xlio gives them. A note's text is in runs (`TextSpan`), a run with
properties resolved as a cell's is, one without in the Normal font (unverified, no capture in this
repository yet); a note's runs are not entries of the cells' font table. A thread's placeholder
note stays in `comments` as the file holds it. They are census
features (§3.7), counted by `_pass_notes.presence`: under `notes="off"` (the default) `comment.off`,
which every output reports as left out by the option, counting the notes and threads of the cells
laid out, and every one of the sheet's past the range when it was read without one (a note on a
hidden cell inside the range is not counted, as the cell is not laid out: decided); under the
other options `comment` and `comment.threaded`, the notes and threads laid out. Under those options the cells of
notes and threads past the used range, and the anchored boxes the option draws, extend the range
as pictures do (§4.22).

`Sheet.layout`'s `notes` lays them out in `excel` mode (`_pass_notes`, `RenderedSheet.notes` of
`NoteDraw`, places in points from the range's corner, resolved for the platform): `"off"` (the
default) none; `"shown"` every note's and thread's mark and the boxes of the notes the file shows;
`"hover"` those and every other note's box, to show on hover; `"all"` every note's box shown, as
Excel's Show All Notes. A mark lies in its cell's top-right corner, a device pixel under the top
gridline, at the platform's size below; a thread's placeholder note draws nothing. A box is placed
on the whole sheet, by its anchor on the columns and rows (an anchor pixel at the platform's
points), else by its `style`'s margins from the sheet's corner at its size (a length past a float
left out). The columns and rows before the range lie at their own sizes (`_pass_notes._Lead`, from
the reader's `<col>` widths and stored rows, kept for a sheet with notes as runs of alike rows):
a row there that Excel fits to its cells takes the height it has without them, since its cells
are not read (decided). Those past the range lie at the default sizes, as for pictures. A box
is drawn as far as the edge of the range laid out; one the edge cuts is reported `comment.cut`
(approximated), and one with no place in the range (wholly outside it, or of no size) is not
drawn, its mark is, and it is reported `comment.cut` (omitted) on the note's cell (decided). A note
on a cell outside a given range is left out with its cell, without a notice. Its fill, line color and width and shadow come from
the VML (`fillcolor`, `v:stroke` or `strokecolor`/`strokeweight`, `stroked`, `v:shadow on`), a
color that is not `#RRGGBB` taking Excel's default (unverified). The line runs from the cell's
top-right corner to the box's top-left (the captures show black ink from the cell's edge; its
ends are unverified). Against both captures each box lies within 1 pt of Excel's fill (within half
the line past 1 pt for a 2 pt line, 1.25 for the box a style places), each mark within a device
pixel, a mark under thick borders inside its triangle.

The HTML output draws them after the pictures (`backends/html/_notes.py`), snapped to its pixels:
a mark as an `<img>` of an SVG with hard edges (`crispEdges`, as Excel's marks have) in the layout's
resolved color (`NoteDraw.mark_color`); a box as a `div` with its fill, line and a 2 pt shadow
(the offset unverified), its runs as spans in their fonts, wrapped by the browser inside VML's
default inset (unverified); the line from the cell as a thin rotated `div` in the box's line color.
Under `"hover"` a box the file does not show is hidden until the pointer is on its cell, by CSS
alone. A thread is drawn as its mark: Excel shows its comments in a card of its own, which is
Excel's interface, not the sheet. HTML reports `comment` and `comment.threaded` as approximated
for these reasons. The text, `rich` and Markdown outputs, which have no place over the cells, list
the notes and threads after the table by cell (`backends/_notes_text.py`): a note's text as the
file holds it, its author's name included where the file's runs hold it, a thread's comments in order with their authors, a resolved one
marked so; in their modes the layout gives `NoteDraw`s with no places for this (`characters` and
`none`), the same notes the census counts. A delimited file holds the cells alone and leaves notes
out. `render` lays a sheet given in another mode out again with the same `notes`.

What Excel draws, on both platforms unless a platform is named (`note_marks`, `note_boxes` and
their Windows twins, the parts written as Excel writes them by `capture/notes.py`):
- **A note's mark:** a red (`FF0000`) right triangle in the cell's top-right corner, under the top
  gridline, against the right edge (a device pixel short of it in a filled cell), 6 pt across on
  the Mac and 4.5 pt on Windows, drawn over the fill, over right-aligned text and inside the
  borders, the same size in a taller row, and scaled with the zoom.
- **A thread's mark:** in the same corner, 8 pt across on the Mac and 6 pt on Windows, purple
  (`6B67DA` on the Mac, `BD67C9` on Windows) for an open thread, one with a reply too, and gray
  (`797472`) for a resolved one; the thread's placeholder note draws no mark of its own, and its
  `x:Visible` shows no box.
- **A shown note's box** (`x:Visible`): it follows `x:Anchor`, whose pixel is 1 pt on the Mac and
  0.75 pt on Windows, so one file places the box differently on each; the anchor wins over the
  shape's `style` size; a note without an anchor (as openpyxl writes one) is placed by the
  `style`'s margins from the sheet's corner at the style's size; an anchor across a hidden row
  shrinks the box by the row. Excel's look is a `FFFFE1` fill inside a black line with a shadow
  to the right and below; a custom fill, line and run colors draw as written, and no shadow when
  it is off. A line runs from the cell to the box.

### 4.24 Sparklines

`Sheet.sparkline_groups` holds the sheet's sparkline groups (Excel 2010's `x14:sparklineGroups`)
in file order, each a `SparklineGroup` with xlio's field names, its colors `RRGGBB` resolved as a
font's are; each sparkline's data range is read while the book is open, from its own sheet or
another worksheet of the book (`_read_sparklines`), a cell that holds no number an empty point;
a range in another workbook, a name, a missing sheet, more than one row or column or more than
16,384 cells is not read, and is reported (`sparkline.data`).

The `excel` layout places each sparkline whose cell the range shows (`_pass_sparklines`,
`RenderedSheet.sparklines` of `SparklineDraw`: the plot area, a line's polylines, a column's or
win/loss sparkline's bars, the markers and the axis, resolved, so that an output draws and never
derives). As captured on Windows (`windows/sparklines`, each role in a color of its own): the
plot area is the cell less 3 device pixels left, right and bottom and 5 at the top; its width is
cut into one slot a point, a line's point at its slot's center, a bar 0.745 of its slot wide; the
scale runs from the minimum at the bottom to the maximum at the top (the points' own, the
group's, or the file's custom values); a column grows from 0 where the scale spans 0, else from
the extreme nearest 0, which still shows a bar of a device pixel; a win/loss bar fills the upper
or the lower half; `gap` breaks a line, `zero` takes 0, `span` joins the points; markers are
squares of 4 device pixels, the highlighted points in their colors; the axis is a line at 0
from the plot area's left edge to a device pixel past its right edge. On the Mac (`sparklines`)
the same rules hold in points but for the top margin, 6 of its device pixels (3 points). Each
role's box lies within 1.51 points of Excel's on Windows (median 0.66; 31 of 53 within a device
pixel) and 1.37 on the Mac (median 0.67; 21 of 52 within a device pixel); the largest are lines,
which Excel draws up to a device pixel or two larger than their points and width give (no rule
yet). Known deviation: in the Mac's wide cells Excel draws a line's last point 1.7 points
further right than its slot's center, its first where the rule puts it, while the columns fit
(lines on the Mac spread wider than columns; no rule yet). HTML draws the sparklines in one SVG under the drawn objects; the
other outputs draw none and report each sheet's count as `sparkline`. Excel draws a sparkline
wherever its cell is, past the sheet's values too (captured on both platforms,
`sparkline_reach`): the range laid out extends to a sparkline's cell past the used range, as for
a picture (§4.22); on a sheet holding no value, the range laid out is the cells its objects
reach, the sparkline's cell here.

### 4.25 Form controls

A sheet's form controls are read from xlio's VML shapes (`x:ClientData`) and the sheet's
`<controls>` entries with their properties parts (`Sheet.controls`, `Control`;
`_read_controls.read_controls`): buttons, check boxes, option buttons, drop-downs, list boxes,
spinners, scroll bars, group boxes and labels; an edit box or a dialog sheet's frame is
reported (`drawing.other`). Excel keeps a control twice, and what it shows was captured on both
platforms (`controls` and `windows/controls`, each case's region whole): where a control has a
properties part, its state comes from there and not from the VML copy, and its place from the
`<controls>` entry's anchor and not from `x:Anchor`; a control of VML only shows its linked
cell's value over its stored state (a check box's `TRUE` or `FALSE`, a drop-down's item number;
a scroll bar's value on Windows, the Mac's short track settling nothing), while one with a
properties part shows its stored state whatever its linked cell holds, but for a list box, whose
linked cell's item is selected over its stored selection either way (captured on Windows,
`items_more`). A drop-down's or list
box's items are the text of its range's first column, on the same sheet. A control over a
hidden row shrinks with the rows. Excel saves each control in the drawing part too, as a hidden
shape that names its VML shape (`a14:compatExt`): the reader takes that for the control's place
in the drawing's order and reads no shape from it (`_read_pictures.control_entry`).

The `excel` layout places each control with the drawing's objects (`RenderedSheet.controls`,
`ControlDraw`, and in `RenderedSheet.objects`), by its anchor as a picture is placed: its
entry's, else its VML anchor as the two-cell anchor it is, a pixel 1 pt on the Mac and 0.75 on
Windows (`Control.anchor`); one the range cuts or leaves out is reported (`control.cut`,
`control.outside`); a control with an entry in the drawing part takes its
place in the drawing's order (captured on both platforms, `controls`: a button between two
rectangles draws over the first and under the second), one of VML only goes after every drawing
object (unverified). Its look is resolved into parts (`PathDraw`, filled paths in points from
the box's corner) and runs of text, in control pixels, the unit of a VML anchor's offsets (1 pt
on the Mac, 0.75 on Windows), in which most of a control measures the same on both platforms
(`_control_draw`): a button's face with a shadow two pixels wide on its right and bottom; a check
box's square of 13 pixels, 5 in, its caption 22 in; an option button's ring of 12; a drop-down's
field with a sunken edge and an arrow button as wide as the field is tall; a list box's sunken
top and left edges, or a flat black frame where its properties part says `noThreeD` (its VML
`NoThreeD2` where it has no properties part), and its scroll track (22 pixels on Windows, or its
properties part's `dx` and one; under a flat frame inside it, a pixel narrower, and set in a
pixel each side on Windows where every item fits); and its lines, as captured on both platforms
(`controls`' windows `items` and `items_more`, each a list box Excel added, `made`, with one
field changed): the VML's `Page` is the count of lines shown, which share the box's height less
a control pixel equally, so that a list of `Page` 0 shows no items whatever its properties
part's `page` says, and `Max` changes nothing; the first line shown is the item after its value
(`val`, the items scrolled past); a selected line is filled to the track (`0078D4` with white
text on Windows, on the Mac the system's highlight color, `AAD0B9` in the
capture's settings) and its text placed from the
line's top (8.5 pt down on Windows in Tahoma 8, 13.5 on the Mac, approximated); a spinner's two arrow
buttons; a group box's frame on its box, broken under its caption. The Mac draws check boxes and
option buttons flat and black where Windows sinks them, and scroll bars with arrows and a dotted
track where Windows draws a flat track and a thumb. Measured by region colors
(`tests/test_suite_controls.py`): the face, shadow and dark shadow pixels' counts within 14% of
the capture's and their box within two device pixels, the outliers named (a scroll bar across,
the Mac's short scroll bars, Windows' option rings, which Excel draws without antialiasing). The
caption's and the item's text is placed approximately (the item's font approximated: Tahoma 8
on Windows, Helvetica 12 on the Mac).

### 4.26 Slicers and timelines

xlio reads each slicer and timeline (`Sheet.slicers` of `Slicer`, `Sheet.timelines` of
`Timeline`; `_read_slicers`), its cache and the frame the drawing draws it in, by name. Excel
shows a slicer's item states and their order as its cache stores them (an item without data is
not moved last on opening), and a timeline's selection as its cache stores it (captured on both
platforms, `slicers` and `timelines`); a slicer's buttons take their texts from its field in the
pivot cache of a table it filters. What cannot be read so is reported (`slicer.unread`,
`timeline.unread`). The `excel` layout places each in z-order with the pictures, shapes and
controls (`RenderedSheet.slicers` of `SlicerDraw`, `RenderedSheet.timelines` of `TimelineDraw`,
both in `RenderedSheet.objects`) and resolves its parts as the sheet's platform draws them.

Excel's built-in slicer and timeline styles are in no standard document; their colors are
captured under the theme openpyxl writes (`_slicer_draw.STYLES`, `_timeline_draw.STYLES`): the
Light and Dark styles each take one accent, at tints or as it is, with a few fixed grays; one
slicer style and every timeline's selection shade in vertical gradients along Excel's curve.
A slicer: a frame and a header line in the style's color, its buttons in its columns, each a
rounded rectangle with a border in its state's color (none in the Dark styles), 21 pt apart at
Excel's own button height, from 23 pt down on the Mac and 24.25 pt on Windows
(`_slicer_draw.GEOMETRY`). A timeline: a frame, a header line, the strip of periods with the
selection shaded over the days it covers (at years and quarters over its share of a period),
its caption, the selection's label and the level's name (`_timeline_draw.GEOMETRY`). Against the
captures on both platforms, every sampled point of a slicer's lines and buttons and of a
timeline's frame, line and strip is Excel's color within a device pixel. Approximated and
reported: a slicer's header buttons (`slicer.header`); a timeline's scroll position (Excel's
rule is not known: as captured at Excel's own width), its period labels, its level menu and
clear-filter button (`timeline.parts`); fonts and text places are approximated and not measured.
Without a header the buttons move up 18 points on Windows and 17 on the Mac (captured,
`slicer_styles`' window `slicers_headless`).

A style the workbook defines is saved by Excel in two parts of one name: a table style of
neither tables nor pivot tables holding its whole and its header (`wholeTable`, `headerRow`),
and the extension's slicer or timeline style holding the rest, its formats in the extension's
list (`_read_slicers.custom`). As captured on both platforms (`slicer_styles`: slicers in styles
setting every element, one, none, only the header, only the whole, only the buttons' borders,
and timelines likewise, `tests/test_suite_slicer_styles.py`): what an element leaves unset draws
nothing of its own, neither a frame, a fill, a border nor a timeline's period blocks and
selection, its text in text 1, a slicer on white and a timeline clear, the sheet's gridlines
showing through it; the whole's fill is the background and its border the frame (a timeline's
blended toward white on the Mac, as its built-in styles' are), the header's line and each
button's border where the button's own element gives none (a medium border two widths of a
thin one); the header's fill is a band across the top under the
caption, which takes the header's font color and styles and is bold only where they say so; a
button's element gives its fill, border and text (`_slicer_draw.custom_style`,
`_timeline_draw._custom`). A style name neither the workbook nor Excel defines draws a slicer
with its frame, header line and every button's border in accent 1, every button white with its
text in text 1 whatever its state (`_slicer_draw.MISSING`), and a timeline in Excel's default
style. A custom timeline style's own elements are saved in a list of formats of their own
(`x15:dxfs`, numbered from the style's last element to its first, which xlio reads); as captured
on both platforms (`slicer_styles`' window `timelines_saved`): the selected blocks take their
element's fill, solid, in place of the built-in gradient, the unselected blocks theirs, and the
gap after each selected block (the last one's too) the selected blocks' space's, where the gaps
between unselected blocks show the whole's fill; the selection label and the level name take
their elements' font color, bold and italic (`_timeline_draw.ELEMENTS`). Excel refuses to open a
workbook whose custom style holds a list of elements that is present and empty, and one whose
custom timeline style sets the timeline's own elements as [MS-XLSX] describes them (in the slicer
styles' list), on both platforms. Not drawn and reported (`timeline.style`): a border or a font
on a block, a fill on a label, and the period labels' fonts (the labels themselves are not
drawn, `timeline.parts`); a slicer style's hovered buttons (never shown on opening), and in
either kind underlines, strikethrough, sizes and fills other than solid (`slicer.style`,
`timeline.style`).

### 4.27 Charts

xlio reads each chart the drawing shows (`Sheet.charts` of `Chart`; `_read_charts`): its kind, its
series' data and its categories, and the reason it is not drawn, if any. Excel plots a series'
cells, so its values and names come from the cells its references name (on any worksheet of the
book) and from the series' cache only where the reference cannot be read; the category labels come
from the cache, which holds them as Excel formatted them, else from the cells, a number written in
the axis's own number format, else its cell's; so is a series' name. X values of text are plotted
at 1, 2, 3 and so on. Of an `mc:AlternateContent` frame Excel shows the first branch, so a
`Fallback`'s chart is left out.

Drawn: column, bar, line, pie, scatter, area, doughnut, radar and stock charts of one chart group,
with Excel's automatic layout or a plot area, title or legend placed by hand. Not drawn, and
reported with its reason (`drawing.chart`): another kind (bubble, surface, the 3-D kinds, a pie of
a pie) or several chart groups, Excel 2016's newer kinds, a pivot chart, a plot area placed by
offsets (manual layout's `factor` mode) or a radar chart's placed by hand, a data label placed by
hand, a legend in a corner, secondary axes, a date axis of a bar chart, with bounds of its own or
over cells that are not all dates, a logarithmic or reversed axis, an axis crossing elsewhere than
at zero, axis labels set low or high, a data table, drop lines, high-low lines and up-down bars but
on a stock chart, trendlines, error bars, multi-level categories, data labels other than values,
and data labels on a pie, an area, doughnut, radar or stock chart. A chart in a group is not drawn
either. The `excel` layout places each drawn chart in z-order with the pictures, shapes, controls,
slicers and timelines (`RenderedSheet.charts` of `ChartDraw`, in `RenderedSheet.objects`) and
resolves it (`_chart_draw.resolve`); other outputs draw none and report the count (`chart`).

The layout (`_chart_layout`) follows Excel's own numbers for its charts, read from its object
model: the suite `charts` (`capture/charts.py`, 721 charts in `tests/captures/charts/`, read on
Windows by the capture job and on the Mac by its scripting) holds every box within half a point and
every scale exactly but for charts whose long category labels Excel turns or cuts (`turned_*` and
`ellipsis_*`: 18 on Windows, ten of them on the Mac), one radar chart's scale, one radar chart's
web (its category axis deleted), the scale of one plot placed by hand and of one stock chart, and
charts over dates that are reported (`tests/test_suite_charts.py`). The chart area is the frame
less 4 points a side. Each element's heights and gaps are multiples of its own font through its
face's ascent `A` and descent `D` (xlformat's drawing metrics, without the line gap; `H = A + D`)
or its line pitch (with the line gap):

- the title: its text kerned from 12 points, plus 6, wide; the line pitch plus 3 high; 2 points
  from the top, centered; a title over the plot area takes no room (openpyxl writes its titles
  without `c:overlay`, which Excel reads as over the plot: `writers_titled_*`, both platforms);
- the legend: each entry its text, not kerned, plus `0.9 H`, or plus 24 where the key is a line
  (a line chart, or a scatter chart whose series draw lines; one of markers alone takes `0.9 H`);
  at the bottom or top, 1.2 times the entries' sum wide and `0.99 H + 6` high, 2 points from the
  edge (under the title by 6); at a side, the widest entry plus 6 wide and a row `0.99 H + 6`
  each, 2 points from the edge, centered in the height under the title (in the whole height
  beside a title over the plot area); a legend over the plot
  area takes no room; its entries `H` high, 3 points under their row's top, at a side 1.5 points
  in, at the bottom or top spaced by equal gaps before, between and after them, each by its own
  width, while every entry Excel reports is as wide as the widest (Georgia's figures differ in
  width: `fonts_22`); every captured entry within half a point;
- axis titles: each kerned as the chart's title, its box the text plus 6 long and the line pitch
  plus 3 deep (a line more for each line wrapped), at the 7-point margin of the side it is on,
  the plot 6 points past it; a turned title is centered on the plot's height and starts no higher
  than the plot's top, and one longer than 0.8 of the chart area's height (estimated: Excel kept
  one of 0.76 on one line and wrapped three of 0.83 to 0.95) is wrapped at spaces, a title near
  that length reported (`chart.labels`); a title under the plot is centered on its width
  (`axis_titles` in `charts`);
- axis labels: a value label's right edge at the plot's left less the gap (half of `D + 5/3 A`),
  centered on its gridline, in every face measured (Aptos Narrow 9: the ink ends 0.44 to 0.68
  points inside it, a side bearing); a line of labels under the plot on a baseline `5/3 A` under
  it, so that its descent ends at the band's edge (Aptos Narrow, Arial, Cambria, Georgia, Tahoma
  and Verdana at 8 to 14 points: a median of 0.19 points, all within 0.82). Both measured in
  Excel for Windows' window pictures of `charts` at 96 dpi, a pixel 0.75 points
  (`tests/captures/windows/chart_ink.tsv`, by `capture/chart_ink.py`; `tests/test_chart_ink.py`);
- the plot area: 7 points from the edges, 11 under a title or beside a legend (or 5 plus half the
  value labels' `H` if more); the value labels' width plus half of `D + 5/3 A`, less 4.5; the
  category labels' band `D + 5/3 A`, less 4.5; a pie a square centered in the room left;
- category labels: at the smallest spacing at which they fit, level if the widest fits, wrapped
  at spaces if every word fits (a line `H` each), else turned 45 degrees if the slot is at least
  `H` times the square root of 2, else 90; at 45 degrees the plot's left edge moves to `w1 / sqrt
  2 - slot / 2 + 7 - 12.55 / n` (`w1` the first label's width, `n` the categories). Skipped labels
  are drawn as Excel's spacing says, the plot 3 points narrower where they are level or at 45
  degrees (fitted: five charts of `charts`, 3.1 to 3.4 points on Windows and 2.7 to 3.4 on the
  Mac; none at 90), and reported
  (`chart.labels`), as are turned labels whose band would pass 89.2 points: between 89.2 and
  118.9 Excel was not seen to choose (the chart is drawn with its plot placed approximately),
  and past it Excel cuts each label at a word and adds an ellipsis (Excel for Windows' windows of
  `turned_*` and `ellipsis_*`), at a length not yet found: it grows with the chart's height, but
  a length fitted on the twelve `ellipsis_*` charts from their height and font size missed four of
  the five `turned_*` charts Excel cuts, held out; and its 45-degree left edge measures the first
  label without the ellipsis. Such charts are drawn with the band of the widest word. On the Mac
  eight of the 18 charts have their labels wrapped instead (`turned_0`, `turned_4`, `turned_6` and
  `ellipsis_1` to `ellipsis_5`), their plots within half a point of sheetmosaic's; nine are as on
  Windows; and `ellipsis_0` (200 points high) has a band of 23 points where sheetmosaic wraps the
  labels into 89, 0.586 of the room for the plot and its labels. Wrapped or turned labels, dates
  among them, that take more than 0.49 of that room are reported (`chart.labels`): of the
  568 charts of `charts` with such labels, counted on each platform, six of the eight past it are 14
  to 150 points off, and of the 560 others every one that is off is reported for a reason of its
  own.

Date axes (`_chart_dates`; column, line, area and stock charts; suite `charts`, `dates_*`,
`dates_axis_*`, `dates_more_*` and `dates_held_*`). Excel works an automatic axis's type
(`c:auto`, or no such element, as openpyxl writes) out from its cells, whether the file writes a
`dateAx` or a `catAx`: numbers in a format that shows a date make a date axis, any text among them
or another format a text axis. The suite `charts` shows it on both platforms: nine charts as
openpyxl writes them over dates (`dates_held_openpyxl_*`: `catAx`, no `c:auto`), whose category
axis Excel gives a first and a last date and a base unit; the same chart with `c:auto` taken out
(`dates_held_unstated_text`) or set to 1 (`dates_axis_text_daily`), dates again; and with it set to
0 (`dates_axis_text_forced_daily`), no dates. The axis has a slot for
every base unit from its first date to its last, whether or not a date falls in it; each point
stands in its date's slot, and lines and areas join their points by date. The base unit is the
file's `baseTimeUnit`, else what the smallest gap between two dates gives: a year from 365 days, a
month from 28, else a day. An axis of months runs from the first day of a month, one of years from
a 1 January. Its labels stand every major unit from its first date; months over an axis of days
keep the first date's day or, where they are shorter, their last. The major unit is the file's
(`majorUnit`, `majorTimeUnit`), else the first of 1, 2, 7 and 14 days, 1 to 12 months and any
number of years whose labels, set upright, fit the plot's width before they move its edges, each
taking `1.2 H`, a last part of a step counting as a label. Over an axis of days, 7 and 14 days are
taken only where a month of 31 days holds two labels level, `2 x 1.2` times the widest word of the
labels, and 2 months or more only where a year does. A unit near those limits, three months
and more over an axis of days, and years where 12 months do not fit, are reported (`chart.scale`).

Date labels take 1.2 times the room a text axis's take, each its even share of the plot's width:
level where the first label's width fits so, wrapped where its widest word does, else at 45 degrees
where `1.2 H` times the square root of 2 fits, else at 90. The level rule is held out in xlformat's
captures ([its
CAPTURING.md](https://github.com/sheetmill/xlformat/blob/95237b05b2634adfbbe0e3c930ea3ed5bc0b1121/CAPTURING.md)
section 2 item 164: `m/d/yyyy`, `mm/dd` and `dddd`, eight faces at 8 to 20 points, none of them
fitted here): it decides 144 of 144 date axes as Excel for Mac does and 136 of 138 as Excel for
Windows does; with the widest label in the first one's place the weekday names fall from 48 of 48
to 33, and from 45 of 45 to 30. The two Windows misses are unexplained: 1.2 times the first label
is 0.995 and 0.996 of its slot (`m/d/yyyy` in Arial 10, seven labels; `mm/dd` in Courier New 12,
five), and Excel turns them. A wrapped label counts by its widest line. Between the categories'
slots (`crossBetween` `between`) only labels at 45 degrees move an edge: the left one is at least
`w1 / sqrt 2 - s / 2 + 7`, and the right one moves in by `H / sqrt 2 - s / 2` where that is more
than nothing (`s` the plot's right edge plus 5, over the slots). With the categories at the plot's
edges (`midCat`, as area charts have) the left edge is at least 7 plus half the first label level,
`w1 / sqrt 2` at 45 degrees and `H / 2` at 90, and the right edge moves in by half the last label,
by `H / sqrt 2` and by nothing. Turned labels deeper than 0.22 of the chart area's height, which
Excel was seen to cut, wrapped labels of three lines or with a word wider than its share, labels
whose room is within 1 % of what 45 degrees takes, and those on more than 75 slots with up to 15 %
more than it, are reported (`chart.labels`), as is a plot placed by hand by its outer box, or whose
date labels are not level.

Gridlines and major tick marks (suite `chart_lines`: 72 small charts, a color a role, in Excel's
windows at zoom 100 on both platforms, a third of them held out; every line seen within 0.38 points,
half a pixel on Windows, whose Excel draws a line in the pixel its place falls in: rounded down to
a pixel, every line's place is Excel's pixel; the test names the charts left out). A
category axis has a major line at the start of every slot, whichever labels are skipped, or of
every `tickMarkSkip`-th; with the categories at the plot's edges, at the categories themselves. A
date axis has them at its major units. The axis's end has one only where a step falls on it. Minor
lines stand halfway between a category axis's major ones, none where that is a slot's edge (an
even `tickMarkSkip`), at a date axis's minor unit (its base unit where the file states none), and at
a value axis's minor unit (a fifth of its unit). Major tick marks, where the file has them, are
2.25 points long, at the major lines' places. Reported (`chart.look`): a radar chart's minor
gridlines and tick marks and every axis's minor tick marks, which are not drawn; minor lines with
an odd `tickMarkSkip` past 1, whose place was fitted; and columns, bars and stock charts whose
categories Excel puts at the plot's edges (`midCat`), drawn between them.

A label linked to its source is written in the number format of its first cell, as the viewer's
region has it (the cache names the format as the Excel that saved it showed it), and every label by
the sheet's regional settings (§3.2): separators, month and day names, the short date. sheetmosaic
reads none of the computer's own settings. A series without a name is `Series1`, in Excel's display
language, English here whatever the region. An axis's own format that is a built-in date's or time's
code (`d-mmm`, `h:mm`, the platform's own short date) is that built-in, so the region's form of it
(`01. Jan`); an amount's code stays as stated (`charts_de`, `regional_charts_de`). An axis's own
format is its labels' alone: a legend of points names them in their cells' format. A data label
leaves out the blank a format's `_)` ends with, an axis's label keeps it. With labels in Germany's
region the rules fitted on the United States' hold: 463 of the 464 charts of `charts_de` on Windows,
and 459 on the Mac, are within half a point or reported. The others: on Windows `dates_57`, wrapped
labels in Times New Roman 13, its plot 0.53 points higher in Excel (cause not found); on the Mac
`dates_63`, a date axis over 64 months for which Excel takes a unit of 3 months, where it takes 4 on
Windows and in the United States' region, as here (cause not found), and four stock charts whose
series are named by date cells (`dates_21`, `dates_105`, `dates_117`, `dates_123`), where the boxes
Excel's scripting gives hold the names in the United States' form (the window is not captured; Excel
for Windows has them in the region's). Known deviation: Excel shows only the entries that fit of a
legend at the side too tall for its chart (10 of 12 in a chart 212 points high, in each of the four
regions); sheetmosaic draws them all and reports the chart (`chart.look`), as it does every
automatic legend that leaves less free height than Excel was seen to leave, and one at the bottom or
top wider than its chart.

The value scale: data from zero (the lowest at most 5/6 of the highest) run from 0 to the highest
plus 5 %; narrow data from the lowest less half the range (a scatter chart's: less 5 %) to the
highest plus 5 % of the distance from there; data crossing zero take 5 % of the range past each
end, negative data the mirror image; 100 % stacked data no headroom. The unit is the smallest 1,
2 or 5 times a power of ten for which the unrounded span is at most `N` units, the ends then
rounded outward: `N` is the plot's height before its axis labels over the value labels' `H`,
less 2, at most 10; on a horizontal axis its width over 1.25 times the top value's digits (at
least 6) in digit widths. Labels in General are written nine characters wide on every axis,
its format its own or linked to its source (`xlformat.format_value(..., width=9)`, xlformat's
captures of chart axes, both platforms; Excel for Windows' windows of `horizontal_*` show
`5E+09` and `5E+10`). The room the plot leaves a horizontal value axis's labels, and the count
of its units, are those of its labels written eleven characters wide, its format its own or
linked to its source: the plot leaves half of `5000000000` past its right edge where `5E+09` is
drawn, half of `50000000000` for `5E+10`, and half of `6E+11` for 6 times 10^11 (`horizontal_*`
and `scales_bar_large`: eleven charts of values from 10^-9 to 10^13, every plot within half a
point). A bound or unit the file fixes is taken; a bound fixed
with the other automatic is reported (`chart.scale`).

Bars take the group's gap width and overlap (a stacked group's series in one bar where the
overlap is 100); stacks add each sign apart, 100 % stacks over the values' absolute sum. Lines
and markers stand at their categories' middles (at the plot's edges with `crossBetween`
`midCat`), scatter points at their values, a pie's slices clockwise from its first slice's angle.
A data label is centered at its point's place: 3 points inside or past a bar's end or base, 5.5
right of a line's or scatter's point; it is the text plus 6 wide and the line pitch plus 3 high,
in the font of the series' own labels where they have one; a centered label stays centered on a
segment shorter than itself (`stacked_*_labeled`).
Labels on stacks of both signs are reported (`chart.labels`).

Manual layout (`manualLayout`; suite `charts`, `manual_*`: 76 charts of seven kinds in several
sizes and fonts, every box of those drawn within half a point on both platforms). An element
placed at an edge sits at its fractions of the frame, `(x W - 4, y H - 4)` in the chart area (`W`
and `H` the frame), its size `w W` by `h H` or to its right and bottom edges (`edge` widths), or
its automatic size where the file gives none; a title or legend placed by offsets sits `x W` and
`y H` from its automatic place. Nothing else moves: a title or legend placed by hand leaves the
plot where it would be with that element in its automatic place, and a plot placed by hand
leaves the title and legend in theirs. A plot's box is its inside box (`layoutTarget` `inner`)
or the box round its axis labels (`outer`); between the two Excel keeps the labels' room: the
side labels' widest plus their gap plus 1.5 on the left, half the top value label's line on top
(but on a bar chart), the band under the plot plus 1.5 at the bottom, and on the right half the
last label plus 6 on a bar chart (its last value label), a scatter chart (its last X label) or
one whose categories sit at the plot's edges; an inside box whose labels' room would pass the
frame's left edge moves right (`manual_42`; not seen on a bar chart, whose category labels' room
by hand is narrower: `manual_32`). The value scales are counted from the outer box: its height,
and its width short of the right-hand room. A pie or doughnut is a square centered in its box.
A legend placed by hand has its entries placed approximately (`chart.look`). A plot placed by
offsets keeps the file's size but sits from a base that eleven charts do not settle, so it is
not drawn; one unit differs (`manual_17`: 20 where the outer box gives 10, the 23 others alike).

Area, doughnut, radar and stock charts take the rules above for the title, the legend
(area, stock and a filled radar keyed by boxes, other radars by lines), the room they leave and
the fonts (suite `charts`, `area_*`, `doughnut_*`, `radar_*` and `stock_*`, 52 charts: every
box, scale and point within half a point on both platforms). An area or stock chart is laid out
and scaled as a line chart of its data (stacked area as stacked lines; a stock chart over every
series): an area's categories at the plot's edges (`crossBetween` `midCat`, which Excel writes
for them), each series filled down to the axis or the stack below; a stock chart's high-low
lines from each category's highest value to its lowest, its up-down bars from the first series
to the last, as wide as columns of their gap (reported: their place is not in Excel's object
model). A doughnut takes the pie's square, its hole `holeSize` of the radius (the schema's 10
where the file has none), its rings the rest, the first series innermost. A radar chart takes
the pie's room without the half value label over the plot; its web is that square inset by
`m = D + 4/3 A - 5.25` of the category labels' font on every side, its spokes clockwise from
the top, its scale from zero to the highest value with no headroom in at most
`(R + 2H) / 1.25 H` units (at most 10, `H` of the value labels' font). Its labels are placed by
rules fitted on Excel for Windows' windows of 15 radar charts (`radar_*`, `radar_text_*`; nine
faces at 8 to 14 points; the ink a median of 0.43 points from the category labels' anchored
edges and 0.63 from the value labels' right edges, side bearings included:
`tests/captures/windows/chart_ink.tsv`) and still
reported (`chart.labels`): held out on Windows they come as close (`radar_held_*`, twelve
charts: medians 0.39 and 0.51), but Excel for Mac's windows are not captured, and the ink, side
bearings included, does not show each label within half a point: each category label at a point
4 points out along its spoke, starting there on the right, ending there on the left, centered on
it vertically, or straight up or down centered on it with its box's edge there; the value labels
right-aligned two digit widths left of the first spoke, centered on their rings. A scale over
data all within its top sixth is reported (`chart.scale`).

The look is what the file states for each part; where it states none, Excel's own for a chart it
inserts: the theme's accents in order (then darker and lighter), text in text 1 at 65 %, data
labels at 75 %, gridlines and the category axis in text 1 at 15 %, three-quarter-point lines,
2.25-point series lines, the chart area white. A chart that states no text properties (openpyxl
writes none) takes 10-point text, a bold title of 10 points where the file gives its text
(openpyxl) and of 18 where Excel makes it of a series' name (XlsxWriter's pie), and text 1.
Gradients and patterns drawn solid, Excel's own markers drawn by the series' index and text in a
face xlformat does not measure (measured as Calibri) are reported (`chart.look`), as is a chart
style other than the colorful ones (`c:style` 2, 10, 18 and so on) whose series state no colors:
its palette is not measured, and the accents are drawn. Every line of text is drawn in the face the
fitting rule chooses (§7.3) and fitted to Excel's width.

## 5. Reading

sheetmosaic reads a workbook through xlio (`xlio==0.13.*`), the sheetmill project's reader of
`.xlsx` and `.xlsb` files, after a check of its own (§5.5). openpyxl is not imported at run time;
the tests and the documentation's examples build workbooks with it.

### 5.1 What the reader takes from xlio

- **The workbook** (`xlio.open`): the sheet list with each sheet's kind, state and tab color, the
  first book view's active tab, the date system, the defined names (print areas and titles,
  §4.18), the theme's colors and fonts, the indexed palette, and the cell formats with their
  fonts, fills, borders and alignment, read by the cell's style index.
- **Each sheet's structure**: the sheet format, `<cols>`, every `<row>` with its height, hidden
  flag, outline level and format, `<mergeCells>`, `<hyperlinks>`, the first `<sheetView>`, the
  outline settings, and the sheet's relationships and unparsed children, which the detectors
  read (§3.7).
- **Each sheet's cells**, in one pass of `Sheet.cells(rich=True)` (§5.4): value, type, style
  index, formula text and rich-text runs.

Values arrive as Excel reads them: numbers as doubles (a whole number below 2^53 in magnitude
becomes an `int` in `Cell.value`), booleans, error codes (an error rich value behind `vm` wins
over the cached value), and text with OOXML's `_xHHHH_` escapes decoded (§5.6). A `t="d"` cell,
ISO 8601 text, becomes its date serial (§5.3).

Two facts about openpyxl as a writer matter for the tests that build workbooks with it:
- it writes an uncached formula as `<f>…</f><v></v>`, an empty value element rather than none;
- it drops a column width of 0, treating it as unset.

### 5.2 Memory and time

`bench/load_modes.py` writes a workbook of 100,000 rows × 20 columns, 2,000,000 cells: floats
with a number format, strings, datetimes and integers, with bold and a fill on every 50th row.
It is 18.8 MB on disk. Best of three, each in a fresh process (Python 3.11, Apple M4 Pro):

| what | time | peak RSS |
|---|---|---|
| sheetmosaic's package check (§5.5) | 0.13 s | 39 MB |
| xlio's cell stream alone, every cell | 4.57 s | 36 MB |
| `sheetmosaic.open(path).sheet()`, the whole sheet as a `Sheet` | 8.50 s | 384 MB |
| openpyxl's read-only mode, for comparison | 6.54 s | 39 MB |
| openpyxl's normal mode, for comparison | 7.46 s | 928 MB |

The stream holds one row at a time; a `Sheet` holds every cell of the range read, so its memory
grows with the range (`max_cells`, §5.5, bounds it).

Reading and laying out a large workbook are measured on the one `bench/large_workbook.py` writes
(§5.7 compares the recalculation modes on it): six sheets, 264,408 rows and 14.8 million cells,
nearly all of them styled and empty (two sheets 99 columns wide), a sheet of 37,000 values, 76
cell formats and 675 strings; its scale multiplies the rows. Its styled empty cells (wrap and top alignment, a number format, a font, no fill or
border) draw nothing, so its used ranges (§3.2) hold 2.65 million cells. `bench/layout.py` (every
sheet in `excel` mode, read time apart) and `bench/read.py` (every sheet read,
`recalc_on_load="excel"`), on the workbook at scale 1, best of three, each in a fresh process
(sheetmosaic 0.10.0 with xlio 0.8.0, xlformat 0.15.0 and xlrecalc 0.16.0; Python 3.11.18, macOS,
Apple M4 Pro):

| | time | peak RSS |
|---|---|---|
| layout, every sheet in `excel` mode | 12.59 s | 883 MiB |
| read, every sheet | 39.33 s | 721 MiB |

Each repeated within 1 % in time and 7 MiB in peak over the three runs. Time and memory grow
with the cells of the range read and laid out, which a `Sheet` and its layout hold whole; a styled
empty cell counts in that range when it draws something, a fill or a border (§3.2).

### 5.3 Dates stay serials

A date is a number under a date format, and the reader keeps the number: xlformat formats the
serial itself. Converting through `datetime` would lose information, as openpyxl's conversion
showed (`bench/date_fidelity.py`):

- serials 59 and 60 both become `1900-02-28`, where Excel shows serial 60 as `1900-02-29`, which
  xlformat reproduces (quirk `leap_year_1900`) only from the serial;
- rounding to the millisecond changes the displayed second of 106 in 200,000 random serials under
  `hh:mm:ss` (`28139.378153931324`: `09:04:32` from the serial, `09:04:33` from the `datetime`).

A `t="d"` cell holds ISO 8601 text, which Excel reads as a date serial. `_dates.iso_serial` turns
it into one, in the 1900 or 1904 system as the workbook says (1900-02-29 is 60), with the forms
ECMA-376 lists and the `PT..H..M..S` durations.

### 5.4 Reading strategy

xlio reads the sheet format (`<sheetFormatPr>`), `<cols>`, each `<row>`'s height, hidden flag and
format (a `<row>` that sets nothing included), `<mergeCells>`, `<hyperlinks>` and the first
`<sheetView>`'s settings, each value as Excel takes it (`_structure.fill`,
`_read_links.with_elements`). The cells come from one pass of xlio's stream (`Sheet.cells` with
runs, in `Book._stream`), which gives at the same time:
- the bounds of the cells that draw something, which with the merged ranges make the used range
  (§3.2), the other cells with an element as each row's first and last column, which a table or
  a conditional format that draws on a blank may add (`Book._extent`), and the rows with cells,
  which with xlio's rows make the rows the file lists (§4.7);
- formulas without a cached value, strings with runs, shown phonetic guides, and formulas that
  call `HYPERLINK()` (`_read_links.add_formula`, §4.10);
- every formula, for the recalculation check while it takes them, and the formula cells and
  array ranges of the range read, for the values on opening (§5.7).

Each sheetmosaic cell is built as the stream yields it and kept in its row's list; no `xlio.Cell`
is kept, and a row's cells share one row number (each cell's own `int` cost 32 bytes a cell).
With `ref`, only the cells inside it are built, but the whole part is read, since the used range
needs every cell. Without it every cell is built, and the rows past the used range are let go
before the grid is made: a sheet of styled empty cells to a far corner lays out only what draws. The style notices go to a collector of their own, merged after the sheet's own
notices, so the notices keep the file's order. The sheet's other children reach the detectors as
xlio's models (`_detect.sheet_notices`), drawings, VML, the background and tables through the
sheet's relationships, everything else as `Sheet.unparsed`. A test reads files whose
`<dimension>` is missing, too small and too large, and checks the used range and that no cell is
dropped.

Measured: the workbook of §5.2 in §5.2's environment, `bench/read.py --trace`, two runs alike.
Python's live allocations peak at 618 MiB while its sheet `Grid B` is read: 65,523 rows of 99
cells streamed and built, of which the 655,230 in its used range are kept. The peak is the cells
built before the rows past the used range are let go.

### 5.5 Untrusted files

**Refusals come before anything parses the file**, in `_package.open_package`, which `Book` calls
before `xlio.open`. xlio reads the parts itself, some whole, with the same `zipfile` on the same
bytes, so a check of every entry covers whatever it reads, including what it reads lazily and
whichever part it decides is the workbook.

**The check**, `_package.check_package`:
1. From the central directory, with nothing decompressed: the number of parts, each part's size
   and the total against `ReadLimits`; a name used twice; a method other than stored or deflate;
   encryption.
2. One streaming pass over every entry, whatever its name: inflate it through `zlib` from its
   local header and refuse it unless it produces exactly the stated size; hand its first bytes to
   `_package._Prolog`.

**Why the sizes must be made true.** `zipfile` stops its output at the central directory's size,
on Python 3.11 to 3.14 and for all four methods, and a CRC of the prefix makes that read succeed.
But `ZipFile.read` decompresses first and cuts afterward: a 1 MB deflated part stating 1,000 bytes
peaks at 2.07 GB in 0.3 s, up to the 2 GiB `ZipExtFile.MAX_N` allows, and bzip2 and LZMA, which
take no output limit at all, do the same without that bound. `ZipFile.open` with a bounded read
stays at 18 MB, but a reader that calls `read` gets the first behavior. Measured with
`bench/load_modes.py` on the workbook of §5.2, the whole check takes 0.13 s at 39 MB peak. Once
it has passed, every later read, xlio's included, can rely on the sizes.

**A DTD is refused, in every part, under any name.** expat itself reads the prolog
(`StartDoctypeDeclHandler`, stopping at the first start element, within 1 MiB), so a comment
before the DTD, UTF-16 and any other encoding the parsers accept are seen as the parsers will see
them; a part's name decides nothing, because `[Content_Types].xml` and the relationships name the
parts. Without a DTD there are no entities, which removes:
- expat's own defense as a dependency. Amplification limits exist only from expat 2.4: under
  2.2.8 a billion-laughs part was still growing when stopped at 4 GB after 60 s;
- what that defense allows. It is a ratio, not a cap: a 36 KB file with one large entity used 90
  times expands to a 3 GiB string, 5.9 GB peak.

External entities are not fetched (file and HTTP, general, parameter and external subset), and a
refused DTD keeps it so. A part expat cannot read at all, such as an image, passes: no parser
that would expand an entity accepts it (lxml reads UTF-32, which expat cannot, and leaves its
entities unexpanded). An encoding expat refuses by name is refused here too, because another
parser may accept it.

**What Excel does** (suite `package`, `CAPTURING.md`): it opens none of these. A `<!DOCTYPE>`, a
bzip2 or LZMA part, a name used twice and all three kinds of false size give error -50 with alerts
off, between two controls that open. So a refusal never turns away a file Excel opens without a
repair. A DTD stays refused whatever Excel does.

**Numbers no column, row or font can have** (suite `package`, 68 cases) reach no arithmetic.
`_structure.py` and `size` in `_style/font.py` take them as Excel does, and refuse what Excel
refuses:

- **`<col width>`** is kept in points modulo 65,536, at the Normal font's digit (6 pt at Calibri
  11): 256 and 1e4 are as usual, 1e6 is 6036.5 units, -1 is 10921, -100 is 10822 (a negative one
  with one more point). From 1e9 to 1e300 it is one point (0.09 units). NaN, either infinity and
  1e308 are 0, a hidden column.
- **`<row ht>`** is its magnitude: -0.5 is 0.5, -100 is 100. Past 409.5 it wraps in twips modulo
  65,536 and is capped there: 410, 1e6, 1e9 and 1e30 are 409.5, and 1e4 is 169.5. NaN and either
  infinity are ignored, and 1e308 is 0.
- **Font size** is its magnitude from 1 to 409.5: -1 is size 1, -2 and -10 their magnitudes, and
  409.5 is shown as 409 but laid out wider. 0, 0.5, -0.5, 410, 1e6, 1e30, 1e308, NaN and infinity
  are refused.
- **`defaultColWidth`:** NaN and infinity are ignored, and 1e308 makes every column 0. 255 is
  kept (1,530 pt at Calibri 11). Negative numbers, 256 and past, 1e30 and `99999999999` are
  refused.
- **`baseColWidth`:** 256 and past are refused; -1 and `99999999999` are ignored, and 255 gives
  columns of 10 characters.
- **`defaultRowHeight`:** NaN and infinity are refused. Without `customHeight` a number is ignored,
  as ever (§4.7). With it, -1 is 1 pt, and 1e308 acts as `zeroHeight`.

The suite `package_more` settles the edges (Excel 16.115): a width past 1e30 is one point up to
1e300, a `baseColWidth` of 255 gives columns of 10 characters, and a font size of 409.5 opens.
xlio reads these numbers as Excel takes them, a width at Calibri 11's 6 pt digit; sheetmosaic
wraps a width again at the Normal font's own digit, as Excel does (`_structure.width_at_digit`:
under Calibri 14, 7 pt, 1e6 is 53,184 pt and -1 is 65,530). A Normal font xlformat has not
measured keeps the 6 pt digit. Where 0 starts between 1e300 and 1e308 is not captured. Row heights
come from xlformat's row model from 1 to 72 points (a font size of 1 gives a 4 pt row, as in
Excel), and past 72 from 72's height scaled with the size (unverified), at most 409.5, Excel's
tallest row, which a 409 pt Normal font gives (§4.7). A known deviation of sheetmosaic's own: a size
of 409.5 is kept, where Excel reports 409.

**A column in `characters` mode is at most 255 characters**, Excel's own limit, whatever its width
in points. Each character costs about 10 bytes in every row while the rows are built (the canvas),
so without the cap a tiny file with a width of -1 needed 1.1 GB per 10,000 rows, and about 111 GB
for a full column; with it, a full column peaks at 3.6 GB. `excel` mode keeps Excel's width, which
costs nothing per point.

**`ReadLimits`** has `max_parts`, `max_part_bytes`, `max_total_bytes`, `max_cells` and
`max_vml_bytes`; `ReadLimits.UNTRUSTED`, a class attribute as `xlio.ReadLimits.UNTRUSTED` is
xlio's, holds the lower limits for files from people one does not trust, and `serve` reads with
it:

| limit | library, `view` (defaults) | `ReadLimits.UNTRUSTED`, `serve` |
|---|---|---|
| `max_parts` | 100,000 | 10,000 |
| `max_part_bytes` | 4 GiB | 256 MiB |
| `max_total_bytes` | 16 GiB | 1 GiB |
| `max_cells` | 100,000,000 | 1,048,576 (one full column) |
| `max_vml_bytes` | 1 GiB | 8 MiB |

**`max_vml_bytes` bounds a legacy (VML) drawing**, the part that holds notes' boxes and form
controls. It is read whole, as text: xlio refuses one over the limit when it reads notes' boxes,
and `_detect._vml`, which searches it for form controls, refuses it by its stated size before
reading it. Its default is xlio's own.

**`max_cells` is a grid area**, not a count of populated cells. It is enforced before anything is
allocated, on what is actually read: `ref` when given, otherwise the used range from the cell
stream and the merges, never `<dimension>`. Without it, a 4.6 KB file with a merge
`A1:XFD1048576` or a cell at `XFD1048576` reaches 6 GB in 30 s, and so does
`?ref=A1:XFD1048576` on an ordinary file. It applies again to the layout, through `Sheet.max_cells`:
one 32,767-character string, which Excel allows, spills over 3,710 columns, so `A1:A1000` of that
sheet is 3.7 million rendered cells, 2.3 GB. Empty columns past the range are therefore neither
formatted nor counted until the layout knows which ones spilled text reaches.
The layout's map of merges is clipped to the range read, because a merge can cover the sheet.

**What the limits leave.** Parts are not equally expensive, and the costs are proportional to
what the limits allow:

| part, sizes honestly declared | on disk | time | peak |
|---|---|---|---|
| `sharedStrings`, 256 MiB of 24-byte entries | 0.6 MiB | 33 s | 2.5 GB |
| `sharedStrings`, 1 GiB of 24-byte entries | 2.5 MiB | 131 s | 7.2 GB |
| `sharedStrings`, one 1 GiB string | 1.0 MiB | 1.9 s | 2.4 GB |
| styles or theme, 256 MiB of elements, parsed whole | 0.3 MiB | 29 s, 10 s | 6.5 GB |
| worksheet, 1 GiB of one-cell rows | 3.0 MiB | 169 s | 2.6 GB |

A lower limit only for parts parsed whole was ruled out: which parts those are is the reader's
internal detail (styles, the theme and drawings among them), so a split would follow every
change in it. The library's defaults stop what could hardly be read
anyway and do not make it safe on a small machine: 100 million rendered cells take tens of GB. A
service lowers them, as `serve` does with `ReadLimits.UNTRUSTED`.

**Who reaches `serve`.** It has no upload and answers only GET and HEAD. A crafted file arrives
through whoever can write to the folder, or a file the operator saved there; the 6.5 GB above
needs that. Any HTTP client chooses the file, `sheet` and `ref`, with no authentication, and is
stopped by the cell limit: a full column of one number costs 6.6 s and about 1 GB. Two reads run at
once, each holding its slot through layout and rendering. A request that gets no slot within 2 s
is answered 503 with `Retry-After`, not queued, since blocked threads would be unbounded too. Bound
to a loopback address, the server answers only to `localhost`, `127.0.0.1`, `[::1]` and that
address, with 403 otherwise: without this, DNS rebinding would let any web page read the folder's
sheets. Only the name is compared, as Django's `ALLOWED_HOSTS` and Vite's `server.allowedHosts`
do, because a tunnel brings its own port. Bound to anything else it answers to any name and anyone
who can reach it can read the folder; it has no authentication.

**What reaches a terminal.** A control character in output is a command to the terminal: ESC, and
U+009B, the one-character form of `ESC [`, which XML can hold. Cells lose them in the layout (§4.1).
Everything else the command line prints that a workbook, a file name or a client can influence
goes through `_model.one_line`, which also drops line breaks, so a name cannot forge a line: every
message on standard output and error, sheet names from `--list`, the sheet name and font names in
HTML, and `serve`'s log lines, since a request line is anyone's and overriding
`log_message` gives up `http.server`'s own escaping. The model keeps the original, so `--sheet`
matches the name as the file has it. In `serve`, sheet names in pages are only escaped for HTML.

**What reaches markup.** The HTML backend escapes cell text and sheet and font names; a theme color
is used only if it is six hex digits, since it goes into a `style` attribute. Markdown escapes what
acts as markup in a table cell, which holds inline content only: `\\`, `` ` ``, `*`, `_`, `[`, `]`,
`<`, `&`, `~`, `|`, `$` and `@`, and the first character after a bare link's scheme or `www`, with
no other change, so numbers stay readable. Checked with cmark-gfm, markdown-it and mistune, with
HTML allowed. A lone carriage return is dropped, since it would end the row. An email address
remains a link in cmark-gfm whatever is escaped: the same text, as `mailto:`.

**One open file.** `Book` opens a path once, for the check and for every read after it, so a path
swapped after the check is not what gets read. A file overwritten in place during a read still
could be, and `Book` is for one thread at a time. `_package.open_package` gives advice for `.xls`,
looking at the content first and the name second.

**Binary workbooks (`.xlsb`).** xlio reads one as the `.xlsx` of the same workbook, each binary part
converted as it is read, and sheetmosaic asks it for everything: the sheets and their kinds, and
`showObjects`, come from its workbook for both formats, and no part of the package is parsed here
but the drawings, which are XML in both. `tests/test_binary.py` shows 18 workbooks that Excel for
Mac, and again Excel for Windows, saved in both formats alike in every output, notices included. One
output differs: Excel leaves a form control's properties out of the binary file, so a drop-down and
a list box take the arrow of a control kept in VML alone (§4.25; that Excel draws it so in a binary
workbook is unverified, no capture in this repository yet). A note's identifier, which Excel leaves
out too, draws nothing. What xlio lists as not read (`Sheet.unparsed`, elements of its own that give
a path and a count) is reported where the same element of an `.xlsx` is: embedded objects, each
counted; an extension of a later version, by the URI an `.xlsx` has it under where xlio knows that,
so that one silent there is silent here, else by the type of its first record; a record of no known
kind; and formulas it could not read, with their cells, where recalculation on opening would compute
them. Scenarios, custom views, smart tags and the like stay silent, as there. A notice says "binary
workbook" where `Workbook.format` is `xlsb`, and "workbook" for any other kind that xlio comes to
read.

A binary part grows as it is converted: a formula of 250 names of 200 characters is 1.5 KB stored
and 50 KB as text. xlio counts what a part becomes against `max_part_bytes` and, with the part as
stored, against `max_total_bytes`. So a file small on disk is refused by what it becomes
(`tests/test_binary.py`). The limits bound the bytes converted, not
the memory of the cells, formats and strings kept of them.

**Errors.** `PackageError` is a `ValueError`, and `LimitError` a `PackageError`, as in xlrecalc; the
classes are separate, and xlrecalc's refusals while computing are reported, not raised (§5.7). xlio's refusals become
sheetmosaic's: its `LimitError` a `LimitError`, its `PackageError` a `PackageError` ("cannot read
this workbook: ...") with the original as its cause and the file's folder dropped from the
message, since `serve` shows messages to clients. A path that cannot be opened keeps its
`OSError`. **Measured for no false refusals:** the 15,935 workbooks of two public corpora (the
Enron spreadsheets and xlcalculator's test workbooks) all pass the check, at about 1 ms each, and
all open.

### 5.6 Text as xlio returns it

xlio decodes OOXML's `_xHHHH_` escapes in cell text, shared and inline strings and cached text
results, as Excel does (`layout` rows 190 to 193, and xlrecalc's capture of the same rule):
`_x0041_` is `A`, hex digits in either case, `_x005F_x0041_` the text `_x0041_`, and three digits
no escape. A `<t>` without `xml:space="preserve"` loses its leading and trailing whitespace, as in
Excel (xlrecalc's capture `whitespace`). Escaped UTF-16 surrogates join into the character they
spell; a lone one, which no output can encode, becomes the replacement character.

Rich text keeps its runs in shared and inline strings alike (§4.16).

### 5.7 Values on opening

A formula cell shows what Excel shows when it opens the file: the cached value where Excel keeps
it, a computed one where Excel recalculates. Which formulas Excel recalculates is xlrecalc's
rule, captured there (`open_calc`, `volatile_names`): every formula in a file without `calcPr`,
with `fullCalcOnLoad`, last calculated by an older Excel (`calcId`), not saved by Excel (no
`<fileVersion appName="xl">`), or calling a volatile function in a cell Excel did not mark
`ca="1"`; otherwise only the marked cells (volatile cells and their dependents); none in manual
calculation. `recalc_on_load` takes xlrecalc's three values with its meaning: `"excel"`, the
default, that rule; `"full"`, every formula evaluated, no cached value trusted; `"off"`, none
but the formulas without a cached value and the volatile ones. The earlier words `"always"` and
`"never"` are taken for `"full"` and `"off"` with a `DeprecationWarning` (on the command line, a
line on standard error) and will be removed in 1.0; xlrecalc is given the new word. `open`, `read`, `Book`, `make_server` and the command line's
`--recalc-on-load` take it. The loader computes as the sheet's platform and regional settings
say (§3.2): on Excel for Windows `CHAR` and `CODE` in Windows-1252 (`CHAR(128)` is "€") and text
ordered and compared as Excel for Windows orders it, from xlrecalc's captures of Excel for Windows.

**Work only where it is needed.** Each worksheet's cells pass through an `xlrecalc.Loader`
(`_recalc.Recalc`) as `Book._stream` reads them, so the engine is built from the reader's own
reading of the file. Which formulas Excel recalculates is the loader's `opening`, asked once,
when a range read has formulas: the workbook part settles most files; otherwise the formulas fed
decide, and the worksheets not read yet get a formulas-only reading (xlio's `Sheet.formulas`, no
values). The answer is the whole workbook's, since a volatile cell or a formula without a value
on one sheet changes what another shows. A range without formulas asks nothing, and an
`opening` of `"none"` (Excel recalculates nothing; the others are `"all"` and `"some"`) keeps
every cached value without an engine: the loader is let go and has compiled nothing.
Otherwise one engine per `Book`, taken from the loader on first use (`Loader.workbook`), gives
the value of each formula cell of the range and of each cell an array formula or data table
fills there, and its status (`Workbook.status`: computed, or the file's value kept, and why).
The range's values are read in one call, `Workbook.values_at`, which evaluates their stale
precedents in one pass and gives each the value reading the cells in turn in the same order
would; should it raise, the cells are read one by one (`Workbook.value`), so that each failing
cell keeps its own error. Each status is read after every value, so the report's passes run
once. The engine computes what is asked for, and reads only the sheets that evaluation reaches; a
sheet no value reaches is not read for it. The loader stays while the book is open, so a sheet
the book reads later is recorded as it is read; a sheet the engine read first is read from the
file again when the book reads it. Read so, in one pass or cell by cell, values differ from a
whole recalculation's in two ways only (xlrecalc's `Workbook.value` and `Workbook.values_at`):
the draws of `RAND` and the other random functions follow the order cells are read in, and a
step limit counts each read apart (the one pass gives each read its own allowance of steps).
xlrecalc is given the open workbook, not the file's path, so `CELL("filename")` shows empty text
where Excel shows the file's path (a known deviation, not reported).

**What xlrecalc does not compute** keeps the value the file holds: a function or construct it
does not implement, a cell that depends on one, an error inside xlrecalc, a value the model has
no kind for. Each such formula cell is reported as `value.not_computed`, with xlrecalc's reason as
the detail (the function's name, or that it depends on one); one without a cached value shows as
empty and is counted in `value.no_cached_value` too. A workbook xlrecalc refuses keeps every
cached value, and the range's formulas are reported with the refusal. A macro sheet keeps its
cached values, since xlrecalc computes worksheets only. An array formula fills the range the
file records for it: a dynamic array that would spill further is not grown. Computed values take
the model's types as read ones do (§3): a whole number below 2**53 an `int`, an error an
`xlformat.ExcelError` with the `ERROR.TYPE` xlrecalc computes (§6.3).

**Measured.** The workbook `bench/large_workbook.py` writes (§5.2; nine `SUM`s over their own
sheets and no `<fileVersion appName="xl">`, so Excel recalculates them all), every sheet read in
the book's order by `bench/read.py`, best of three, each in a fresh process, the tree at
`fb73515` with the dependencies of its lock file (Python 3.11.18, Apple M4 Pro, macOS, a load
average of about 6): 40.3 s and 784 MiB under `"excel"`, 40.3 s and 795 MiB under `"full"`,
39.8 s and 793 MiB under `"off"`. The modes differ by less than the runs vary (about 5 %): nine
formulas over sheets the reader reads anyway cost nothing measurable, and no sheet is read twice.
The run compares the modes; §5.2 gives the reader's time and memory as last measured, with the
versions it names, §5.4 its traced peak. Formulas that are computed cost time: against the same
reader without recalculation (`fc1e731`), measured together on a quiet machine, the highest peak
of three, the tree at `ddf2532`, a workbook openpyxl wrote, 100,000 rows of 4 formulas with no
values, took 2.7 s and 178 MiB without, 7.7 s and 314 MiB with, nearly all of it computing
400,001 formulas one read at a time; the same workbook with its values and marked as Excel saves
it, where nothing is recalculated, 2.8 s and 170 MiB without, 3.7 s and 255 MiB with, the
loader's recording.

## 6. The xlformat seam

### 6.1 The call

For every cell holding a number, text, boolean or error:

```python
xlformat.format_cell(value, number_format, column_width=w, font=cell_font,
                     normal_font=normal_font, date1904=sheet.date1904)  # excel mode; and
                                                                        # characters mode's numbers
xlformat.format_cell(value, number_format, width=n, font=cell_font,
                     normal_font=normal_font, date1904=...)             # characters mode's texts,
                                                                        # and all under a scale
xlformat.format_cell(value, number_format, font=cell_font,
                     normal_font=normal_font, date1904=...)             # none mode
```

Each call also passes the sheet's `platform=`, `regional_settings=` and `show_zeros=`, left out
above.

- `value` is the raw serial for dates (§5.3), never a `datetime`.
- `w` is the column width in dialog units, from the file width through xlformat's conversion
  (§6.4).
- For a merge anchor, `w` is the merged width (§4.4).
- `cell_font` and `normal_font` are `xlformat.Font(name, size, bold, italic)`, from the cell's
  font and the Normal style's, built once per distinct font. A call with `width=` counts
  characters and one without a width measures nothing, so there the fonts change nothing; they are
  passed so every mode makes the same call. `file_column_metrics` takes the Normal font as
  `normal_font=`.
- `NumberFormat.parse` is cached by xlformat, so a repeated format costs nothing extra.

### 6.2 Failures

- **`FormatError`**: the cell is formatted again with `"General"` at the same width, and the sheet
  records one `format.refused` notice naming the format. This is what Excel's repair does.
- **A name in none of xlformat's tables** is drawn in the face `xlformat.fallback_font` names
  for it, xlformat's rule for the face Excel measures a name it lacks as: its widths are
  captured by xlformat on both platforms ([its CAPTURING.md](https://github.com/sheetmill/xlformat/blob/b27bff05682fe973e2306943112bc45d4580ba48/CAPTURING.md) section 2 item 97);
  that Excel draws the glyphs in that face, and the rows and positions laid out in it, are
  unverified (no capture in this repository yet). sheetmosaic passes the font's family class (`Font.family`, read by xlio) and
  measures the text in that face, with one `font.fallback` notice per name and style, its
  context `{"font": ..., "style": ..., "drawn": ...}` naming both faces (outcome `substituted`,
  reason `file`). xlformat's rule follows the style on the Mac (Times New Roman regular,
  Helvetica bold) and the family class on Windows (Times New Roman, Courier New, else Arial).
  `_platform.drawn_face` resolves it once per name, style, family class and character set.
  Where no measured face is named, the font goes on as one without a glyph table (below):
  italic and bold italic on the Mac, which `fallback_font` refuses, and on Windows a symbol (2)
  or Shift-JIS (128) character set (`Font.charset`), for which xlformat's documentation names a
  face it does not measure, whatever the family class.
- **A font without a glyph table** (xlformat measures the families `xlformat.measured_fonts`
  lists, 27 on the Mac; others would raise `LookupError`), or **a style it is not measured in**
  (`measured_fonts` lists a family's styles: on Windows MS Sans Serif in its regular style only),
  and with no fallback face: **decided**, the layout measures it as Calibri at the same size and
  style, and records one `font.no_metrics` notice per family, only where the font's
  widths decide the layout (the Normal font for column widths; cell fonts in `excel` mode, and
  those of numbers in `characters` mode, §2.2).
  Character mode was rejected because it counts a comma like a digit, which makes HTML disagree
  with Excel on more cells than a proportional approximation does. What it costs, captured
  before xlformat measured Arial (`spill_neighbors`): Excel's Arial 11 numbers in a 22 pt column
  showed `##` where Calibri's widths gave `###`; another face costs the same kind of difference
  (Times New Roman's rows, §4.7).
- **A font with glyph tables but not every metric**: xlformat's row, line and inset functions
  cover fewer families than its widths (on the Mac, `row_metrics` and `vertical_metrics` miss
  some measured families and `rule_metrics` more; on Windows, `text_insets` and `rule_metrics`
  cover Calibri, Aptos Narrow and Arial).
  **Decided**: each function that has no metrics for a family is called with Calibri at the
  same size and style, the others with the family's own, and the layout records one
  `font.no_metrics` notice per family and function, its context `{"font": ..., "function":
  ...}` naming the face and the xlformat function (`text_width` for a face without glyph
  tables, measured as Calibri throughout). A family measured in some styles but not others has
  a notice per style, its context naming it (`"style": "bold"`). Which families and styles a
  function covers is asked of xlformat (`_platform.covers`), so a family it adds is measured
  without a change here; a fallback face's metrics are asked of the same way. A size
  a function does not cover keeps its own rule: insets past 72 points are the Normal font's
  (§3.6), rows past 72 points 72's scaled (§4.7). A face the platform does not have is measured
  in the face xlformat substitutes for it (`xlformat.font_substitutes`: on the Mac, MS Sans
  Serif as Times New Roman), with no notice.
- **A size whose widths are estimated** (on Windows, past 24 points at a size `measured_fonts` does
  not list, such as Arial 32 or 44: xlformat takes the face's own proportions, a pixel off in some
  glyphs): one `font.no_metrics` notice per face and size, its context `{"font": ..., "function":
  "text_width", "size": ...}`. A text or a line within a pixel of its column may fit or break
  otherwise in Excel. The Mac has no such size.
- **`ValueError` / `TypeError`** (a value no format shows, or an unexpected type): shown as
  `str(value)`, left-aligned, with one `value.unshowable` notice per format string naming the
  first cell. When a refused format's `General` retry fails so, the notice names `General`.

### 6.3 Error values

The reader wraps an error value (xlio's cell type `e`, or an `xlio.ErrorCode`) as `xlformat.ExcelError`: the pair of
the text Excel shows and the number `ERROR.TYPE` gives, as xlio reads it from the file's form (a
plain code, or a rich value's `errorType` and `subType`) or as xlrecalc computes it. One text can
stand for two errors (`#CALC!` 14 and 15, `#UNKNOWN!` 12 and 19) and one number for two texts
(19, `#UNKNOWN!` and `#PYTHON!`), as xlio's capture [`error_kinds`](https://github.com/sheetmill/xlio/blob/9d78dcef6964a4d1c24ca922bbc81bfd12cf0c4e/tests/captures/error_kinds.tsv)
shows on both platforms (a plain `#BUSY!` is 0, a CSV field's 16), so
each conversion passes both (`ExcelError(e.text, e.error_type)`). An error is not a `str` and is
never equal to its text, as Excel keeps an error and its text apart (xlrecalc's capture
[`error_text`](https://github.com/sheetmill/xlrecalc/blob/0452130a71ce2555d3c9c51eaa0d647a8c5bffab/tests/captures/error_text.tsv): `UNIQUE` keeps both, `=` and `EXACT` tell them apart). A
computed error replaces the cached one when the pairs differ: a cached `#CALC!` 15 recalculated
shows the computed `#CALC!` 14, the number Excel gives `FILTER(1,FALSE)` (xlrecalc's capture
[`error_pairs`](https://github.com/sheetmill/xlrecalc/blob/0452130a71ce2555d3c9c51eaa0d647a8c5bffab/tests/captures/error_pairs.tsv), both platforms), §5.7; the two in one cell unverified (no
capture yet). xlformat formats it like any value: its text under any number format, centered, with no section color (so
the font color applies), and a `#` run in a column too narrow for it (§4.2). Every error
xlio gives is one of the texts Excel shows; a workbook whose error cell holds any other text is
refused, as Excel refuses it (xlio's capture [`errors`](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/errors.tsv): `#UNHEARD!`, `#field!` or a newer code such
as `#SPILL!` in a plain error cell), with xlio's `PackageError`, so no error cell reads as text.
sheetmosaic does not re-export `ExcelError`.

### 6.4 What sheetmosaic takes from xlformat

xlformat provides the measurements and formatting below, row heights (§4.7) and the positions of
underlines and strikethrough (§4.13) included. Every call that takes a `platform` passes the
sheet's (`tests/test_provider_calls.py` checks it); the table leaves the platform arguments out.

| from xlformat | used for |
|---|---|
| `format_cell(value, format, width= or column_width=, font=, normal_font=, date1904=)` → `FormattedCell` | every cell's text, overflow and section color in every mode (`_layout._Formatter`); `FormattedCell.align` is the default alignment (§4.3) |
| `Font(name, size, bold, italic)` | the cell font and the Normal font passed to xlformat, built once per font; a family a function does not measure becomes Calibri for that function, with a notice (§6.2) |
| `file_column_metrics(file_width, base_col_width=, default_col_width=, normal_font=)` → `ColumnMetrics` | column widths: characters from `width` (§2.2), points from `points` (§3.6); `left_inset`, `right_inset` and `digit_width` place text and indent it |
| `column_metrics_from_points(points, normal_font=)` → `ColumnMetrics` | a merged cell's width: its `width` is the `column_width` of the merge's sum of points (§3.6) |
| `text_width(text, font=)` | `excel` mode: spill, placement, wrapping, `distributed` spacing, `fill` copies and `TextRun.width` (§3.6) |
| `row_metrics(normal_font, cell_fonts=, wrapped=)` → `RowMetrics` | row heights: a font's height at its face and size (`font_height`), what an accounting underline adds (`accounting_height`), and a fitted row's height with its cell fonts and wrapped lines (§4.7) |
| `text_insets(font)` → `TextInsets` | where a cell's text starts and ends inside its boundaries, by the cell's font (§3.6) |
| `vertical_metrics(font)` → `VerticalMetrics` | on Windows, a face's height, baselines and line inset in whole pixels (§4.7) |
| `rule_metrics(font)` → `RuleMetrics` | where underlines and strikethrough sit below or above the baseline, their thickness and a double underline's gap, at zoom 100 (§4.13) |
| `builtin_format(id)` | the code of a built-in number format id a cell names without defining it; an id xlformat does not list reads as General |
| `glyph_widths(text, font=)` | where the glyphs of a `TextRun` sit, as the model documents it (§3.6); the layout itself measures whole texts |
| `ExcelError` | cached error values, formatted like any value (§6.3) |
| `FormatError` | a refused number format, shown as `General` (§6.2) |
| `DEFAULT_PALETTE` | the `RRGGBB` of a section color such as `[Red]` (§3.3) |

## 7. Backends

### 7.1 Precedent

- **pandas `Styler`** (pandas 3.1.0): `_translate()` builds one dictionary of cells with
  `display_value`, classes, spans and visibility. Four Jinja2 templates render it (`html.tpl`,
  `latex.tpl`, `typst.tpl`, `string.tpl`). It has no third-party output registration.
- **tabulate** 0.10.0: built-in formats are a module-level dictionary of `TableFormat` named
  tuples. A caller passes a `TableFormat` directly as `tablefmt` instead of a name. There is no
  registration and no entry points.
- **rich** 15.0.0: no registry; anything with `__rich_console__` (the `ConsoleRenderable`
  protocol) or `__rich__` renders.
- **Pygments** 2.21.0: built-in formatters are looked up by name, and third-party formatters
  register through the entry-point group `pygments.formatters`.
- **pandas plotting**: the `pandas_plotting_backends` entry-point group, selected by name.

### 7.2 Interface

```python
class Backend(Protocol):
    name: str
    mode: Literal["excel", "characters", "none"]
    def render(self, sheet: RenderedSheet, out: TextIO, /) -> None: ...
```

A backend writes to a text stream, so the server and large sheets stream instead of building one
string. Backends are classes whose constructors take their drawing options; layout options
(`show_hidden`, `scale`, `max_width`) belong to `Sheet.layout`. Built in:

- `TextBackend`, name `text`;
- `RichBackend`, name `rich`;
- `HTMLBackend`, name `html` (§7.3);
- `MarkdownBackend`, name `markdown`;
- `DelimitedBackend`, names `csv` and `tsv`.

Their constructors' parameters, with their defaults, are in the API reference (`docs/api.md`).

They receive a `RenderedSheet` already laid out in their mode and never call xlformat.
`render()` lays a `Sheet` out in the backend's mode, and lays a `RenderedSheet` out again when
its mode differs.

**Registration (decided): a plain registry, and backend objects passed directly.**
`render(..., to="html")` looks the name up in a module-level dict of the built-ins. `to=` also
accepts any object that satisfies `Backend`, as tabulate accepts a `TableFormat`, so a
third-party backend needs no registration. `register_backend(name, factory)` adds a name. Entry
points (a `sheetmosaic.backends` group, as Pygments does) can be added later without breaking
anything.

`Sheet` and `RenderedSheet` implement `__rich_console__` and import `rich` only inside it, so
`rich.print(sheet)` works without sheetmosaic importing rich at module import time.

### 7.3 HTML

The HTML backend draws `excel` mode's geometry (§3.6) as a **static** page, or as a fragment to
embed: no script, and nothing read from the viewer's system. Geometry is exact (column x, row y,
run starts, clip windows, fills, gridlines); glyphs inside a run may be off by a couple of
points.

- **A fixed-layout table** carries the cells: `table-layout: fixed`, a `<col>` per visible
  column, a height per row, each cell drawing its own left and top gridline as a 1 px border and
  the table its right and bottom edges. A merge is one cell with `colspan`/`rowspan` and the
  anchor's fill; its covered cells are left out.
- **A text layer:** each `TextRun` is an absolutely positioned span inside its origin cell,
  placed in sheet coordinates against the `.sheetmosaic` wrapper, inside a span for its clip
  window (`overflow: hidden`). It is anchored by its `align`: left text by its start, right text
  by its end, centered text by its center, so a font with other widths keeps Excel's anchor and
  is still cut where Excel cuts. **The cells are not positioned**, so the browser paints every
  cell background before any run: spilled text lies over each neighbor's own fill, and the
  spilling cell's fill stays home. Two competing spills are both painted. Each run stays inside
  its origin cell in document order, so copying and screen readers see the cell's text there.
- **Whole CSS pixels.** Every position is `round(pt × 4/3)` px and every size the difference of
  two rounded positions. Measured in WebKit on a page of 300 columns and 310 rows: WebKit floors
  each row height to its 1/64 px unit, so rows of 19 pt (25.33 px) given in points drift 1.2 pt
  in 300 rows; in whole pixels cells stay within 0.25 pt of their exact place at any size, and
  every run keeps its exact offset from its own cell. Font sizes stay in points.
- **Fills** paint the cell and its own gridlines, and the right neighbor's left gridline and the
  top gridline of the cell below take the fill's color, as Excel's fill covers them. A crossed
  boundary (`RenderedRow.crossed`) gets the class `sm-crossed`, a transparent gridline.
- **Pattern and gradient fills, and borders** (§4.12) are two layers of absolutely positioned
  boxes (`sm-fills`, `sm-borders`) written before the table's text, so text lies over them and
  they over the cells' backgrounds and gridlines; their sizes are CSS px, not points. Each
  distinct fill or line is a generated class in the page's stylesheet (`sm-f-` and `sm-b-` and
  letters, not public interface).
- **Baseline:** with `line-height: 1`, a run's `top` is its baseline less 0.8418 em, in pixels;
  0.8418 em is where the baseline of Calibri and Carlito sits in a 1 em box (ascent 0.952,
  descent 0.269).
- **Clip spans only where needed:** a level run scaled to Excel's width, whatever its face, whose
  box lies inside its clip window by Excel's measure is written without the clip span, positioned
  against the wrapper. A run left unfitted or short of Excel's width, a turned one and a rich-text
  one keep their window.
- **Every run is anchored at its alignment edge**, as Excel anchors it: `left:` for left text,
  `right:` (from its window, or from the wrapper's right edge) for right text, its center for
  centered text. A font with other widths then moves where letters start, never where right or
  centered text ends.
- **Which face draws, and fitting** (`_fit`, one module for cells and charts). Excel draws
  glyphs on whole units, `TextRun.width` being xlformat's `text_width` on the sheet's platform:
  hinted whole pixels on Windows, whole points on the Mac. A browser draws a face's own advances,
  and draws a face the viewer lacks in another. So each run is drawn in a face whose advances are
  known, and scaled horizontally to Excel's width:
  - **The bundled face** draws the faces viewers commonly lack: Calibri, Calibri Light, Aptos,
    Aptos Narrow, Cambria, Candara, Garamond, Book Antiqua, Arial Narrow, and any face xlformat does
    not measure. It is Sheetmosaic Sans, Carlito 1.104 renamed (SIL Open Font License; Carlito is
    metric-compatible with Calibri; `fonts/NOTICE`), and its advances are `_bundled_font`'s, for
    every code point it maps. Measured against xlformat's widths at 8 to 12 pt on both platforms,
    its scale to Excel's width has a median of 1.00 for Calibri, 0.99 for Aptos Narrow, 1.06 for
    Aptos and 0.92 for Arial Narrow. Only the bundled face is named for these faces, so a run's
    width is known; a viewer with real Aptos Narrow sees the bundled face's shapes at Excel's
    widths.
  - **Faces that ship with both Windows and macOS** (`_fit.OWN`: Arial, Arial Black, Times New
    Roman, Courier New, Georgia, Verdana, Tahoma, Trebuchet MS, Comic Sans MS, Impact, and
    Helvetica, which Windows draws as Arial) draw in themselves, their advances xlformat's
    (`glyph_widths`, unrounded) for the cp1252 characters it measures, their metric-compatible free
    faces (Liberation, Arimo, Tinos, Cousine) named as fallbacks. Consolas, Lucida Console and
    Courier draw in Courier New.
  - **The fit:** `transform: scaleX()` about the run's anchor, within 0.88 to 1.12 (`SQUEEZE`,
    `STRETCH`, judged on pictures: letters began to look condensed at 0.85; `letter-spacing`, used
    before for Calibri, ran letters together at 0.80). A run that needs less than 0.88 is scaled
    by 0.88 at a smaller size, still placed by Excel's measures; one that needs more than 1.12 is
    stretched by 1.12 and left short, placed by its alignment in Excel's box. A transform leaves
    the text selectable and copyable as it is.
  - **Unfitted:** a run with a character whose width in the drawn face is not known (outside the
    bundled face, or outside cp1252 for an own face) is drawn in its face's own widths and
    reported as `font.unfitted`; with `fonts="none"` the bundled face's faces are named as the
    workbook names them, drawn unfitted and reported the same way; a face the caller maps
    (`font_faces`) is drawn unfitted, as the caller chose. A script could fit such runs in the
    viewer's fonts (about 1.5 KB and a width attribute a run, measuring with canvas `measureText`
    once fonts load); it is not built, and a page stays static. SVG text a run would fit any face
    (`textLength`), as shapes and charts do, but costs about 150 to 200 bytes a run and makes
    selecting across cells select fragments, so cells do not use it.
- **Measured against Excel's window** (`fit_text`, Excel 16.115 for Mac and Excel for Windows,
  one window each at zoom 100): the page rendered in WebKit and measured with the captures' own
  code (ink box, baseline, a wrapped cell's lines, from the page's markers; `fit_page`, by
  `capture/fit_page.py`, held to these figures by `tests/test_fit_page.py`) differs from Excel
  by these medians, in points (page less Excel, Mac and Windows): Aptos Narrow, drawn in the
  bundled face, start −0.24 and −0.25, end +0.25 and +0.12, baseline −0.44 and −0.25 (26 cells);
  Times New Roman, in itself, start +0.25 and 0, end 0 and 0, baseline −0.36 and 0, a wrapped
  line's start and end within 0.75; Calibri, in the bundled face, start 0 and −0.5, end −0.26
  and +0.25, baseline −0.29 and −0.5. Up to 1 pt where a baseline is read from descenders or a
  "Q"'s tail, whose shapes differ in the bundled face. Two cases are not the page's: text in
  the shape of a number starts where Excel's green error triangle is, and Calibri's "Ω" and
  "Δ", outside the cp1252 characters xlformat measures, make the layout's run up to 2.75 pt
  narrower than Excel draws it (Windows), which the page then draws.
- **Fonts.** The bundled face's `@font-face` rules follow each page's markup, written for the
  styles and the unicode-range slices (Latin, Latin Extended, Greek, Cyrillic, other) its text
  used, each once on a page of several sheets or blocks: `fonts="embed"` (the default) embeds the
  slices as WOFF2 data URIs, about 29 KB of base64 for one style's Latin slice; `"link"` links the
  same slices under `font_url`, with the same `unicode-range` (`font_files()` gives the files, with
  `OFL.txt` and `NOTICE`), so the package holds the face once; `"none"` writes none. The rules pin
  Calibri's ascent and descent (0.952 and 0.269 em). A run's `top` is its baseline less its face's
  baseline in a 1 em line box (`Face.baseline`: half the leading above the ascent, from the hhea
  metrics macOS ships for the own faces; unverified on Windows' browsers). Each run's `font`
  shorthand sets its line height (`/1`, a rich-text span's `/0`), since the shorthand would reset
  it to `normal`. Kerning and ligatures are off, as in Excel. The slices are made once by
  `tools/bundled_font.py` (fontTools and Brotli, the `fonts` dependency group) and shipped as data:
  nothing is needed at run time.
- **Paper, headings and colors.** Excel 16 for Mac keeps its cells white in dark mode, so the paper
  is always white and automatic ink black. Excel for Windows in a dark theme is not captured
  (unverified); its pages are drawn the same way. `column_headings` and `row_headings` add `<th>`
  cells (`sm-colhead` in a `<thead>`, `sm-rowhead` with `scope="row"`, `sm-corner`);
  `color_scheme="light" | "dark"` (default light, never read from the system) changes only the
  headings, as in Excel. A sheet without gridlines gets `sm-nogrid`. The heading sizes and colors
  and the grid color are §4.14's.
- **The outline gutter** (§4.11) is cells of the table, so it scrolls with it: a `<col>` and a
  `<td class="sm-ol">` before the row headings, and a row of them above the column headings.
  Each holds absolutely positioned segments (`<i>`), buttons (`sm-olbutton`, strokes as `<i>`, no
  glyph) and level buttons (`sm-ollevel`), sized in CSS px, not points; the column gutter is the
  row gutter's geometry transposed. The level buttons sit in the headings' bands, so they are
  drawn only with both headings. `buttons="none"` leaves the gutter out; `"static"`, the
  default, draws it, and leaves room for working buttons later. Its stylesheet is written only on
  a page that draws a gutter. Its colors are captured in the light appearance and the dark one.
- **The CSS surface is public interface**, changed only with a changelog entry: the custom
  properties, classes and ids that docs/html.md's tables list ("Restyling"), and the ids
  `sm-<cell>` of cells a link goes to. Explicit
  colors from the file (fills, font and section
  colors) are inline styles, so restyled dark paper keeps a cell's explicit dark text (§9).
- **Links** (§4.10): a linked cell's runs sit inside one `<a>`, so spilled text stays
  clickable; the anchor inherits color and decoration (`.sheetmosaic a`), since the cell's format
  draws a link. `href` only for an allowed URL (with `rel="noopener noreferrer"`, and
  `target="_blank"` with `new_tab=True`) or a cell on the page (`#sm-C2`, the id on the cell
  that draws it, a merge's first visible cell); `title` is the tooltip alone.
- **Text styles** (§4.13): underlines and strikethrough are `<i class="sm-rule">` elements at
  their thickness (1 px for a 1 pt rule, at any page scale), a double one `sm-double`.
  Superscript, subscript and shrunk runs take their drawn size; a right-to-left run
  `direction: rtl`.
- **Rich text** (§4.16): a nested span per run inside the positioned run, each with
  `line-height: 0`, its own font, color and Calibri spacing; superscript and subscript runs by a
  relative offset.
- **Page or fragment:** a page is a standalone document titled with the sheet's name; a
  fragment is the stylesheet and the `<div class="sheetmosaic">`, for a host page.
- **The workbook page** (§4.15) holds every sheet's `<div class="sheetmosaic">` in a `<div
  class="sm-book">` with a `<nav>` of tabs; its classes `sm-book`, `sm-first`, `sm-hidden` and
  `sm-notshown`, the section ids `sm-<n>` and the cell ids `sm-<n>-<cell>` join the public interface
  (`sm-t-` and letters, a tab color, is generated).
- **Size** (`bench/html_size.py`, 5,000 rows × 20 columns, 100,000 cells and 97,144 runs, Apple
  M4 Pro): 13.4 MB of HTML, 134 bytes per cell, 0.56 MB gzipped, each run carrying its
  horizontal scale and the page the bundled face's Latin slices its text uses. The same grid with
  every cell using a drawn feature (borders, pattern fills, runs, angled text, links, outlines) is
  31.4 MB, 314 bytes per cell (`bench/README.md` gives the commands). Best of three, each in a fresh
  process, on a quiet machine: the plain grid read in 0.49 s, laid out in 2.05 s and rendered in
  0.41 s, peaking at 290 MiB; the one with every feature 0.92 s, 3.58 s and 0.87 s, at 395 MiB.
  `bench/results/html_size.txt` holds every run, with the versions and the machine, and those of
  0.12.2 measured alternating with them: pages of 11.2 and 32.2 MB, 0.32 and 0.70 s to render, 2.01
  and 4.25 s to lay out. A sheet pays only for the features it
  uses: the passes and the HTML layers skip what is absent, and fonts, heights and line
  metrics are looked up by the identity of the style's font, which every cell of a style
  shares. Clip spans only where a run needs one, and the baseline written as a number, not a
  `calc()`, keep the page small. Layout time is mostly xlformat's formatting.

**Ruled out:**
- **Plain `colspan` for spill** (Excel's own web export, route A): a spanned cell has one
  background, so the spilling cell's fill would cover its neighbors and a filled neighbor's fill
  would vanish; `colspan` cannot express left or centered spill or two spills sharing a cell; the
  neighbors' cells vanish from the markup; and the browser's font, not Excel's measure, would
  decide where text stops.
- **Per-cell slices of the text:** fragile across fonts, and they break selection.
- **One element per glyph:** exact glyphs, but it breaks selection and copying (a possible later
  option, §9).
- **A script fitting runs to the browser's font:** measured (every glyph within 1.8 pt in
  Calibri, 2.8 pt in Helvetica), but the output is static; whether to offer it is an open
  question (§9).
- **Canvas or SVG as the HTML output:** no table semantics; SVG belongs in a later geometry
  backend.

## 8. Package layout and API

### 8.1 Layout

```
src/sheetmosaic/
  __init__.py        public names, __version__
  _model.py          Sheet, Cell, CellStyle, Column, Row, CellRange, Font
  _hyperlink.py      Hyperlink; the scheme check and place lookup every output shares (§4.10)
  _outline_model.py  Outline, OutlineMark, RenderedOutline (§4.11)
  _filter_model.py   AutoFilter, FilterColumn, SortCondition, FilterButtonState (§4.19)
  _table_model.py    Table, TableStyleInfo, TableStyle, TableStyleElement, DifferentialFormat (§4.20)
  _fill_border_model.py  Pattern, Gradient, Side, Borders, RenderedBorders; the conflict rule (§4.12)
  _fill_border_census.py fills and borders in the census; the style that draws a cell's fill
  _text_model.py     TextRule, the lines drawn with text (§4.13)
  _runs_model.py     TextSpan, a run of rich text (§4.16)
  _conditional_model.py  ConditionalRule, ColorScale, Cfvo, DataBar, DataBarDraw, IconSet, IconDraw;
                     where a bar and an icon lie in a cell (§4.21)
  _picture_model.py  Picture, Image, PictureDraw (§4.22)
  _comment_model.py  Comment, ThreadedComment, NoteDraw, the notes option (§4.23)
  _rendered.py       RenderedSheet, RenderedRow, RenderedCell, RenderedColumn, Gap
  _package.py        ReadLimits, the check before reading (§5.5), sheet name → worksheet part
  _structure.py      the sheet structure (§5.4): `Structure`, filled from xlio and the cell stream
  _read_links.py     hyperlinks from xlio and the cell stream, and the reader's link notices (§4.10)
  _read_outline.py   the outline from xlio: its rows, columns and settings
  _read_filters.py   the sheet's and tables' filters from xlio (§4.19)
  _read_tables.py    the sheet's tables and the styles they name, from xlio (§4.20)
  _read_conditional.py  the sheet's conditional formatting rules from xlio, with their formats (§4.21)
  _read_pictures.py  the sheet's pictures from xlio's drawing, their images left in the book (§4.22)
  _read_comments.py  the sheet's notes, each joined to its VML box, and threaded comments (§4.23)
  _read_view.py      the sheet view as the file states it: zoom, zero display, panes (§4.18)
  _view_model.py     the sheet view's model (§4.18)
  _page.py           the print area and manual page breaks (§4.18)
  _dates.py          ISO 8601 date cells as the serials Excel reads them as (§5.3)
  _read.py           the reader: xlio's models and cell stream into a Sheet (§5.4)
  _recalc.py         the values on opening through xlrecalc: the check, the engine (§5.7)
  _style/            a cell's style, one module per aspect: number format, border, fill, font,
                     alignment
  _detect.py         what a file uses that the model does not carry: one rule per sheet child
  _notices.py        Notice, the registry of codes, aggregation (§3.7)
  _census.py         what laid-out cells use, and each output's notices from it (§3.7)
  _colors.py         theme parsing, tint, indexed palette
  _fit_columns.py    characters mode's columns, widened to the numbers they show (§2.2)
  _layout.py         width modes, the xlformat seam, alignment, spill, merges, wrapping;
                     the ordered layout passes
  _pass_outline.py   the outline pass: groups, buttons and dots (§4.11)
  _pass_borders.py   the borders pass: one resolved side per edge, the diagonals (§4.12)
  _pass_buttons.py   the filter-button pass: which header cells draw one, and its glyph (§4.19)
  _pass_tables.py    the tables pass: the style each table cell is displayed in (§4.20)
  _dxf.py            a cell's own style stacked over differential formats (§4.20)
  _pass_conditional.py  the conditional formats pass: each rule's format where it is true, bars
                     and icons (§4.21)
  _cf_scale.py       what color scales, data bars, icon sets and the rank and unique rules give
                     each cell (§4.21)
  _cf_period.py      timePeriod rules, and the one clock for them and recalculation (§4.21)
  _pass_pictures.py  the pictures pass: each picture's box and frame, the range they extend (§4.22)
  _pass_notes.py     the notes pass: marks and boxes, placed on the whole sheet (§4.23)
  _excel.py          excel mode: geometry in points, text runs, clips
  _platform.py       the platform and regional settings a sheet is shown with, and which
                     faces each xlformat function measures (§3.2, §6.2)
  _rows.py           row heights (§4.7) and baselines
  _text_styles.py    superscript, subscript, underlines, shrink to fit, direction (§4.13)
  _runs.py           rich-text runs in the layout: measured, broken and cut by run (§4.16)
  _sheets.py         SheetInfo, NotAWorksheetError; sheet kinds, states, tab colors (§4.15)
  backends/
    __init__.py      Backend protocol, registry, render(), notices()
    _support.py      what each output shows of each feature (§3.7)
    _outline_text.py the outline gutter in characters, for rich and text
    _buttons_text.py the filter buttons in characters (a ▾), for rich and text
    _notes_text.py   notes and threaded comments listed after the table, for text, rich and
                     Markdown (§4.23)
    text.py  rich.py  markdown.py  delimited.py
    html/            __init__ (backend, page), _css, _table (grid, fills, gridlines),
                     _text (runs), _headings, _links (anchors, ids), _outline (the gutter), _notices
                     _patterns (the fill layer), _borders (the border layer)
                     _workbook (render_workbook: the workbook page, §4.15),
                     _buttons (the filter buttons, §4.19), _panes (frozen panes and page
                     breaks, §4.18), _bars (data bars) and _icons (icon sets, §4.21),
                     _pictures (pictures, §4.22), _notes (notes and threads, §4.23)
  cli.py             `sheetmosaic view`, `sheetmosaic serve`
  _serve.py          the server behind `sheetmosaic serve`
  _fit.py            which face draws a run and its fit to Excel's width (§7.3)
  _bundled_font.py   the bundled face's advances and slices, generated by tools/bundled_font.py
  fonts/             the bundled face (WOFF2), its OFL.txt and NOTICE
  __main__.py
tests/               unit tests; captures/ (TSV) and their loader
capture/             capture tooling (not in the wheel)
tools/               bundled_font.py, which writes the bundled face; reader_snapshot.py, which snapshots what the
                     reader gives for a folder of workbooks and diffs two snapshots (not in the wheel)
bench/               scripts that rerun §5 and §7.3's figures, which those sections record
docs/                Sphinx, as in xlformat
```

**The reader is isolated.** The reading modules (`_read.py`, `_recalc.py`, `_structure.py`, the
`_read_*` modules, `_detect.py`, `_sheets.py`, `_page.py`) take xlio's models; nothing imports openpyxl (a
test enforces it), and only the package's entry points import `_read.py`. Everything else works
on sheetmosaic's own model, so layout and backends do not know the reader. `_structure.py` knows
nothing of layout.

**Where a feature plugs in.** Each stage has one place per feature, so that features can be
built side by side with little overlap:
- **reading the sheet:** a function that takes the `Structure` and the `xlio.Sheet` and keeps
  what it reads of xlio's models in `Structure.extra` under its own key (`_read_outline.with_levels`,
  `_read_links.with_elements`); what a feature needs of each cell is taken in `Book._stream`;
- **reading a style:** the aspect's module in `_style/`, whose `read` gives model fields and
  whose `unread` reports what is not drawn yet; a feature moves from one to the other;
- **reporting what is not read:** a rule per sheet child in `_detect.RULES`, replaced when the
  feature comes to be drawn; a code moves from the reader's `CODES` to the census;
- **laying out:** a pass in `_layout.PASSES`, working on the `Draft` (borders after the cells,
  since spill decides them; chrome after the geometry), with its own slot in `Draft.extra`;
- **drawing HTML:** a module per layer in `backends/html/`;
- **telling each output's support:** a line per output in `backends/_support.py`;
- **the model:** a feature's types in a module of their own, with one field on the shared
  dataclasses.

### 8.2 Public API

```python
import sheetmosaic

sheet = sheetmosaic.read("book.xlsx", sheet="Data", ref="A1:H40")   # Sheet, layout-free
rs = sheet.layout("characters")                                   # RenderedSheet
rs.cell(1, 1).text, rs.cell(1, 1).align, rs.columns[0].width

sheetmosaic.render("book.xlsx", to="html", sheet="Data")            # str, from a path
sheetmosaic.render(sheet, to="markdown")                            # or from a Sheet
sheetmosaic.render(sheet, to="text", out=sys.stdout)                # or to a stream
rich.print(sheet)

with sheetmosaic.open("book.xlsx") as book:                         # several sheets, one load
    for name in book.sheet_names: ...
    for info in book.sheets: info.kind, info.state, info.tab_color

sheetmosaic.render_workbook("book.xlsx")                            # every sheet, one HTML page
sheet.conditional_formats, sheet.pictures, sheet.comments         # rules, pictures, notes
sheetmosaic.render(sheet.layout("excel", notes="hover"), to="html") # notes and threads shown

limits = sheetmosaic.ReadLimits(max_part_bytes=2**28, max_cells=10**6)
sheetmosaic.read(upload, limits=limits)                             # a file from someone else (§5.5)
sheetmosaic.read("book.xlsx", recalc_on_load="off")                 # cached values (§5.7)
```

**Functions, not methods (decided).** Methods such as `rs.to_html()` can be added later; they
cannot be removed. **`ref=` names the range**, not `range=`, which would shadow the built-in
(ruff A002). `ref` is openpyxl's own name for a range in a user-facing constructor
(`openpyxl.worksheet.table.Table(ref="A1:E5")`, also `AutoFilter.ref`), matching the `ref`
attribute of `<dimension>`, `<mergeCell>` and `<autoFilter>` in the file format.

**CLI.**
- `sheetmosaic view book.xlsx [--sheet NAME] [--ref A1:H40] [--to rich|text|html|markdown|csv|tsv]
  [--column-headings] [--row-headings] [--hidden] [--list] [--all-sheets] [--hidden-sheets]
  [--print-area] [--page-breaks] [--zoom PERCENT] [--notices summary|full|none] [--strict]
  [--suppress CODE] [--max-parts N] [--max-part-bytes N] [--max-total-bytes N] [--max-cells N]
  [--max-vml-bytes N] [--recalc-on-load excel|full|off] [--platform mac|windows]
  [--region TAG|system] [--notes off|shown|hover|all] [--fonts embed|link|none]`.
  `--recalc-on-load` and `--platform` are `read()`'s `recalc_on_load=` (§5.7) and `platform=`
  (§3.2), `--region` its `regional_settings=` (`system`: `RegionalSettings.from_system()`),
  `--notes` `Sheet.layout`'s and `render_workbook`'s `notes=` (§4.23), `--fonts`
  `HTMLBackend`'s `fonts=` (§7.3; HTML only). The default is `rich` on a terminal and `text` when piped
  or when `rich` is not installed. `--all-sheets` writes the workbook page (§4.15), HTML only, with
  `--hidden-sheets` adding hidden and very hidden sheets. `--print-area` shows the print area
  instead of the used range (not with `--ref` or `--all-sheets`); `--page-breaks` and `--zoom`
  are HTML options (§4.18), refused with another output. Notices (§3.7) go to standard error, one
  line per kind by default (`--notices`); `--strict` exits with status 3 when anything is not shown,
  and `--suppress` leaves a code and the codes under it out. An unreadable or refused file, an
  unknown sheet or a bad range exits with status 1 and one line of explanation on standard
  error.
- `sheetmosaic serve DIR [--host 127.0.0.1] [--port 8000]`, with the same `--max-*` options and its
  own defaults (§5.5), and `--recalc-on-load`, `--platform`, `--region` and `--notes` (`_serve.py`):
  a standard-library `ThreadingHTTPServer`. `/` lists the `.xlsx` and `.xlsb` files under DIR, under
  the folder's name and not its path, `/view/<path>` shows a workbook's default sheet through the
  HTML backend (a fragment with headings inside the server's page, with links to the other sheets);
  `?sheet=` and `?ref=` choose a sheet and a range, `?zoom=` a zoom (10 to 400) and `?print_area=1`
  the print area (not with `?ref=`). It binds to 127.0.0.1 by default and is read-only with no
  state: GET and HEAD only. A request names a workbook only if, after resolving `..` and symbolic
  links, it is a regular `.xlsx` or `.xlsb` file inside DIR whose path has no part starting with a
  dot; anything else is a 404. A refused or unreadable file is a 422, a request with another host
  name a 403 and one that gets no read slot a 503 (§5.5). There is no authentication, and it is not
  for production: `http.server` is not recommended for it, and a production service calls the Python
  API with `limits=`. Pages carry `Content-Security-Policy: default-src 'none'; style-src
  'unsafe-inline'; img-src data:`, since they have no script and fetch nothing: their images
  (pattern tiles, icons, pictures, note marks) are `data:` URIs in the page.

### 8.3 Dependencies

- `xlio==0.13.*` (§5): the sheetmill project's reader, pinned to a minor.
- `xlrecalc>=0.21,<1` (§5.7), imported normally: it is required.
- `xlformat>=0.19,<1` (§6.4), imported normally: it is required.
- openpyxl is a dev dependency only: the tests and the documentation's examples build workbooks
  with it, and the tests that need it are left out without it.
- Extra `sheetmosaic[rich]`: `rich>=13`.

## 9. Planned options

sheetmosaic's defaults show what Excel shows. Where a rendering has no single obviously right form,
or Excel's form does not suit the output, a named option will choose another. Options are
named, not hard-coded, and each has a scope:
- a **document** option applies to the whole layout (an argument of `Sheet.layout` or a
  backend);
- a **column** option overrides it per column;
- a **cell** option overrides it per cell.

The options that exist are `range_edge` (formerly `spill_edge`, deprecated and to be removed in 1.0),
`show_hidden`, `scale` and `max_width` on `Sheet.layout`; `render`'s `print_area`; the backends'
`column_headings`, `row_headings` and `color_scheme`; HTML's `zoom`, `freeze`, `page_breaks`,
`buttons`, `notices`, `new_tab` and `local_links`; and Markdown's `header` and `emphasis`; the
rest are planned. Behaviors a capture has settled
with one right answer are not listed: Excel's behavior is the only rendering (hidden columns
crossed whatever they hold, three Normal-font spaces per indent level, a merge's text at the bottom by default).

**Spill at the edge of the range** (`range_edge`; §4.1). Default `"extend"`: empty
columns at the file's widths past the used range, marked `added`, and for a picture empty
columns and rows (§4.22). One option for text and objects reaching past the edge, hence its
general name.
- *Alternatives:* `"margin"` (a borderless overflow margin past the last column, not a column);
  `"widen"` (the last column widened to hold its spill); `"clip"`, with an `ellipsis` of `"…"`,
  `"..."` or a custom string.
- *Edge colors:* whether added columns and the margin carry the row's fill or stay unfilled.
- *Scope leaning:* document. A per-column form has no use, since only the outer columns have an
  edge.
- *Related:* when an explicit `ref` cuts through the data, `"extend"` adds nothing on that side,
  because the cells there were not read. Reading one more column per side to learn whether it is
  empty would let `"extend"` work there too.

**Two spills competing for one empty cell** (§4.1). Excel lets both take the cell and draws the
texts over each other, unreadably (captured). Characters cannot be drawn over each other, so
`characters` mode cannot copy Excel; its default is that the first spill placed, left to right,
takes the cell. HTML draws both texts over each other, as Excel does (§3.6, §7.3).
- *Alternatives (characters):* the right cell's spill wins; the cell is split between them;
  neither spills into it.
- *Scope leaning:* document.

**Clipped text** (§4.1). Excel cuts blocked text at the cell's edge, through a glyph, with no
marker (captured); `characters` mode cuts at a character.
- *Alternatives:* an ellipsis marker where text is cut, with the same `ellipsis` strings as
  `range_edge="clip"`.
- *Scope leaning:* document, with a column override for one narrow column of long labels.

**Values that do not fit** (§4.2). Default: `#` filling the column in the section's color, as Excel
shows numbers, dates, booleans and errors (captured).
- *Alternatives:* `"full"` (the full text, spilling or clipped like text); `"truncate"`; an
  ellipsis.
- *Scope leaning:* document, with a column override. A terminal user may want one column's numbers
  never hidden.
- *Related:* a `#` run without the section color (`"plain"`).

**Column widths in characters** (§2.2). Default: Excel's width rounded, wider where a number Excel
shows needs it, with `scale` and `max_width`.
- *Alternatives:* floor or ceiling instead of rounding; a `min_width`; widths from the content
  (autofit) instead of the file; explicit widths per column.
- *Scope leaning:* document for the rule, column for explicit widths.

**Odd remainders in `characters` mode** (§4.1). Centered text with an odd remainder puts the extra
character on the right, as Excel puts its extra point on the right (captured).
- *Alternatives:* the extra character on the left.
- *Scope leaning:* document.

**Hidden rows and columns** (§3.4). Default: omitted; `show_hidden` keeps them.
- *Alternatives:* kept and marked (dimmed in `rich`).
- *Scope leaning:* document.

**Wrapped text and row heights** (§4.7). Excel: a row with a custom height shows only the lines
that fit, and a row without one is fitted to its wrapped lines (both captured). `characters`
default: the row grows to fit.
- *Alternatives:* respect a custom row height and cut the lines that do not fit, as Excel does when
  the height is fixed; never wrap (one line, clipped or spilled).
- *Scope leaning:* document, with a row override for fixed heights.

**Line breaks in a cell without wrapping** (§4.1). Default: not drawn, the lines joined without a
space, as Excel shows them (captured).
- *Alternatives:* drawn as a space; drawn as a visible marker such as `↵`.
- *Scope leaning:* document.

**Merged ranges in formats without merges** (Markdown, CSV; §3.4). Default: the anchor's text in
its cell, the covered cells empty.
- *Alternatives:* the anchor's text repeated in every covered cell, which suits data processing (as
  a forward fill does).
- *Scope leaning:* document.

**Colors in the terminal** (§3.3). Default: automatic colors and the untinted "Text 1" are the
terminal's own foreground; fills and font colors are drawn.
- *Alternatives:* Excel's look (black on white throughout); no colors; fills only; fonts only.
- *Scope leaning:* document (a `rich` backend option).

**Separators and gridlines** (§3.4). Default: one separator character between columns, which
spilled and merged text covers, as text covers Excel's gridlines.
- *Alternatives:* honor the sheet's `show_gridlines` (a space when the sheet hides them); hide the
  separators beside a filled cell, as Excel hides gridlines there (captured in print); keep
  separators visible under spilled text.
- *Scope leaning:* document (backend).

**Markdown header and alignment** (backend options). Default: the first row is the
header, and each column's alignment comes from the first body row.
- *Alternatives:* alignment from the majority of a column.
- *Scope leaning:* document.

**Column and row headings** (backend options). `column_headings` (letters) and `row_headings`
(numbers) are separate options, both off by default. They exist in every backend that can show them
(HTML, rich, text).
- *Scope:* document (backend).

**Light or dark** (`color_scheme`, in the HTML backend). An explicit argument, default light, never
read from the OS. In `excel` mode it changes only the headings, because Excel 16 for Mac keeps its
cells white in dark mode (the screen suites, captured in the dark appearance). Excel for Windows
in a dark theme is not captured (unverified), and its pages follow the Mac's rule.
- *Alternatives:* a later HTML `auto` through CSS `prefers-color-scheme`.
- *Scope:* document.

**Exact glyph placement** (possible later option, off by default). HTML scales each run as a
whole, which leaves glyphs inside a run up to about 2 pt from Excel's whole-point positions with
`platform="mac"` (Windows pages are not measured). One element per glyph would place every glyph
exactly, but it breaks text selection and copying.
- *Scope leaning:* document.

**A script fitting runs in the viewer's fonts** (§7.3; not built: the default output is
static). It would fit the runs a page draws unfitted (`fonts="none"`, a caller's mapping).
- *Scope leaning:* document (HTML backend).

**An on-screen scale for HTML** (planned). The page uses CSS points and pixels at 4/3 px per
point, so it is 4/3 the size Excel for Mac shows at 100 %, where Excel draws one point as one
screen point (§4.11). Excel for Windows at 96 dpi draws a point as 4/3 px, the page's own scale
(its captures are in those pixels). The default stays as it is. The option is a CSS custom property, such as
`--sheetmosaic-scale`, applied to the wrapper, so a caller can match Excel's on-screen size without
the layout changing.
- *Scope:* document (HTML backend, or the caller's stylesheet).

**A style override for every backend** (a later design question). HTML exposes the paper, ink,
gridline and heading colors as CSS custom properties with stable class names, so a caller can
restyle a static page. Whether the model should carry such an override for the terminal and
text backends too is open.

**Colors outside `excel` mode** (to be designed later). The hazard to settle: an explicit fill
or explicit dark text shown on a dark background (a dark host page, a dark terminal). Automatic
ink already follows the terminal; an explicit `000000` font color does not.

**Excluding rows and columns** (planned). Besides `ref`, a list of rows and columns to leave out,
anywhere in the range. *Open:* whether an excluded column behaves like a hidden one, crossed by
spilled text and by merges as Excel crosses hidden columns, or is absent, so that spill stops at
it as at the edge of the range. The first keeps what Excel shows around it; the second is what
leaving data out of a report usually means.
- *Scope:* document.

**Hover text for hidden values** (planned). A `title` attribute with `full_text` on a `#` run or
on a clipped text, so the full value shows on hover. No script: the output stays static.
- *Scope:* document (HTML backend), off by default.

**Opt-in HTML scripts** (planned). The default output stays static; each script is an option:
- a copy helper that copies a cell's full value, also behind a `#` run, rather than the text
  drawn;
- selecting rows and columns to copy, as a range is copied from Excel;
- custom scripts the caller supplies.
- *Scope:* document (HTML backend).

**Frozen headings** (planned). The column headings, the row headings, or the first N rows and
columns stay in place while the page scrolls, as the sheet's own frozen panes do (§4.18), for a
sheet without them.
- *Scope:* document (HTML backend).

**A terminal pager** (planned). `sheetmosaic view --pager` pages the output with rich's pager,
through `less -RS` so that long rows scroll sideways. Output piped elsewhere is unchanged.
- *Scope:* command line.

**A Textual viewer** (planned). An optional interactive viewer in the terminal, on its own entry
point (`sheetmosaic browse`) and its own extra, with a row-count option for large sheets.
sheetmosaic itself stays free of any UI; the viewer draws from the same model as the other backends.
- *Scope:* a separate entry point.

**`serve`: stale pages and live reload** (planned). A page that shows when its workbook has
changed on disk, or reloads itself: the server polls the file's modification time and pushes a
notice over Server-Sent Events, through a script that `serve` alone adds to its pages.
- *Scope:* `serve`.

**`serve` as a WSGI or ASGI app** (planned). The server's pages as an application that other
frameworks can mount under a path, with the same rule that only `.xlsx` and `.xlsb` files inside the
folder are read.
- *Scope:* `serve`.

## 10. Tests

- **Unit tests** (default `pytest`, no Excel needed): workbooks built in the test with openpyxl,
  and written as XML parts directly where cached values, missing attributes or exact XML matter.
  They cover:
  - the package lookup and the structure the reader finds;
  - dates kept as serials, and `t="d"` cells read as Excel reads them (§5.3);
  - wrong or missing `<dimension>`;
  - colors;
  - each layout rule, on the characters each column draws (`tests/test_layout.py`), with the
    verified rules citing §4 and characters mode's own choices named as such;
  - each backend's output for one workbook that exercises the layout, compared with golden
    files in `tests/golden/` (regenerated on purpose with `SHEETMOSAIC_UPDATE_GOLDEN=1`, then read
    before committing);
  - the command line, and that nothing in the package imports openpyxl;
  - crafted packages (`tests/test_limits.py`), built in the test and never committed, and the
    forms a real package may take: zip64, data descriptors, a prefixed archive, stored parts;
  - that a guard's regression costs a failed test and not the machine's memory
    (`tests/watchdog.py`): a crafted case that could fail into a huge allocation runs in a child
    under a limit of 1 GiB, and the whole run under 4 GiB;
  - that no string a file controls becomes markup (`tests/test_markup.py`): one payload in each
    string, through every HTML and Markdown configuration in every layout mode and through `serve`,
    with the output parsed, Markdown through a CommonMark renderer that allows HTML.
- **Captures** (`tests/captures/*.tsv`, marker `excel`, in the default run): `layout.tsv` from
  route B, against which `tests/test_captures.py` checks the reach of every captured spill of
  digits in `characters` mode, with the rows where characters and points must differ listed as
  known deviations and their reasons, and every row's boundaries, runs and baselines in `excel`
  mode; `theme_colors`, `merge_width` and `error_width` cell by cell (§4.9); the screen suites
  `text_style` (wrapped and distributed lines, `tests/test_capture_suites.py`) and `rotation`
  (slanted sides, text between them, turned wrapping, `tests/test_rotation.py`) case by case,
  `borders` and `fills` through the rules their tests state. Rows for xlformat's
  own behavior are not captured again; xlformat's suites own them.
  A `--tier=fast` option can be added when a suite is large enough to need it.
- **Extras:** CI runs the suite with `rich` installed and without it. Tests needing `rich` skip via
  `pytest.importorskip`. Doc examples are doctests.
- **Latest openpyxl:** one CI job upgrades openpyxl, which builds the test workbooks, to the
  newest release before testing.
- **Real-world files:** workbooks saved by Excel under `tests/files/`, by Excel for Mac
  (`excel_formulas.xlsx`, `excel_controls.xlsx`, a few KB each) and by Excel for Windows
  (`excel_smartart.xlsx`, 52 KB; none yet from LibreOffice). The first, `excel_formulas.xlsx`, holds Excel's own cached
  formula results (§4.8).

## 11. Roadmap

1. **The next feature groups** (§1): the print settings not yet drawn (titles, headers and
   footers); then the rest of pivot tables (field buttons, conditional formats, §4.20). Their
   parts come from xlio. Within the groups drawn: Excel 2010 data bars with lengths other than
   0 and 100 (§4.21), pictures' outlines and text in shapes other than one font at single
   spacing (§4.22).
2. **Charts**: the features not drawn yet (§4.27), such as secondary axes, trendlines, several kinds
   in one chart and a bar chart's date axis. Planned options (§9) as they are asked for.
3. **Parity on both platforms.** `platform=` takes either Excel (§3.2), Excel for Windows by
   default (most Excel users have it), with Excel for Mac kept. Parity comes before a beta: every rule captured on the Mac is captured on Windows too,
   and where the two differ each platform gets its own. Still to capture on Windows: the rules labeled unverified there
   (font sizes above 72 points and faces outside xlformat's Windows tables), the screen suites not yet run there,
   and the zoom-dependent layout both platforms share.
4. **After 1.0:** a PDF backend drawing from the `excel` mode geometry (§2.1), possibly as an
   optional extra.
5. **Other viewers and refinements**, logged here until they are taken up:
   - Linux viewers, and Chrome and Firefox for the HTML technique (only WebKit is measured);
   - whether to offer the HTML fitting script (§9).

## 12. Prior art

Checked 2026-10-27; versions and dates from PyPI.

- **LibreOffice headless** (`soffice --headless --convert-to html`, 26.8.1, downloads of 220 to
  375 MB). Its HTML export (`sc/source/filter/html/htmlexp.cxx`):
  - writes all sheets into one file;
  - applies number formats with LibreOffice's own formatter;
  - writes merges as `colspan`/`rowspan` and widths in pixels;
  - skips hidden rows and columns.

  Concurrent runs need a separate profile per process (`-env:UserInstallation`). `unoconv` was
  archived in 2025; `unoserver` 3.7 keeps a listener running. It is an external process, and
  its formatting is LibreOffice's, not Excel's.
- **xlsx2html** 0.6.4 (2026-02, MIT): openpyxl `data_only`, with its own Babel-based number
  formatter that applies only the first section of date formats.
  - Merges become spans; hidden rows and columns are dropped.
  - Widths are heuristic pixels.
  - Fonts, fills and borders are copied.
  - No `####` and no spill; HTML only.
- **xlsx2csv** 0.8.6: classifies formats as float, date or percentage and applies the user's own
  formats; CSV only.
- **xlsx2md** 0.1.1: read-only mode, raw values, no merges, widths from content.
- **markitdown** 0.1.9: `pandas.read_excel(...).to_html()`.
- **pandas** 3.1.0: `read_excel` parses values "regardless of display format", merged regions
  become NaN, and no styles, widths or hidden state are read. `Styler` styles what the user
  rebuilds by hand.
- **Terminal viewers:** VisiData 3.4 (via openpyxl), tabiew 0.16 (Rust), sc-im. None documents
  Excel number formats or merges.
- **Others:** excel2img drives a real Excel over COM (Windows only). Aspose.Cells and Spire.XLS are
  commercial engines. SheetJS Community Edition's `sheet_to_html` writes formatted text and merges
  but no styles, widths or hidden state.

What sheetmosaic does that these do not:
- Excel-exact number formats through xlformat, including width-dependent `####`, `General` digit
  reduction and `*` fills.
- Text spill.
- One model shown in HTML, Markdown, terminal and plain text.
- The rendered cells as public data.
- Pure Python, with no office suite.
