# Usage

## Reading a sheet

{func}`sheetmosaic.read` returns a {class}`sheetmosaic.Sheet`: what the file says about one
worksheet, before any layout. The examples on this page use a small workbook written with openpyxl.

```python
>>> import tempfile, pathlib, openpyxl, sheetmosaic
>>> path = pathlib.Path(tempfile.mkdtemp()) / "sales.xlsx"
>>> wb = openpyxl.Workbook()
>>> ws = wb.active
>>> ws.append(["Region", "Sales"])
>>> ws.append(["North", 1234567.891])
>>> ws.append(["A note long enough to spill"])
>>> ws["B2"].number_format = "#,##0.00"
>>> wb.save(path)
>>> sheet = sheetmosaic.read(path)
>>> sheet.cell(2, 2).value, sheet.cell(2, 2).number_format
(1234567.891, '#,##0.00')
```

## Binary workbooks

A binary workbook (`.xlsb`) is read as the same workbook saved as `.xlsx` is, and shows the same in
every output. Excel leaves a little out of the file when it saves one: a form control's properties,
so that a drop-down's or a list box's arrow is drawn a few pixels wider. What the file holds and
[xlio](https://github.com/sheetmill/xlio), which reads it, does not is reported as the same content
of an `.xlsx` is: embedded objects (`drawing.ole`), what a later version of Excel added
(`sheet.unknown_extension`), and a formula that cannot be read, where Excel would compute it
(`value.not_computed`). The old `.xls` format is not read.

## Formulas

A formula cell shows what Excel shows when it opens the file. Excel keeps the values a file it
saved holds, and recalculates a file another program wrote, such as openpyxl, which stores no
values at all; sheetmosaic computes those through
[xlrecalc](https://github.com/sheetmill/xlrecalc), by the same rule.

```python
>>> ws["C2"] = "=B2*2"
>>> wb.save(path)
>>> sheetmosaic.read(path).cell(2, 3).value
2469135.782
```

`recalc_on_load` changes the rule: `"full"` evaluates every formula, trusting no cached value;
`"off"` keeps every cached value but those of formulas without one and of volatile ones
(`NOW()`, `RAND()`). A formula xlrecalc does not compute keeps the value the file holds and is
reported (`value.not_computed`).

## Platform and regional settings

`platform` says which Excel to show the workbook as: `"windows"`, Excel for Windows at 96 dpi,
by default, or `"mac"`, Excel for Mac, or an `xlformat.Platform` (imported from xlformat).
Column widths, built-in number formats and text measure as that Excel's, and the sheet keeps the
platform it was read with for its layout and every output. On Windows, row heights, where text sits
and its underlines are in whole pixels, as Excel for Windows draws them.

```python
>>> mac = sheetmosaic.read(path, platform="mac")
>>> mac.platform.name
'mac'
>>> mac.layout("excel").columns[0].width_pt
53.0
```

`regional_settings` says whose regional settings Excel runs under: an `xlformat.RegionalSettings`,
by default the platform's for the United States. It takes a region, and any setting stated
otherwise (`RegionalSettings("de-DE", currency="CHF")`); every output follows it, charts included.

```python
>>> from xlformat import RegionalSettings
>>> german = sheetmosaic.read(path, regional_settings=RegionalSettings("de-DE"))
>>> sheetmosaic.render(german, "markdown").splitlines()[2]
'| North | 1.234.567,89 | 2469135,782 |'
```

What the file states wins, as in Excel: a currency format written out keeps its currency, and a text
stays as it was saved. The formats a file names by number alone (the short date, the plain currency
format), the system's date and time (`[$-F800]`, `[$-F400]`), and a chart axis's own date or time
format that is a built-in one take the region's form. Excel's own words (`TRUE`, `#N/A`, `Series1`)
follow its display language, not the region, and are English here. So is the name of a timeline's
level (`MONTHS`), which Excel does write in the region's language: a known difference. A formula
computed on opening, or in a conditional format, turns numbers into text and text into numbers by
the same settings: `VALUE("2,5")` is two and a half in Germany.

sheetmosaic does not read the settings of the computer it runs on unless it is asked to, so a file
gives the same output everywhere. `RegionalSettings.from_system()` asks for them, as that computer's
Excel takes them: pass them with the `platform=` of the same computer.

## Showing it

{func}`sheetmosaic.render` shows a sheet with a backend: `text`, `rich`, `html`, `markdown`,
`csv` or `tsv`. The text view (`text` and `rich`) shows what Excel shows: a number, date or logical
value Excel hides because it does not fit its column is a run of `#` here too, and one Excel shows
is shown. Every column takes its width in Excel, in whole characters, or more where a number needs
it; text never widens a column, and spills into empty neighbors or is cut, as in Excel. To see every
value whatever its column's width, use Markdown, CSV or TSV, or `sheet.layout("none")`.

```python
>>> print(sheetmosaic.render(sheet, "text"))
Region   Sales
North    ########
A note long enough to spill
<BLANKLINE>
>>> print(sheetmosaic.render(sheet, "markdown"))
| Region | Sales |
| --- | ---: |
| North | 1,234,567.89 |
| A note long enough to spill |  |
<BLANKLINE>
```

A column is widened by the cells laid out, so a range (`ref`) may show it narrower than the whole
sheet does. `sheet.layout("characters", max_width=20)` caps every column, and a number of more
characters than that shows `#`.

Markdown and CSV have no column widths, so every cell shows its full text. Text that spills past
the last used column runs on into empty columns added for it, as it does in Excel; the layout
marks them as added.

A cell's hyperlink is a {class}`~sheetmosaic.Hyperlink` in `Cell.hyperlink`, from a `<hyperlink>`
element or from a `HYPERLINK()` formula whose target is a string. HTML makes it an anchor,
`rich` a terminal hyperlink and Markdown a `[text](url)` link; plain text, CSV and TSV keep the
text without the target. Only `http`, `https` and `mailto` targets become links in any output;
others are reported, as the HTML page describes.

`print_area=True` shows the sheet's print area instead of its used range, as Excel prints it:
each of its ranges as a block of its own, in the file's order, separated by a blank line (an
empty record in CSV and TSV; HTML draws them one below another on one page). A range of whole
columns or rows is cut to the used range. A sheet without a print area is shown whole. It is off
by default, since Excel's Normal view shows the whole sheet.

```python
>>> wb = openpyxl.Workbook()
>>> for row in range(1, 4):
...     wb.active.append([f"a{row}", f"b{row}"])
>>> wb.active.print_area = ["A1:A2", "B3"]
>>> wb.save(path)
>>> print(sheetmosaic.render(path, "csv", print_area=True), end="")
a1
a2
<BLANKLINE>
b3
```

## The rendered cells

{meth}`sheetmosaic.Sheet.layout` gives the layout itself, the same data every backend draws from.
In `characters` mode each cell records the characters drawn in its column and the cell they come
from.

```python
>>> rendered = sheet.layout("characters")
>>> cell = rendered.cell(2, 2)
>>> cell.text, cell.full_text, cell.overflow, cell.align
('########', '1,234,567.89', True, 'right')
>>> spilled = rendered.cell(3, 2)
>>> spilled.lines, spilled.source
(('ng enoug',), (3, 1))
```

## Excel's geometry

In `excel` mode the layout is in points, as Excel lays the sheet out on the sheet's platform
(Excel for Windows at 96 dpi unless read with `platform="mac"`): each column's x and width, each row's y
and height, and each text as a {class}`sheetmosaic.TextRun` with its start, baseline, width and
clip window. A number shows as many `#` as Excel shows.

```python
>>> excel = sheet.layout("excel")
>>> [(c.letter, c.x_pt, c.width_pt) for c in excel.columns]
[('A', 0.0, 48.0), ('B', 48.0, 48.0), ('C', 96.0, 48.0)]
>>> run = excel.rows[2].runs[0]
>>> run.text, run.x, run.y, run.clip
('A note long enough to spill', 2.25, 42.0, (1.0, 31.0, 144.0, 45.0))
>>> excel.rows[2].crossed
(True, True)
>>> excel.cell(2, 2).text
'########'
```

Column C was added for the spill: it lies past the last used column, where the sheet is empty.

One known difference: on a sheet that holds right-to-left text, Excel makes room for the space after
a line's last word, and sheetmosaic does not. There a word whose line ends just short of its column
can stand a line higher here than in Excel, and justified and distributed words a little further
apart. This was captured with a Hebrew word on the sheet; in Excel for Windows a cell whose reading
order is right to left is enough. The {doc}`changelog` says which versions differ.

## HTML

The `html` backend draws that geometry as a static page, or as a fragment to embed; the
{doc}`html` page describes its options and the CSS names a stylesheet can restyle.

```python
>>> page = sheetmosaic.render(sheet, "html")
>>> page.splitlines()[0]
'<!doctype html>'
```

## Conditional formatting

{attr}`Sheet.conditional_formats <sheetmosaic.Sheet.conditional_formats>` holds the rules whose
ranges touch the range read, by priority, each a {class}`~sheetmosaic.ConditionalRule`: its type,
ranges, format, formulas and, for a color scale, a data bar or an icon set, its stops and settings.
The layout applies them, so every output shows the result as far as it can show the cell's style.

```python
>>> from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
>>> from openpyxl.styles import Font, PatternFill
>>> wb = openpyxl.Workbook()
>>> ws = wb.active
>>> for row, amount in enumerate([120, 480, 950], start=1):
...     ws.append([amount, amount, amount])
>>> ws.conditional_formatting.add("A1:A3", CellIsRule(
...     operator="greaterThan", formula=["400"],
...     font=Font(color="9C0006"), fill=PatternFill(bgColor="FFC7CE")))
>>> ws.conditional_formatting.add("B1:B3", ColorScaleRule(
...     start_type="min", start_color="F8696B", end_type="max", end_color="63BE7B"))
>>> ws.conditional_formatting.add("C1:C3", DataBarRule(
...     start_type="min", end_type="max", color="638EC6"))
>>> wb.save(path)
>>> rules = sheetmosaic.read(path).conditional_formats
>>> [(rule.priority, rule.type, str(rule.ranges[0]), rule.status) for rule in rules]
[(1, 'cellIs', 'A1:A3', 'shown'), (2, 'colorScale', 'B1:B3', 'shown'), (3, 'dataBar', 'C1:C3', 'shown')]
>>> excel = sheetmosaic.read(path).layout("excel")
>>> [excel.cell(row, 1).display_style.fill for row in (1, 2, 3)]
[None, 'FFC7CE', 'FFC7CE']
>>> excel.cell(2, 1).display_style.font.color
'9C0006'
>>> [excel.cell(row, 2).display_style.fill for row in (1, 2, 3)]
['F8696B', 'B88D71', '63BE7B']
>>> [round(excel.cell(row, 3).data_bar.end, 2) for row in (1, 2, 3)]
[0.1, 0.45, 0.9]
```

Where a rule is true, its format's font, fill (a gradient included), borders, number format and
horizontal alignment are laid over the cell's style in
{attr}`RenderedCell.display_style <sheetmosaic.RenderedCell.display_style>`, property by property:
the higher-priority rule wins each property, and a true `stopIfTrue` rule stops the rules below
it. sheetmosaic computes these types, through
[xlrecalc](https://github.com/sheetmill/xlrecalc) where a formula decides:

- `cellIs` and `expression`;
- the text, blank and error types (`containsText`, `notContainsText`, `beginsWith`, `endsWith`,
  `containsBlanks`, `notContainsBlanks`, `containsErrors`, `notContainsErrors`), by the formula the
  file stores for them;
- `timePeriod`, by its period, from the system's date;
- `top10`, `aboveAverage`, `duplicateValues` and `uniqueValues`, by the values of the rule's
  whole range;
- `colorScale`: each number of the scale's ranges takes its color as its fill;
- `dataBar`, Excel 2007's bars and those with the Excel 2010 extension (an axis for negative
  numbers, solid or fading fills, borders, right to left):
  {attr}`RenderedCell.data_bar <sheetmosaic.RenderedCell.data_bar>` is a
  {class}`~sheetmosaic.DataBarDraw` whose `start` and `end` are shares of the cell's bar room, left
  to right, with the colors to draw;
- `iconSet`, Excel 2007's 17 sets, the extension's `3Stars`, `3Triangles` and `5Boxes`, and icons
  chosen one by one: {attr}`RenderedCell.icon <sheetmosaic.RenderedCell.icon>` is an
  {class}`~sheetmosaic.IconDraw`, the set and the icon's index in it.

A bar or icon rule that hides the value (`showValue="0"`) leaves the cell without text in every
output ({attr}`RenderedCell.value_shown <sheetmosaic.RenderedCell.value_shown>` is false). HTML
draws the bars and icons at the size and place Excel draws them on the sheet's platform, the icons
in sheetmosaic's own artwork in Excel's colors; `rich` draws a bar as the background of its share of
the cell's characters and an icon as a character in its color; the other outputs report them
(`cf.data_bar`, `cf.icon`).

A rule whose formula uses a function xlrecalc does not compute or reads past the range read or
another sheet, or a `top10` rule without a rank, is not computed: its `status` says so, and the
layout reports it (`cf.formula`) on the cells it would draw. Lower rules then leave out the properties such a rule sets (`cf.suppressed`),
since it may be true there. A rule of a type Excel does not know is left out and reported (`cf`).

## Pictures

{attr}`Sheet.pictures <sheetmosaic.Sheet.pictures>` holds the sheet's pictures in z-order, each a
{class}`~sheetmosaic.Picture` with its anchor, alt text, crop, rotation and flips, under the names
[xlio](https://github.com/sheetmill/xlio) gives them. Its image, an {class}`~sheetmosaic.Image` of
the bytes the file holds and of an SVG version where there is one, is read with the sheet by
{func}`sheetmosaic.read`; a sheet from an open {class}`~sheetmosaic.Book` leaves the images in the
file until {meth}`Book.image <sheetmosaic.Book.image>` reads one, which the HTML output does as it
draws.

In `excel` mode, {attr}`RenderedSheet.pictures <sheetmosaic.RenderedSheet.pictures>` places each
picture as a {class}`~sheetmosaic.PictureDraw`: its box in points from the range's corner, where
Excel places it on the sheet's platform. A picture that reaches past the used range extends it, as
spilled text does: the layout adds empty columns and rows, at the sizes the file gives them or
else the default ones, as far as the picture reaches, marked `added` ({attr}`RenderedRow.added <sheetmosaic.RenderedRow.added>`), up to
100,000 empty cells. A range you give that cuts through the data cuts the picture at its edge
(`picture.cut`), and a picture wholly outside it is not drawn (`picture.outside`).

The HTML output draws each picture over the cells as an `<img>` whose image is a `data:` URI in the
page, the SVG version where the file has one, with the picture's alt text. Crop, rotation and flips
are drawn as Excel draws them, and pictures scale with the zoom. A picture's outline is not drawn
yet (`picture.line`). An EMF that only wraps a bitmap is drawn as that bitmap. A linked picture is
never fetched (`picture.linked`), and any other EMF, a WMF or TIFF image (`picture.format`) or an
image that cannot be read (`picture.unread`, such as a sheet whose book was closed before
rendering) is drawn as an empty box. A picture a browser does not draw can be drawn by a function
of your own, `picture_converter=` on `read`, `open`, `render` and `notices`: it receives a
{class}`~sheetmosaic.ConvertiblePicture` (the image's bytes and type, the largest size in points it
is drawn at, its part) and returns an {class}`~sheetmosaic.Image` (PNG, JPEG, GIF, BMP or SVG) or
`None`. sheetmosaic runs no program of its own: the converter may run LibreOffice or Inkscape. It
is called once an image part a book, only for what sheetmosaic does not draw itself (an EMF that
wraps a bitmap is drawn without it); its pictures are reported as approximated
(`picture.converted`), and what it raises or returns that cannot be drawn keeps the empty box and
is reported (`picture.converter_error`). The other outputs have no pictures and
report them (`picture`). A workbook that hides its objects (`showObjects="none"`) shows none on
the Mac, as Excel for Mac does; Excel for Windows, and so the layout for Windows, draws every object
whatever `showObjects` says.

## Shapes, controls, sparklines, slicers and timelines

The `excel` layout places a sheet's other drawn objects with its pictures, in one z-order
({attr}`RenderedSheet.objects <sheetmosaic.RenderedSheet.objects>`): shapes and text boxes with their
text, groups and SmartArt diagrams ({attr}`RenderedSheet.shapes <sheetmosaic.RenderedSheet.shapes>`),
form controls in the state Excel shows on opening (`RenderedSheet.controls`), slicers and timelines
in their styles (`RenderedSheet.slicers`, `RenderedSheet.timelines`), and sparklines in their cells
(`RenderedSheet.sparklines`). HTML draws them as inline SVG; the other outputs leave them out and
report them, and what a drawn object holds that the layout does not draw is reported too.

## Notes and threaded comments

Excel has two kinds of comment on a cell: the note, which older Excel called a comment, and the
threaded comment, a conversation of replies. {attr}`Sheet.comments <sheetmosaic.Sheet.comments>`
holds the notes, each a {class}`~sheetmosaic.Comment`: **a `Comment` is what Excel calls a note**,
with its cell, author, text in runs and box. {attr}`Sheet.threaded_comments
<sheetmosaic.Sheet.threaded_comments>` holds the threads' comments, each a
{class}`~sheetmosaic.ThreadedComment`.

Neither is shown by default, and every output reports them (`comment.off`). The `notes` option of
{meth}`~sheetmosaic.Sheet.layout` lays them out, and **it covers threaded comments too**:

- `"off"` (the default): none;
- `"shown"`: what Excel draws as the sheet opens: each note's and thread's mark in its cell's
  corner, and the boxes of the notes the file shows;
- `"hover"`: those, and the other notes' boxes, which the HTML page shows when the pointer is on
  the cell (with CSS, no script);
- `"all"`: every note's box shown, as Excel's Show All Notes does.

A threaded comment has a mark and no box. Under these options a note on an empty cell past the
used range extends the range, as a picture does. A note's box lies where Excel draws it on the
whole sheet, whatever range is laid out; one the range's edge cuts is drawn as far as the edge,
and one with no place in the range is left out, its mark drawn; both are reported
(`comment.cut`). A note on a cell outside a range you give is left out with its cell. In `excel` mode
{attr}`RenderedSheet.notes <sheetmosaic.RenderedSheet.notes>` places each as a
{class}`~sheetmosaic.NoteDraw`, its mark and box at the sizes and places Excel draws them on the
sheet's platform; the HTML output draws them. The text, `rich` and Markdown outputs list the notes
and threads after the table, by cell; CSV and TSV hold only the cells.

```python
>>> from openpyxl.comments import Comment
>>> wb = openpyxl.Workbook()
>>> wb.active.append(["Region", "Sales"])
>>> wb.active.append(["North", 1234.5])
>>> wb.active["B2"].comment = Comment("Checked against the ledger", "Ann")
>>> wb.save(path)
>>> sheet = sheetmosaic.read(path)
>>> note = sheet.comments[0]
>>> note.ref, note.author, [span.text for span in note.text]
('B2', 'Ann', ['Checked against the ledger'])
>>> [notice.code for notice in sheetmosaic.notices(path, "text")]
['comment.off']
>>> print(sheetmosaic.render(sheet.layout("characters", notes="shown"), "text", on_notice="ignore"))
Region   Sales
North      1234.5
<BLANKLINE>
B2  Checked against the ledger
<BLANKLINE>
>>> page = sheetmosaic.render(sheet.layout("excel", notes="hover"), "html", on_notice="ignore")
>>> 'class="sm-hover"' in page
True
```

{func}`sheetmosaic.render` takes the laid-out sheet, and keeps its `notes` if it lays the sheet out
again for another mode.

## What is not shown

sheetmosaic never drops silently what a workbook uses. Whatever a rendering leaves out or
approximates is reported as a {class}`~sheetmosaic.Notice`, with a code, an outcome (`omitted`,
`approximated` or `substituted`), a reason, the cells, and the output that decided it. The reasons are
`not_implemented` (sheetmosaic does not draw it yet), `not_representable` (this output cannot),
`needs_dependency`, `option` (an option you gave), `unsafe` (refused on purpose, such as a linked
picture, which Excel fetches and sheetmosaic never does) and `file`. {func}`sheetmosaic.notices`
lists them without rendering:

```python
>>> from openpyxl.styles import Border, Font, Side
>>> wb = openpyxl.Workbook()
>>> wb.active["A1"] = "Total"
>>> wb.active["A1"].font = Font(bold=True)
>>> wb.active["A1"].border = Border(bottom=Side("thin"))
>>> wb.save(path)
>>> for notice in sheetmosaic.notices(path, "csv"):
...     print(notice.code, "|", notice.message)
font.bold | bold text not shown in csv (1 cell): csv cannot show it
border | borders not shown in csv (1 cell): csv cannot show it
>>> [notice.code for notice in sheetmosaic.notices(path, "html")]
[]
```

A file is reported for what it **uses**, not what it contains: page margins, page setup,
protection, validation and the like draw nothing on the sheet and are never reported, and a plain
workbook gives no notice at all. Anything a sheet holds that sheetmosaic does not recognize is
reported as `sheet.unknown_element` or `sheet.unknown_extension`.

The outcome `substituted` is for information. It marks text drawn in a face other than the one
the file names: for a font Excel does not have, the face Excel measures it as (its widths are
captured by xlformat on both platforms, [its CAPTURING.md](https://github.com/sheetmill/xlformat/blob/b27bff05682fe973e2306943112bc45d4580ba48/CAPTURING.md) section 2 item 97; that
Excel draws the glyphs in that face is unverified, with no capture in this repository yet). One
notice has it, `font.fallback`: a font in none of xlformat's tables is drawn in the face
`xlformat.fallback_font` names for it.

{func}`sheetmosaic.render` issues one {class}`~sheetmosaic.NotShownWarning` per call when there is
something to report; substituted notices alone issue none. Filter it as any warning (`warnings.simplefilter("error",
sheetmosaic.NotShownWarning)` makes it an error), or pass `on_notice`: a callable that receives each
notice instead, or `"ignore"`.

```python
>>> found = []
>>> output = sheetmosaic.render(path, "csv", on_notice=found.append)
>>> [notice.matches("font") for notice in found]
[True, False]
```

Codes are dotted, and {meth}`~sheetmosaic.Notice.matches` takes a code or the area above it
(`"font"` matches `"font.bold"`). {data}`sheetmosaic.FEATURES` lists every code, and so does the
{doc}`notices` page. A backend of your
own declares what it shows in a `support` mapping from code to {class}`~sheetmosaic.Support`; one
without it has every feature reported as not shown.

## From the command line

```bash
sheetmosaic view sales.xlsx                 # rich on a terminal, plain text when piped
sheetmosaic view sales.xlsx --column-headings --row-headings   # letters and numbers
sheetmosaic view sales.xlsx -t markdown     # or html, csv, tsv, text, rich
sheetmosaic view sales.xlsx --list          # the sheet names, and what each is
sheetmosaic view sales.xlsx --all-sheets > sales.html   # every sheet on one HTML page, with tabs
sheetmosaic view sales.xlsx --print-area   # the print area, a block for each of its ranges
sheetmosaic view sales.xlsx -t html --zoom 150 > sales.html   # at 150 % (default: the saved zoom)
sheetmosaic view sales.xlsx -t html --page-breaks > sales.html  # manual page breaks marked
sheetmosaic view sales.xlsx --region de-DE  # as Excel shows it in Germany
sheetmosaic view sales.xlsx --region system --platform mac   # as this Mac's own Excel shows it
sheetmosaic view sales.xlsx --notes shown   # notes and threaded comments listed after the table
sheetmosaic view sales.xlsx -t html --notes hover > sales.html  # the other notes on hover
sheetmosaic view sales.xlsx -t csv --notices full     # what is not shown, with its cells
sheetmosaic view sales.xlsx --strict --suppress font  # exit status 3 if anything else is not shown
sheetmosaic serve reports/                  # every workbook under reports/ as HTML pages
```

Unlike most command-line tools, `sheetmosaic` does not follow the user's locale: it writes numbers
and dates as Excel for Windows does in the United States, or with `--platform mac` as Excel for Mac
does there, whatever computer it runs on. It imitates Excel for Windows even on a Mac, and the Mac's
own settings alone would give a mixture no Excel shows. `--region de-DE` shows a workbook with
another region's settings, on `view` and on `serve`, whose visitors all see the same:
`make_server(regional_settings=...)` in Python. A region without settings of its own is an error
that names those there are.

`--region system` takes the settings of the computer the command runs on, as its Excel takes them,
in a region with or without settings of its own here. On `serve` they are the serving computer's,
not the visitor's. On a Mac, `--region system` alone still shows Excel for Windows' layout: add
`--platform mac` for what that Mac's Excel shows. Where there are no such settings to take, on Linux
or in a region whose settings Excel takes in a way not known here, the command says why in one line
and stops with status 2.

`sheetmosaic view` writes what the output does not show to standard error, one line per kind, the
code first: `--notices summary` (the default), `full` (with the cells) or `none`. `--suppress
CODE` leaves out a code and the codes under it, and `--strict` exits with status 3 when anything
is left to report other than a substituted notice. `sheetmosaic serve` lists it at the foot of each page.

`--notes off|shown|hover|all`, on `view` and `serve`, is the layout's `notes` option (see "Notes
and threaded comments" above): `off` by default, so notes and threaded comments are left out and
reported. With `--all-sheets` it applies to every sheet.

`sheetmosaic serve` is a small read-only web server, from the standard library: an index of the
`.xlsx` and `.xlsb` files under the folder, and one page per sheet. It binds to 127.0.0.1 unless
`--host` says otherwise, and it reads only such files inside the folder.

**`serve` has no authentication.** Bound to 127.0.0.1, it answers only to `localhost`, `127.0.0.1`
and `[::1]`, which keeps web pages in your browser from reading the folder's sheets. With `--host`,
anyone who can reach the address can read every workbook in the folder. It reads two workbooks at
a time and answers 503 to more.

**`serve` is not for production.** It is built on Python's `http.server`, which Python's
documentation does not recommend for production, and its safeguards do not make it a production
server. For a production service, call sheetmosaic's Python API from a web framework and pass
`limits=`: the library's defaults are not memory-safe for untrusted files (see below).

## Files from people you do not trust

A workbook is a zip of XML, and a small one can ask for a great deal. Before anything parses a
file, sheetmosaic refuses a part that declares a DTD, sizes in the archive that are not the parts'
sizes, compression methods and encryption a workbook's package does not use, and a part named twice,
all with {class}`sheetmosaic.PackageError`. {class}`sheetmosaic.ReadLimits` sets what a read may
cost, and going over it raises {class}`sheetmosaic.LimitError`, a kind of `PackageError`, which is a
`ValueError`.

```python
>>> limits = sheetmosaic.ReadLimits(max_cells=4)
>>> sheetmosaic.read(path, ref="A1:B3", limits=limits)
Traceback (most recent call last):
sheetmosaic...LimitError: A1:B3 is 6 cells, more than the limit of 4: read a smaller range
```

`max_cells` is the area of the grid read, rows times columns, whether the cells hold anything or
not. It applies to `ref` when one is given and otherwise to the sheet's used range, and again to
the layout, which adds columns for spilled text. The defaults refuse only what could hardly be read
anyway: they do not make reading safe on a small machine, because some parts are held in memory
(a part of markup read whole can take about 25 times its size). A service should lower them:
`ReadLimits.UNTRUSTED` holds the limits `sheetmosaic serve` reads with, and
`dataclasses.replace(sheetmosaic.ReadLimits.UNTRUSTED, max_cells=...)` changes one of them.

```python
>>> print(sheetmosaic.read(path, limits=sheetmosaic.ReadLimits.UNTRUSTED).used_range)
A1
```

| limit | `read`, `open`, `view` | `ReadLimits.UNTRUSTED`, `serve` |
|---|---|---|
| `max_parts` | 100,000 | 10,000 |
| `max_part_bytes` | 4 GiB | 256 MiB |
| `max_total_bytes` | 16 GiB | 1 GiB |
| `max_cells` | 100,000,000 | 1,048,576 |
| `max_vml_bytes` | 1 GiB | 8 MiB |

`max_vml_bytes` bounds a legacy drawing (VML), the part that holds notes' boxes and form
controls, which is read whole. Both commands take `--max-parts`, `--max-part-bytes`,
`--max-total-bytes`, `--max-cells` and `--max-vml-bytes`.

CSV and TSV output keeps a text such as `=1+1` as it is, because it is the cell's text. A
spreadsheet opening that file may treat it as a formula, so be careful with output made from a file
you do not trust.
