# HTML

The `html` backend ({class}`sheetmosaic.backends.HTMLBackend`) draws a sheet laid out in `excel`
mode as static HTML: no script, and nothing read from the viewer's system. Column widths, row
heights, where each text starts and where it is cut, fills and gridlines come from Excel's own
layout; spilled text lies over its neighbors' fills, as Excel draws it.

```python
>>> import tempfile, pathlib, openpyxl, sheetmosaic
>>> from sheetmosaic.backends import HTMLBackend
>>> path = pathlib.Path(tempfile.mkdtemp()) / "notes.xlsx"
>>> wb = openpyxl.Workbook()
>>> wb.active["A1"] = "A note long enough to spill"
>>> wb.active["B2"] = 42
>>> wb.save(path)
>>> sheet = sheetmosaic.read(path)
>>> page = sheetmosaic.render(sheet, "html")
>>> page.splitlines()[0]
'<!doctype html>'
>>> part = sheetmosaic.render(sheet, HTMLBackend(fragment=True, row_headings=True))
>>> part.startswith("<style>")
True
>>> '<th class="sm-rowhead" scope="row">2</th>' in part
True
```

Angled text is turned with CSS's `transform: rotate()` about the start of its baseline, as
Excel turns it, and spills by the box it turns into; stacked text draws a character a line. The
render model carries the angle on each run ({attr}`sheetmosaic.TextRun.angle`).

```python
>>> from openpyxl.styles import Alignment
>>> wb.active["A1"].alignment = Alignment(textRotation=45)
>>> wb.save(path)
>>> rendered = sheetmosaic.read(path).layout("excel")
>>> rendered.rows[0].runs[0].angle
45.0
>>> "transform:rotate(-45deg)" in sheetmosaic.render(rendered, "html")
True
```

## Options

- `fragment=True` writes the stylesheet and a `<div class="sheetmosaic">` to place in a page of
  your own, instead of a whole document.
- `column_headings=True` and `row_headings=True` add Excel's column letters and row numbers.
- `color_scheme="light"` (the default) or `"dark"` colors the headings; the cells stay white
  either way. Excel for Mac keeps its cells white in dark mode and changes only the headings;
  Excel for Windows in a dark theme is not captured, and its pages are drawn the same way. The
  scheme is never read from the viewer's system.
- `new_tab=True` opens links to web pages and e-mail addresses in a new tab
  (`target="_blank"`). It is off by default.
- `local_links=True` also links local targets (`file:` URLs, relative, UNC and drive-letter
  paths), which Excel follows; off by default (see "Links" below).
- `notices=True` adds, after the sheet, a collapsed list of what the page does not show; off by
  default.
- `buttons="static"` (the default) or `"none"`: whether to draw Excel's buttons, which do nothing
  on a static page: the outline of grouped rows and columns, a gutter before the row headings and
  above the column headings with its bars, dots and − and + buttons, and the level buttons when
  both headings are drawn (a sheet's outline is drawn only when the file shows outline symbols);
  and the filter buttons on the header cells of a sheet's or a table's filter, each showing
  whether its column is filtered or sorted, as large as the row up to 17 of Excel's screen
  points. Both keep Excel's screen sizes at any zoom, at 4/3 CSS pixels a screen point (the
  cells' scale at 100 %), so they keep their proportion to the cells; their lines stay 1 or 2 CSS
  pixels wide, like gridlines and borders.
- `zoom=None` (the default) draws each sheet at the zoom saved with it, as Excel opens it; a
  whole percent from 10 to 400 overrides it. Cells, text and the headings scale; gridlines,
  border lines, pattern tiles, underlines and the outline's symbols keep their size in CSS
  pixels, as Excel keeps them in screen points. The page scales the layout Excel makes at 100 %:
  Excel lays out each zoom in whole screen pixels, so where it wraps or places text differently
  at another zoom, the page does not follow. The other outputs have no zoom.
- `freeze`: how a sheet's frozen pane is drawn. `"panes"` keeps the frozen rows and columns in
  place while the page scrolls, through CSS `position: sticky`, with no script; `"static"`
  draws only the freeze lines. By default, panes on a whole page and static in a fragment, whose
  host page decides how it scrolls. Every row and column of the range is drawn either way: where
  the file was scrolled to is the viewer's state, not content, and is not followed.
- `page_breaks=True` marks the sheet's manual page breaks with a solid blue line 3 CSS pixels
  wide, as Excel's page break preview draws them; off by default, as in Excel's Normal view.

```python
>>> wb = openpyxl.Workbook()
>>> for row in range(1, 5):
...     wb.active.cell(row, 1).value = row
>>> for row in (2, 3):
...     wb.active.row_dimensions[row].outlineLevel = 1
>>> wb.save(path)
>>> '<td class="sm-ol">' in sheetmosaic.render(path, "html", on_notice="ignore")
True
>>> "sm-ol" in sheetmosaic.render(path, HTMLBackend(buttons="none"), on_notice="ignore")
False
>>> "--sheetmosaic-zoom:1.5" in sheetmosaic.render(path, HTMLBackend(zoom=150), on_notice="ignore")
True
```

## Restyling

The colors are CSS custom properties on `.sheetmosaic`, and every element the backend writes has
a stable class name, so a stylesheet of your own can restyle a page and the output stays
static. **These names are public interface:** a change to them is listed in the changelog like
an API change.

| custom property | what it colors | default |
|---|---|---|
| `--sheetmosaic-paper` | the cells | `#ffffff` |
| `--sheetmosaic-ink` | text in the automatic color | `#000000` |
| `--sheetmosaic-grid` | gridlines; a sheet with a grid color of its own sets it from the file | `#d4d4d4` |
| `--sheetmosaic-heading-paper` | the headings' background | `#f7f7f7`, dark `#161616` |
| `--sheetmosaic-heading-ink` | the headings' text | `#5e5e5e`, dark `#ffffff` |
| `--sheetmosaic-heading-grid` | the headings' lines | `#e0dfdd`, dark `#565656` |
| `--sheetmosaic-zoom` | set by the page when its zoom is not 100: the zoom as a factor, which scales the headings' font | `1` |
| `--sheetmosaic-freeze` | a frozen pane's freeze lines | `#9b9b9b` |
| `--sheetmosaic-page-break` | the page-break marks, when the `page_breaks` option asks for them | `#0000d0` |
| `--sheetmosaic-outline-paper` | the outline gutter | `#e6e6e6`, dark `#555555` |
| `--sheetmosaic-outline-ink` | the outline's bars, ticks and dots | `#999999` |
| `--sheetmosaic-outline-button` | the outline buttons' borders | `#8a8a8a`, dark `#333333` |
| `--sheetmosaic-outline-button-paper` | the outline buttons' background | `#ffffff` |
| `--sheetmosaic-outline-stroke` | the minus and plus in the outline buttons | `#333333` |

| class | element |
|---|---|
| `sheetmosaic` | the wrapper `<div>`, with `data-color-scheme` |
| `sm-nogrid` | on the wrapper of a sheet that hides its gridlines |
| `sm-crossed` | a cell whose left gridline text or a merge crosses |
| `sm-clip` | a text's clip window |
| `sm-run` | a text |
| `sm-center` | a centered text |
| `sm-rule`, `sm-double` | an underline or strikethrough, at its thickness (1 px for a 1 pt rule); a double underline |
| `sm-colhead`, `sm-rowhead`, `sm-corner` | the headings |
| `sm-ol`, `sm-olbutton`, `sm-ollevel` | the outline gutter's cells, its − and + buttons, its level buttons |
| `sm-fb` | a filter button, over its header cell |
| `sm-fills`, `sm-borders` | the layers of pattern and gradient fills and of borders, each a box per fill or line; their own classes (`sm-f-…`, `sm-b-…`) are generated per page, as is a grid color's (`sm-g-…`, on the wrapper) |
| `sm-book` | the workbook page's wrapper `<div>`, around its `<nav>` of tabs and a `<section>` per sheet |
| `sm-first`, `sm-hidden` | on the workbook page, the tab and section shown first; a hidden sheet's tab. A tab color's class (`sm-t-…`) is generated |
| `sm-notshown` | on the workbook page, the line that says a chartsheet or dialog sheet is not shown |
| `sm-freeze` | a freeze line |
| `sm-panes`, `sm-pane`, `sm-pane-top`, `sm-pane-left`, `sm-pane-corner` | a sheet with frozen panes, and the copies of its frozen rows, columns and corner |
| `sm-pagebreak` | a page-break mark |
| `sm-area` | a block of the print area, when `render(print_area=True)` shows several |
| `sm-notices` | the `<details>` list of notices, when the backend's `notices` option asks for it |
| `sm-pictures` | the layer of pictures over the cells |
| `sm-picture`, `sm-placeholder` | a picture's box: an `<img>`, or a `<div>` around a cropped, turned or flipped picture's frame (`sm-frame`) and image (`sm-image`); a box with `sm-placeholder` stands for a picture the page cannot draw |
| `sm-shape` | a shape's box, around its inline SVG |
| `sm-draw` | the SVG that draws a shape, a form control, a slicer, a timeline or a chart |
| `sm-shade`, `sm-glow`, `sm-reflection` | a shape's shadow, glow and reflection, each an SVG beside its drawing |
| `sm-control` | a form control's box |
| `sm-slicer`, `sm-timeline` | a slicer's or a timeline's box |
| `sm-chart` | a chart's box, around its inline SVG |
| `sm-sparklines` | the SVG of the sheet's sparklines, under the drawn objects |
| `sm-notes` | the layer of notes and threaded comments, over the pictures |
| `sm-mark` | a note's or a thread's mark in its cell's corner |
| `sm-note-box`, `sm-note-line` | a note's box, and the line from its cell to the box |
| `sm-hover`, `sm-note-cell`, `sm-hide` | under `notes="hover"`, a note shown on hover: its cell's area, which the pointer is on, and the box it shows |

A cell that a link on the page goes to has the id `sm-` and its coordinate, such as `sm-C2`; on
the workbook page, `sm-`, the sheet's position and its coordinate, such as `sm-2-C2`.

```css
/* Dark cells: the file's own fills and font colors are inline styles and stay as they are,
   so text the file colors black stays black. */
.sheetmosaic { --sheetmosaic-paper: #1e1e1e; --sheetmosaic-ink: #e6e6e6; --sheetmosaic-grid: #3a3a3a; }
```

## Conditional formats, pictures and notes

Conditional formats are drawn as the layout resolves them (the usage page's "Conditional
formatting"): a rule's font, fill and borders as the cell's own, a data bar and an icon as
background images of the cell, beneath its text and over its fill, at the size and place Excel
draws them on the sheet's platform. The icons are sheetmosaic's own artwork in Excel's colors.

Pictures are drawn over the cells, in z-order, each an `<img>` with the picture's alt text and its
image as a `data:` URI in the page (the SVG version where the file has one), cut at the edge of the
range. A cropped, turned or flipped picture is an image inside a frame, turned and flipped with CSS.
An EMF that only wraps a bitmap, as most metafile pictures in older workbooks do, is drawn as that
bitmap, a PNG in the page, where the metafile draws it. The page fetches nothing: a linked
picture, any other EMF, a WMF or TIFF image, or an image that cannot be read is an empty box
(`sm-placeholder`), and reported.

Shapes, form controls, slicers and timelines are drawn in the same layer and z-order as the
pictures, each as inline SVG in its box (`sm-shape`, `sm-control`, `sm-slicer`, `sm-timeline`):
a shape's outline, fill, line, text, shadow, glow and reflection, a control in the state Excel
shows on opening, a slicer's buttons and a timeline's period blocks in their style. Sparklines
are one SVG under the drawn objects (`sm-sparklines`).

Charts of nine kinds (column, bar, line, pie, scatter, area, doughnut, radar and stock) are drawn,
with Excel's automatic layout or as placed by hand, over categories or on a date axis, in the same
layer and z-order, as inline SVG in their box (`sm-chart`): the chart and plot areas, the scales
Excel works out, gridlines, axes and their labels, bars, lines, markers, slices, the title, the
legend and data labels, in the looks the file states or Excel's own. Each line of a chart's text is
drawn in the face the fitting rule chooses and fitted to Excel's width (`textLength`), whatever the
face. A chart of another kind, or with a feature whose layout was not measured (secondary axes,
trendlines, a plot area placed by offsets, among others), is not drawn and is reported with its
reason (`drawing.chart`); other outputs draw no chart and report the count (`chart`).

Notes and threaded comments are drawn when the sheet is laid out with them
(`Sheet.layout(notes=...)`, which covers threaded comments too; none by default): each mark in its
cell's corner as an SVG image with hard edges, as Excel draws it, and a note's box with its fill,
line, shadow and text, and the line from the cell. The browser wraps the box's text. Under
`notes="hover"` a box the file does not show appears while the pointer is on its cell, through CSS
alone. A box is cut at the edge of the range, as pictures are, and reported (`comment.cut`).
{func}`sheetmosaic.render_workbook` takes the same `notes` for every sheet.

```python
>>> from openpyxl.comments import Comment
>>> wb = openpyxl.Workbook()
>>> wb.active.append(["Total", 42])
>>> wb.active["B1"].comment = Comment("Checked", "Ann")
>>> wb.save(path)
>>> laid_out = sheetmosaic.read(path).layout("excel", notes="all")
>>> page = sheetmosaic.render(laid_out, "html", on_notice="ignore")
>>> 'class="sm-mark"' in page, 'class="sm-note-box"' in page
(True, True)
```

## Links

A linked cell's text is wrapped in an `<a>`, which holds the text whole, also where it spills
over its neighbors. The link adds no color or underline of its own: as in Excel, the cell's
format draws it (the Hyperlink cell style is blue and underlined, a link in the Normal style
looks like any text). Its `title` is the file's tooltip, if it has one. The text shown is the
cell's value; the hyperlink's `display` text, which Excel does not show either, is not drawn.

By default only `http`, `https` and `mailto` targets become links, with
`rel="noopener noreferrer"`. A `javascript:` or `data:` target, or any other scheme, is never
linked: it is drawn as plain text, never echoed into the page, and reported (`link.scheme`).
Local targets, which Excel follows (`file:` URLs, relative paths, UNC names and drive-letter
paths), are drawn as text and reported (`link.local`) unless `HTMLBackend(local_links=True)`,
which links them as the file writes them. Such links point into the viewer's own files and reveal
the paths the workbook names, and a target that starts with `//` (a UNC name written with forward
slashes) resolves to a network host when the page is served over HTTP, as an `http` link to that
host would. A link to a cell on the page goes to that cell; a link to another sheet or a defined
name stays an `<a>` without a target (`link.elsewhere`).

```python
>>> from openpyxl.worksheet.hyperlink import Hyperlink
>>> wb = openpyxl.Workbook()
>>> wb.active["A1"] = "Example"
>>> wb.active["A1"].hyperlink = "https://example.com/"
>>> wb.active["A2"] = "Unsafe"
>>> wb.active["A2"].hyperlink = "javascript:alert(1)"
>>> wb.active["A3"] = "Back to the top"
>>> wb.active["A3"].hyperlink = Hyperlink(ref="A3", location="A1", tooltip="First row")
>>> wb.save(path)
>>> page = sheetmosaic.render(path, "html", on_notice="ignore")
>>> '<a href="https://example.com/" rel="noopener noreferrer">' in page
True
>>> "javascript" in page
False
>>> '<td id="sm-A1">' in page, '<a href="#sm-A1" title="First row">' in page
(True, True)
>>> [n.code for n in sheetmosaic.notices(path, "html")]
['link.scheme']
```

## The whole workbook

{func}`sheetmosaic.render_workbook` draws every sheet on one page, an option beside the one sheet a
page that {func}`sheetmosaic.render` draws. Each sheet is drawn as above in a section of its own,
and a strip of tabs, as Excel's, follows them (`tabs="top"` puts it first): the visible sheets in
workbook order, each tab in its tab color (filled with white text; the active one a gradient to a
light tint of it). A chartsheet or a dialog sheet gets a tab and a line saying it is not shown.
Hidden sheets have no tab, as in Excel, unless `hidden_sheets=True`; hidden rows and columns are a
separate option, `show_hidden=True`, as for {meth}`sheetmosaic.Sheet.layout`. The page has no
script: a tab is a link to its sheet's section, and in a browser with CSS's `:has()` only the
chosen sheet shows. A link to a cell of another sheet on the page goes there. Every option of the
`html` backend applies.

```python
>>> wb = openpyxl.Workbook()
>>> wb.active.title = "Summary"
>>> wb.active["A1"] = "See the detail"
>>> wb.active["A1"].hyperlink = Hyperlink(ref="A1", location="Detail!B2")
>>> wb.active.sheet_properties.tabColor = "4472C4"
>>> wb.create_sheet("Detail")["B2"] = 42
>>> wb.create_sheet("Notes").sheet_state = "hidden"
>>> wb.save(path)
>>> with sheetmosaic.open(path) as book:
...     [(s.name, s.state, s.tab_color) for s in book.sheets]
[('Summary', 'visible', '4472C4'), ('Detail', 'visible', None), ('Notes', 'hidden', None)]
>>> page = sheetmosaic.render_workbook(path, on_notice="ignore")
>>> '<a href="#sm-1" class="sm-first sm-t-a">Summary</a><a href="#sm-2">Detail</a>' in page
True
>>> '<a href="#sm-2-B2">' in page, '<td id="sm-2-B2">' in page
(True, True)
```

Each section's id is `sm-` and the sheet's position in the workbook, from 1, and a cell a link goes
to is `sm-<n>-<cell>`. `sheetmosaic view book.xlsx --all-sheets` writes the same page
(`--hidden-sheets` for hidden sheets, `--hidden` for hidden rows and columns). The text outputs
have no workbook page.

## Fonts

Excel draws each glyph on a whole unit, whole pixels with widths hinted for the screen on Windows
(the default) and whole points with `platform="mac"`, so a browser drawing the same face draws its
text wider or narrower; and a viewer often lacks the face (Calibri, Aptos Narrow). So each run is
drawn in a face whose widths are known and scaled horizontally to Excel's width:

- Calibri, Aptos Narrow, the other Office faces and any face sheetmosaic does not measure are
  drawn in the bundled face, Sheetmosaic Sans: Carlito, which is metric-compatible with Calibri,
  renamed as its license asks (SIL Open Font License 1.1; the package's `fonts/NOTICE` and
  `fonts/OFL.txt`).
- Faces that ship with both Windows and macOS (Arial, Times New Roman, Verdana, Georgia and the
  like) are drawn in themselves.
- A run is scaled by 88 % to 112 %. A run that needs less is drawn smaller as well; one that needs
  more is left short of Excel's width, placed as its cell aligns it. The text stays text: it can
  be selected, copied and searched.

`HTMLBackend(fonts=...)` says how a page carries the bundled face: `"embed"` (the default) embeds
only the pieces of it the page's text uses (about 29 KB for one style of Latin text); `"link"`
links its files under `font_url`, which `sheetmosaic.backends.html.font_files()` gives, with the
license; `"none"` leaves it out and names the workbook's own faces, unfitted.
`font_faces={"Calibri": "Inter, sans-serif"}` draws a workbook face in a family list of your own,
or in a font file (a value ending in `.woff2`, `.woff`, `.ttf` or `.otf`), unfitted. Text the page
cannot fit (a character the drawn face lacks), and with `fonts="none"` the text the bundled face
would draw, is reported with the notice `font.unfitted`.
`sheetmosaic view --fonts` sets the same.

## Where the measurements come from

The outline gutter's colors and sizes, the headings' sizes and colors and the grid color come from
Excel's screen, in the light appearance and the dark one. The heading bands are in points, so they
scale with the page like the cells, and grow with the Normal font's size. A sheet's own grid color
draws its gridlines half a CSS pixel wide, one device pixel on a high-density display, as Excel
draws it. The text's baseline and its insets come from Excel's screen; the baseline of angled text
comes from Excel's print layout and is unverified on screen.
