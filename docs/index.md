# sheetmosaic

The sheetmill renderer: what Excel shows.

sheetmosaic shows an Excel workbook the way Excel shows it: as HTML, Markdown, terminal output
or plain text. It is pure Python, needs no office suite, and gives programs access to the
rendered cells. Number formats are applied by `xlformat`. The defaults follow Excel for Windows
at 96 dpi with en-US regional settings; `platform="mac"` shows a workbook as Excel for Mac does.

The package was published as `sheetpeek` up to 0.9.0; the archived repository [sheetmill/sheetpeek](https://github.com/sheetmill/sheetpeek) keeps the Release pages of 0.1.0 to 0.9.1.

```bash
pip install sheetmosaic
pip install "sheetmosaic[rich]"   # with styled terminal output
```

Python 3.11 or later. The source is at <https://github.com/sheetmill/sheetmosaic>.

sheetmosaic is part of the [sheetmill](https://github.com/sheetmill) project, with
[xlio](https://github.com/sheetmill/xlio), which reads and writes the workbooks,
[xlformat](https://github.com/sheetmill/xlformat), which applies Excel number formats, and
[xlrecalc](https://github.com/sheetmill/xlrecalc), a formula engine.

```{toctree}
:maxdepth: 2

usage
html
notices
api
changelog
```
