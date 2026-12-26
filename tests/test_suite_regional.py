"""What Excel shows in Germany's region (suites ``regional_*`` and ``charts_de``), without Excel.

``capture/regional.py`` builds the workbooks; Excel for Mac and Excel for Windows read them in
Germany's region and, as a control, in the United States'. sheetmosaic reads the same workbooks
under each region's settings: every formatted cell's text, the cells a conditional format marks,
each chart's boxes and scales, and where the window's text sits.
"""

import datetime as dt
import functools

import pytest
import xlformat

import sheetmosaic
from sheetmosaic import CellRange, _cf_period

pytest.importorskip("openpyxl")
pytest.importorskip("xlcraft")  # capture/charts.py names its cases with xlcraft's types

from capture import charts
from capture import regional as suite

from tests import test_suite_charts as measured

FOLDERS = {"mac": suite.CAPTURES, "windows": suite.CAPTURES / "windows"}
EACH = [(p, r) for p in sorted(FOLDERS) for r in sorted(suite.REGIONS)]

SCALE = 'scale formula VALUE("1,5")'
MISREAD = {
    "containsText 1,5 1.5",
    "containsText 1.5 1.5",
    "beginsWith 0, 0.5",
    "beginsWith 0. 0.5",
    '{c}="1,5"*1 1.5',
    '{c}="1.5"*1 1.5',
    '{c}=DATEVALUE("1.2.2026") 46054',
    'TEXT({c},"0,0")="1,5" 1.5',
    '{c}&""="1,5" 1.5',
}
DATED = '{c}=DATEVALUE("1.2.2026") 46054'
"""Cells the Mac's scripting said in one run are marked otherwise than its window draws them."""

KNOWN_FORMATS = {
    ("mac", "mx"): {
        ("[$-F400]h:mm:ss AM/PM 46082.765", "B67"): "Excel writes ``p. m.`` in the system's time, "
        "with a space, and ``p.m.`` in any other",
    },
}
"""Formats shown otherwise than Excel for Mac shows them in Spanish."""
UNSTEADY = {"de", "es"}
"""Regions with a decimal comma: what the Mac's scripting reads of a rule is not steady there. Its
window is (``regional_rules_*``)."""

LEGEND = (
    "a legend at the side with more entries than its chart is high: Excel shows those that fit "
    "(10 of 12), in both regions; the chart is reported (chart.look)"
)
KNOWN_CHARTS = dict.fromkeys(("short_dates", "day_months", "slashes", "axis_own"), LEGEND)
SPANISH_AXES = {
    ("mac", "es"): {"currency_stated", "months", "percent", "time_own_2"},
    ("mac", "mx"): {"months", "time_own_2"},
}
"""Charts whose boxes, as the Mac's scripting gives them, are 2 to 8 points off in Spanish. All but
``time_own_2`` are its reading, not what the window draws (``regional_axes_*``): it reads a stated
code in the region's own notation, ``0.0%`` as ``60%`` for ``60,0%`` and the year of ``mmmm yyyy``
as the letters ``yyyy``, since Spanish writes it ``a``."""
AXES_OFF = {
    ("es", "time_own_2"): "the narrow no-break space of ``a. m.`` is 2.0 points wide in Excel at "
    "10 points, a fifth of an em, and as wide as a digit in xlformat's widths for drawings",
    ("mx", "time_own_2"): "an axis writes ``a. m.``, with a space, where a cell writes ``a.m.``",
}
"""Charts whose plot starts elsewhere in the Mac's window, and why."""
SCRIPTED = (
    "a stock chart whose series are named by date cells: the boxes the Mac's scripting gives hold "
    "the names in the United States' form, as it may read conditional formats; what the window "
    "draws is not captured (Excel for Windows gives them in the region's)"
)
KNOWN_AGAIN = {
    **{
        ("mac", case, element): SCRIPTED
        for case, elements in (
            ("dates_21", ("plot stock", "legend stock", "legend entries stock", "bars stock")),
            ("dates_105", ("plot stock", "legend stock", "legend entries stock", "bars stock")),
            ("dates_117", ("legend stock", "legend entries stock")),
            ("dates_123", ("legend stock", "legend entries stock")),
        )
        for element in elements
    },
    **dict.fromkeys(
        (("mac", "dates_63", e) for e in ("plot stock", "date_scale stock", "bars stock")),
        "a date axis over 64 months: Excel takes 3 months where the count gives 4, as Excel for "
        "Windows takes and as the Mac does in en-US (one chart; cause not found)",
    ),
    ("windows", "dates_57", "plot stock"): "wrapped labels in Times New Roman 13, the plot 0.53 "
    "points higher than Excel's (cause not found)",
}
"""Charts of ``charts_de`` off where the same chart in en-US is not, and why."""
"""Charts of ``regional_charts`` whose layout is off, and why."""


def _settings(region):
    return xlformat.RegionalSettings(suite.REGIONS[region])


def _path(platform, name):
    path = FOLDERS[platform] / f"{name}.tsv"
    if not path.exists():
        pytest.skip(f"no capture {path.name} for {platform} yet")
    return path


def _capture(platform, name):
    path = _path(platform, name)
    lines = path.read_text(encoding="utf-8").splitlines()
    head = dict(x[2:].partition(": ")[::2] for x in lines if x.startswith("# "))
    rows = [x.split("\t") for x in lines if x and not x.startswith("# ")]
    return head, [dict(zip(rows[0], r, strict=True)) for r in rows[1:]]


@pytest.fixture(scope="module")
def files(tmp_path_factory):
    folder = tmp_path_factory.mktemp("regional")
    suite.build(folder)
    return folder


@functools.cache
def _cells(folder, platform, region, day):
    del day  # what the clock is held at: part of the key
    sheet = sheetmosaic.read(
        folder / suite.CELLS, platform=platform, regional_settings=_settings(region)
    )
    laid = sheet.layout("excel")

    def at(cell):
        area = CellRange.parse(cell)
        return laid.cell(area.min_row, area.min_col)

    return {cell: at(cell) for _, _, cell in suite.cells()}


def _day(rows):
    """The day Excel measured its periods from: what ``=TODAY()+0`` shows, a serial (a job's header
    dates its run in UTC)."""
    (text,) = {r["text"] for r in rows if r["case"] == "thisWeek 0"}
    return dt.date(1899, 12, 30) + dt.timedelta(days=int(text))


def _read(folder, platform, region, monkeypatch):
    _, rows = _capture(platform, f"regional_cells_{region}")
    day = _day(rows)
    monkeypatch.setattr(_cf_period, "now", lambda: dt.datetime(day.year, day.month, day.day, 12))
    assert [(r["kind"], r["case"], r["cell"]) for r in rows] == suite.cells()
    return rows, _cells(folder, platform, region, day)


@pytest.mark.excel
@pytest.mark.parametrize(("platform", "region"), EACH)
def test_every_format_shows_the_text_excel_shows(files, platform, region, monkeypatch):
    rows, drawn = _read(files, platform, region, monkeypatch)
    wrong = {
        (r["case"], r["cell"]): (r["text"], drawn[r["cell"]].text)
        for r in rows
        if r["kind"] == "format" and r["text"] != (drawn[r["cell"]].text or "")
    }
    assert wrong.keys() == KNOWN_FORMATS.get((platform, region), {}).keys()


@pytest.mark.excel
@pytest.mark.parametrize(("platform", "region"), EACH)
def test_every_rule_marks_the_cells_excel_marks(files, platform, region, monkeypatch):
    rows, drawn = _read(files, platform, region, monkeypatch)
    if platform == "mac" and region in UNSTEADY:  # its scripting's read of these: below
        read_by_text = [r.name for r in suite.DRAWN_RULES] + [SCALE]
        rows = [r for r in rows if not r["case"].startswith(tuple(read_by_text))]
    wrong = set()
    for row in (r for r in rows if r["kind"] == "rule"):
        fill = drawn[row["cell"]].display_style.fill
        ours = ",".join(str(int(fill[k : k + 2], 16)) for k in (0, 2, 4)) if fill else ""
        if (ours or "255,255,255") != (row["fill"] or "255,255,255"):
            wrong.add(row["case"])
    assert wrong == set()


@pytest.mark.excel
@pytest.mark.parametrize(
    "name",
    [
        "regional_rules_de",
        "regional_rules_de_opened",
        "regional_rules_en",
        "regional_rules_es",
        "regional_rules_mx",
    ],
)
def test_the_macs_window_draws_the_rules_as_windows_does(name):
    """What the window draws in Germany's region, however the workbook was opened. What Excel's
    scripting reads of it is not steady: the United States' marks in one run, the window's in the
    other."""
    _, rows = _capture("mac", name)
    region = name.removeprefix("regional_rules_").removesuffix("_opened")
    _, windows = _capture("windows", f"regional_cells_{region}")
    shown = {r["case"]: r["fill"] for r in windows}
    assert len(rows) == len(suite.DRAWN_RULES) * len(suite.TEXTS)
    assert {r["case"]: r["drawn"] for r in rows} == {r["case"]: shown[r["case"]] for r in rows}
    apart = {r["case"] for r in rows if r["drawn"] != r["read"]}
    misread = {"regional_rules_de_opened": MISREAD, "regional_rules_es": MISREAD - {DATED}}
    assert apart == misread.get(name, set())


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(FOLDERS))
def test_a_week_starts_on_sunday_whatever_the_region(platform):
    """Excel's ``thisWeek`` in Germany's region, whose settings start the week on Monday."""
    assert _settings("de").resolve(platform).first_day_of_week == "monday"
    _, rows = _capture(platform, "regional_cells_de")
    day = _day(rows)
    sunday = day - dt.timedelta(days=(day.weekday() + 1) % 7)
    for period, first in (("lastWeek", -7), ("thisWeek", 0), ("nextWeek", 7)):
        marked = [
            int(r["case"].removeprefix(period + " "))
            for r in rows
            if r["case"].startswith(period + " ") and r["fill"] == "255,0,0"
        ]
        start = (sunday - day).days + first
        assert marked == [d for d in range(start, start + 7) if d in suite.DAYS]


def _laid_out(path, names, platform, region):
    out = {}
    with sheetmosaic.open(path, platform=platform, regional_settings=_settings(region)) as book:
        for k, name in enumerate(names):
            placed = book.sheet(f"c{k}").layout("excel")
            layout = dict(placed.charts[0]._layout) if placed.charts else {}
            if layout:
                layout["legend_reported"] = any(
                    "legend too large" in n.message
                    for n in placed.notices
                    if n.code == "chart.look"
                )
                layout["reported"] = {n.code for n in placed.notices} & measured.REPORTS
            kind = placed.sheet.charts[0].kind or "none"
            out[name] = (kind, layout)
    return out


def _off(platform, name, drawn):
    excel = measured.read_capture(_path(platform, name))
    assert set(excel) == set(drawn)
    errors = measured.compare(platform, excel, drawn)
    assert errors
    return {
        (case, element)
        for element, found in errors.items()
        for case, error in found
        if error > measured.CLOSE
    }


@pytest.mark.excel
@pytest.mark.parametrize(("platform", "region"), EACH)
def test_charts_are_laid_out_as_excels(files, platform, region):
    names = [c.name for c in suite.CHARTS]
    drawn = _laid_out(files / suite.CHARTS_FILE, names, platform, region)
    off = {c for c, _ in _off(platform, f"regional_charts_{region}", drawn)}
    off = {c for c in off if not drawn[c][1].get("reported")} - set(KNOWN_CHARTS)
    assert off == SPANISH_AXES.get((platform, region), set())
    cut = {c for c, (_, layout) in drawn.items() if layout["legend_reported"]}
    assert cut == set(KNOWN_CHARTS)  # those Excel cuts, and no other


@pytest.mark.excel
@pytest.mark.parametrize("opened", ["", "_opened"])
@pytest.mark.parametrize("region", ["de", "en", "es", "mx"])
def test_the_macs_window_draws_the_axes_as_here(files, region, opened):
    """Where each plot starts and ends in the window: how wide its labels and its legend are."""
    if opened and region not in ("de", "es"):
        pytest.skip("not captured opened by the system")
    _, rows = _capture("mac", f"regional_axes_{region}{opened}")
    assert [(r["case"], r["cached"]) for r in rows] == [
        (chart.name, cached) for cached in ("no", "yes") for chart in suite.AXES
    ]
    laid = sheetmosaic.read(
        files / suite.AXES_FILE, platform="mac", regional_settings=_settings(region)
    ).layout("excel")
    off = set()
    for k, row in enumerate(rows):
        column, cached = k % len(suite.AXES), row["cached"] == "yes"
        left, _, width, _ = laid.charts[2 * column + cached]._layout["plot"]
        ends = [(left + 4, row["left"])]  # the chart's area starts 4 points inside its frame
        if not cached:  # with a cache Excel draws this legend over the plot
            ends.append((left + width + 4, row["right"]))
        if cached and (region, row["case"]) == ("en", "months"):
            continue  # its labels turn for want of the room the legend takes here
        if any(abs(ours - float(excel)) > 0.25 for ours, excel in ends):
            off.add((region, row["case"]))
    assert off == {k for k in AXES_OFF if k[0] == region}


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(FOLDERS))
def test_the_charts_suite_holds_with_german_labels(platform):
    """The rules fitted on en-US labels, on the same charts with Germany's: held within half a
    point, but where the same chart is off in en-US or sheetmosaic reports it."""
    drawn = {}
    for name, part in suite.chart_workbooks():
        drawn |= _laid_out(charts.FILES / name, [c.name for c in part], platform, "de")
    off = _off(platform, "charts_de", drawn)
    dated = {(c, e) for c, e in off if c.startswith("dates_") and drawn[c][1].get("reported")}
    new = {(platform, c, e) for c, e in off - dated if not measured._known(c, e)}
    assert new == {k for k in KNOWN_AGAIN if k[0] == platform}


def _red(fill):
    red, green, _ = (int(v) for v in fill.split(","))
    return red > 200 and green < 80


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(FOLDERS))
@pytest.mark.parametrize("region", ["en", "es", "mx"])
def test_rules_that_compare_texts_mark_what_excel_marks(files, platform, region):
    _, rows = _capture(platform, f"regional_texts_{region}")
    assert [(r["case"], r["cell"]) for r in rows] == suite.text_cells()
    laid = sheetmosaic.read(
        files / suite.TEXTS_FILE, platform=platform, regional_settings=_settings(region)
    ).layout("excel")
    wrong = set()
    for row in rows:
        area = CellRange.parse(row["cell"])
        ours = bool(laid.cell(area.min_row, area.min_col).display_style.fill)
        if ours != _red(row["drawn"] or row["read"]):
            wrong.add(row["case"])
    assert wrong == set()


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(FOLDERS))
@pytest.mark.parametrize("region", ["en", "es", "mx"])
def test_a_pivot_tables_cells_show_what_excel_shows(files, platform, region):
    _, rows = _capture(platform, f"regional_pivots_{region}")
    laid = sheetmosaic.read(
        files / suite.PIVOTS_FILE, "Pivots", ref=suite.PIVOT_AREA, platform=platform,
        regional_settings=_settings(region),
    ).layout("excel")  # fmt: skip
    shown = {c.cell.coordinate: c.text for row in laid.rows for c in row.cells if c.text}
    assert shown == {r["cell"]: r["text"] for r in rows}
    assert len(rows) == 36


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(FOLDERS))
@pytest.mark.parametrize("region", ["de", "es", "mx"])
def test_the_windows_text_sits_where_excel_draws_it(files, platform, region):
    _, rows = _capture(platform, f"regional_window_{region}")
    sheet = sheetmosaic.read(
        files / suite.WINDOW_FILE, platform=platform, regional_settings=_settings(region)
    )
    laid = sheet.layout("excel")
    lefts = {c.index: c.x_pt for c in laid.columns}
    runs = {r.source: r for row in laid.rows for r in row.runs}
    errors = []
    for row in rows:
        area = CellRange.parse(row["cell"])
        run = runs[area.min_row, area.min_col]
        start = run.x - lefts[area.min_col]
        end = start + run.width - float(row["cell_width"])
        errors += [abs(start - float(row["ink_left"])), abs(end - float(row["ink_right"]))]
    assert len(errors) == 2 * len(suite.WINDOW)
    assert sorted(errors)[len(errors) // 2] <= 0.75  # side bearings, read at whole pixels
    assert max(errors) <= 1.5


@pytest.mark.excel
def test_a_timeline_and_slicers_name_what_excel_names(files):
    """The texts read by eye from the window pictures (``regional_objects``)."""
    _, rows = _capture("mac", "regional_objects")
    for row in rows:
        region = next(r for r, tag in suite.REGIONS.items() if tag == row["region"])
        sheet = sheetmosaic.read(
            files / suite.OBJECTS_FILE, "Sheet", ref="A1:P24", platform=row["platform"],
            regional_settings=_settings(region),
        )  # fmt: skip
        (timeline,) = sheet.layout("excel").timelines
        texts = {s.name: "|".join(i.text for i in s.items) for s in sheet.slicers}
        shown = {
            "timeline selection": timeline.text[1].text,
            "timeline level": timeline.text[2].text,
            "slicer dates": texts["dates"],
            "slicer amounts": texts["amounts"],
        }
        if row["object"] == "timeline level" and region != "en":
            # a known deviation: English here
            assert row["text"] == {"de": "MONATE", "es": "MESES", "mx": "MESES"}[region]
            assert shown[row["object"]] == "MONTHS"
        else:
            assert shown[row["object"]] == row["text"], row
