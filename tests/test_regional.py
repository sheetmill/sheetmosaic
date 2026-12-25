"""Outputs under another region's settings: German's, whose period separates thousands and dates.

What a file stores is in English whatever the region, and what it states wins: a stored currency
code keeps its currency and layout, a cached text is shown as it is. The rest is the viewer's.
"""

import dataclasses
import datetime as dt
import io
import re

import pytest
import xlformat

import sheetmosaic
from sheetmosaic import _chart_layout as rules
from sheetmosaic._platform import plain_text
from sheetmosaic._read_slicers import _text as slicer_text
from sheetmosaic._timeline_draw import _label
from sheetmosaic.backends import backend_names

openpyxl = pytest.importorskip("openpyxl")

from tests.workbooks import rewrite  # noqa: E402

DE = xlformat.RegionalSettings("de-DE")
RESOLVED = {name: DE.resolve(name) for name in ("windows", "mac")}
SERIAL = 46082  # 2026-03-01


def _sheet(tmp_path, cells, platform="windows", settings=DE, width=30):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.column_dimensions["A"].width = width
    for k, (value, code) in enumerate(cells, 1):
        ws.cell(k, 1, value).number_format = code
    path = tmp_path / "regional.xlsx"
    wb.save(path)
    return sheetmosaic.read(path, platform=platform, regional_settings=settings)


def _shown(sheet):
    out = sheetmosaic.render(sheet, "text", on_notice="ignore")
    return [line.strip() for line in out.splitlines()]


@pytest.mark.parametrize(("platform", "march"), [("windows", "Mrz"), ("mac", "Mär")])
def test_cells_follow_the_settings(tmp_path, platform, march):
    cells = [
        (-1234567.891, "#,##0.00"),
        (1234.5, "General"),
        (SERIAL, "mm-dd-yy"),  # id 14
        (SERIAL, "d-mmm-yy"),  # id 15
        (SERIAL, "dddd, d mmmm yyyy"),
        (SERIAL, "m/d/yyyy"),  # a code of the file's: its "/" is the region's separator
        (-1234.5, '"$"#,##0.00;("$"#,##0.00)'),  # a currency the file states
    ]
    short = "01.03.2026" if platform == "windows" else "01.03.26"
    assert _shown(_sheet(tmp_path, cells, platform)) == [
        "-1.234.567,89", "1234,5", short, f"01. {march} 26", "Sonntag, 1 März 2026", "3.1.2026",
        "($1.234,50)",
    ]  # fmt: skip


def test_a_currency_code_the_file_states_beside_its_id_wins_over_the_region(tmp_path):
    bare = '"$"#,##0.00_);("$"#,##0.00)'  # openpyxl writes this one as id 7 alone
    assert _shown(_sheet(tmp_path, [(-1234.5, bare)])) == ["-1.234,50 €"]
    stated = _sheet(tmp_path, [(-1234.5, '"$"#,##0.00;("$"#,##0.00)')])
    assert _shown(stated) == ["($1.234,50)"]
    path = tmp_path / "regional.xlsx"
    rewrite(path, "xl/styles.xml", lambda text: text.replace('numFmtId="164"', 'numFmtId="7"'))
    sheet = sheetmosaic.read(path, regional_settings=DE)
    assert _shown(sheet) == ["($1.234,50)"]


def test_the_settings_are_resolved_where_they_enter(tmp_path):
    bare = xlformat.RegionalSettings()
    sheet = _sheet(tmp_path, [(1.5, "0.0")], settings=bare)
    assert sheet.regional_settings is xlformat.RegionalSettings.EN_US_WINDOWS
    for same in (bare, bare.resolve("windows"), xlformat.RegionalSettings("en_US")):
        for source in (sheet, sheet.layout("characters")):
            assert "1.5" in sheetmosaic.render(source, "text", regional_settings=same)
            sheetmosaic.notices(source, "text", regional_settings=same)  # not refused
    with pytest.raises(ValueError, match="read with"):
        sheetmosaic.render(sheet, "text", regional_settings=DE)
    with sheetmosaic.open(tmp_path / "regional.xlsx", regional_settings=DE) as book:
        for same in (DE, DE.resolve("windows")):
            page = sheetmosaic.render_workbook(book, regional_settings=same, on_notice="ignore")
            assert "1,5" in page
        with pytest.raises(ValueError, match="opened with"):
            sheetmosaic.render_workbook(book, regional_settings=bare)


def test_no_sheet_holds_settings_with_a_field_missing(tmp_path):
    sheet = _sheet(tmp_path, [(1.5, "0.0")])
    changed = dataclasses.replace(sheet, regional_settings=xlformat.RegionalSettings())
    for found in (sheet, changed, sheet.layout("excel").sheet):
        settings = found.regional_settings
        assert None not in [getattr(settings, f.name) for f in dataclasses.fields(settings)]
    assert _shown(changed) == ["1.5"]


def test_a_long_german_date_is_a_run_of_number_signs_where_it_does_not_fit(tmp_path):
    cells = [(SERIAL, "mm-dd-yy")]
    assert _shown(_sheet(tmp_path, cells, width=9)) == ["########"]
    assert _shown(_sheet(tmp_path, cells, width=9, settings=None)) == ["3/1/2026"]


def test_a_cached_text_is_shown_as_it_is(tmp_path):
    assert _shown(_sheet(tmp_path, [("1,234.50 March", "General")])) == ["1,234.50 March"]


def test_every_output_shows_the_settings_text(tmp_path):
    pytest.importorskip("rich")
    sheet = _sheet(tmp_path, [(1234.5, "#,##0.00"), (SERIAL, "mm-dd-yy")])
    for name in backend_names():
        out = io.StringIO()
        sheetmosaic.render(sheet, name, out=out, on_notice="ignore")
        assert "1.234,50" in out.getvalue(), name
        assert re.search(r"01\\?\.03\\?\.2026", out.getvalue()), name


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_chart_labels_follow_the_settings(platform):
    settings = RESOLVED[platform]

    def label(value, code):
        return rules.format_label(value, code, platform, settings=settings)

    assert label(0.25, None) == "0,25"
    assert label(5e9, None) == "5E+09"
    assert label(1234.5, "#,##0.0") == "1.234,5"
    assert rules.value_labels(0, 1, 0.5, None, platform, 9, settings) == ["0", "0,5", "1"]
    assert rules.value_labels(0, 1, 0.5, None, platform) == ["0", "0.5", "1"]


def test_a_stored_value_without_a_format_takes_the_decimal_separator():
    settings = RESOLVED["windows"]
    given = (None, True, 3.0, 3, 2.5, -0.25, "2.5")
    assert [plain_text(v, settings) for v in given] == ["", "TRUE", "3", "3", "2,5", "-0,25", "2.5"]


@pytest.mark.parametrize(("platform", "date"), [("windows", "01.03.2026"), ("mac", "01.03.26")])
def test_a_slicers_items_follow_the_settings_and_its_labels_do_not(platform, date):
    given = getattr(xlformat.Platform, platform.upper()), RESOLVED[platform]
    assert [slicer_text(v, *given) for v in (dt.datetime(2026, 3, 1), 2.5, "Mar", None)] == [
        date, "2,5", "Mar", "(blank)",
    ]  # fmt: skip


def test_a_timelines_selection_names_the_regions_months():
    chosen = dt.date(2025, 12, 1), dt.date(2026, 3, 31)
    assert _label(chosen, RESOLVED["windows"]) == "Dez 2025 - Mrz 2026"
    assert _label(chosen, xlformat.RegionalSettings.EN_US_WINDOWS) == "Dec 2025 - Mar 2026"


def _chart_texts(path, settings, platform="windows"):
    sheet = sheetmosaic.read(path, platform=platform, regional_settings=settings)
    (chart,) = sheet.layout("excel").charts
    return [t.run.text if hasattr(t, "run") else t.text for t in chart.text]


def test_a_charts_axes_and_data_labels_follow_the_settings(tmp_path):
    from openpyxl.chart import LineChart, Reference
    from openpyxl.chart.label import DataLabelList

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["day", "share"])
    for k in range(4):
        ws.append([dt.date(2026, 3, 1 + k), 0.25 * (k + 1)])
        ws.cell(k + 2, 1).number_format = "mm-dd-yy"
    chart = LineChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=5), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=5))
    chart.x_axis.delete = chart.y_axis.delete = False
    chart.x_axis.number_format, chart.x_axis.numFmt.sourceLinked = "General", True
    chart.y_axis.number_format, chart.y_axis.numFmt.sourceLinked = "0.0", False
    chart.dataLabels = DataLabelList(showVal=True)
    ws.add_chart(chart, "D2")
    path = tmp_path / "chart.xlsx"
    wb.save(path)
    german, english = _chart_texts(path, DE), _chart_texts(path, None)
    assert {"01.03.2026", "0,5", "0,75"} <= set(german)
    assert {"3/1/2026", "0.5", "0.75"} <= set(english)
    assert "01.03.26" in _chart_texts(path, DE, "mac")
    assert not any(re.search(r"\d\.\d$|/", t) for t in german)


def _marked(tmp_path, value, rule, settings=DE):
    from openpyxl.styles import PatternFill
    from openpyxl.styles.differential import DifferentialStyle

    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = value
    rule.dxf = DifferentialStyle(fill=PatternFill(bgColor="FFFF0000"))
    ws.conditional_formatting.add("A1", rule)
    path = tmp_path / "cf.xlsx"
    wb.save(path)
    sheet = sheetmosaic.read(path, regional_settings=settings)
    return "ff0000" in sheetmosaic.render(sheet, "html", on_notice="ignore").lower()


def _contains(text):
    from openpyxl.formatting.rule import Rule

    formula = f'NOT(ISERROR(SEARCH("{text}",A1)))'
    return Rule(type="containsText", operator="containsText", text=text, formula=[formula])


def test_a_text_rule_reads_a_number_by_the_settings(tmp_path):
    assert _marked(tmp_path, 1.5, _contains("1.5"), settings=None)
    assert not _marked(tmp_path, 1.5, _contains("2.5"), settings=None)
    assert _marked(tmp_path, 1.5, _contains("1,5"))
    assert not _marked(tmp_path, 1.5, _contains("1.5"))


def test_a_formula_computed_on_opening_follows_the_settings(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1.5
    for row, formula in enumerate(('=A1&""', '=VALUE("2,5")', '=TEXT(A1,"0,00")'), 2):
        wb.active.cell(row, 1, formula)
    path = tmp_path / "computed.xlsx"
    wb.save(path)
    shown = {
        settings: sheetmosaic.render(
            sheetmosaic.read(path, regional_settings=settings), "tsv", on_notice="ignore"
        ).split()
        for settings in (DE, None)
    }
    assert shown[DE] == ["1,5", "1,5", "2,5", "1,50"]
    assert shown[None] == ["1.5", "1.5", "#VALUE!", "002"]


def _run(capsys, *arguments):
    from sheetmosaic.cli import main

    status = main([str(a) for a in arguments])
    return status, capsys.readouterr()


def test_the_command_takes_a_region(tmp_path, capsys, monkeypatch):
    _sheet(tmp_path, [(1234.5, "#,##0.00"), (SERIAL, "mm-dd-yy")])
    path = tmp_path / "regional.xlsx"
    monkeypatch.setenv("LC_ALL", "de_DE.UTF-8")  # the locale is not looked at
    monkeypatch.setenv("LANG", "de_DE.UTF-8")
    for options, date, number in (
        ((), "3/1/2026", "1,234.50"),
        (("--region", "de-DE"), "01.03.2026", "1.234,50"),
        (("--region", "de_DE", "--platform", "mac"), "01.03.26", "1.234,50"),
    ):
        status, shown = _run(capsys, "view", path, "-t", "tsv", "--notices", "none", *options)
        assert (status, shown.out.split()) == (0, [number, date])
    status, shown = _run(capsys, "view", path, "--all-sheets", "--region", "de-DE")
    assert status == 0
    assert "1.234,50" in shown.out


@pytest.mark.parametrize("command", ["view", "serve"])
def test_a_region_without_settings_is_an_error_that_names_those_there_are(command, capsys):
    with pytest.raises(SystemExit) as stopped:
        _run(capsys, command, "x", "--region", "xx-XX")
    assert stopped.value.code == 2
    assert "'xx-XX'; there are: de-DE, en-US" in capsys.readouterr().err


def _a_system(**stated):
    """This computer's settings, as ``from_system`` gives them: every field stated, in a region
    without a preset."""
    german = {f.name: getattr(RESOLVED["mac"], f.name) for f in dataclasses.fields(DE)}
    return xlformat.RegionalSettings(**german | {"region": "de-LU", "currency": "F"} | stated)


def test_the_command_takes_this_computers_settings(tmp_path, capsys, monkeypatch):
    _sheet(tmp_path, [(1234.5, "#,##0.00"), (SERIAL, "mm-dd-yy")])
    path = tmp_path / "regional.xlsx"
    settings = _a_system(short_date="yyyy/mm/dd", thousands_separator="'")
    monkeypatch.setattr(xlformat.RegionalSettings, "from_system", lambda: settings)
    for options in ((), ("--platform", "mac")):
        for to in ("tsv", "html", "text"):
            status, shown = _run(
                capsys, "view", path, "-t", to, "--region", "system", "--notices", "none", *options
            )
            assert status == 0
            assert "2026/03/01" in shown.out
            assert "1'234,50" in shown.out.replace("&#x27;", "'").replace("&#39;", "'")
    given = {}

    def make_server(*arguments, **options):
        given.update(options)
        raise OSError("not served")

    monkeypatch.setattr("sheetmosaic._serve.make_server", make_server)
    assert _run(capsys, "serve", tmp_path, "--region", "system")[0] == 1
    assert given["regional_settings"] is settings


@pytest.mark.parametrize("command", ["view", "serve"])
def test_there_are_no_settings_to_take_where_there_is_no_excel(command, capsys, monkeypatch):
    monkeypatch.setattr("sys.platform", "linux")
    status, shown = _run(capsys, command, "x", "--region", "system")
    assert (status, shown.out) == (2, "")
    assert shown.err == (
        "sheetmosaic: --region system reads the settings Excel takes on Windows or a Mac; on "
        "'linux' there is no Excel to match; name a region instead, such as --region de-DE\n"
    )


@pytest.mark.parametrize(
    ("error", "reason"),
    [
        (
            LookupError(
                "Excel for Mac shows ja-JP otherwise: name a region that has a preset, "
                "RegionalSettings('de-DE'), or state every field, RegionalSettings('ja-JP', ...)"
            ),
            "Excel for Mac shows ja-JP otherwise",
        ),
        (
            ValueError(
                "the system's short_date pattern 'dd.MM.yyyy gg' has 'gg', which has no Excel "
                "code: state it, from_system(short_date=...), or name a region that has a preset"
            ),
            "the system's short_date pattern 'dd.MM.yyyy gg' has 'gg', which has no Excel code",
        ),
        (ValueError("in other words,\na second line"), "in other words,a second line"),
    ],
)
def test_settings_that_cannot_be_taken_are_one_plain_line(error, reason, capsys, monkeypatch):
    def from_system():
        raise error

    monkeypatch.setattr(xlformat.RegionalSettings, "from_system", from_system)
    status, shown = _run(capsys, "view", "x", "--region", "system")
    assert (status, shown.out) == (2, "")
    assert shown.err == (
        f"sheetmosaic: --region system: {reason}; name a region instead, such as --region de-DE\n"
    )


def test_the_help_says_whose_settings_the_system_has(capsys):
    for command, whose in (
        ("view", "this computer's own settings"),
        ("serve", "the settings of the computer that serves, not the visitor's"),
    ):
        with pytest.raises(SystemExit):
            _run(capsys, command, "--help")
        said = " ".join(capsys.readouterr().out.split())
        assert f"system, {whose}, as its Excel takes them" in said
        assert "add --platform mac for what that Mac's Excel shows" in said


def test_a_server_shows_every_page_with_its_settings(tmp_path):
    import threading
    import urllib.request

    from sheetmosaic._serve import make_server

    _sheet(tmp_path, [(1234.5, "#,##0.00")])
    with pytest.raises(TypeError, match="RegionalSettings"):
        make_server(tmp_path, port=0, regional_settings="de-DE")
    for settings, number in ((None, "1,234.50"), (DE, "1.234,50")):
        server = make_server(tmp_path, port=0, regional_settings=settings)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        try:
            url = f"http://127.0.0.1:{server.server_address[1]}/view/regional.xlsx"
            request = urllib.request.Request(url, headers={"Accept-Language": "fr"})
            assert number in urllib.request.urlopen(request, timeout=10).read().decode()
        finally:
            server.shutdown()
            server.server_close()
