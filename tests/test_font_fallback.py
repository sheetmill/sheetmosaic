"""Faces xlformat measures in some styles only, and the fallback face for a name it lacks.

A style xlformat does not measure a face in is measured as Calibri and reported, never raised
(``font.no_metrics`` with the style). A name in no table is drawn and measured in the face
``xlformat.fallback_font`` names, and reported ``font.fallback``; where that
function cannot name one, the font is measured as Calibri as before.
"""

import openpyxl
import pytest
import xlformat
from openpyxl.styles import Font

import sheetmosaic
from sheetmosaic._platform import covers, resolve


def _book(tmp_path, normal=None, **font):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["A2"] = "some text", 1234.5
    for cell in ("A1", "A2"):
        ws[cell].font = Font(**font)
    path = tmp_path / "book.xlsx"
    wb.save(path)
    return path


def _notices(path, platform, code):
    found = sheetmosaic.notices(path, "html", platform=platform)
    return [n.context for n in found if n.code == code]


@pytest.mark.parametrize(
    ("face", "bold", "italic"),
    [("Courier", True, False), ("MS Sans Serif", True, False), ("MS Sans Serif", False, True)],
)
def test_a_style_a_face_is_not_measured_in_is_reported_not_raised(tmp_path, face, bold, italic):
    windows = resolve("windows")
    if covers("text_width", face, windows, bold, italic):
        pytest.skip(f"this xlformat measures {face} in that style on Windows")
    path = _book(tmp_path, name=face, sz=10, bold=bold, italic=italic)
    html = sheetmosaic.render(path, "html", platform="windows", on_notice="ignore")
    assert "1,234.5" in html or "1234.5" in html
    found = _notices(path, "windows", "font.no_metrics")
    assert {"font": face, "function": "text_width"}.items() <= found[0].items()
    if covers("text_width", face, windows):  # measured in its regular style: the style is named
        assert found[0]["style"] == ("bold" if bold else "italic")


def test_a_style_not_measured_is_measured_as_a_face_without_a_table(tmp_path):
    # drawn as a missing face is: at Calibri's widths, as an unknown italic symbol face is
    windows = resolve("windows")
    if covers("text_width", "Courier", windows, True, False):
        pytest.skip("this xlformat measures Courier bold on Windows")
    courier = sheetmosaic.read(
        _book(tmp_path, name="Courier", sz=10, bold=True), platform="windows"
    )
    other = tmp_path / "other"
    other.mkdir()
    unknown = _book(other, name="Segoe UI", sz=10, bold=True, italic=False, charset=2)
    missing = sheetmosaic.read(unknown, platform="windows")

    def placed(sheet):
        return [[(c.text, c.lines, c.spill) for c in r.cells] for r in sheet.layout("excel").rows]

    assert placed(courier) == placed(missing)


@pytest.mark.parametrize(
    ("family", "drawn"), [(1, "Times New Roman"), (3, "Courier New"), (2, "Arial"), (None, "Arial")]
)
def test_windows_draws_a_name_it_lacks_by_its_family(tmp_path, family, drawn):
    path = _book(tmp_path, name="Univers", sz=10, family=family)
    assert _notices(path, "windows", "font.fallback") == [
        {"font": "Univers", "style": "regular", "drawn": drawn}
    ]
    assert _notices(path, "windows", "font.no_metrics") == [
        n for n in _notices(path, "windows", "font.no_metrics") if n["font"] == drawn
    ]


@pytest.mark.parametrize(("bold", "drawn"), [(False, "Times New Roman"), (True, "Helvetica")])
def test_the_mac_draws_a_name_it_lacks_by_its_style(tmp_path, bold, drawn):
    path = _book(tmp_path, name="Univers", sz=10, bold=bold, family=2)
    style = "bold" if bold else "regular"
    assert _notices(path, "mac", "font.fallback") == [
        {"font": "Univers", "style": style, "drawn": drawn}
    ]


@pytest.mark.parametrize(
    ("platform", "font"),
    [
        ("mac", {"italic": True}),  # fallback_font names no measured face in italic
        ("windows", {"charset": 2}),  # symbol
        ("windows", {"charset": 128}),  # Shift-JIS
    ],
)
def test_where_no_fallback_is_measured_the_face_is_measured_as_calibri(tmp_path, platform, font):
    path = _book(tmp_path, name="Univers", sz=10, family=1, **font)
    assert _notices(path, platform, "font.fallback") == []
    found = _notices(path, platform, "font.no_metrics")
    assert [(n["font"], n["function"]) for n in found] == [("Univers", "text_width")]


def test_the_fallback_face_is_measured(tmp_path):
    # A Normal font in no xlformat table takes its fallback's digit: a Times New Roman book's
    # columns.
    def normal(path, name):
        wb = openpyxl.Workbook()
        wb._fonts[0] = Font(name=name, sz=10, family=1)  # the Normal style's font
        wb.active["A1"] = "x"
        wb.save(path)
        return sheetmosaic.read(path, platform="windows").layout("excel").columns

    tnr = normal(tmp_path / "tnr.xlsx", "Times New Roman")
    univers = normal(tmp_path / "univers.xlsx", "Univers")
    assert [c.width_pt for c in univers] == [c.width_pt for c in tnr]


def test_a_fallback_alone_issues_no_warning_and_passes_strict(tmp_path):
    import warnings

    from sheetmosaic import cli

    # The page also draws Univers text in its own widths (font.spacing, approximated), which
    # warns; the fallback alone is what is tested, with that notice set aside.
    path = _book(tmp_path, name="Univers", sz=10, family=1)
    found = sheetmosaic.notices(path, "html", platform="windows")
    assert [(n.code, n.outcome) for n in found] == [
        ("font.fallback", "substituted"),
        ("font.spacing", "approximated"),
    ]
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always", sheetmosaic.NotShownWarning)
        sheetmosaic.render(path, "html", platform="windows")
    assert [str(w.message).count("font.") for w in caught] == [1]  # font.spacing alone
    view = ["view", str(path), "-t", "html", "--strict"]
    assert cli.main([*view, "--suppress", "font.spacing"]) == 0
    assert cli.main(view) != 0


# --- lines (underline, strikethrough) xlformat has for a face's widths but not its style or size


def _lined(tmp_path, **font):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["A2"] = "Total", 1234.5
    for cell in ("A1", "A2"):
        ws[cell].font = Font(**font)
    path = tmp_path / "lined.xlsx"
    wb.save(path)
    return path


def test_a_style_without_lines_is_reported_and_drawn_with_calibris(tmp_path):
    # Arial bold italic at ppem 15 (11.25 pt): a style xlformat has no lines for on Windows; its
    # widths are measured, its lines are Calibri bold italic's.
    from sheetmosaic._platform import line_metrics, lines_measured

    windows = resolve("windows")
    if lines_measured("Arial", 11.25, True, True, windows):
        pytest.skip("this xlformat has Arial bold italic's lines")
    path = _lined(tmp_path, name="Arial", sz=11.25, b=True, i=True, u="single", strike=True)
    sheetmosaic.render(path, "html", platform="windows", on_notice="ignore")
    found = _notices(path, "windows", "font.no_metrics")
    assert found == [{"font": "Arial", "function": "rule_metrics", "style": "bold italic"}]
    calibri = xlformat.rule_metrics(xlformat.Font("Calibri", 11.25, True, True), platform="windows")
    assert line_metrics("Arial", 11.25, True, True, windows) == calibri


@pytest.mark.parametrize("underline", ["single", "singleAccounting", "doubleAccounting"])
def test_a_size_without_lines_is_reported_never_raised(tmp_path, underline):
    # Arial bold at 8 pt is ppem 10.67, below the lines measured in bold (ppem 12 up): the row
    # an accounting underline fits and the line drawn both fall back.
    from sheetmosaic._platform import lines_measured

    windows = resolve("windows")
    if lines_measured("Arial", 8.0, True, False, windows):
        pytest.skip("this xlformat has Arial bold's lines at 8 pt")
    path = _lined(tmp_path, name="Arial", sz=8, b=True, u=underline)
    sheetmosaic.render(path, "html", platform="windows", on_notice="ignore")
    found = _notices(path, "windows", "font.no_metrics")
    assert [(n["font"], n["function"]) for n in found] == [("Arial", "rule_metrics")]
