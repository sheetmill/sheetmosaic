"""Captures from Excel for Windows (``tests/captures/windows/``), against sheetmosaic's layout with
``platform="windows"``.

Each file is the Mac suite's schema, read from a capture job's result by ``capture/job.py``; its
header names the job and holds the result's header. A comparison is skipped until its file exists.
"""

import tempfile
from pathlib import Path

import pytest

import sheetmosaic
from tests.capture_report import REPORT

WINDOWS = Path(__file__).with_name("captures") / "windows"


def _rows(name):
    path = WINDOWS / name
    if not path.exists():
        pytest.skip(f"not captured yet: {path.name}")
    lines = path.read_text(encoding="utf-8").splitlines()
    head = [line for line in lines if line.startswith("# ")]
    assert "# platform: windows" in head
    return [line.split("\t") for line in lines if line and not line.startswith("# ")][1:]


@pytest.fixture(scope="module")
def cells(tmp_path_factory):
    pytest.importorskip("openpyxl")
    from capture.cell_text import build

    path = build(tmp_path_factory.mktemp("cell_text") / "cell_text.xlsx")
    return sheetmosaic.open(path, platform="windows")


@pytest.mark.excel
def test_merge_width_matches_excel_for_windows(cells):
    rows: dict[tuple[str, bool], list[str]] = {}
    for width, merge, _value, _fmt, shown in _rows("merge_width.tsv"):
        rows.setdefault((width, merge == "A:C, B hidden"), []).append(shown)
    compared, deviations = 0, {}
    for (width, hidden), texts in rows.items():
        rendered = cells.sheet(("h" if hidden else "w") + width).layout("excel")
        for row, shown in enumerate(texts, 1):
            compared += 1
            if rendered.cell(row, 1).text != shown:
                deviations[(width, hidden, row)] = (rendered.cell(row, 1).text, shown)
    REPORT["merge width (Windows)"] = (
        f"merge width, Excel for Windows: {compared} cells compared, {len(deviations)} deviations"
    )
    assert compared == 150
    assert deviations == {}


@pytest.mark.excel
def test_error_width_matches_excel_for_windows(cells):
    from capture.cell_text import ERROR_WIDTHS, ERRORS

    rendered = cells.sheet("errors").layout("excel")
    records = _rows("error_width.tsv")
    deviations = {}
    for error, width, shown in records:
        cell = rendered.cell(ERRORS.index(error) + 1, ERROR_WIDTHS.index(float(width)) + 2)
        if cell.text != shown:
            deviations[(error, width)] = (cell.text, shown)
    REPORT["error width (Windows)"] = (
        f"error width, Excel for Windows: {len(records)} cells compared, {len(deviations)} "
        "deviations"
    )
    assert len(records) == 56
    assert deviations == {}


# --- borders and fills: the Mac's lines and tiles in device pixels


def _table(name):
    path = WINDOWS / name
    if not path.exists():
        pytest.skip(f"not captured yet: {path.name}")
    lines = path.read_text(encoding="utf-8").splitlines()
    head = [line for line in lines if line.startswith("# ")]
    rows = [line.split("\t") for line in lines if line and not line.startswith("# ")]
    return head, [dict(zip(rows[0], r, strict=True)) for r in rows[1:]]


def _px(length, zoom):
    """A length in sheet points at ``zoom`` as Windows device pixels (96 dpi)."""
    px = float(length) * 96 / 72 * int(zoom) / 100
    assert abs(px - round(px)) < 1e-6, (length, zoom)
    return round(px)


@pytest.mark.excel
def test_the_gridline_gray_is_the_one_recorded_for_windows():
    from capture.screen.window import GRIDLINE

    for name in ("borders.tsv", "fills.tsv"):
        head, _ = _table(name)
        (line,) = [x for x in head if x.startswith("# gridline: ")]
        gray = line.split()[2]
        assert gray == "".join(f"{c:02X}" for c in GRIDLINE["windows"]) == "E0E0E0"


@pytest.mark.excel
def test_windows_dashes_have_sheetmosaics_lengths_in_device_pixels():
    # As the Mac's test (tests/test_borders.py): every dashed side, dash and gap lengths exact in
    # the platform's unit (a device pixel here, where the Mac's is a screen point), the starting
    # point free; each device row against its own row of the tile (slantDashDot's two differ:
    # the row before the gridline is the tile's first, the row on it its third).
    from tests.test_borders import _fits_cycle, _tile_runs

    _, body = _table("borders.tsv")
    checked, wrong = 0, []
    for row in body:
        style, pattern = row["style"], row["pattern"]
        if style == "none" or pattern in ("solid", "empty", ""):
            continue
        tokens = pattern.removeprefix("irregular: ").split()
        measured = [
            (kind == "on", _px(length, row["zoom"]))
            for kind, length in zip(tokens[::2], tokens[1::2], strict=True)
        ]
        tile_row = 0 if float(row["offset"]) < 0 else 2
        checked += 1
        if not _fits_cycle(measured, _tile_runs(style, "windows", tile_row)):
            wrong.append((row["zoom"], style, row["edge"], row["offset"], pattern))
    REPORT["borders (Windows)"] = (
        f"borders, Excel for Windows: {checked} dashed sides compared, {len(wrong)} deviations"
    )
    assert checked == 104  # one device row a unit, where the Mac has two; slantDashDot's 16
    assert wrong == []


@pytest.mark.excel
def test_windows_lines_sit_where_the_macs_do_in_device_pixels():
    # Each style's device rows against its gridline, in Windows pixels, are the Mac's in screen
    # points: the Mac's two device rows a screen point read as one row each.
    mac = (WINDOWS.parent / "borders.tsv").read_text(encoding="utf-8").splitlines()
    rows = [x.split("\t") for x in mac if x and not x.startswith("#")]
    mac_body = [dict(zip(rows[0], r, strict=True)) for r in rows[1:]]
    _, body = _table("borders.tsv")

    def offsets(records, unit):
        found: dict[tuple[str, str, str], set[int]] = {}
        for r in records:
            n = float(r["offset"]) * int(r["zoom"]) / 100 / unit
            found.setdefault((r["zoom"], r["style"], r["edge"]), set()).add(int(n // 1))
        return found

    assert offsets(body, 0.75) == offsets(mac_body, 1.0)


@pytest.mark.excel
def test_windows_fill_tiles_are_sheetmosaics_in_device_pixels():
    from sheetmosaic._fill_border_model import TILES

    def turns(tile):
        rows = tile.split("/")
        h, w = len(rows), len(rows[0])
        return {
            "/".join("".join(rows[(y + dy) % h][(x + dx) % w] for x in range(w)) for y in range(h))
            for dy in range(h)
            for dx in range(w)
        }

    _, body = _table("fills.tsv")
    compared, wrong = 0, []
    for row in body:
        if row["pattern"] not in TILES:
            continue
        compared += 1
        tile = TILES[row["pattern"]]
        # the measured tile repeats the pattern to a whole number of units on each axis
        h, w = len(row["tile_sheet"].split("/")), len(row["tile_sheet"].split("/")[0])
        ours = "/".join(
            "".join(tile[y % len(tile)][x % len(tile[0])] for x in range(w)) for y in range(h)
        )
        if row["tile_unit"] != "device_px" or row["tile_sheet"] not in turns(ours):
            wrong.append((row["zoom"], row["pattern"], row["cell"], row["tile_sheet"]))
    REPORT["fills (Windows)"] = (
        f"fills, Excel for Windows: {compared} pattern tiles compared, {len(wrong)} deviations"
    )
    assert compared == 74  # 17 patterns in two color sets and the 3 anchor cells, 2 zooms
    assert wrong == []


# --- text_steps: indents and shrink to fit in device pixels


@pytest.fixture(scope="module")
def steps_built(tmp_path_factory):
    pytest.importorskip("openpyxl")
    from capture import text_steps

    return text_steps.build(tmp_path_factory.mktemp("text_steps"))


def _steps_drawn(path, group):
    """sheetmosaic's runs for each case with platform="windows": the first run's left and the last
    run's right from the cell's edges, in points, and the run's scale."""
    from capture import text_steps
    from openpyxl.utils import column_index_from_string
    from openpyxl.utils.cell import coordinate_from_string

    rendered = sheetmosaic.read(path, platform="windows").layout("excel")
    columns = {c.index: c for c in rendered.columns}
    found = {}
    for case in text_steps.cases(group):
        letters, r = coordinate_from_string(case.cell)
        c = column_index_from_string(letters)
        row = next(x for x in rendered.rows if x.index == r)
        runs = [t for t in row.runs if t.source == (r, c)]
        left = columns[c].x_pt
        found[case.cell] = (
            min(t.x for t in runs) - left,
            max(t.x + t.width for t in runs) - left - columns[c].width_pt,
            runs[0].scale,
        )
    return found


@pytest.mark.excel
def test_windows_indents_move_text_as_sheetmosaic_moves_it(steps_built):
    # As the Mac's test: the ink's edge at each level less its edge at level 0, against
    # sheetmosaic's runs, within one device pixel (0.75 pt).
    from capture import text_steps

    _, body = _table("text_steps.tsv")
    captured = {(r["group"], r["cell"]): r for r in body}
    compared, wrong = 0, {}
    for group in text_steps.GROUPS:
        if not group.startswith("indent"):
            continue
        drawn = _steps_drawn(steps_built[group], group)
        found = text_steps.cases(group)
        for case in found:
            base = found[found.index(case) - int(case.name.split()[-1]) * 2]
            side, key = (0, "ink_left") if " left " in case.name else (1, "ink_right")
            moved = float(captured[(group, case.cell)][key]) - float(
                captured[(group, base.cell)][key]
            )
            expected = drawn[case.cell][side] - drawn[base.cell][side]
            compared += 1
            if abs(moved - expected) > 0.75:
                wrong[(group, case.name)] = (moved, expected)
    REPORT["indent (Windows)"] = (
        f"indent, Excel for Windows: {compared} cases compared, {len(wrong)} deviations"
    )
    assert compared == 108
    assert wrong == {}


@pytest.mark.excel
def test_windows_shrinks_each_length_to_the_pixel_level_sheetmosaic_gives_it(steps_built):
    # The "H" advance Excel draws each length at, in device pixels: its ink width plus the
    # unshrunk text's side bearings (from the group's references), over its length; in Calibri
    # 11's group, the ink width over each length's unshrunk copy's times the unshrunk advance
    # (xlformat's, 9 px). A text clipped at the cell's right edge (ink to its last pixel) has no
    # measurable advance: sheetmosaic must draw it at the smallest level, 2 px, as nothing fits.
    import xlformat
    from capture import text_steps

    _, body = _table("text_steps.tsv")
    captured = {(r["group"], r["cell"]): r for r in body}

    def ink(record):
        return float(record["cell_width"]) - float(record["ink_left"]) + float(record["ink_right"])

    compared, clipped, wrong = 0, 0, {}
    for group in ("shrink", "shrink_calibri16", "shrink_aptos_narrow11"):
        drawn = _steps_drawn(steps_built[group], group)
        if group == "shrink":
            font = xlformat.Font("Calibri", 11)
            unshrunk = round(xlformat.text_width("H", font=font, platform="windows") * 4 / 3)
        else:
            short, long = (ink(captured[(group, c)]) for c in text_steps.REFERENCES)
            unshrunk = round((long - short) / 10 * 4 / 3)
            bearings = (long - short) - short
        for case in text_steps.cases(group):
            if not case.name.startswith("shrunk"):
                continue
            record = captured[(group, case.cell)]
            ours = drawn[case.cell][2] * unshrunk
            compared += 1
            if float(record["ink_right"]) == 0:
                clipped += 1
                if round(ours, 6) != 2:
                    wrong[(group, case.name)] = ("clipped", ours)
                continue
            if group == "shrink":
                level = round(float(record["width_ratio"]) * unshrunk)
            else:
                n = int(case.name.split()[1])
                level = round((ink(record) + bearings) * 4 / 3 / n)
            if level != round(ours, 6):
                wrong[(group, case.name)] = (level, ours)
    REPORT["shrink (Windows)"] = (
        f"shrink, Excel for Windows: {compared} lengths compared ({clipped} clipped), "
        f"{len(wrong)} deviations"
    )
    assert compared == 27 + 48 + 48
    assert wrong == {}


# --- text_style: cell widths, fitted rows and line counts at zoom 100

KNOWN_ROWS: dict[str, tuple[int, ...]] = {
    # Known deviations, rows by group: a line higher in this capture alone, whose session opened
    # right-to-left text first (group align) and so counts the space at a break. In a session
    # without any the same build of Excel fits both texts a line lower, as sheetmosaic does
    # (captured, wrap_spaces, column w_again; §4.7).
    "shrink": (4,),
    "lone": (4,),
}
KNOWN_LINES: dict[str, tuple[str, ...]] = {
    # Known deviations: the same session draws the text of row 4 on as many lines as it fits.
    "shrink": ("E4",),
    # Vertical justify and distributed text keeps on one line what fits
    # the cell less Windows' insets of the Normal font (Excel fits "bbbb cccc", 59 px, on one
    # line of a 64 px cell between insets of 3 and 2 px).
}
SHOWN_LINES: dict[str, tuple[str, ...]] = {
    # Not compared: a 15 pt row shows one line of several, and the capture counts the lines shown.
    "lone": ("C6", "E6", "G6", "I6"),
}


@pytest.mark.excel
def test_windows_text_style_widths_rows_and_lines_are_sheetmosaics():
    pytest.importorskip("openpyxl")
    import tempfile

    import openpyxl
    from capture import text_style
    from openpyxl.utils import column_index_from_string
    from openpyxl.utils.cell import coordinate_from_string

    _, body = _table("text_style.tsv")
    widths = rows = lines = 0
    wrong_widths, wrong_rows, wrong_lines = [], set(), set()
    with tempfile.TemporaryDirectory() as tmp:
        for group in text_style.GROUPS:
            wb = openpyxl.Workbook()
            text_style.fill(wb.active, group)
            path = Path(tmp) / f"{group}.xlsx"
            wb.save(path)
            rendered = sheetmosaic.read(path, platform="windows").layout("excel")
            columns = {c.index: c for c in rendered.columns}
            by_row = {r.index: r for r in rendered.rows}
            for record in body:
                if record["group"] != group or record["zoom"] != "100":
                    continue
                letters, r = coordinate_from_string(record["cell"])
                c = column_index_from_string(letters)
                widths += 1
                if float(record["cell_width"]) != columns[c].width_pt:
                    wrong_widths.append((group, record["cell"]))
                rows += 1
                if float(record["row_height"]) != by_row[r].height_pt:
                    wrong_rows.add((group, r))
                if record["lines"] and record["cell"] not in SHOWN_LINES.get(group, ()):
                    lines += 1
                    ours = {round(t.y, 3) for t in by_row[r].runs if t.source == (r, c)}
                    if int(record["lines"]) != len(ours):
                        wrong_lines.add((group, record["cell"]))
    known_rows = {(g, r) for g, found in KNOWN_ROWS.items() for r in found}
    known_lines = {(g, c) for g, found in KNOWN_LINES.items() for c in found}
    REPORT["text_style (Windows)"] = (
        f"text_style, Excel for Windows: {widths} cell widths, {len(wrong_widths)} deviations; "
        f"{len(known_rows)} of the rows known deviations; {lines} line counts, "
        f"{len(known_lines)} known deviations"
    )
    assert (widths, rows, lines) == (141, 141, 78)
    assert wrong_widths == []
    assert wrong_rows == known_rows
    assert wrong_lines == known_lines


# --- shrink_fonts: the Windows shrink levels on fonts text_steps' other groups do not hold

KNOWN_FIT = {
    # Known deviations: Excel draws one level lower than sheetmosaic's fit test gives, (n + 0.375)
    # times the level no more than the cell less a pixel; which length takes which level is not
    # modeled exactly on either platform (§4.13).
    "Calibri 20 shrunk 4": (13, 14),
    "Arial 11 shrunk 7": (7, 8),
}


@pytest.mark.excel
def test_windows_shrink_levels_hold_on_fonts_of_their_own():
    # Excel's level per case in device pixels: the ink width over the length less the side
    # bearings in advances (the font's two unshrunk references give its advance and bearings;
    # bearings scale with the drawn size). Every level is a whole pixel within 0.25, never 6.
    from capture import text_steps

    _, body = _table("shrink_fonts.tsv")
    records = {r["name"]: r for r in body}

    def ink(record):
        width = float(record["cell_width"]) - float(record["ink_left"])
        return (width + float(record["ink_right"])) * 4 / 3

    with tempfile.TemporaryDirectory() as tmp:
        path = text_steps.build(Path(tmp))["shrink_fonts"]
        drawn = _steps_drawn(path, "shrink_fonts")
    levels, wrong = {}, {}
    for face, size in text_steps.FONTS:
        font = f"{face} {size}"
        short = ink(records[f"{font} reference 10"])
        long = ink(records[f"{font} reference 20"])
        advance = (long - short) / 10
        bearings = 10 * advance - short
        for case in text_steps.cases("shrink_fonts"):
            if not case.name.startswith(f"{font} shrunk "):
                continue
            n = int(case.name.split()[-1])
            found = ink(records[case.name]) / (n - bearings / advance)
            assert abs(found - round(found)) <= 0.25, (case.name, found)
            level = round(found)
            levels[case.name] = level
            ours = round(drawn[case.cell][2] * advance, 6)
            if level != ours:
                wrong[case.name] = (level, ours)
    REPORT["shrink fonts (Windows)"] = (
        f"shrink, fresh fonts, Excel for Windows: {len(levels)} lengths, {len(wrong)} known "
        "deviations (the fit test)"
    )
    assert len(levels) == 55
    assert 6 not in levels.values()
    assert wrong == KNOWN_FIT


# --- line_budget: two words a few pixels short of the cell


@pytest.mark.excel
def test_windows_line_budget_against_sheetmosaic():
    # Excel's lines from the capture's line bands, an "i"'s dots left out: on Windows they stand
    # 2 px above their stems, a band of 1 or 2 px of their own. Every cell's insets follow its
    # font: 3 and 2 px under cell fonts to 12 points, larger ones for Calibri 14, which breaks
    # texts the cell less 6 and 5 px wide.
    pytest.importorskip("openpyxl")
    import openpyxl
    from capture import text_style
    from openpyxl.utils import column_index_from_string
    from openpyxl.utils.cell import coordinate_from_string

    _, body = _table("line_budget.tsv")
    records = {r["name"]: r for r in body}
    wb = openpyxl.Workbook()
    found = text_style.fill(wb.active, "line_budget")
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "line_budget.xlsx"
        wb.save(path)
        rendered = sheetmosaic.read(path, platform="windows").layout("excel")
    by_row = {r.index: r for r in rendered.rows}
    wrong = set()
    for case in found:
        bands = records[case.name]["line_tops"].split()
        excel = sum(1 for band in bands if float(band.split("+")[1]) > 2.25)
        letters, r = coordinate_from_string(case.cell)
        c = column_index_from_string(letters)
        ours = len({round(t.y, 3) for t in by_row[r].runs if t.source == (r, c)})
        if excel != ours:
            wrong.add(case.name)
    REPORT["line budget (Windows)"] = (
        f"line budget, Excel for Windows: {len(found)} cells, {len(wrong)} deviations"
    )
    assert len(found) == 136
    assert wrong == set()


# --- font_cut: Excel for Windows' font table cut


@pytest.mark.excel
def test_windows_cuts_the_font_table_where_captured():
    # Excel for Windows draws a probe past its font table's cut in an 11-point face, black for a
    # list font and in its own color for a rich-text run, its row the larger of 15 pt and the
    # Normal font's. The cut is at entry 1,000 under a Calibri 11 Normal font, the theme's body
    # font (groups list and rich), and at 999 under a Times New Roman Normal font (the theme
    # groups); the face is Aptos Narrow 11 (font_faces).
    _, body = _table("font_cut.tsv")
    first_cut = {"list": 1000, "rich": 1000, "theme_10": 999, "theme_16": 999}
    assert len(body) == 50
    for r in body:
        cut = int(r["entry"]) >= first_cut[r["group"]]
        normal_row = 20.25 if r["group"] == "theme_16" else 15.0
        assert float(r["row_height"]) == (normal_row if cut else 30.0), r
        if cut:
            glyphs = "2.25 9 13.5" if r["group"] == "rich" else "2.25 9.75 13.5"
            assert r["glyphs"] == glyphs, r
            if r["group"] == "rich":
                assert int(r["dark"]) == 0, r  # its own red
            else:
                assert int(r["dark"]) > int(r["red"]), r  # black, ClearType fringes aside


@pytest.mark.excel
def test_windows_draws_a_cut_cell_in_aptos_narrow_11():
    # font_faces: a cut probe's glyphs and ink equal the Aptos Narrow 11 reference's exactly (its
    # standard font), and no other reference's; the cut is at entry 1,000 under a Calibri 11
    # Normal font and at 999 under Times New Roman 10, both under openpyxl's theme (font_aptos
    # tells which: the Normal font other than the theme's body font).
    _, body = _table("font_faces.tsv")
    assert len(body) == 22
    for group, first_cut in (("faces_calibri", 1000), ("faces_times", 999)):
        rows = [r for r in body if r["group"] == group]
        refs = {r["font_name"]: r for r in rows if int(r["entry"]) <= 5}
        for r in rows:
            if int(r["entry"]) <= 5:
                continue
            if int(r["entry"]) >= first_cut:
                matches = {
                    name
                    for name, ref in refs.items()
                    if (ref["glyphs"], ref["red"], ref["dark"])
                    == (r["glyphs"], r["red"], r["dark"])
                }
                assert matches == {"Aptos Narrow"}, r
            else:
                assert float(r["row_height"]) == 30.0, r


@pytest.mark.excel
def test_windows_cuts_at_1000_under_its_theme_body_font():
    # font_aptos: under a theme of Aptos Narrow body text and an Aptos Narrow 11 Normal font, the
    # cut is at entry 1,000 (not 999), the cut probes in Aptos Narrow 11: the extra entry comes
    # with a Normal font other than the theme's body font, not with one other than Calibri.
    _, body = _table("font_aptos.tsv")
    assert len(body) == 11
    refs = {r["font_name"]: r for r in body if int(r["entry"]) <= 5}
    for r in body:
        entry = int(r["entry"])
        if entry <= 5:
            continue
        if entry >= 1000:
            aptos = refs["Aptos Narrow"]
            assert (r["glyphs"], r["red"], r["dark"]) == (
                aptos["glyphs"],
                aptos["red"],
                aptos["dark"],
            )
            assert float(r["row_height"]) == 15.0, r
        else:
            assert float(r["row_height"]) == 30.0, r


KNOWN_CUT_ROWS = {
    # Known deviations, one reason: a face without Windows tables in xlformat, which sheetmosaic
    # measures as Calibri at its size (reported font.no_metrics): a Segoe UI 11 cell makes a
    # 22 px row, Calibri 11's 20.
    ("faces_times", "C6"): (16.5, 15.0),
    ("faces_times", "E6"): (16.5, 15.0),
}


@pytest.mark.excel
def test_windows_font_cut_rows_are_sheetmosaics():
    # Every captured row of the three font_cut jobs against sheetmosaic's layout with
    # platform="windows": Arial 24 probes 30 pt, cut probes Aptos Narrow 11, their rows the
    # larger of 15 pt and the Normal row.
    pytest.importorskip("openpyxl")
    from capture import font_cut

    with tempfile.TemporaryDirectory() as tmp:
        paths = font_cut.build(Path(tmp))
        layouts = {
            group: sheetmosaic.read(path, platform="windows").layout("excel")
            for group, path in paths.items()
        }
    compared, wrong = 0, {}
    for name in ("font_cut.tsv", "font_faces.tsv", "font_aptos.tsv"):
        _, body = _table(name)
        for r in body:
            heights = {row.index: row.height_pt for row in layouts[r["group"]].rows}
            ours = heights[int(r["cell"][1:])]
            compared += 1
            if ours != float(r["row_height"]):
                wrong[(r["group"], r["cell"])] = (float(r["row_height"]), ours)
    REPORT["font cut (Windows)"] = (
        f"font cut, Excel for Windows: {compared} rows, {len(wrong)} known deviations (faces "
        "without Windows tables)"
    )
    assert compared == 50 + 22 + 11
    assert wrong == KNOWN_CUT_ROWS


# --- merge_rows: a merge across rows on Excel for Windows


@pytest.mark.excel
def test_windows_merge_rows_are_sheetmosaics():
    # Every captured row against sheetmosaic's layout with platform="windows": a merge across rows
    # fits no row, by its font or its wrapped lines, as on the Mac; the controls are the row of
    # three wrapped lines in one cell (60 px) and in a merge over A:C (15 pt).
    pytest.importorskip("openpyxl")
    from capture import merge_rows

    _, body = _table("merge_rows.tsv")
    with tempfile.TemporaryDirectory() as tmp:
        path = merge_rows.build(Path(tmp))
        rendered = sheetmosaic.read(path, platform="windows").layout("excel")
    heights = {row.index: row.height_pt for row in rendered.rows}
    wrong = {}
    for case, record in zip(merge_rows.CASES, body, strict=True):
        assert (record["label"], int(record["offset"])) == (case.block.label, case.offset)
        if heights[case.row] != float(record["height"]):
            wrong[(case.block.label, case.offset)] = (float(record["height"]), heights[case.row])
    REPORT["merge rows (Windows)"] = (
        f"merge rows, Excel for Windows: {len(body)} rows, {len(wrong)} deviations"
    )
    assert len(body) == 22
    assert wrong == {}


# --- fitted_rows: row_height_fitted's styled and scripts groups, and wrap_rows, on Windows


@pytest.mark.excel
def test_windows_wrapped_rows_are_sheetmosaics():
    # Wrapped, justified and distributed text of one to six lines, with the wrap flag or without
    # it: the alignment adds no line on Windows either (k lines of Calibri 11 take 20k px).
    pytest.importorskip("openpyxl")
    from capture import wrap_rows

    _, body = _table("wrap_rows.tsv")
    with tempfile.TemporaryDirectory() as tmp:
        path = wrap_rows.build(Path(tmp))
        rendered = sheetmosaic.read(path, platform="windows").layout("excel")
    heights = {row.index: row.height_pt for row in rendered.rows}
    wrong = {
        r["name"]: (float(r["height"]), heights[int(r["row"])])
        for r in body
        if heights[int(r["row"])] != float(r["height"])
    }
    REPORT["wrap rows (Windows)"] = (
        f"wrap rows, Excel for Windows: {len(body)} rows, {len(wrong)} deviations"
    )
    assert len(body) == 96
    assert wrong == {}


@pytest.mark.excel
def test_windows_fitted_rows_are_sheetmosaics():
    pytest.importorskip("openpyxl")
    from capture import row_height_fitted

    _, body = _table("row_height_fitted.tsv")
    found = {}
    with tempfile.TemporaryDirectory() as tmp:
        for group in ("styled", "scripts"):
            path = row_height_fitted.build_one(group, Path(tmp))
            rendered = sheetmosaic.read(path, platform="windows").layout("excel")
            found[group] = {row.index: row.height_pt for row in rendered.rows}
    wrong = {}
    for record in body:
        ours = found[record["group"]][int(record["row"])]
        if ours != float(record["height"]):
            wrong[(record["group"], record["name"])] = (float(record["height"]), ours)
    REPORT["fitted rows (Windows)"] = (
        f"fitted rows, Excel for Windows: {len(body)} rows, {len(wrong)} deviations"
    )
    assert len(body) == 483
    assert wrong == {}


# --- row_labels: row_bottoms' group labels on Windows

SMALL_PPEM = "xlformat's Windows widths below 11 ppem (8 pt) are unverified"
LABEL_HEIGHTS_PINNED = {
    "90 degrees at 5 pt, fitted": SMALL_PPEM,
    "90 degrees at 6 pt, fitted": SMALL_PPEM,
    "90 degrees at 7 pt, fitted": SMALL_PPEM,
    "45 degrees unmerged, fitted": "angled text fits Windows rows by the Mac's rule in points",
}
"""Fitted rows of ``windows/row_labels`` sheetmosaic fits otherwise, with the reason (§4.17)."""
STORED_ROW = (31.5, 31.5)
"""A row stored at 32 pt: Excel for Windows lays it out at 42 px, 31.5 pt (``stored_rows``)."""


@pytest.mark.excel
def test_windows_row_labels_are_sheetmosaics():
    # The row's bottom, measured up from the row's bottom edge: a merge across columns counts,
    # an empty cell styled turned does not; a turned text in any merge leaves a fitted row at
    # the Normal font's 15 pt.
    pytest.importorskip("openpyxl")
    from capture import row_bottoms
    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

    _, body = _table("row_labels.tsv")
    with tempfile.TemporaryDirectory() as tmp:
        paths = row_bottoms.build(Path(tmp))
        rendered = sheetmosaic.read(paths["labels"], platform="windows").layout("excel")
    wrong = {}
    for case in row_bottoms.cases("labels"):
        (record,) = [r for r in body if r["name"] == case.name]
        letters, index = coordinate_from_string(case.cell)
        row = next(r for r in rendered.rows if r.index == index)
        excel = float(record["row_height"])
        if case.name in row_bottoms.FITTED_ONLY:
            if case.name not in LABEL_HEIGHTS_PINNED and excel != row.height_pt:
                wrong[case.name] = (excel, row.height_pt)
            continue
        assert (row.height_pt, excel) == STORED_ROW, case.name
        source = (index, column_index_from_string(letters))
        ours = row.height_pt - max(t.y - row.y_pt for t in row.runs if t.source == source)
        theirs = excel - row_bottoms.baselines(record["line_tops"])[-1]
        if abs(ours - theirs) > 0.375:  # half a device pixel
            wrong[case.name] = (theirs, ours)
    REPORT["row labels (Windows)"] = (
        f"row labels, Excel for Windows: {len(body)} rows, {len(LABEL_HEIGHTS_PINNED)} known "
        "deviations (small sizes, 45 degrees)"
    )
    assert len(body) == 15
    assert wrong == {}


# --- stored_rows: row heights a file stores, on Windows


@pytest.mark.excel
def test_windows_stored_row_heights_are_whole_pixels():
    # Every stored height (a row's ht with customHeight, the sheet's defaultRowHeight with
    # customHeight) is laid out at floor(4s/3 + c) px, and each row's top is the sum of the
    # whole-pixel rows above it. A row's ht without customHeight is ignored: the row is fitted
    # (15 pt beside its Calibri 11 cell), and each row below it moves with it.
    pytest.importorskip("openpyxl")
    from capture import stored_rows

    _, body = _table("stored_rows.tsv")
    captured = {r["name"]: r for r in body}
    wrong = {}
    with tempfile.TemporaryDirectory() as tmp:
        for form, stored in stored_rows.workbooks():
            path = stored_rows.build_one(form, stored, Path(tmp))
            last = len(stored_rows.cases(form, stored))
            rendered = sheetmosaic.read(path, platform="windows", ref=f"A1:A{last}").layout("excel")
            for case in stored_rows.cases(form, stored):
                row = next(r for r in rendered.rows if r.index == case.row)
                excel = captured[case.name]
                ours = (row.height_pt, row.y_pt)
                if ours != (float(excel["height"]), float(excel["top"])):
                    wrong[case.name] = (excel["height"], excel["top"], ours)
    REPORT["stored rows (Windows)"] = f"stored rows, Excel for Windows: {len(body)} rows"
    assert len(body) == 100
    assert wrong == {}
