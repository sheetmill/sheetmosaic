"""``capture/job.py``: the jobs it writes, and the suite files a result gives, without Excel.

The reader runs on a result made from the Mac's committed captures, so that its files must hold
the Mac's rows exactly: the grid a job returns and the text the Mac's AppleScript returns are
written by the same code.
"""

import hashlib
import json

import pytest

pytest.importorskip("openpyxl")

from capture import cell_text, job

CAPTURES = job.ROOT / "tests" / "captures"


def _sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_writing_a_job_again_gives_the_same_bytes(tmp_path):
    first = job.write("cells", "sheetmosaic-test-cells", tmp_path / "a")
    second = job.write("cells", "sheetmosaic-test-cells", tmp_path / "b")
    for name in ("job.json", "files/cell_text.xlsx"):
        assert _sha(first / name) == _sha(second / name), name
    doc = json.loads((first / "job.json").read_text(encoding="utf-8"))
    assert doc["package"] == "sheetmosaic"
    assert doc["purpose"].startswith("sheetmosaic capture group cells")
    (workbook,) = doc["workbooks"]
    assert workbook["steps"][0] == {"op": "open"}
    assert [s["range"] for s in workbook["steps"][1:]] == cell_text.specs()


def _mac_grids():
    """The text the Mac read, as the grids a job's read steps return, from the committed files."""
    rows = {}
    for suite in ("merge_width", "error_width"):
        lines = (CAPTURES / f"{suite}.tsv").read_text(encoding="utf-8").splitlines()
        rows[suite] = [line.split("\t") for line in lines if not line.startswith("# ")][1:]
    # The Mac's file goes width by width: each width's merges, then its hidden-column rows.
    by_sheet: dict[str, list[list[str]]] = {}
    for r in rows["merge_width"]:
        sheet = ("h" if r[1] == "A:C, B hidden" else "w") + r[0]
        by_sheet.setdefault(sheet, []).append([r[4]])
    grids = {}
    for k, spec in enumerate(cell_text.specs()):
        if spec.startswith("errors!"):
            width = len(cell_text.ERROR_WIDTHS)
            texts = [r[2] for r in rows["error_width"]]
            grids[f"text_{k}"] = [texts[i : i + width] for i in range(0, len(texts), width)]
        else:
            grids[f"text_{k}"] = by_sheet[spec.split("!")[0]]
    return grids


def _result(folder, job_folder, grids, *, manifest_sha=None):
    steps = [{"op": "open", "status": "ok"}]
    steps += [
        {"op": "read", "id": key, "status": "ok", "result": {"text": grid}}
        for key, grid in grids.items()
    ]
    header = {
        "manifest_sha256": manifest_sha or _sha(job_folder / "job.json"),
        "inputs": {"cell_text.xlsx": {"sha256": _sha(job_folder / "files" / "cell_text.xlsx")}},
        "environment": {"excel": {"build": "16.0.0.0"}},
    }
    outcome = {
        "status": "ok",
        "started": "2026-11-23T00:00:00Z",
        "header": header,
        "workbooks": [{"file": "cell_text.xlsx", "status": "ok", "steps": steps}],
    }
    folder.mkdir(parents=True)
    (folder / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    return folder


def test_a_result_reads_into_the_macs_schema_and_rows(tmp_path):
    job_folder = job.write("cells", "sheetmosaic-test-cells", tmp_path / "jobs")
    result = _result(tmp_path / "result", job_folder, _mac_grids())
    out = tmp_path / "windows"
    written = job.read("cells", job_folder, result, out)
    assert [p.name for p in written] == ["merge_width.tsv", "error_width.tsv"]
    for path in written:
        ours = [x for x in path.read_text(encoding="utf-8").splitlines() if not x.startswith("# ")]
        theirs = (CAPTURES / path.name).read_text(encoding="utf-8").splitlines()
        assert ours == [x for x in theirs if not x.startswith("# ")], path.name
        assert "# platform: windows" in path.read_text(encoding="utf-8")
        assert "# excel_build: 16.0.0.0" in path.read_text(encoding="utf-8")
    assert (out / "cells.job.json").read_bytes() == (job_folder / "job.json").read_bytes()


def test_a_result_of_another_job_is_refused(tmp_path):
    job_folder = job.write("cells", "sheetmosaic-test-cells", tmp_path / "jobs")
    result = _result(tmp_path / "result", job_folder, _mac_grids(), manifest_sha="0" * 64)
    with pytest.raises(ValueError, match="manifest_sha256"):
        job.read("cells", job_folder, result, tmp_path / "windows")


# --- the screen group borders_fills ---------------------------------------------------------------

COLUMN_PT, ROW_PT = 30.0, 24.0
"""The hand-built result's grid: every column and row alike, tall enough to scan an edge clear
of its corners at zoom 100."""


def test_writing_a_screen_job_again_gives_the_same_bytes(tmp_path):
    first = job.write("borders_fills", "sheetmosaic-test-bf", tmp_path / "a")
    second = job.write("borders_fills", "sheetmosaic-test-bf", tmp_path / "b")
    for name in ("job.json", "files/borders.xlsx", "files/fills.xlsx"):
        assert _sha(first / name) == _sha(second / name), name
    doc = json.loads((first / "job.json").read_text(encoding="utf-8"))
    assert [wb["file"] for wb in doc["workbooks"]] == ["borders.xlsx", "fills.xlsx"]
    for wb in doc["workbooks"]:
        ops = [s["op"] for s in wb["steps"]]
        assert ops == ["open", "view", "read", "read_format"] + ["view", "capture_window"] * 2 + [
            "close"
        ]
        assert [s["zoom"] for s in wb["steps"] if s["op"] == "view"] == [100, 100, 200]


def _geometry_grid(rows, columns, text=""):
    return {
        "rows": rows,
        "columns": columns,
        "left": [[c * COLUMN_PT for c in range(columns)] for _ in range(rows)],
        "top": [[r * ROW_PT for _ in range(columns)] for r in range(rows)],
        "width": [[COLUMN_PT] * columns for _ in range(rows)],
        "height": [[ROW_PT] * columns for _ in range(rows)],
        "text": [[text] * columns for _ in range(rows)],
    }


def _picture(path, window, zoom, gray, rows_n=24):
    """A Windows window at 96 dpi: white, gridlines on every cell's bottom and right edge, the
    two markers filled magenta; nothing else drawn."""
    from capture.screen import png
    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

    scale = 96 / 72 * zoom / 100
    width, height = round(15 * COLUMN_PT * scale), round(rows_n * ROW_PT * scale)
    template = bytearray(b"\xff" * (3 * width))
    for c in range(1, 16):
        x = round(c * COLUMN_PT * scale)
        if x < width:
            template[3 * x : 3 * x + 3] = bytes(gray)
    rows = [bytearray(template) for _ in range(height)]
    for r in range(1, rows_n + 1):
        y = round(r * ROW_PT * scale)
        if y < height:
            rows[y] = bytearray(bytes(gray) * width)
    for marker in window.markers:
        letter, row = coordinate_from_string(marker)
        c = column_index_from_string(letter) - 1
        x0, x1 = round(c * COLUMN_PT * scale), round((c + 1) * COLUMN_PT * scale)
        y0, y1 = round((row - 1) * ROW_PT * scale), round(row * ROW_PT * scale)
        for y in range(y0, y1):
            rows[y][3 * x0 : 3 * x1] = b"\xff\x00\xff" * (x1 - x0)
    image = png.Image(width, height, 3, rows, "sRGB")
    png.write_crop(image, (0, 0, width, height), path)


def _screen_result(folder, job_folder, gray=(224, 224, 224), group="borders_fills", rows_n=24):
    (folder / "artifacts").mkdir(parents=True)
    books = []
    for window in job.WINDOWS_OF[group]:
        white = {"interior.color": 16777215.0, "interior.pattern": -4142}
        steps = [
            {"op": "open", "status": "ok"},
            {"op": "read", "id": "geometry", "status": "ok",
             "result": _geometry_grid(rows_n, 15)},
            {"op": "read_format", "id": "display", "status": "ok",
             "result": {"cells": [[white] * 15 for _ in range(rows_n)]}},
        ]  # fmt: skip
        for zoom in window.zooms:
            name = f"{window.stem}_z{zoom}.png"
            _picture(folder / "artifacts" / name, window, zoom, gray, rows_n)
            steps.append({"op": "view", "id": f"view_z{zoom}", "status": "ok",
                          "result": {"zoom": float(zoom)}})  # fmt: skip
            steps.append({"op": "capture_window", "id": f"shot_z{zoom}", "status": "ok",
                          "result": {"artifact": name, "dpi": 96}})  # fmt: skip
        books.append({"file": f"{window.stem}.xlsx", "status": "ok", "steps": steps})
    inputs = {wb["file"]: {"sha256": _sha(job_folder / "files" / wb["file"])} for wb in books}
    header = {
        "manifest_sha256": _sha(job_folder / "job.json"),
        "inputs": inputs,
        "environment": {"excel": {"build": "16.0.0.0"}},
    }
    outcome = {"status": "ok", "started": "2026-11-23T00:00:00Z", "header": header,
               "workbooks": books}  # fmt: skip
    (folder / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    return folder


def test_a_screen_result_reads_into_the_macs_schema_with_its_measured_gray(tmp_path):
    from capture import borders, fills

    job_folder = job.write("borders_fills", "sheetmosaic-test-bf", tmp_path / "jobs")
    result = _screen_result(tmp_path / "result", job_folder, gray=(201, 202, 203))
    out = tmp_path / "windows"
    written = job.read("borders_fills", job_folder, result, out)
    assert [p.name for p in written] == ["borders.tsv", "fills.tsv"]
    for path, columns in zip(written, (borders.COLUMNS, fills.COLUMNS), strict=True):
        lines = path.read_text(encoding="utf-8").splitlines()
        head = [x for x in lines if x.startswith("# ")]
        assert "# platform: windows" in head
        assert "# excel_build: 16.0.0.0" in head
        # the gray is the picture's, whatever the platform's recorded one
        assert any(x.startswith("# gridline: C9CACB ") for x in head)
        body = [x.split("\t") for x in lines if not x.startswith("# ")]
        assert tuple(body[0]) == columns
    rows = (out / "borders.tsv").read_text(encoding="utf-8").splitlines()
    controls = [x.split("\t") for x in rows if "\tnone\t" in x]
    # the control's four edges at each zoom: one gridline row each, the gray's own
    assert len(controls) == 8
    assert {x[borders.COLUMNS.index("ink")] for x in controls} == {"C9CACB"}
    assert (out / "borders_fills.job.json").read_bytes() == (job_folder / "job.json").read_bytes()


def test_a_screen_result_without_a_gridline_is_refused(tmp_path):
    job_folder = job.write("borders_fills", "sheetmosaic-test-bf", tmp_path / "jobs")
    result = _screen_result(tmp_path / "result", job_folder, gray=(255, 255, 255))
    with pytest.raises(ValueError, match="no gridline gray"):
        job.read("borders_fills", job_folder, result, tmp_path / "windows")


def test_display_reads_keep_the_macs_form():
    steps = {
        "geometry": _geometry_grid(1, 1, "x"),
        "display": {"cells": [[{"interior.color": 0xFF0000 + 0x80, "interior.pattern": -4125.0}]]},
    }
    rows = {(cell, key): value for cell, key, value in job._cell_rows(steps)}
    assert rows[("A1", "display.fill")] == "128,0,255"  # red in the low byte
    assert rows[("A1", "display.pattern")] == "-4125"
    assert rows[("A1", "geometry.width")] == repr(COLUMN_PT)
    assert rows[("A1", "geometry.text")] == "x"


def test_a_text_steps_job_has_a_window_a_group_and_reads_into_one_file(tmp_path):
    from capture import text_steps

    first = job.write("text_steps", "sheetmosaic-test-ts", tmp_path / "a")
    second = job.write("text_steps", "sheetmosaic-test-ts", tmp_path / "b")
    doc = json.loads((first / "job.json").read_text(encoding="utf-8"))
    names = [wb["file"] for wb in doc["workbooks"]]
    # shrink_fonts, added later, is a job of its own, so that this one is written as it ran
    groups = [g for g in text_steps.GROUPS if g != "shrink_fonts"]
    assert names == [f"text_steps_{group}.xlsx" for group in groups]
    for name in ["job.json", *(f"files/{n}" for n in names)]:
        assert _sha(first / name) == _sha(second / name), name
    # a hand-built result: pictures with markers and gridlines only, so no case has ink
    result = _screen_result(tmp_path / "result", first, group="text_steps", rows_n=32)
    (path,) = job.read("text_steps", first, result, tmp_path / "windows")
    lines = path.read_text(encoding="utf-8").splitlines()
    assert path.name == "text_steps.tsv"
    assert "# gridline: E0E0E0 (measured: D1's bottom edge)" in lines
    assert "# zooms: 100" in lines
    columns = next(x for x in lines if not x.startswith("# "))
    assert columns.split("\t") == list(text_steps.COLUMNS)


def test_a_text_style_job_reads_the_displayed_font_and_alignment(tmp_path):
    from capture import text_style

    folder = job.write("text_style", "sheetmosaic-test-tst", tmp_path / "a")
    doc = json.loads((folder / "job.json").read_text(encoding="utf-8"))
    groups = [g for g in text_style.GROUPS if g != "line_budget"]  # a job of its own
    assert [wb["file"] for wb in doc["workbooks"]] == [
        f"text_style_{group}.xlsx" for group in groups
    ]
    for wb, group in zip(doc["workbooks"], groups, strict=True):
        (read,) = [s for s in wb["steps"] if s["op"] == "read_format"]
        assert read["props"] == [
            "font.name", "font.size", "font.underline", "align.horizontal", "align.vertical"
        ]  # fmt: skip
        zooms = [s["zoom"] for s in wb["steps"] if s.get("id", "").startswith("view_z")]
        assert zooms == list(text_style.ZOOMS[group])


def test_displayed_fonts_and_alignments_keep_the_macs_keys():
    cell = {"font.name": "Calibri", "font.size": 11.0, "font.underline": -4142.0,
            "align.horizontal": 1.0, "align.vertical": -4107.0}  # fmt: skip
    steps = {"geometry": _geometry_grid(1, 1, "aaa\nbbb\r\nc\td"), "display": {"cells": [[cell]]}}
    rows = {(c, key): value for c, key, value in job._cell_rows(steps)}
    assert rows[("A1", "geometry.text")] == "aaa bbb  c d"  # as the Mac's reads are written
    assert rows[("A1", "display.font_name")] == "Calibri"
    assert rows[("A1", "display.font_size")] == "11"
    assert rows[("A1", "display.underline")] == "-4142"
    assert rows[("A1", "display.h_align")] == "1"
    assert rows[("A1", "display.v_align")] == "-4107"


def test_the_shrink_fonts_job_reads_into_a_file_of_its_own(tmp_path):
    from capture import text_steps

    first = job.write("shrink_fonts", "sheetmosaic-test-sf", tmp_path / "a")
    doc = json.loads((first / "job.json").read_text(encoding="utf-8"))
    assert [wb["file"] for wb in doc["workbooks"]] == ["text_steps_shrink_fonts.xlsx"]
    result = _screen_result(tmp_path / "result", first, group="shrink_fonts", rows_n=16)
    (path,) = job.read("shrink_fonts", first, result, tmp_path / "windows")
    assert path.name == "shrink_fonts.tsv"
    lines = path.read_text(encoding="utf-8").splitlines()
    columns = next(x for x in lines if not x.startswith("# "))
    assert columns.split("\t") == list(text_steps.COLUMNS)


def test_the_line_budget_job_reads_into_a_file_of_its_own(tmp_path):
    from capture import text_style

    first = job.write("line_budget", "sheetmosaic-test-lb", tmp_path / "a")
    doc = json.loads((first / "job.json").read_text(encoding="utf-8"))
    assert [wb["file"] for wb in doc["workbooks"]] == ["text_style_line_budget.xlsx"]
    result = _screen_result(tmp_path / "result", first, group="line_budget", rows_n=22)
    (path,) = job.read("line_budget", first, result, tmp_path / "windows")
    assert path.name == "line_budget.tsv"
    lines = path.read_text(encoding="utf-8").splitlines()
    columns = next(x for x in lines if not x.startswith("# "))
    assert columns.split("\t") == list(text_style.COLUMNS)
    assert len(text_style.cases("line_budget")) == 136  # 34 texts, four alignments each


def test_the_font_cut_job_rewrites_its_themes_and_reads_font_colors(tmp_path):
    import zipfile

    from capture import font_cut

    folder = job.write("font_cut", "sheetmosaic-test-fc", tmp_path / "a")
    doc = json.loads((folder / "job.json").read_text(encoding="utf-8"))
    assert [wb["file"] for wb in doc["workbooks"]] == [
        f"font_cut_{group}.xlsx" for group in font_cut.GROUPS if group not in font_cut.FACES
    ]
    for wb in doc["workbooks"]:
        (read,) = [s for s in wb["steps"] if s["op"] == "read_format"]
        assert read["props"] == ["font.name", "font.size", "font.color"]
    with zipfile.ZipFile(folder / "files" / "font_cut_theme_16.xlsx") as z:
        theme = z.read("xl/theme/theme1.xml").decode()
    assert '<a:minorFont>\n        <a:latin typeface="Arial"/>' in theme
    cell = {"font.name": "Arial", "font.size": 24.0, "font.color": 0x0000FF + 0.0}
    steps = {"geometry": _geometry_grid(1, 1), "display": {"cells": [[cell]]}}
    rows = {(c, key): value for c, key, value in job._cell_rows(steps)}
    assert rows[("A1", "display.font_color")] == "255,0,0"  # red in the low byte
    mixed = {"font.name": None, "font.size": None, "font.color": None}  # a rich-text cell
    steps = {"geometry": _geometry_grid(1, 1), "display": {"cells": [[mixed]]}}
    rows = {(c, key): value for c, key, value in job._cell_rows(steps)}
    assert rows[("A1", "display.font_size")] == rows[("A1", "display.font_color")] == ""


def test_the_turned_blanks_job_reads_into_the_suites_rows(tmp_path):
    from capture import turned_blanks

    job_folder = job.write("turned_blanks", "sheetmosaic-test-turned", tmp_path / "jobs")
    count = len(turned_blanks.CASES)
    fonts = [[{"font.name": c.face, "font.size": float(c.size)}] for c in turned_blanks.CASES]
    steps = [
        {"op": "open", "status": "ok"},
        {
            "op": "read",
            "id": "heights",
            "status": "ok",
            "result": {"row_height": [[k + 0.75] for k in range(count)]},
        },
        {"op": "read_format", "id": "fonts", "status": "ok", "result": {"cells": fonts}},
    ]
    name = turned_blanks.WORKBOOK
    outcome = {
        "status": "ok",
        "started": "2026-12-10T00:00:00Z",
        "header": {
            "manifest_sha256": _sha(job_folder / "job.json"),
            "inputs": {name: {"sha256": _sha(job_folder / "files" / name)}},
            "environment": {"excel": {"build": "16.0.0.0"}},
        },
        "workbooks": [{"file": name, "status": "ok", "steps": steps}],
    }
    result = tmp_path / "result"
    result.mkdir()
    (result / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    (path,) = job.read("turned_blanks", job_folder, result, tmp_path / "windows")
    body = [x for x in path.read_text(encoding="utf-8").splitlines() if not x.startswith("# ")]
    rows = [line.split("\t") for line in body]
    assert rows[0] == list(turned_blanks.COLUMNS)
    assert [r[0] for r in rows[1:]] == [c.name for c in turned_blanks.CASES]
    assert [float(r[5]) for r in rows[1:]] == [k + 0.75 for k in range(count)]


def test_the_merge_rows_job_reads_into_the_macs_rows(tmp_path):
    # A result made from the Mac's merge_rows capture reads back into its rows exactly.
    from capture import merge_rows

    job_folder = job.write("merge_rows", "sheetmosaic-test-merge-rows", tmp_path / "jobs")
    mac = (CAPTURES / "merge_rows.tsv").read_text(encoding="utf-8").splitlines()
    body = [line for line in mac if not line.startswith("# ")]
    records = [dict(zip(body[0].split("\t"), line.split("\t"), strict=True)) for line in body[1:]]
    last = max(case.row for case in merge_rows.CASES)
    heights = [[15.0] for _ in range(last)]
    fonts = [[{"font.name": "Calibri", "font.size": 11.0}] for _ in range(last)]
    for case, record in zip(merge_rows.CASES, records, strict=True):
        name, size = record["applied"].rsplit(" ", 1)
        heights[case.row - 1] = [float(record["height"])]
        fonts[case.row - 1] = [{"font.name": name, "font.size": float(size)}]
    steps = [
        {"op": "open", "status": "ok"},
        {"op": "read", "id": "heights", "status": "ok", "result": {"row_height": heights}},
        {"op": "read_format", "id": "fonts", "status": "ok", "result": {"cells": fonts}},
    ]
    files = job_folder / "files"
    outcome = {
        "status": "ok",
        "started": "2026-11-24T00:00:00Z",
        "header": {
            "manifest_sha256": _sha(job_folder / "job.json"),
            "inputs": {"merge_rows.xlsx": {"sha256": _sha(files / "merge_rows.xlsx")}},
            "environment": {"excel": {"build": "16.0.0.0"}},
        },
        "workbooks": [{"file": "merge_rows.xlsx", "status": "ok", "steps": steps}],
    }
    result = tmp_path / "result"
    result.mkdir()
    (result / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    (path,) = job.read("merge_rows", job_folder, result, tmp_path / "windows")
    ours = [x for x in path.read_text(encoding="utf-8").splitlines() if not x.startswith("# ")]
    assert ours == body


def test_the_fitted_rows_job_reads_into_the_macs_rows(tmp_path):
    # A result made from the Mac's row_height_fitted capture (groups styled and scripts) reads
    # back into those rows exactly; wrap_rows' rows from a synthetic answer, as its reader does.
    from capture import row_height_fitted, wrap_rows

    first = job.write("fitted_rows", "sheetmosaic-test-fitted-rows", tmp_path / "a")
    again = job.write("fitted_rows", "sheetmosaic-test-fitted-rows", tmp_path / "b")
    names = [*(row_height_fitted.workbook_name(g) for g in job.FITTED_GROUPS), "wrap_rows.xlsx"]
    for name in ("job.json", *(f"files/{n}" for n in names)):
        assert _sha(first / name) == _sha(again / name), name
    mac = (CAPTURES / "row_height_fitted.tsv").read_text(encoding="utf-8").splitlines()
    body = [line for line in mac if not line.startswith("# ")]
    header = body[0].split("\t")
    records = [dict(zip(header, line.split("\t"), strict=True)) for line in body[1:]]
    wanted = [r for r in records if r["group"] in job.FITTED_GROUPS]

    def steps(rows):
        heights = [[float(r["height"])] for r in rows]
        fonts = [
            [{"font.name": r["applied"].rsplit(" ", 1)[0], "font.size": r["applied"].rsplit()[-1]}]
            for r in rows
        ]
        return [
            {"op": "open", "status": "ok"},
            {"op": "read", "id": "heights", "status": "ok", "result": {"row_height": heights}},
            {"op": "read_format", "id": "fonts", "status": "ok", "result": {"cells": fonts}},
        ]

    books = [
        {
            "file": row_height_fitted.workbook_name(g),
            "status": "ok",
            "steps": steps([r for r in wanted if r["group"] == g]),
        }
        for g in job.FITTED_GROUPS
    ]
    synthetic = [
        {"height": str(15 * c.lines), "applied": f"{c.face} {c.size}"} for c in wrap_rows.CASES
    ]
    books.append({"file": "wrap_rows.xlsx", "status": "ok", "steps": steps(synthetic)})
    files = first / "files"
    outcome = {
        "status": "ok",
        "started": "2026-11-24T00:00:00Z",
        "header": {
            "manifest_sha256": _sha(first / "job.json"),
            "inputs": {n: {"sha256": _sha(files / n)} for n in names},
            "environment": {"excel": {"build": "16.0.0.0"}},
        },
        "workbooks": books,
    }
    result = tmp_path / "result"
    result.mkdir()
    (result / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    fitted, wrapped = job.read("fitted_rows", first, result, tmp_path / "windows")
    ours = [x for x in fitted.read_text(encoding="utf-8").splitlines() if not x.startswith("# ")]
    assert ours == [body[0]] + [
        line for line in body[1:] if line.split("\t")[0] in job.FITTED_GROUPS
    ]
    rows = [x for x in wrapped.read_text(encoding="utf-8").splitlines() if not x.startswith("# ")]
    assert rows[0].split("\t") == list(wrap_rows.COLUMNS)
    assert [r.split("\t")[7] for r in rows[1:]] == [str(15 * c.lines) for c in wrap_rows.CASES]
    assert (tmp_path / "windows" / "fitted_rows.job.json").exists()


def test_the_wrap_band_job_reads_into_the_suites_rows(tmp_path):
    # A synthetic result reads back into one record a case, through the reader the Mac's answer
    # takes, with each workbook's column width and width.
    from capture import wrap_band

    first = job.write("wrap_band", "sheetmosaic-test-wrap-band", tmp_path / "a")
    again = job.write("wrap_band", "sheetmosaic-test-wrap-band", tmp_path / "b")
    names = [wrap_band.workbook_name(c) for c in wrap_band.COLUMN_KEYS]
    for name in ("job.json", *(f"files/{n}" for n in names)):
        assert _sha(first / name) == _sha(again / name), name
    books = []
    for column in wrap_band.COLUMN_KEYS:
        cases = wrap_band.cases(column)
        size = wrap_band.column_size(column)
        result = {
            "row_height": [[15.0 + 15 * (k % 2)] for k in range(len(cases))],
            "column_width": [[wrap_band.file_width(column)]] * len(cases),
            "width": [[size * 0.75 if column.startswith("w") else size]] * len(cases),
        }
        fonts = [[{"font.name": c.face[0], "font.size": c.face[1]}] for c in cases]
        books.append(
            {
                "file": wrap_band.workbook_name(column),
                "status": "ok",
                "steps": [
                    {"op": "open", "status": "ok"},
                    {"op": "read", "id": "heights", "status": "ok", "result": result},
                    {"op": "read_format", "id": "fonts", "status": "ok",
                     "result": {"cells": fonts}},
                ],
            }
        )  # fmt: skip
    files = first / "files"
    outcome = {
        "status": "ok",
        "started": "2026-11-25T00:00:00Z",
        "header": {
            "manifest_sha256": _sha(first / "job.json"),
            "inputs": {n: {"sha256": _sha(files / n)} for n in names},
            "environment": {"excel": {"build": "16.0.0.0"}},
        },
        "workbooks": books,
    }
    result_dir = tmp_path / "result"
    result_dir.mkdir()
    (result_dir / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    (path,) = job.read("wrap_band", first, result_dir, tmp_path / "windows")
    rows = [x.split("\t") for x in path.read_text(encoding="utf-8").splitlines()]
    rows = [r for r in rows if not r[0].startswith("# ")]
    assert rows[0] == list(wrap_band.COLUMNS)
    records = [dict(zip(rows[0], r, strict=True)) for r in rows[1:]]
    every = [c for column in wrap_band.COLUMN_KEYS for c in wrap_band.cases(column)]
    assert [r["name"] for r in records] == [c.name for c in every]
    assert records[0]["width"] == "48"
    assert records[0]["column_width"] == repr(64 / 7)
    assert {r["height"] for r in records} == {"15", "30"}
    assert (tmp_path / "windows" / "wrap_band.job.json").exists()


def test_each_wrap_band_text_is_its_target_wide_on_its_platform():
    # The texts are measured by xlformat's whole advances in the column's unit; a word case is
    # one word, the others two.
    import xlformat
    from capture import wrap_band

    for column in wrap_band.COLUMN_KEYS:
        for case in wrap_band.cases(column):
            font = xlformat.Font(*case.face)
            scale = 4 / 3 if case.platform == "windows" else 1
            width = xlformat.text_width(case.text, font, platform=case.platform) * scale
            assert round(width, 9) == case.target, case
            assert ("word" in case.variant) == (" " not in case.text), case


def test_the_wrap_steps_job_reads_into_the_suites_rows(tmp_path):
    from capture import wrap_steps

    first = job.write("wrap_steps", "sheetmosaic-test-wrap-steps", tmp_path / "a")
    again = job.write("wrap_steps", "sheetmosaic-test-wrap-steps", tmp_path / "b")
    names = [c.workbook for c in wrap_steps.COLUMN_LIST]
    for name in ("job.json", *(f"files/{n}" for n in names)):
        assert _sha(first / name) == _sha(again / name), name
    books = []
    for column in wrap_steps.COLUMN_LIST:
        count = len(wrap_steps.cases(column))
        result = {
            "row_height": [[15.0]] * count,
            "column_width": [[column.file_width]] * count,
            "width": [[float(column.size)]] * count,
        }
        fonts = [[{"font.name": column.cell[0], "font.size": column.cell[1]}]] * count
        books.append(
            {
                "file": column.workbook,
                "status": "ok",
                "steps": [
                    {"op": "open", "status": "ok"},
                    {"op": "read", "id": "heights", "status": "ok", "result": result},
                    {"op": "read_format", "id": "fonts", "status": "ok",
                     "result": {"cells": fonts}},
                ],
            }
        )  # fmt: skip
    files = first / "files"
    outcome = {
        "status": "ok",
        "started": "2026-11-25T00:00:00Z",
        "header": {
            "manifest_sha256": _sha(first / "job.json"),
            "inputs": {n: {"sha256": _sha(files / n)} for n in names},
            "environment": {"excel": {"build": "16.0.0.0"}},
        },
        "workbooks": books,
    }
    result_dir = tmp_path / "result"
    result_dir.mkdir()
    (result_dir / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    (path,) = job.read("wrap_steps", first, result_dir, tmp_path / "windows")
    rows = [x.split("\t") for x in path.read_text(encoding="utf-8").splitlines()]
    rows = [r for r in rows if not r[0].startswith("# ")]
    assert rows[0] == list(wrap_steps.COLUMNS)
    every = [c for column in wrap_steps.COLUMN_LIST for c in wrap_steps.cases(column)]
    assert [r[0] for r in rows[1:]] == [c.name for c in every]
    assert rows[-1][wrap_steps.COLUMNS.index("normal")] == "Courier 10"


def test_the_wrap_spaces_job_is_the_one_captured(tmp_path):
    kept = json.loads((job.WINDOWS / "wrap_spaces.job.json").read_text(encoding="utf-8"))
    again = job.write("wrap_spaces", kept["job_id"], tmp_path)
    assert json.loads((again / "job.json").read_text(encoding="utf-8")) == kept


@pytest.mark.parametrize("group", sorted(g for g in job.GROUPS if g.startswith("line_spaces")))
def test_the_line_spaces_jobs_are_the_ones_captured(tmp_path, group):
    kept = json.loads((job.WINDOWS / f"{group}.job.json").read_text(encoding="utf-8"))
    again = job.write(group, kept["job_id"], tmp_path)
    assert json.loads((again / "job.json").read_text(encoding="utf-8")) == kept


def test_the_stored_rows_job_reads_one_record_a_row(tmp_path):
    from capture import stored_rows

    first = job.write("stored_rows", "sheetmosaic-test-stored-rows", tmp_path / "a")
    again = job.write("stored_rows", "sheetmosaic-test-stored-rows", tmp_path / "b")
    names = [stored_rows.workbook_name(f, s) for f, s in stored_rows.workbooks()]
    for name in ("job.json", *(f"files/{n}" for n in names)):
        assert _sha(first / name) == _sha(again / name), name
    books = []
    for form, stored in stored_rows.workbooks():
        count = len(stored_rows.cases(form, stored))
        result = {key: [[15.0]] * count for key in ("row_height", "height", "top")}
        books.append(
            {
                "file": stored_rows.workbook_name(form, stored),
                "status": "ok",
                "steps": [
                    {"op": "open", "status": "ok"},
                    {"op": "read", "id": "rows", "status": "ok", "result": result},
                ],
            }
        )
    files = first / "files"
    outcome = {
        "status": "ok",
        "started": "2026-11-25T00:00:00Z",
        "header": {
            "manifest_sha256": _sha(first / "job.json"),
            "inputs": {n: {"sha256": _sha(files / n)} for n in names},
            "environment": {"excel": {"build": "16.0.0.0"}},
        },
        "workbooks": books,
    }
    result_dir = tmp_path / "result"
    result_dir.mkdir()
    (result_dir / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    (path,) = job.read("stored_rows", first, result_dir, tmp_path / "windows")
    rows = [r.split("\t") for r in path.read_text(encoding="utf-8").splitlines()]
    rows = [r for r in rows if not r[0].startswith("# ")]
    assert rows[0] == list(stored_rows.COLUMNS)
    every = [c for f, s in stored_rows.workbooks() for c in stored_rows.cases(f, s)]
    assert [r[1] for r in rows[1:]] == [c.name for c in every]


def test_the_saved_rows_job_reads_the_rows_of_the_copy_excel_saved(tmp_path):
    import zipfile

    from capture import saved_rows

    first = job.write("saved_rows", "sheetmosaic-test-saved-rows", tmp_path / "a")
    again = job.write("saved_rows", "sheetmosaic-test-saved-rows", tmp_path / "b")
    name = "saved_rows_source.xlsx"
    for part in ("job.json", f"files/{name}"):
        assert _sha(first / part) == _sha(again / part), part
    steps = json.loads((first / "job.json").read_text())["workbooks"][0]["steps"]
    assert steps == [{"op": "open"}, {"op": "save_as", "name": job.SAVED_COPY, "format": "xlsx"}]
    # a copy as Excel would save it: row 2 fitted to 26 pt, without customHeight
    result_dir = tmp_path / "result"
    (result_dir / "artifacts").mkdir(parents=True)
    with (
        zipfile.ZipFile(first / "files" / name) as zin,
        zipfile.ZipFile(result_dir / "artifacts" / job.SAVED_COPY, "w") as zout,
    ):
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(b'<row r="2">', b'<row r="2" ht="26">')
            zout.writestr(info, data)
    outcome = {
        "status": "ok",
        "started": "2026-11-27T00:00:00Z",
        "header": {
            "manifest_sha256": _sha(first / "job.json"),
            "inputs": {name: {"sha256": _sha(first / "files" / name)}},
            "environment": {"excel": {"build": "16.0.0.0"}},
        },
        "workbooks": [
            {
                "file": name,
                "status": "ok",
                "steps": [{"op": "open", "status": "ok"}, {"op": "save_as", "status": "ok"}],
            }
        ],
    }
    (result_dir / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    (path,) = job.read("saved_rows", first, result_dir, tmp_path / "windows")
    rows = [r.split("\t") for r in path.read_text(encoding="utf-8").splitlines()]
    assert rows[0][0] == "# platform: windows"
    rows = [r for r in rows if not r[0].startswith("# ")]
    assert rows[0] == list(saved_rows.COLUMNS)
    assert [r[1] for r in rows[1:]] == [row[0] for row in saved_rows.ROWS]
    assert rows[2][-2:] == ["26", ""]


def test_the_cf_rules_job_reads_into_the_rows_the_macs_reads_give(tmp_path):
    # The same displayed fills, colors and texts, as a job returns them and as the Mac's
    # AppleScript does, give the same rows; a red fill is marked and no other.
    from capture import cf_rules
    from capture.screen.run import write_tsv
    from openpyxl.utils import get_column_letter

    job_folder = job.write("cf_rules", "sheetmosaic-test-cf-rules", tmp_path / "jobs")
    rows = len(cf_rules.CASES)
    columns = max(len(c.values) for c in cf_rules.CASES)
    red = {(cf_rules.row_of(c), cf_rules.FIRST) for c in cf_rules.CASES[::2]}
    cells, texts, mac = [], [], []
    for r in range(rows):
        cells.append([])
        texts.append([])
        for c in range(columns):
            position = (cf_rules.TOP + r, cf_rules.FIRST + c)
            fill = 255 if position in red else 16777215
            cells[-1].append({"interior.color": fill, "font.color": 65280})
            texts[-1].append(f"t{r}.{c}")
            name = f"{get_column_letter(position[1])}{position[0]}"
            shown = "255,0,0" if position in red else "255,255,255"
            mac += [
                (name, "display.fill", shown),
                (name, "display.font_color", "0,255,0"),
                (name, "geometry.text", f"t{r}.{c}"),
            ]
    steps = [
        {"op": "open", "status": "ok"},
        {"op": "read_format", "id": "display", "status": "ok", "result": {"cells": cells}},
        {"op": "read", "id": "text", "status": "ok", "result": {"text": texts}},
    ]
    files = job_folder / "files"
    outcome = {
        "status": "ok",
        "started": "2026-11-29T00:00:00Z",
        "header": {
            "manifest_sha256": _sha(job_folder / "job.json"),
            "inputs": {"cf_rules.xlsx": {"sha256": _sha(files / "cf_rules.xlsx")}},
            "environment": {"excel": {"build": "16.0.0.0"}},
        },
        "workbooks": [{"file": "cf_rules.xlsx", "status": "ok", "steps": steps}],
    }
    result = tmp_path / "result"
    result.mkdir()
    (result / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    (path,) = job.read("cf_rules", job_folder, result, tmp_path / "windows")
    formats = tmp_path / "formats.tsv"
    write_tsv(formats, {"excel": "16.0"}, mac)
    cf_rules.write(formats, tmp_path / "mac.tsv")

    def body(p):
        return [x for x in p.read_text(encoding="utf-8").splitlines() if not x.startswith("# ")]

    assert body(path) == body(tmp_path / "mac.tsv")
    marked = [line.split("\t")[-1] for line in body(path)[1:]]
    assert marked.count("1") == len(red)


def test_the_cf_stacking_job_reads_each_case_with_its_borders(tmp_path):
    from capture import cf_stacking

    first = job.write("cf_stacking", "sheetmosaic-test-cf-stacking", tmp_path / "a")
    again = job.write("cf_stacking", "sheetmosaic-test-cf-stacking", tmp_path / "b")
    for name in ("job.json", "files/cf_stacking.xlsx"):
        assert _sha(first / name) == _sha(again / name), name
    rows = max(int(cell[1:]) for _, _, cell in cf_stacking.cells()) - cf_stacking.TOP + 1
    shown = dict.fromkeys(job.STACKING_PROPS)
    shown.update({"interior.color": 255, "font.bold": True, "borders.top.weight": 2})
    cells = [[dict(shown), dict(shown)] for _ in range(rows)]
    texts = [["0.5", "0.5"] for _ in range(rows)]
    steps = [
        {"op": "open", "status": "ok"},
        {"op": "read_format", "id": "display", "status": "ok", "result": {"cells": cells}},
        {"op": "read", "id": "text", "status": "ok", "result": {"text": texts}},
    ]
    files = first / "files"
    outcome = {
        "status": "ok",
        "started": "2026-11-29T00:00:00Z",
        "header": {
            "manifest_sha256": _sha(first / "job.json"),
            "inputs": {"cf_stacking.xlsx": {"sha256": _sha(files / "cf_stacking.xlsx")}},
            "environment": {"excel": {"build": "16.0.0.0"}},
        },
        "workbooks": [{"file": "cf_stacking.xlsx", "status": "ok", "steps": steps}],
    }
    result = tmp_path / "result"
    result.mkdir()
    (result / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    (path,) = job.read("cf_stacking", first, result, tmp_path / "windows")
    lines = [x for x in path.read_text(encoding="utf-8").splitlines() if not x.startswith("# ")]
    records = [dict(zip(lines[0].split("\t"), x.split("\t"), strict=True)) for x in lines[1:]]
    assert len(records) == len(cf_stacking.cells())
    assert {(r["fill"], r["bold"], r["border_top_weight"], r["text"]) for r in records} == {
        ("255,0,0", "true", "2", "0.5")
    }


def test_the_cf_scales_job_reads_each_value_cell(tmp_path):
    from capture import cf_scales

    first = job.write("cf_scales", "sheetmosaic-test-cf-scales", tmp_path / "a")
    again = job.write("cf_scales", "sheetmosaic-test-cf-scales", tmp_path / "b")
    for name in ("job.json", "files/cf_scales.xlsx"):
        assert _sha(first / name) == _sha(again / name), name
    rows = len(cf_scales.CASES)
    columns = max(len(c.values) for c in cf_scales.CASES)
    cells = [[{"interior.color": 0x7BBE63, "interior.pattern": 1}] * columns for _ in range(rows)]
    texts = [["0"] * columns for _ in range(rows)]
    steps = [
        {"op": "open", "status": "ok"},
        {"op": "read_format", "id": "display", "status": "ok", "result": {"cells": cells}},
        {"op": "read", "id": "text", "status": "ok", "result": {"text": texts}},
    ]
    files = first / "files"
    outcome = {
        "status": "ok",
        "started": "2026-11-29T00:00:00Z",
        "header": {
            "manifest_sha256": _sha(first / "job.json"),
            "inputs": {"cf_scales.xlsx": {"sha256": _sha(files / "cf_scales.xlsx")}},
            "environment": {"excel": {"build": "16.0.0.0"}},
        },
        "workbooks": [{"file": "cf_scales.xlsx", "status": "ok", "steps": steps}],
    }
    result = tmp_path / "result"
    result.mkdir()
    (result / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
    (path,) = job.read("cf_scales", first, result, tmp_path / "windows")
    lines = [x for x in path.read_text(encoding="utf-8").splitlines() if not x.startswith("# ")]
    assert len(lines) == 1 + len(cf_scales.all_cells())
    assert {tuple(x.split("\t")[4:6]) for x in lines[1:]} == {("99,190,123", "1")}
