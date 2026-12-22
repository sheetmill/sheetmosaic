"""The rules fitted from Excel's window pictures of charts, against their measurements.

``tests/captures/windows/chart_ink.tsv`` holds the ink of every line of text in the pictures
(``capture/chart_ink.py``). Ink includes a glyph's side bearings and is read at whole pixels (0.75
points), so the tolerances below are set from the distributions of the errors.
"""

import math
import re
import statistics
from pathlib import Path

import pytest

import sheetmosaic
from sheetmosaic import _chart_layout as rules

ROOT = Path(__file__).resolve().parents[1]
INK = ROOT / "tests" / "captures" / "windows" / "chart_ink.tsv"


def _ink() -> dict[str, list[dict[str, str]]]:
    lines = [x for x in INK.read_text(encoding="utf-8").splitlines() if not x.startswith("#")]
    head = lines[0].split("\t")
    out: dict[str, list[dict[str, str]]] = {}
    for line in lines[1:]:
        row = dict(zip(head, line.split("\t"), strict=True))
        out.setdefault(row["case"], []).append(row)
    return out


def _draws(cases):
    charts = pytest.importorskip("capture.charts")
    where = {c.name: (n, f"c{k}") for n, part in charts.workbooks() for k, c in enumerate(part)}
    for case in cases:
        name, sheet = where[case]
        with sheetmosaic.open(charts.FILES / name, platform="windows") as book:
            found = book.sheet(sheet)
            layout = found.layout("excel")
            reported = {n.code for n in layout.notices} & {"chart.labels", "chart.scale"}
            if case.startswith("dates_") and reported:  # not claimed to be where Excel's are
                continue
            yield case, layout.charts[0], found.charts[0]


def errors():
    """Each rule's errors in points: the category labels' baseline, the value labels' right
    edge, a radar chart's category and value labels."""
    ink = _ink()
    out: dict[str, list[float]] = {"baseline": [], "value": [], "radar_category": [],
                                   "radar_value": [], "date": []}  # fmt: skip
    for case, draw, chart in _draws(ink):
        rows = ink[case]
        if chart.kind == "radar":
            texts = {
                (t.text, t.anchor != "end" or t.text in chart.categories): t for t in draw.text
            }
            for row in rows:
                category = row["role"] == "radar_category"
                line = texts.get((row["text"], category))
                if line is None:
                    continue
                if category:
                    left = (
                        line.x
                        - {"start": 0, "middle": line.width / 2, "end": line.width}[line.anchor]
                    )
                    edge = {"start": (float(row["left"]), left),
                            "end": (float(row["right"]), left + line.width),
                            "middle": ((float(row["left"]) + float(row["right"])) / 2,
                                       left + line.width / 2)}[line.anchor]  # fmt: skip
                    out["radar_category"].append(abs(edge[0] - edge[1]))
                elif row["text"] not in ("100", "200"):  # their search box meets the top label
                    out["radar_value"].append(abs(float(row["right"]) - line.x))
            continue
        if case.startswith(("turned_", "ellipsis_")):  # labels Excel cuts: a known deviation
            continue
        plot = draw._layout["plot"]
        bottom = 4 + plot[1] + plot[3]
        for row in rows:
            if row["role"] == "category" and re.fullmatch(r"Q[12]", row["text"]):
                font = rules.Font(row["face"], float(row["size"]))
                ascent = rules.metrics(font, "windows")[0]
                out["baseline"].append(abs(float(row["last_bottom"]) - (bottom + 5 / 3 * ascent)))
            if row["role"] == "category" and case.startswith("dates_"):
                dated = [t.x for t in draw.text if t.text == row["text"] and t.anchor == "middle"]
                center = (float(row["left"]) + float(row["right"])) / 2
                if len(dated) == 1 and float(row["right"]) < draw.width - 1:  # not cut by the frame
                    out["date"].append(abs(center - dated[0]))
            if (row["role"] == "value" and row["text"].isdigit() and chart.kind != "bar"
                    and row["face"] == "Aptos Narrow" and row["size"] == "9.0"):  # fmt: skip
                line = next(t for t in draw.text if t.text == row["text"] and t.anchor == "end")
                out["value"].append(float(row["right"]) - line.x)
    return out


def test_the_rules_fitted_from_the_windows_hold_on_their_measurements():
    pytest.importorskip("openpyxl")
    pytest.importorskip("xlcraft")  # capture/charts.py names its cases with xlcraft's types
    found = errors()
    # category labels' baseline 5/3 A under the plot: six faces, 8 to 14 points
    assert statistics.median(found["baseline"]) <= 0.25
    assert max(found["baseline"]) <= 0.85  # Arial 11's Q1 the widest
    # value labels end at the plot's left less half the band (Aptos Narrow 9): the ink stops a
    # side bearing inside, within a pixel (0.75 points; the last figure's rounding past it)
    assert all(-0.8 <= e <= 0 for e in found["value"])
    # a date axis's level labels: their text, centered on their dates' slots
    assert len(found["date"]) >= 25
    assert statistics.median(found["date"]) <= 0.35
    assert max(found["date"]) <= 0.75
    # a radar chart's labels (15 charts, nine faces): medians with side bearings, a few labels of
    # the smallest chart (radar_2, 240 by 160) and two large top labels far off
    assert statistics.median(found["radar_category"]) <= 0.5
    assert statistics.median(found["radar_value"]) <= 0.7
    assert len(found["radar_category"]) >= 80
    assert not math.isnan(statistics.median(found["radar_value"]))
