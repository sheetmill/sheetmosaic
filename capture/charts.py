"""Capture where Excel lays out charts, from its own object model (ARCHITECTURE.md §4.27).

    uv run --group capture python -m capture.charts build FOLDER    # the workbooks, no Excel
    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.charts run
    uv run --group capture python -m capture.charts read            # the saved capture again

Each case is one chart on a sheet of its own (``c0``, ``c1``, ...), its table at A1 and the chart
at E2, built as Excel's Insert > Chart builds it (xlcraft), its elements' fonts written after where
a case sets them. The workbooks are committed in ``tests/captures/charts/`` and read on both
platforms as they are: Excel for Windows through the capture job group ``charts``
(``read_chart``, and window pictures of a few cases), Excel for Mac here through its scripting
(``capture/screen/excel.applescript``'s ``chart``). Two more workbooks hold charts other programs
write: openpyxl's (its axes written deleted) and XlsxWriter's.

Groups, in :data:`GROUPS` order: ``kinds`` (each kind with each legend position and a few sizes),
``fonts`` (a face and a size per element, random), ``stacked`` (stacked and 100 % stacked columns,
bars and lines, of one sign and of both, some labeled), ``labels`` (data labels at each position),
``categories`` (labels that fit, wrap, turn and are skipped), ``scales`` (narrow, negative,
crossing, large and small data, fixed bounds), ``writers`` (openpyxl and XlsxWriter),
``axis_titles`` (axis titles of several lengths and fonts), ``writers_titled`` (openpyxl's charts
with a title, which openpyxl writes without ``c:overlay``), ``area``, ``doughnut``, ``radar`` and
``stock`` (each kind's groupings, holes, sizes, legends and fonts), ``skipped`` (category labels
Excel skips), ``turned`` (long labels, chosen to turn into bands of about 89 to 119 points),
``horizontal`` (bar charts of values from 10^-9 to 10^13, the axis's General linked to its source
or its own, each window captured: the labels Excel draws on a horizontal value axis),
``manual`` (plots, titles and legends placed by hand, ``manualLayout`` as Excel writes it),
``radar_text`` (radar charts in several faces and sizes, each window captured), ``ellipsis``
(category labels far too long, at six chart heights: where Excel cuts them), ``radar_held``
(radar charts held out from the labels' rules, each window captured), ``dates`` (charts over dates
at random), ``dates_axis`` (what a file may state of a date axis), ``dates_more`` (date axes near
where Excel changes its mind) and ``dates_held`` (charts over dates held out from the rules the
other date groups corrected, openpyxl's and XlsxWriter's among them).

Read for each chart: the chart object, the chart area, the plot area and its inside box, the
title, the legend and its entries, each axis's box and scale, and each point's box and its data
label's. ``tests/captures/charts.tsv`` (Mac) and ``tests/captures/windows/charts.tsv`` hold one
line a part: case, part, the numbers as Excel returns them, joined by commas.
"""

from __future__ import annotations

import calendar
import datetime as dt
import os
import random
import re
import shutil
import sys
import tempfile
import zipfile
from collections.abc import Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from capture import cli

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "charts"
FILES = ROOT / "tests" / "captures" / "charts"
OUTPUT = ROOT / "tests" / "captures" / "charts.tsv"
CHUNK = 25
"""Cases a workbook: xlcraft's time grows with the square of the sheets."""
FACES = ("Aptos Narrow", "Calibri", "Arial", "Times New Roman", "Georgia", "Verdana", "Tahoma",
         "Cambria", "Courier New")  # fmt: skip
PICTURES = ("kinds_column_bottom", "kinds_line_right", "kinds_pie", "kinds_scatter",
            "categories_turned_1", "stacked_column_mixed",
            "fonts_0", "fonts_4", "fonts_5", "fonts_8", "fonts_15", "fonts_17", "fonts_20",
            "fonts_23", "writers_titled_column", "writers_titled_line", "area_0", "area_1",
            "doughnut_0", "radar_0", "radar_1", "radar_2", "stock_0", "stock_1",
            "scales_bar_large", *(f"horizontal_{t}" for t in ("e7", "e9", "e10", "e11", "e13",
            "em7", "em9", "e9_own", "e11_own", "em9_own")),
            *(f"turned_{k}" for k in (0, 3, 5, 6, 9)),
            *(f"radar_text_{k}" for k in range(12)),
            *(f"ellipsis_{k}" for k in (0, 3, 6, 9)),
            *(f"radar_held_{k}" for k in range(12)),
            *(f"dates_{k}" for k in range(0, 48, 4)), "dates_axis_month_ends",
            "dates_axis_month_ends_text", "dates_axis_ticks_cross", "dates_axis_ticks_in",
            "dates_axis_unsorted", "dates_axis_mid", "dates_axis_bar_daily",
            *(f"dates_more_long_{k}" for k in range(0, 8, 2)),
            *(f"dates_held_{k}" for k in (0, 5, 10, 15)), "dates_held_numbers_forced",
            "dates_held_forced_text_own", "dates_held_numbers_own", "dates_held_times",
            *(f"dates_held_{w}_column_gaps" for w in ("openpyxl", "xlsxwriter")),
            "dates_held_openpyxl_shown_gaps")  # fmt: skip
"""Cases whose window Excel for Windows also captures: where text sits in its box, in several
faces and sizes, what Excel draws of labels too long, and how it sets a date axis's labels and
tick marks."""


@dataclass(frozen=True)
class Case:
    """One chart: its kind, its table (first row the series' names, first column the categories
    or a scatter chart's X values), xlcraft's ``add_chart`` arguments and fonts by element
    (``title``, ``category``, ``value``, ``legend``, ``label``: size and face, ``None`` for the
    theme's)."""

    name: str
    group: str
    kind: str
    rows: tuple[tuple[Any, ...], ...]
    args: dict[str, Any] = field(default_factory=dict)
    fonts: dict[str, tuple[float, str | None]] = field(default_factory=dict)
    writer: str = "xlcraft"
    placed: dict[str, dict[str, Any]] = field(default_factory=dict)
    """Elements placed by hand (``plot``, ``title``, ``legend``): ``manualLayout``'s values."""
    deleted: tuple[str, ...] = ()
    """Axes written deleted after the build (``catAx``, ``valAx``), where xlcraft does not."""
    edits: tuple[tuple[str, str], ...] = ()
    """Replacements made once each in the chart part after the build: a regular expression and
    its replacement, each of which must match."""
    cell_format: str | None = None
    """A number format for the categories' cells; ``None``: xlcraft's for their values."""
    format_after: str | None = None
    """One given them after the chart is made."""


def _table(series: int = 3, count: int = 4, label: Any = None, scale: float = 1.0,
           base: tuple[float, ...] = (37, 52, 81, 24, 66, 45, 90, 12, 58, 71, 33, 49),
           ) -> tuple[tuple[Any, ...], ...]:  # fmt: skip
    label = label or (lambda j: f"Q{j + 1}")
    head: tuple[Any, ...] = ("", *(f"S{s + 1}" for s in range(series)))
    body = [
        (label(j), *(round(base[(j * 3 + s * 5) % len(base)] * scale, 6) for s in range(series)))
        for j in range(count)
    ]
    return (head, *body)


def _kinds() -> list[Case]:
    out = []
    for kind in ("column", "bar", "line"):
        out += [
            Case(f"kinds_{kind}_{legend or 'none'}", "kinds", kind, _table(), {"legend": legend})
            for legend in ("bottom", "right", "top", "left", None)
        ]
        out += [
            Case(
                f"kinds_{kind}_{w}x{h}", "kinds", kind, _table(series=1), {"width": w, "height": h}
            )
            for w, h in ((240, 160), (520, 320))
        ]
    out.append(Case("kinds_pie", "kinds", "pie", _table(series=1)))
    out.append(Case("kinds_pie_right", "kinds", "pie", _table(series=1, count=6),
                    {"legend": "right", "width": 420, "height": 260}))  # fmt: skip
    scatter = tuple([("x", "S1", "S2")] + [(x, (x * 7) % 23 + 3, (x * 5) % 17 + 8)
                                           for x in (1, 2.5, 4, 7, 9, 12)])  # fmt: skip
    out.append(Case("kinds_scatter", "kinds", "scatter", scatter))
    out.append(Case("kinds_scatter_right", "kinds", "scatter", scatter, {"legend": "right"}))
    return out


def _fonts() -> list[Case]:
    rnd = random.Random(20261221)
    out = []
    for k in range(24):
        kind = rnd.choice(("column", "bar", "line", "pie", "scatter", "column"))
        fonts = {
            "title": (float(rnd.choice((10, 12, 14, 16, 18, 20))), rnd.choice(FACES)),
            **{el: (float(rnd.choice((8, 9, 10, 11, 12, 14))), rnd.choice(FACES))
               for el in ("category", "value", "legend")},
        }  # fmt: skip
        rows = _table(series=1 if kind == "pie" else rnd.choice((1, 2, 3)))
        if kind == "scatter":
            rows = tuple([("x", "S1")] + [(x, (x * 7) % 23 + 3) for x in (1, 3, 4, 8, 11)])
        size = rnd.choice(((360, 216), (420, 260), (480, 300)))
        legend = rnd.choice(("bottom", "right", "auto"))
        args = {"width": size[0], "height": size[1], "legend": legend}
        out.append(Case(f"fonts_{k}", "fonts", kind, rows, args, fonts))
    return out


def _stacked() -> list[Case]:
    from xlcraft import DataLabels

    out = []
    mixed = tuple((r[0], r[1], -r[2] if isinstance(r[2], float | int) else r[2], r[3])
                  for r in _table())  # fmt: skip
    labeled = {"grouping": "stacked", "data_labels": DataLabels(value=True, position="center")}
    for kind in ("column", "bar", "line"):
        out += [
            Case(f"stacked_{kind}_{grouping}", "stacked", kind, _table(), {"grouping": grouping})
            for grouping in ("stacked", "percent_stacked")
        ]
        out.append(Case(f"stacked_{kind}_labeled", "stacked", kind, _table(), labeled))
    out += [
        Case(f"stacked_{kind}_mixed", "stacked", kind, mixed, {"grouping": "stacked"})
        for kind in ("column", "bar")
    ]
    return out


def _labels() -> list[Case]:
    from xlcraft import DataLabels

    out = []
    ends = ("outside_end", "inside_end", "center", "inside_base")
    for kind, positions in (("column", ends), ("bar", ends), ("line", ("right", "center")),
                            ("scatter", ("right", "center"))):  # fmt: skip
        for position in positions:
            rows = _table(series=2)
            if kind == "scatter":
                rows = tuple([("x", "S1")] + [(x, (x * 7) % 23 + 3) for x in (1, 3, 4, 8)])
            out.append(Case(f"labels_{kind}_{position}", "labels", kind, rows,
                            {"data_labels": DataLabels(value=True, position=position)},
                            {"label": (float(9 + len(out) % 4), FACES[len(out) % 4])}))  # fmt: skip
    return out


def _categories() -> list[Case]:
    words = ("North America", "Western Europe", "Asia Pacific", "Latin America",
             "Middle East and Africa", "Central Asia", "Oceania", "Nordic countries")  # fmt: skip
    longs = ("Administration", "Communications", "Infrastructure", "Manufacturing",
             "Transportation", "Entertainment", "Pharmaceuticals", "Telecommunication")  # fmt: skip
    out = []
    for k, (count, width) in enumerate(((4, 360), (8, 360), (8, 260), (6, 300))):
        out.append(Case(f"categories_wrapped_{k}", "categories", "column",
                        _table(series=1, count=count, label=lambda j: words[j % len(words)]),
                        {"width": width}))  # fmt: skip
    for k, (count, width, size) in enumerate(((8, 300, 9), (8, 360, 10), (12, 420, 9),
                                              (10, 300, 11), (16, 480, 9))):  # fmt: skip
        out.append(Case(f"categories_turned_{k}", "categories", "column" if k % 2 else "line",
                        _table(series=1, count=count, label=lambda j: longs[j % len(longs)]),
                        {"width": width}, {"category": (float(size), None)}))  # fmt: skip
    for k, (count, width) in enumerate(((30, 300), (40, 360), (60, 420))):
        out.append(Case(f"categories_skipped_{k}", "categories", "column",
                        _table(series=1, count=count, label=lambda j: f"Item {j + 1}"),
                        {"width": width}))  # fmt: skip
    return out


def _scales() -> list[Case]:
    from xlcraft import ChartAxis

    out = []
    data = (("narrow", 1.0, (9180, 9230, 9260, 9310)), ("negative", 1.0, (-37, -52, -81, -24)),
            ("crossing", 1.0, (37, -52, 81, -24)), ("large", 1.0, (2.3e9, 4.1e9, 3.7e9, 1.2e9)),
            ("small", 1.0, (0.0012, 0.0031, 0.0027, 0.0009)),
            ("decimals", 1.0, (1.25, 3.5, 2.75, 4.125)))  # fmt: skip
    for kind in ("column", "bar", "line"):
        for name, _, values in data:
            rows = (("", "S1"), *((f"Q{j + 1}", v) for j, v in enumerate(values)))
            out.append(Case(f"scales_{kind}_{name}", "scales", kind, rows))
    rows = _table(series=1)
    out.append(Case("scales_fixed", "scales", "column", rows,
                    {"value_axis": ChartAxis(min=0, max=120, major_unit=30)}))  # fmt: skip
    out.append(Case("scales_fixed_unit", "scales", "line", rows,
                    {"value_axis": ChartAxis(major_unit=25)}))  # fmt: skip
    narrow = tuple([("x", "S1")] + [(x, 9200 + (x * 37) % 90) for x in (1001, 1004, 1009, 1015)])
    out.append(Case("scales_scatter_narrow", "scales", "scatter", narrow))
    return out


def _writers() -> list[Case]:
    out = []
    for writer in ("openpyxl", "xlsxwriter"):
        for kind in ("column", "bar", "line", "pie", "scatter"):
            rows = _table(series=1 if kind == "pie" else 3)
            if kind == "scatter":
                rows = tuple([("x", "S1", "S2")] + [(x, (x * 7) % 23 + 3, (x * 5) % 17 + 8)
                                                    for x in (1, 2.5, 4, 7)])  # fmt: skip
            out.append(Case(f"writers_{writer}_{kind}", "writers", kind, rows, writer=writer))
    return out


def _axis_titles() -> list[Case]:
    from xlcraft import ChartAxis

    rnd = random.Random(20261222)
    texts = ("Revenue", "Units sold (thousands)", "Q", "Share of all regional revenue in percent",
             "Year", "Region")  # fmt: skip
    out = []
    for k in range(40):
        kind = rnd.choice(("column", "bar", "line", "scatter", "column"))
        which = rnd.choice(("value", "category", "both"))
        args: dict[str, Any] = {"legend": rnd.choice(("bottom", "right", None)),
                                "width": rnd.choice((300, 360, 480)),
                                "height": rnd.choice((200, 216, 300))}  # fmt: skip
        value, category = (
            ("value_axis", "category_axis") if kind != "scatter" else ("y_axis", "x_axis")
        )
        if which in ("value", "both"):
            args[value] = ChartAxis(title=rnd.choice(texts))
        if which in ("category", "both"):
            args[category] = ChartAxis(title=rnd.choice(texts))
        fonts: dict[str, tuple[float, str | None]] = {}
        if k % 2:
            size = float(rnd.choice((8, 9, 11, 12, 14, 16)))
            fonts = {"axis_title": (size, rnd.choice(FACES))}
        rows = _table(series=rnd.choice((1, 2)))
        if kind == "scatter":
            rows = tuple([("x", "S1")] + [(x, (x * 7) % 23 + 3) for x in (1, 3, 4, 8, 11)])
        out.append(Case(f"axis_titles_{k}", "axis_titles", kind, rows, args, fonts))
    return out


def _writers_titled() -> list[Case]:
    out = []
    for kind in ("column", "bar", "line", "pie", "scatter"):
        rows = _table(series=1 if kind == "pie" else 3)
        if kind == "scatter":
            rows = tuple([("x", "S1", "S2")] + [(x, (x * 7) % 23 + 3, (x * 5) % 17 + 8)
                                                for x in (1, 2.5, 4, 7)])  # fmt: skip
        out.append(Case(f"writers_titled_{kind}", "writers_titled", kind, rows,
                        {"title": "Sales by region"}, writer="openpyxl"))  # fmt: skip
    out.append(Case("writers_titled_column_no_legend", "writers_titled", "column", _table(),
                    {"title": "Sales by region", "legend": None}, writer="openpyxl"))  # fmt: skip
    return out


def _area_to_stock() -> list[Case]:
    """Area, doughnut, radar and stock charts: groupings, holes, sizes, legends and fonts."""
    rnd = random.Random(20261223)
    out = []
    sizes = ((240, 160), (300, 200), (360, 216), (420, 260), (480, 300))
    for k in range(16):
        series, count = rnd.choice((1, 2, 3)), rnd.choice((4, 5, 6, 8))
        args: dict[str, Any] = {
            "grouping": rnd.choice((None, "stacked", "percent_stacked")),
            "legend": rnd.choice(("auto", "right", "bottom", "top", None)),
        }
        args["width"], args["height"] = rnd.choice(sizes)
        fonts = {} if k % 3 else {"category": (float(rnd.choice((8, 10, 12))), rnd.choice(FACES))}
        out.append(Case(f"area_{k}", "area", "area", _table(series, count), args, fonts))
    for k in range(12):
        series, count = rnd.choice((1, 1, 2, 3)), rnd.choice((4, 5, 6))
        args = {"hole_size": rnd.choice((None, 30, 50, 85)),
                "legend": rnd.choice(("auto", "right", "left", "bottom"))}  # fmt: skip
        args["width"], args["height"] = rnd.choice(sizes)
        fonts = {} if k % 2 else {"legend": (float(rnd.choice((8, 10, 12))), rnd.choice(FACES))}
        out.append(Case(f"doughnut_{k}", "doughnut", "doughnut", _table(series, count), args,
                        fonts))  # fmt: skip
    for k in range(14):
        series, count = rnd.choice((1, 2, 3)), rnd.choice((3, 5, 6, 8, 9))
        args = {"legend": rnd.choice(("auto", "right", "bottom"))}
        args["width"], args["height"] = rnd.choice(sizes)
        fonts = {"category": (float(rnd.choice((8, 9, 11, 14))), rnd.choice(FACES)),
                 "value": (float(rnd.choice((8, 9, 11))), rnd.choice(FACES))}  # fmt: skip
        out.append(Case(f"radar_{k}", "radar", "radar", _table(series, count), args, fonts))
    for k in range(10):
        count = rnd.choice((4, 5, 7, 10))
        rows: list[tuple[Any, ...]] = [("", "High", "Low", "Close")]
        for j in range(count):
            low = 20 + (j * 7 + k * 3) % 30
            high = low + 4 + (j * 5 + k) % 12
            rows.append((f"D{j + 1}", high, low, low + (high - low) * ((j + k) % 3) / 2))
        args = {"legend": rnd.choice(("auto", "right", None))}
        args["width"], args["height"] = rnd.choice(sizes)
        out.append(Case(f"stock_{k}", "stock", "stock", tuple(rows), args))
    return out


def _label_bands() -> list[Case]:
    """Category labels that Excel skips, and turned labels whose band is 89 to 119 points."""
    rnd = random.Random(20261224)
    out = []
    for k in range(12):
        count = rnd.choice((20, 25, 30, 36, 45, 50))
        width = rnd.choice((240, 300, 360, 420, 520))
        size = float(rnd.choice((8, 9, 10, 11)))
        stem = rnd.choice(("Item", "Unit", "Week"))
        out.append(Case(f"skipped_{k}", "skipped", rnd.choice(("column", "line")),
                        _table(series=1, count=count, label=lambda j, s=stem: f"{s} {j + 1}"),
                        {"width": width}, {"category": (size, None)}))  # fmt: skip
    words = ("Northern", "regional", "distribution", "center", "operations", "and", "logistics",
             "services", "for", "wholesale", "customers", "overseas")  # fmt: skip
    for k in range(10):
        count = rnd.choice((6, 8, 10, 12))
        names = [" ".join(rnd.sample(words, rnd.choice((3, 4, 5)))) for _ in range(count)]
        out.append(Case(f"turned_{k}", "turned", rnd.choice(("column", "line")),
                        _table(series=1, count=count, label=lambda j, n=names: n[j]),
                        {"width": rnd.choice((300, 360, 420)), "height": rnd.choice((260, 300))},
                        {"category": (float(rnd.choice((9, 10, 11))), None)}))  # fmt: skip
    return out


def _horizontal() -> list[Case]:
    """Bar charts of large and small values: the room a horizontal value axis's labels take."""
    from xlcraft import ChartAxis

    out = []
    for power in (7, 9, 10, 11, 13, -7, -9):
        digits = 12 - power if power < 0 else 0
        values = [round(v * 10.0**power, digits) for v in (2.3, 4.1, 3.7, 1.2)]
        rows = (("", "S1"), *((f"Q{j + 1}", v) for j, v in enumerate(values)))
        tag = f"e{power}".replace("-", "m")
        out.append(Case(f"horizontal_{tag}", "horizontal", "bar", rows))
        if power in (9, 11, -9):
            out.append(Case(f"horizontal_{tag}_own", "horizontal", "bar", rows,
                            {"value_axis": ChartAxis(number_format="General")}))  # fmt: skip
    return out


def _manual() -> list[Case]:
    """Plots, titles and legends placed by hand, as Excel writes them (edge modes; a few by
    offsets), in several kinds, sizes and fonts."""
    rnd = random.Random(20261225)
    out = []
    kinds = ("column", "bar", "line", "area", "pie", "doughnut", "scatter", "column", "line")
    sizes = ((300, 200), (360, 216), (420, 260), (480, 300))
    for k in range(60):
        kind = rnd.choice(kinds)
        rows = _table(series=1 if kind in ("pie", "doughnut") else rnd.choice((1, 2, 3)),
                      count=rnd.choice((4, 5, 6)))  # fmt: skip
        if kind == "scatter":
            rows = tuple([("x", "S1", "S2")] + [(x, (x * 7) % 23 + 3, (x * 5) % 17 + 8)
                                                for x in (1, 2.5, 4, 7, 9)])  # fmt: skip
        width, height = rnd.choice(sizes)
        args: dict[str, Any] = {"width": width, "height": height,
                                "legend": rnd.choice(("bottom", "right", "auto"))}  # fmt: skip
        placed: dict[str, dict[str, Any]] = {}
        which = rnd.choice(("plot", "plot", "title", "legend", "plot+legend", "plot+title"))
        if "plot" in which:
            x, y = rnd.choice((0.05, 0.1, 0.15)), rnd.choice((0.12, 0.18, 0.22))
            w, h = rnd.choice((0.55, 0.65, 0.75)), rnd.choice((0.5, 0.6, 0.66))
            plot = {"target": rnd.choice(("inner", "outer")), "x": "edge", "y": "edge",
                    "xv": x, "yv": y, "wv": w, "hv": h}  # fmt: skip
            if k % 7 == 3:  # right and bottom edges
                plot.update(w="edge", h="edge", wv=round(x + w, 4), hv=round(y + h, 4))
            if k % 11 == 5:  # by offsets from the automatic place
                plot.update(x="factor", y="factor", xv=0.04, yv=-0.03, wv=0.8, hv=0.75)
            placed["plot"] = plot
        if "title" in which:
            placed["title"] = ({"x": "edge", "y": "edge", "xv": rnd.choice((0.05, 0.3)),
                                "yv": rnd.choice((0.02, 0.05))} if k % 3 else
                               {"x": "factor", "y": "factor", "xv": 0.1, "yv": 0.03})  # fmt: skip
        if "legend" in which:
            args["legend"] = rnd.choice(("bottom", "right"))  # one series has none by default
            placed["legend"] = {"x": "edge", "y": "edge", "xv": rnd.choice((0.72, 0.78)),
                                "yv": rnd.choice((0.25, 0.4)), "wv": 0.2, "hv": 0.3}  # fmt: skip
        fonts = {} if k % 2 else {
            el: (float(rnd.choice((8, 9, 10, 11, 12))), rnd.choice(FACES))
            for el in ("category", "value", "legend", "title")}  # fmt: skip
        out.append(Case(f"manual_{k}", "manual", kind, rows, args, fonts, placed=placed))
    scatter = tuple([("x", "S1", "S2")] + [(x, (x * 7) % 23 + 3, (x * 5) % 17 + 8)
                                           for x in (1, 2.5, 4, 7, 9)])  # fmt: skip
    for k in range(16):  # scatter plots at edges, and plots of every kind by offsets
        kind = "scatter" if k < 8 else ("column", "bar", "line", "pie")[k % 4]
        rows = scatter if kind == "scatter" else _table(series=1 if kind == "pie" else 2)
        width, height = sizes[k % 4]
        if kind == "scatter":
            plot = {"target": ("inner", "outer")[k % 2], "x": "edge", "y": "edge",
                    "xv": (0.08, 0.12)[k // 2 % 2], "yv": 0.15, "wv": (0.6, 0.75)[k // 4 % 2],
                    "hv": 0.6}  # fmt: skip
        else:
            plot = {"target": ("inner", "outer")[k % 2], "x": "factor", "y": "factor",
                    "xv": (0.03, -0.04, 0.06, 0.0)[k % 4], "yv": (0.05, -0.02)[k // 4 % 2],
                    "wv": (0.7, 0.85)[k // 2 % 2], "hv": (0.65, 0.8)[k // 3 % 2]}  # fmt: skip
        out.append(Case(f"manual_more_{k}", "manual", kind, rows,
                        {"width": width, "height": height, "legend": "right"},
                        placed={"plot": plot}))  # fmt: skip
    return out


def _radar_text() -> list[Case]:
    """Radar charts whose labels' places the windows show: faces, sizes and category counts."""
    rnd = random.Random(20261226)
    out = []
    for k in range(12):
        count = (3, 4, 5, 6, 7, 8, 10, 12)[k % 8]
        fonts = {
            "category": (float(rnd.choice((8, 9, 10, 11, 12, 14))), FACES[k % len(FACES)]),
            "value": (float(rnd.choice((8, 9, 10, 11, 12))), FACES[(k * 5 + 2) % len(FACES)]),
        }
        out.append(Case(f"radar_text_{k}", "radar_text", "radar",
                        _table(rnd.choice((1, 2)), count),
                        {"legend": "right", "width": rnd.choice((360, 420, 480)),
                         "height": rnd.choice((260, 300))}, fonts))  # fmt: skip
    return out


def _radar_held() -> list[Case]:
    """Radar charts held out from the labels' rules: faces, sizes, counts, an axis deleted."""
    rnd = random.Random(20261227)
    out = []
    for k in range(12):
        count = rnd.choice((3, 5, 6, 7, 9, 11))
        fonts = {"category": (float(rnd.choice((8, 9, 10, 11, 12, 13))), rnd.choice(FACES)),
                 "value": (float(rnd.choice((8, 9, 10, 11, 12))), rnd.choice(FACES))}  # fmt: skip
        args: dict[str, Any] = {"legend": rnd.choice(("right", "bottom", None)),
                                "width": rnd.choice((320, 400, 460)),
                                "height": rnd.choice((240, 280, 320))}  # fmt: skip
        deleted = {1: ("valAx",), 3: ("catAx",)}.get(k % 4, ())
        out.append(Case(f"radar_held_{k}", "radar_held", "radar",
                        _table(rnd.choice((1, 2, 3)), count), args, fonts,
                        deleted=deleted))  # fmt: skip
    return out


def _ellipsis() -> list[Case]:
    """Category labels far too long for their band, at six chart heights and two sizes.

    Where Excel cuts a label turned 45 degrees with an ellipsis.
    """
    words = ("Northern", "regional", "distribution", "center", "operations", "and", "logistics",
             "services", "for", "wholesale", "customers", "overseas")  # fmt: skip
    out = []
    for k, (height, size) in enumerate((h, z) for z in (9.0, 11.0)
                                       for h in (200, 240, 280, 320, 360, 420)):  # fmt: skip
        names = [" ".join(words[(j * 3) % 5 : (j * 3) % 5 + 9]) for j in range(8)]
        out.append(Case(f"ellipsis_{k}", "ellipsis", "column",
                        _table(series=1, count=8, label=lambda j, n=names: n[j]),
                        {"width": 360, "height": height}, {"category": (size, None)}))  # fmt: skip
    return out


def _dates(start: dt.date, gap: str, count: int, rnd: random.Random) -> list[dt.date]:
    """``count`` dates from ``start``: every day, weekday, week, month, quarter or year, or by
    gaps of 1 to 9 days."""
    if gap in ("monthly", "quarterly", "yearly"):
        step = {"monthly": 1, "quarterly": 3, "yearly": 12}[gap]
        months = [start.year * 12 + start.month - 1 + step * k for k in range(count)]
        return [
            dt.date(
                m // 12, m % 12 + 1, min(start.day, calendar.monthrange(m // 12, m % 12 + 1)[1])
            )
            for m in months
        ]
    out, day = [], start
    while len(out) < count:
        if gap != "weekdays" or day.weekday() < 5:
            out.append(day)
        days = {"daily": 1, "weekdays": 1, "weekly": 7}.get(gap) or rnd.choice((1, 2, 3, 5, 9))
        day += dt.timedelta(days=days)
    return out


def _dated(
    dates: Sequence[Any], series: int, rnd: random.Random, stock: bool = False
) -> tuple[tuple[Any, ...], ...]:
    """A table over ``dates``: random values, a stock chart's high, low and close in order."""
    rows: list[tuple[Any, ...]] = [("Date", *(f"S{s + 1}" for s in range(series)))]
    for day in dates:
        if stock:
            low, close, high = sorted(round(rnd.uniform(20, 80), 1) for _ in range(3))
            rows.append((day, high, low, close))
        else:
            rows.append((day, *(round(rnd.uniform(5, 95), 1) for _ in range(series))))
    return tuple(rows)


DATE_FORMATS = ("mmm-yy", "d-mmm", "yyyy", "m/d/yy", "dd/mm/yyyy", "mmm yyyy", "yyyy-mm-dd")
DATE_GAPS = ("daily", "daily", "weekdays", "weekly", "monthly", "monthly", "quarterly", "yearly",
             "irregular")  # fmt: skip


def _own_format(code: str) -> tuple[str, str]:
    """The edit giving a category axis a number format of its own (xlcraft writes none)."""
    return (
        r"(?s)(<c:(?:date|cat)Ax>.*?)<c:numFmt [^>]*/>",
        rf'\g<1><c:numFmt formatCode="{code}" sourceLinked="0"/>',
    )


def _date_axes() -> list[Case]:
    """Charts over dates, at random: their kinds, gaps, lengths, sizes, fonts and formats."""
    rnd = random.Random(20261225)
    out = []
    for k in range(150):
        kind = ("column", "line", "area", "stock", "line", "column")[k % 6]
        gap = rnd.choice(DATE_GAPS)
        count = rnd.choice((3, 5, 7, 10, 14, 19, 26, 35, 48, 65, 85))
        if gap in ("quarterly", "yearly"):
            count = min(count, 40)
        start = dt.date(
            rnd.choice((1998, 2016, 2021, 2024)), rnd.randint(1, 12), rnd.randint(1, 28)
        )
        series = 3 if kind == "stock" else rnd.choice((1, 1, 2))
        args: dict[str, Any] = {"width": rnd.choice((280, 330, 390, 450, 510, 590)),
                                "height": rnd.choice((190, 230, 280, 330))}  # fmt: skip
        if rnd.random() < 0.3:
            args["legend"] = rnd.choice(("right", "top", None))
        if rnd.random() < 0.2:
            args["title"] = None
        if kind in ("column", "area") and series > 1 and rnd.random() < 0.4:
            args["grouping"] = "stacked"
        edits = (_own_format(rnd.choice(DATE_FORMATS)),) if rnd.random() < 0.5 else ()
        fonts: dict[str, tuple[float, str | None]] = {}
        if rnd.random() < 0.6:
            for element in ("category", "value"):
                fonts[element] = (float(rnd.choice((8, 9, 10, 11, 12, 13, 14))), rnd.choice(FACES))
        out.append(Case(f"dates_{k}", "dates", kind,
                        _dated(_dates(start, gap, count, rnd), series, rnd, kind == "stock"),
                        args, fonts, edits=edits))  # fmt: skip
    return out


_TO_TEXT_AXIS = (
    (r"<c:dateAx>", "<c:catAx>"),
    (r"</c:dateAx>", "</c:catAx>"),
    (r'<c:lblOffset val="100"/><c:baseTimeUnit val="\w+"/>',
     '<c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>'),
)  # fmt: skip
"""A date axis written as a text axis (``catAx``) over the same dates."""
_TO_DATE_AXIS = (
    (r"<c:catAx>", "<c:dateAx>"),
    (r"</c:catAx>", "</c:dateAx>"),
    (r'<c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>',
     '<c:lblOffset val="100"/><c:baseTimeUnit val="days"/>'),
)  # fmt: skip
"""A text axis written as a date axis."""
_FORCED = (r'<c:auto val="1"/>', '<c:auto val="0"/>')
"""The axis's type stated, not worked out from its cells."""


def _date_axis_settings() -> list[Case]:
    """What a file may say of a date axis: its type, its units, its format, its dates' order."""
    rnd = random.Random(20261226)
    out: list[Case] = []

    def add(
        name: str,
        dates: Sequence[Any],
        edits: tuple[tuple[str, str], ...] = (),
        kind: str = "column",
        args: dict[str, Any] | None = None,
        **more: Any,
    ) -> None:
        out.append(Case(f"dates_axis_{name}", "dates_axis", kind,
                        _dated(dates, 1, rnd), args or {}, edits=edits, **more))  # fmt: skip

    def unit(base: str | None = None, major: tuple[int, str] | None = None) -> tuple[str, str]:
        text = f'<c:baseTimeUnit val="{base}"/>' if base else ""
        if major is not None:
            text += f'<c:majorUnit val="{major[0]}"/><c:majorTimeUnit val="{major[1]}"/>'
        return r'<c:baseTimeUnit val="\w+"/>', text

    day = dt.date(2024, 3, 11)
    daily, monthly = _dates(day, "daily", 20, rnd), _dates(day, "monthly", 14, rnd)
    hundred, years = _dates(day, "daily", 85, rnd), _dates(day, "yearly", 9, rnd)
    add("forced_daily", daily, (_FORCED,))
    add("forced_monthly", monthly, (_FORCED,))
    add("text_daily", daily, _TO_TEXT_AXIS)
    add("text_monthly", monthly, _TO_TEXT_AXIS)
    add("text_forced_daily", daily, (*_TO_TEXT_AXIS, _FORCED))
    add("text_forced_monthly", monthly, (*_TO_TEXT_AXIS, _FORCED))
    numbers = [45, 47, 48, 52, 60, 61]
    add("numbers", numbers, _TO_DATE_AXIS)
    add("numbers_forced", numbers, (*_TO_DATE_AXIS, _FORCED))
    names = ["North", "South", "East", "West"]
    add("names", names, _TO_DATE_AXIS)
    add("names_forced", names, (*_TO_DATE_AXIS, _FORCED))
    for name, dates, base in (("daily_as_months", hundred, "months"),
                              ("monthly_as_days", monthly, "days"),
                              ("monthly_as_years", monthly, "years"),
                              ("yearly_as_months", years, "months"),
                              ("monthly_unstated", monthly, None),
                              ("yearly_unstated", years, None)):  # fmt: skip
        add(f"base_{name}", dates, (unit(base),))
        add(f"base_{name}_forced", dates, (unit(base), _FORCED))
    for number, scale in ((14, "days"), (10, "days"), (3, "days"), (1, "months"), (2, "months")):
        add(f"major_{number}_{scale}", hundred, (unit("days", (number, scale)),))
    for number, scale in ((3, "months"), (1, "years"), (5, "months"), (1, "months")):
        add(f"major_monthly_{number}_{scale}", monthly, (unit("months", (number, scale)),))
    add("format_own_short", daily, (_own_format("m/d/yyyy"),))
    add("format_own_general", daily, (_own_format("General"),))
    add("format_cells", daily, cell_format="d mmm")
    add("format_cells_short", daily, cell_format="m/d/yyyy")
    mixed = [daily[k] for k in (5, 0, 9, 3, 14, 7, 1)]
    add("unsorted", mixed, kind="line")
    add("unsorted_area", mixed, kind="area")
    add("repeated", [daily[k] for k in (0, 0, 1, 4, 4, 4, 9)], kind="line")
    ends = _dates(dt.date(2024, 1, 31), "monthly", 9, rnd)
    add("month_ends", ends, args={"width": 520})
    add("month_ends_text", ends, (unit("days"),), args={"width": 520})
    add("blank", [*daily[:4], None, *daily[5:9]])
    add("one", daily[:1])
    add("two_far", [dt.date(2001, 5, 4), dt.date(2024, 3, 11)])
    ticks = r'<c:majorTickMark val="out"/>'
    for mark in ("cross", "in", "none"):
        add(f"ticks_{mark}", monthly, ((ticks, f'<c:majorTickMark val="{mark}"/>'),))
    mid = (r'<c:crossBetween val="between"/>', '<c:crossBetween val="midCat"/>')
    add("mid", monthly, (mid,), kind="line")
    add("mid_daily", hundred, (mid,), kind="line")
    add("mid_level", daily[:5], (mid,), kind="line")
    bounds = (r'<c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>',
              '<c:orientation val="minMax"/><c:max val="45375"/><c:min val="45365"/></c:scaling>'
              '<c:delete val="0"/><c:axPos val="b"/>')  # fmt: skip
    add("bounds", daily, (bounds,))
    add("bounds_line", daily, (bounds,), kind="line")
    for gap, count in (("daily", 12), ("daily", 60), ("monthly", 10), ("monthly", 40),
                       ("yearly", 8), ("weekly", 30)):  # fmt: skip
        add(f"bar_{gap}" + ("" if count < 30 else "_long"), _dates(day, gap, count, rnd),
            kind="bar")  # fmt: skip
    edge = {"x": "edge", "y": "edge", "xv": 0.14, "yv": 0.2, "wv": 0.78, "hv": 0.55}
    for name, dates, kind in (
        ("daily", daily, "column"),
        ("monthly", monthly, "line"),
        ("hundred", hundred, "area"),
        ("yearly", years, "column"),
    ):
        for target in ("inner", "outer"):
            placed = {"plot": {"target": target, **edge}}
            add(f"placed_{name}_{target}", dates, kind=kind, placed=placed)
    return out


def _dates_more() -> list[Case]:
    """Date axes near where Excel changes its mind, and longer than the others' (exploratory)."""
    rnd = random.Random(20261227)
    out = []
    for k in range(24):  # days over years: the units past two months
        dates = _dates(dt.date(2009 + k % 5, 1 + k % 12, 1 + k), "irregular", 3, rnd)
        dates.append(
            dates[-1] + dt.timedelta(days=(500, 800, 1100, 1500, 2200, 3300, 5000, 9000)[k % 8])
        )
        args = {"width": (300, 420, 560)[k // 8], "height": 230}
        fonts = {"category": (float((9, 12)[k % 2]), None)}
        out.append(Case(f"dates_more_span_{k}", "dates_more", "line", _dated(dates, 1, rnd), args,
                        fonts))  # fmt: skip
    for k in range(24):  # days or months: about 2.4 label widths a month
        size, code = float((8, 9, 10, 12)[k % 4]), ("m/d/yy", "mmm-yy", "yyyy-mm-dd")[k % 3]
        width = (290, 370, 450, 530)[k // 6]
        start = dt.date(2023, 1 + k % 12, 5)
        # digits about half their size wide, so many days that a month takes 2 to 2.8 labels
        label = 0.5 * size * len({"m/d/yy": "1/11/24", "mmm-yy": "Mar-24"}.get(code, code))
        count = round(31 * (width - 35) / (label * (2.0 + 0.8 * (k % 6) / 5)))
        out.append(Case(f"dates_more_switch_{k}", "dates_more", "line",
                        _dated([start + dt.timedelta(days=d)
                                for d in (*range(0, count - 1, 3), count - 1, count)], 1, rnd),
                        {"width": width, "height": 230}, {"category": (size, None)},
                        edits=(_own_format(code),)))  # fmt: skip
    written = _own_format("dddd, mmmm d, yyyy")
    out += [
        Case(f"dates_more_long_{k}", "dates_more", "column",
             _dated(_dates(dt.date(2024, 9, 1), ("monthly", "daily")[k % 2], 12, rnd), 1, rnd),
             {"width": 380, "height": (200, 260, 320, 400)[k // 2]}, edits=(written,))
        for k in range(8)  # labels written out, at four heights
    ]  # fmt: skip
    return out


def _dates_held() -> list[Case]:
    """Charts over dates held out from the rules the other groups corrected.

    Months and years not begun on their first day, days over years, and axes whose type Excel
    works out: a text axis on automatic, and what openpyxl and XlsxWriter write over dates.
    """
    rnd = random.Random(20261228)
    out = []
    for k in range(70):
        kind = ("line", "column", "area", "column", "stock")[k % 5]
        gap = rnd.choice(("monthly", "quarterly", "yearly", "daily", "irregular", "years of days"))
        count = rnd.choice((5, 6, 8, 11, 16, 23, 33, 50, 70))
        if gap in ("quarterly", "yearly"):
            count = min(count, 36)
        start = dt.date(
            rnd.choice((2003, 2012, 2020, 2023)), rnd.randint(1, 12), rnd.randint(2, 28)
        )
        if gap == "years of days":
            dates = _dates(start, "irregular", 6, rnd)
            dates.append(dates[0] + dt.timedelta(days=rnd.randint(400, 4000)))
        else:
            dates = _dates(start, gap, count, rnd)
        edits: tuple[tuple[str, str], ...] = ()
        if rnd.random() < 0.4:
            edits = (_own_format(rnd.choice(DATE_FORMATS)),)
        if rnd.random() < 0.5:
            edits = (*edits, *_TO_TEXT_AXIS)
        fonts: dict[str, tuple[float, str | None]] = {}
        if rnd.random() < 0.5:
            for element in ("category", "value"):
                fonts[element] = (float(rnd.choice((8, 9, 10, 11, 12, 14))), rnd.choice(FACES))
        series = 3 if kind == "stock" else rnd.choice((1, 2))
        out.append(Case(f"dates_held_{k}", "dates_held", kind,
                        _dated(dates, series, rnd, kind == "stock"),
                        {"width": rnd.choice((300, 360, 430, 540)),
                         "height": rnd.choice((210, 250, 310))}, fonts, edits=edits))  # fmt: skip
    day = dt.date(2024, 3, 11)
    for name, dates in (("daily", _dates(day, "daily", 20, rnd)),
                        ("monthly", _dates(day, "monthly", 14, rnd)),
                        ("gaps", _dates(day, "irregular", 9, rnd))):  # fmt: skip
        out += [
            Case(f"dates_held_{writer}_{kind}_{name}", "dates_held", kind,
                 _dated(dates, 2, rnd), writer=writer)
            for writer in ("openpyxl", "xlsxwriter")
            for kind in ("column", "line")
        ]  # fmt: skip
        out.append(Case(f"dates_held_openpyxl_shown_{name}", "dates_held", "column",
                        _dated(dates, 2, rnd), {"shown": True}, writer="openpyxl"))  # fmt: skip
    unstated = (r'<c:auto val="1"/>', "")
    daily = _dates(day, "daily", 20, rnd)
    for name, rows, edits in (
        ("unstated_date", _dated(daily, 2, rnd), (unstated,)),
        ("unstated_text", _dated(daily, 2, rnd), (*_TO_TEXT_AXIS, unstated)),
        ("forced_text_own", _dated(daily, 2, rnd), (*_TO_TEXT_AXIS, _FORCED, _own_format("d-mmm"))),
        ("numbers_auto", _dated(daily, 2, rnd), ()),
        ("numbers_forced", _dated(daily, 2, rnd), (_FORCED,)),
        ("numbers_own", _dated(daily, 2, rnd), (_own_format("d-mmm"),)),
        ("times", tuple((n if k else "", *rest) for k, (n, *rest) in enumerate(
            _dated([dt.time(9), dt.time(12), dt.time(15), dt.time(18)], 2, rnd))), ()),
        ("some_text", _dated([*daily[:3], "later", *daily[4:7]], 2, rnd), ()),
    ):  # fmt: skip
        plain = "General" if name.startswith("numbers") else None
        out.append(Case(f"dates_held_{name}", "dates_held", "column", rows, edits=edits,
                        format_after=plain))  # fmt: skip
    return out


GROUPS = ("kinds", "fonts", "stacked", "labels", "categories", "scales", "writers", "axis_titles",
          "writers_titled", "area", "doughnut", "radar", "stock", "skipped", "turned",
          "horizontal", "manual", "radar_text", "ellipsis", "radar_held", "dates",
          "dates_axis", "dates_more", "dates_held")  # fmt: skip
DATED = ("dates", "dates_axis", "dates_more", "dates_held")
DATED_POINTS = 3
"""The points read of each series of a chart over dates."""
AREA_TO_STOCK = ("area", "doughnut", "radar", "stock")


def cases() -> list[Case]:
    """Every case, in :data:`GROUPS` order."""
    return [*_kinds(), *_fonts(), *_stacked(), *_labels(), *_categories(), *_scales(),
            *_writers(), *_axis_titles(), *_writers_titled(), *_area_to_stock(),
            *_label_bands(), *_horizontal(), *_manual(), *_radar_text(),
            *_ellipsis(), *_radar_held(), *_date_axes(), *_date_axis_settings(),
            *_dates_more(), *_dates_held()]  # fmt: skip


def workbooks() -> list[tuple[str, list[Case]]]:
    """The workbooks and their cases, sheet ``c<k>`` holding a workbook's ``k``-th case."""
    found = cases()
    later = ("axis_titles", *AREA_TO_STOCK, "skipped", "turned", "horizontal", "manual",
             "radar_text", "ellipsis", "radar_held", *DATED)  # fmt: skip
    made = [c for c in found if c.writer == "xlcraft" and c.group not in later]
    out = [(f"charts_{k // CHUNK}.xlsx", made[k : k + CHUNK]) for k in range(0, len(made), CHUNK)]
    titled = [c for c in found if c.group == "axis_titles"]
    out += [
        (f"charts_titles_{k // CHUNK}.xlsx", titled[k : k + CHUNK])
        for k in range(0, len(titled), CHUNK)
    ]
    out += [
        (f"charts_{writer}.xlsx", [c for c in found if c.writer == writer and c.group == "writers"])
        for writer in ("openpyxl", "xlsxwriter")
    ]
    out.append(("charts_openpyxl_titles.xlsx", [c for c in found if c.group == "writers_titled"]))
    kinds = [c for c in found if c.group in AREA_TO_STOCK]
    out += [(f"charts_kinds_{k // CHUNK}.xlsx", kinds[k : k + CHUNK])
            for k in range(0, len(kinds), CHUNK)]  # fmt: skip
    bands = [c for c in found if c.group in ("skipped", "turned")]
    out += [(f"charts_bands_{k // CHUNK}.xlsx", bands[k : k + CHUNK])
            for k in range(0, len(bands), CHUNK)]  # fmt: skip
    out.append(("charts_horizontal.xlsx", [c for c in found if c.group == "horizontal"]))
    out.append(("charts_radar_text.xlsx", [c for c in found if c.group == "radar_text"]))
    out.append(("charts_ellipsis.xlsx", [c for c in found if c.group == "ellipsis"]))
    out.append(("charts_radar_held.xlsx", [c for c in found if c.group == "radar_held"]))
    placed = [c for c in found if c.group == "manual"]
    out += [(f"charts_manual_{k // CHUNK}.xlsx", placed[k : k + CHUNK])
            for k in range(0, len(placed), CHUNK)]  # fmt: skip
    for group in DATED:
        dated = [c for c in found if c.group == group and c.writer == "xlcraft"]
        out += [(f"charts_{group}_{k // CHUNK}.xlsx", dated[k : k + CHUNK])
                for k in range(0, len(dated), CHUNK)]  # fmt: skip
        for writer in ("openpyxl", "xlsxwriter"):
            written = [c for c in found if c.group == group and c.writer == writer]
            if written:
                out.append((f"charts_{group}_{writer}.xlsx", written))
    return out


# Building ------------------------------------------------------------------------------------


def build(folder: Path) -> list[Path]:
    """Every workbook into ``folder``, with fixed zip times and document dates.

    xlcraft numbers a chart's axes afresh each time, so a rebuild differs: the workbooks the
    captures read are the ones committed in ``tests/captures/charts/``.
    """
    from capture.job import fixed_copy

    folder.mkdir(parents=True, exist_ok=True)
    written = []
    for name, part in workbooks():
        with tempfile.TemporaryDirectory() as tmp:
            raw = Path(tmp) / name
            {"openpyxl": _openpyxl, "xlsxwriter": _xlsxwriter}.get(part[0].writer, _xlcraft)(
                part, raw
            )
            if part[0].writer == "xlcraft":
                _fonts_written(raw, part)
            if any(c.placed for c in part):
                _layouts_written(raw, part)
            if any(c.deleted for c in part):
                _deletions_written(raw, part)
            if any(c.edits for c in part):
                _edits_written(raw, part)
            _without_author(raw)
            fixed_copy(raw, folder / name)
        written.append(folder / name)
    return written


def _without_author(path: Path) -> None:
    """The workbook without a ``lastModifiedBy`` (XlsxWriter writes one, empty)."""
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename == "docProps/core.xml":
                data = re.sub(rb"<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>|<cp:lastModifiedBy/>",
                              b"", data)  # fmt: skip
            z.writestr(info, data)


def _last(rows: tuple[tuple[Any, ...], ...]) -> str:
    return f"{chr(64 + len(rows[0]))}{len(rows)}"


def _xlcraft(part: list[Case], path: Path) -> None:
    import xlcraft

    wb = xlcraft.new(platform="windows")
    wb.rename_sheet("Sheet1", "c0")
    for k, case in enumerate(part):
        ws = wb["c0"] if k == 0 else wb.create_sheet(f"c{k}")
        ws.set_values("A1", [list(r) for r in case.rows])
        if case.cell_format is not None:
            ws.format(f"A2:A{len(case.rows)}", number_format=case.cell_format)
        ws.add_chart("E2", case.kind, f"A1:{_last(case.rows)}", **case.args)
        if case.format_after is not None:
            ws.format(f"A2:A{len(case.rows)}", number_format=case.format_after)
    wb.save(path)


_TAGS = {"title": r"<c:title>.*?</c:title>", "category": r"<c:(catAx|dateAx)>.*?</c:\1>",
         "value": r"<c:valAx>.*?</c:valAx>", "legend": r"<c:legend>.*?</c:legend>",
         "label": r"<c:dLbls>.*?</c:dLbls>",
         "axis_title": r"<c:(?:catAx|valAx)>.*?</c:(?:catAx|valAx)>"}  # fmt: skip


def _fonts_written(path: Path, part: list[Case]) -> None:
    """Each case's fonts written into its chart's elements' own text properties (``sz``, and
    ``latin`` for a face); a scatter chart's X axis is its bottom value axis."""
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    by_part = {f"xl/charts/chart{k + 1}.xml": c for k, c in enumerate(part)}
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            case = by_part.get(info.filename)
            text = data.decode("utf-8")
            for element, (size, face) in (case.fonts if case else {}).items():

                def sub(m: re.Match[str], size: float = size, face: str | None = face) -> str:
                    found = re.sub(r'sz="\d+"', f'sz="{round(size * 100)}"', m.group(0))
                    if face is None:
                        return found
                    return found.replace('typeface="+mn-lt"', f'typeface="{face}"')

                tag = _TAGS[element]
                if element == "axis_title":  # only the axes' titles, not their labels

                    def sub(m: re.Match[str], inner: Any = sub) -> str:
                        return re.sub(_TAGS["title"], inner, m.group(0), flags=re.S)

                if case is not None and case.kind == "scatter" and element in ("category", "value"):
                    axes = re.findall(_TAGS["value"], text, flags=re.S)
                    bottom = element == "category"
                    tag = re.escape(next(a for a in axes if ('<c:axPos val="b"/>' in a) == bottom))
                text = re.sub(tag, sub, text, flags=re.S)
            z.writestr(info, text.encode("utf-8") if case else data)


def _layout_xml(values: dict[str, Any], plot: bool) -> str:
    """``c:layout`` as Excel writes it: the target (a plot's), the modes, then the fractions."""
    parts = [f'<c:layoutTarget val="{values["target"]}"/>'] if plot and "target" in values else []
    parts += [f'<c:{name}Mode val="{values[name]}"/>' for name in ("x", "y", "w", "h")
              if name in values and isinstance(values[name], str)]  # fmt: skip
    parts += [f'<c:{name} val="{values[name + "v"]!r}"/>' for name in ("x", "y", "w", "h")
              if name + "v" in values]  # fmt: skip
    return "<c:layout><c:manualLayout>" + "".join(parts) + "</c:manualLayout></c:layout>"


def _deletions_written(path: Path, part: list[Case]) -> None:
    """Each case's ``deleted`` axes: their ``c:delete`` set to 1, as Excel writes it."""
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    by_part = {f"xl/charts/chart{k + 1}.xml": c for k, c in enumerate(part)}
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            case = by_part.get(info.filename)
            text = data.decode("utf-8") if case and case.deleted else None
            for axis in case.deleted if case else ():
                assert text is not None
                start = text.index(f"<c:{axis}>")
                end = text.index(f"</c:{axis}>", start)
                inner = text[start:end].replace('<c:delete val="0"/>', '<c:delete val="1"/>', 1)
                assert inner != text[start:end], axis
                text = text[:start] + inner + text[end:]
            z.writestr(info, text.encode("utf-8") if text is not None else data)


def _edits_written(path: Path, part: list[Case]) -> None:
    """Each case's ``edits`` made in its chart part."""
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    by_part = {f"xl/charts/chart{k + 1}.xml": c for k, c in enumerate(part)}
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            case = by_part.get(info.filename)
            for pattern, new in case.edits if case else ():
                text, made = re.subn(pattern, new, data.decode("utf-8"), count=1)
                assert made, (case.name if case else "", pattern)
                data = text.encode("utf-8")
            z.writestr(info, data)


def _layouts_written(path: Path, part: list[Case]) -> None:
    """Each case's elements placed by hand: the plot area's empty ``c:layout`` filled, and a
    layout put before the title's and the legend's ``c:overlay``, where Excel writes them."""
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    by_part = {f"xl/charts/chart{k + 1}.xml": c for k, c in enumerate(part)}
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            case = by_part.get(info.filename)
            if case is None or not case.placed:
                z.writestr(info, data)
                continue
            text = data.decode("utf-8")
            for element, values in case.placed.items():
                if element == "plot":
                    assert "<c:plotArea><c:layout/>" in text
                    text = text.replace("<c:plotArea><c:layout/>",
                                        "<c:plotArea>" + _layout_xml(values, True), 1)  # fmt: skip
                    continue
                start = text.index(f"<c:{element}>")
                at = text.index("<c:overlay", start)
                assert "<c:layout" not in text[start:at]
                text = text[:at] + _layout_xml(values, False) + text[at:]
            z.writestr(info, text.encode("utf-8"))


def _openpyxl(part: list[Case], path: Path) -> None:
    import openpyxl
    from openpyxl.chart import BarChart, LineChart, PieChart, Reference, ScatterChart, Series

    wb = openpyxl.Workbook()
    for k, case in enumerate(part):
        ws = wb.active if k == 0 else wb.create_sheet()
        ws.title = f"c{k}"
        for row in case.rows:
            ws.append(list(row))
        n, columns = len(case.rows), len(case.rows[0])
        if case.kind == "scatter":
            chart: Any = ScatterChart()
            xs = Reference(ws, min_col=1, min_row=2, max_row=n)
            for col in range(2, columns + 1):
                values = Reference(ws, min_col=col, min_row=1, max_row=n)
                chart.series.append(Series(values, xs, title_from_data=True))
        else:
            chart = {"column": BarChart, "bar": BarChart, "line": LineChart, "pie": PieChart}[
                case.kind
            ]()
            if case.kind == "bar":
                chart.type = "bar"
            data = Reference(ws, min_col=2, min_row=1, max_col=columns, max_row=n)
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=n))
        if case.args.get("shown"):  # its axes written shown, where it leaves c:delete out
            chart.x_axis.delete = chart.y_axis.delete = False
        if "title" in case.args:
            chart.title = case.args["title"]  # written without c:overlay
        if "legend" in case.args and case.args["legend"] is None:
            chart.legend = None
        ws.add_chart(chart, "E2")
    wb.save(path)


def _xlsxwriter(part: list[Case], path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path), {"default_date_format": "m/d/yyyy"})
    for k, case in enumerate(part):
        ws = wb.add_worksheet(f"c{k}")
        for r, row in enumerate(case.rows):
            ws.write_row(r, 0, list(row))
        n, columns = len(case.rows), len(case.rows[0])
        kind = {"column": ("column", None), "bar": ("bar", None), "line": ("line", None),
                "pie": ("pie", None), "scatter": ("scatter", None)}[case.kind]  # fmt: skip
        chart = wb.add_chart({"type": kind[0]})
        for col in range(1, columns):
            series: dict[str, Any] = {
                "name": [f"c{k}", 0, col],
                "values": [f"c{k}", 1, col, n - 1, col],
                "categories": [f"c{k}", 1, 0, n - 1, 0],
            }
            chart.add_series(series)
        ws.insert_chart("E2", chart)
    wb.close()


# Reading -------------------------------------------------------------------------------------


def run() -> None:
    """Read every committed workbook's charts in Excel for Mac (needs Excel)."""
    from capture.screen.session import CONTAINER, ExcelSession, environment

    edition = os.environ.get("EXCEL_EDITION")
    if not edition:
        raise SystemExit("state the Excel edition (Excel > About Excel) in EXCEL_EDITION")
    found = environment(edition)
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    folder = CONTAINER / "sheetmosaic-capture"
    folder.mkdir(parents=True, exist_ok=True)
    rows: list[tuple[str, str, str]] = []
    for name, part in workbooks():
        path = folder / f"{os.getpid()}_{name}"
        shutil.copyfile(FILES / name, path)
        try:
            with ExcelSession(path, evidence=BUILD_DIR / "evidence") as session:
                for k, case in enumerate(part):
                    series, points = _counts(case)
                    for key, value in session.read_chart(f"c{k}", series, points):
                        if key != "category.dates" or case.group in DATED:
                            rows.append((case.name, key, value))
        finally:
            path.unlink(missing_ok=True)
    head = ["# platform: mac"] + [
        f"# {key}: {found[key]}"
        for key in ("excel", "build", "edition", "channel", "macos", "date")
        if key in found
    ]
    regional = regional_settings()
    if regional is not None:
        head.append(f"# locale: {regional}")
    head.append("# method: Excel's chart object model (AppleScript), the workbooks read unchanged")
    write_parts(BUILD_DIR / "parts.tsv", head, rows)
    write()


def regional_settings() -> str | None:
    """The machine's regional settings, as JSON (``CAPTURE_LOCALE``), where what runs this sets it.

    Excel takes the short date a date axis shows from them.
    """
    value = os.environ.get("CAPTURE_LOCALE")
    return " ".join(value.split()) if value else None


def write(parts: Path | None = None, output: Path = OUTPUT) -> None:
    """Write ``charts.tsv`` from a run's saved parts (no Excel)."""
    parts = parts or BUILD_DIR / "parts.tsv"
    if not parts.exists():
        sys.exit(f"not captured yet: no {parts}")
    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(parts, output)
    print(f"{len(read_capture(output)[1])} charts written to {output}")


def _counts(case: Case) -> tuple[int, int]:
    """How many series and points the case's chart has."""
    if case.kind == "pie":
        return 1, len(case.rows) - 1
    points = len(case.rows) - 1
    return len(case.rows[0]) - 1, min(points, DATED_POINTS) if case.group in DATED else points


def write_parts(output: Path, head: list[str], rows: list[tuple[str, str, str]]) -> None:
    """A capture file: the header lines, then one line a part."""
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("w", encoding="utf-8", newline="\n") as out:
        out.write("\n".join(head) + "\n")
        out.write(
            "# case: the case (capture/charts.py); part: object, area, plot, plot.inside, title, "
            "legend, legend.entry<k>, value, category, value.title, category.title (each a box: "
            "left, top, width, height), "
            "value.scale and category.scale (minimum, maximum, major unit, tick label spacing), "
            "category.dates (a date axis's type, base unit and major unit's scale, the Mac only), "
            "s<i>.p<j> and s<i>.p<j>.label (a point's box and its data label's); ERR where Excel "
            "has no such part\n"
        )
        out.write("# suite: charts\ncase\tpart\tvalue\n")
        for row in rows:
            out.write("\t".join(row) + "\n")
    print(f"{len(rows)} parts written to {output}")


def windows_steps(name: str, part: list[Case]) -> list[dict[str, Any]]:
    """The capture job's steps for one workbook: each chart read, a few windows captured."""
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for k, case in enumerate(part):
        steps.append({"op": "read_chart", "id": case.name, "sheet": f"c{k}", "chart": "Chart 1"})
    for k, case in enumerate(part):
        if case.name in PICTURES:
            steps.append({"op": "view", "sheet": f"c{k}", "select": f"c{k}!A1", "zoom": 100,
                          "scroll_row": 1, "scroll_column": 1})  # fmt: skip
            steps.append({"op": "capture_window", "id": f"shot_{case.name}",
                          "name": f"{case.name}.png"})  # fmt: skip
    steps.append({"op": "close", "save": False})
    return steps


def windows_rows(
    case: str, result: dict[str, Any], points: int | None = None
) -> list[tuple[str, str, str]]:
    """``read_chart``'s result as the parts the Mac's read gives, each series' first ``points``."""
    rows: list[tuple[str, str, str]] = []

    def box(
        key: str, found: Any, names: tuple[str, ...] = ("left", "top", "width", "height")
    ) -> None:
        if not found or any(n not in found for n in names):
            rows.append((case, key, "ERR none"))
            return
        rows.append((case, key, ",".join(repr(found[n]) for n in names)))

    box("area", result.get("chart_area"))
    box("plot", result.get("plot_area"))
    box("plot.inside", result.get("plot_area"),
        ("inside_left", "inside_top", "inside_width", "inside_height"))  # fmt: skip
    box("title", result.get("title"))
    box("legend", result.get("legend"))
    for k, entry in enumerate((result.get("legend") or {}).get("entries") or [], 1):
        box(f"legend.entry{k}", entry)
    seen = set()
    for axis in result.get("axes") or []:
        key = "value" if axis.get("type") == "value" and "value" not in seen else "category"
        seen.add(key)
        box(key, axis)
        scale = [axis.get(n) for n in ("minimum_scale", "maximum_scale", "major_unit")]
        spacing = axis.get("tick_label_spacing")
        text = ",".join(repr(v) for v in scale) + "," + ("" if spacing is None else repr(spacing))
        rows.append((case, f"{key}.scale", text))
        if axis.get("title"):
            box(f"{key}.title", axis["title"])
    for s, series in enumerate(result.get("series") or [], 1):
        found = series.get("points") or []
        for j, point in enumerate(found[:points] if points else found, 1):
            box(f"s{s}.p{j}", point)
            if point.get("data_label"):
                box(f"s{s}.p{j}.label", point["data_label"])
    return rows


def read_capture(path: Path) -> tuple[dict[str, str], dict[str, dict[str, list[float] | None]]]:
    """A capture file's header and its parts, case by case (a part Excel has not: ``None``)."""
    head: dict[str, str] = {}
    found: dict[str, dict[str, list[float] | None]] = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("# "):
            key, _, value = line[2:].partition(": ")
            head.setdefault(key, value)
        elif line and line != "case\tpart\tvalue":
            case, part, value = [*line.split("\t"), ""][:3]
            numbers: list[float] | None
            try:
                numbers = [float(v) if v else float("nan") for v in value.split(",")]
            except ValueError:
                numbers = None
            found.setdefault(case, {})[part] = numbers
    return head, found


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        for path in build(args.folder):
            print(path)
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
