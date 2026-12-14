"""The capture suite ``pivot_styles`` (pivot table styles as Excel draws them), without Excel.

The workbooks read back with their pivot tables where the suite places them, and the two
platforms' captures agree cell for cell in the format Excel displays: the styles' colors and
weights are the same on Excel for Mac and Windows, as table styles' are.
"""

import csv
import gzip

import pytest

pytest.importorskip("openpyxl")

import xlio
from capture import pivot_styles as suite

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "pivot_styles.tsv.gz",
}


def captured(platform):
    with gzip.open(CAPTURES[platform], "rt", encoding="utf-8", newline="") as lines:
        body = (line for line in lines if not line.startswith("# "))
        rows = csv.DictReader(body, delimiter="\t", quoting=csv.QUOTE_NONE)
        return {(r["window"], r["table"], r["cell"]): r for r in rows}


def test_each_window_holds_its_tables_where_the_suite_places_them(tmp_path):
    for window, path in zip(suite.WINDOWS, suite.build(tmp_path), strict=True):
        tables = xlio.open(path)["Sheet"].pivot_tables
        assert [t.style.name for t in tables] == [t.style for t in suite.WINDOWS[window]]
        corners = [t.location.ref.split(":")[0] for t in tables]
        assert corners == [f"{chr(64 + c)}{r}" for r, c in suite.PLACES[: len(tables)]]


@pytest.mark.excel
def test_the_platforms_display_the_same_pivot_styles():
    mac, windows = captured("mac"), captured("windows")
    assert mac.keys() == windows.keys()
    assert len(mac) == sum(len(t) for t in suite.WINDOWS.values()) * suite.BOX[0] * suite.BOX[1]
    on = {"1", "true"}
    for key, ours in mac.items():
        theirs = windows[key]
        assert (ours["fill"], ours["font_color"]) == (theirs["fill"], theirs["font_color"]), key
        assert (ours["bold"] in on) == (theirs["bold"] in on), key
