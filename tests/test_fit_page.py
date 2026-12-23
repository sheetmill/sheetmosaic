"""The HTML page against Excel's window (ARCHITECTURE.md §7.3): ``fit_page``, the page's text as
WebKit draws it, beside ``fit_text``, the same sheet in Excel, on both platforms."""

import re
import statistics
from collections import defaultdict
from pathlib import Path

import pytest

CAPTURES = Path(__file__).parent / "captures"
EXCEL = {"mac": CAPTURES / "fit_text.tsv", "windows": CAPTURES / "windows" / "fit_text.tsv"}
MEDIANS = {
    ("mac", "Aptos Narrow"): {"start": -0.24, "end": 0.25, "baseline": -0.44},
    ("windows", "Aptos Narrow"): {"start": -0.25, "end": 0.12, "baseline": -0.25},
    ("mac", "Times New Roman"): {"start": 0.25, "end": 0.0, "baseline": -0.36},
    ("windows", "Times New Roman"): {"start": 0.0, "end": 0.0, "baseline": 0.0},
    ("mac", "Calibri"): {"start": 0.0, "end": -0.26, "baseline": -0.29},
    ("windows", "Calibri"): {"start": -0.5, "end": 0.25, "baseline": -0.5},
}
"""Section 7.3's figures: the page less Excel, in points."""


def _rows(path):
    lines = [
        r for r in path.read_text(encoding="utf-8").splitlines() if r and not r.startswith("# ")
    ]
    head = lines[0].split("\t")
    return [dict(zip(head, line.split("\t"), strict=True)) for line in lines[1:]]


def _number(value):
    found = re.match(r"-?[\d.]+", value)
    assert found, value
    return float(found.group())


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_page_draws_text_where_excel_does(platform):
    excel = {r["cell"]: r for r in _rows(EXCEL[platform])}
    page = [r for r in _rows(CAPTURES / "fit_page.tsv") if r["platform"] == platform]
    assert {r["cell"] for r in page} == set(excel)
    off = defaultdict(list)
    for ours in page:
        theirs = excel[ours["cell"]]
        face = next(f for f in ("Aptos Narrow", "Times New Roman", "Calibri") if f in ours["name"])
        if theirs["lines"]:  # a wrapped cell: each line's ink, start+length
            assert ours["lines"] == theirs["lines"], ours["cell"]
            for a, b in zip(theirs["line_inks"].split(), ours["line_inks"].split(), strict=True):
                (start, length), (at, long) = (map(float, x.split("+")) for x in (a, b))
                off["lines"] += [at - start, at + long - start - length]
            continue
        for key, part in (("start", "ink_left"), ("end", "ink_right"), ("baseline", "baseline")):
            off[face, key].append(_number(ours[part]) - _number(theirs[part]))
    for (on, face), medians in MEDIANS.items():
        if on == platform:
            for key, median in medians.items():
                assert statistics.median(off[face, key]) == pytest.approx(median, abs=0.011)
    assert max(map(abs, off["lines"])) <= 0.75
