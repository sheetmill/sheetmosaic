"""The capture suite ``pivot_styles`` (pivot table styles as Excel draws them), without Excel.

The workbooks read back with their pivot tables where the suite places them, and the two
platforms' captures agree cell for cell in the format Excel displays: the styles' colors and
weights are the same on Excel for Mac and Windows, as table styles' are.
"""

import collections
import csv
import gzip
import itertools

import pytest

pytest.importorskip("openpyxl")

import xlio
from capture import pivot_styles as suite

import sheetmosaic
from sheetmosaic import CellRange
from tests.capture_report import REPORT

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


WIDTH = {
    "mac": {"thin": 2, "medium": 4, "thick": 6},
    "windows": {"thin": 1, "medium": 2, "thick": 3},
}
"""Device pixels across a line of each weight: two a point on the Mac, four thirds on Windows."""
GRIDLINE = {"mac": "D4D4D4", "windows": "E0E0E0"}
TOLERANCE = 8
"""Per channel, as ``tests/test_table_captures.py``."""
_HEADERS = (
    "the region map gives a header row's row-label cell firstHeaderCell and the column subheading "
    "row firstColumnSubheading with no headerRow beneath them, where Excel draws headerRow "
    "across both header rows; and firstColumn only on an item's line, where Excel draws it down "
    "the whole label column (fill, font and lines)"
)
_TOTAL_COLUMN = (
    "and the column subheading over the grand total column's header, where Excel draws none "
    "(the line below it)"
)
KNOWN: dict[tuple[str, str], tuple[int, str]] = {
    ("presets_1", "fill"): (25, _HEADERS),
    ("presets_1", "font_color"): (11, _HEADERS),
    ("presets_1", "bold"): (28, _HEADERS),
    ("presets_1", "edge"): (43, f"{_HEADERS}, {_TOTAL_COLUMN}"),
    ("presets_2", "fill"): (28, _HEADERS),
    ("presets_2", "font_color"): (20, _HEADERS),
    ("presets_2", "bold"): (20, _HEADERS),
    ("presets_2", "edge"): (33, _HEADERS),
    ("forms", "fill"): (29, _HEADERS),
    ("forms", "font_color"): (19, _HEADERS),
    ("forms", "bold"): (29, _HEADERS),
    ("forms", "edge"): (30, _HEADERS),
    ("flags", "fill"): (16, _HEADERS),
    ("flags", "font_color"): (8, _HEADERS),
    ("flags", "bold"): (16, _HEADERS),
    ("flags", "edge"): (16, _HEADERS),
}
"""Known deviations, the same on both platforms: (window, property) to (count, reason). Each
lies in xlio's region map (``PivotTable.regions``), which this capture shows to leave out
elements beneath the top one."""


def _hex(rgb):
    return "".join(f"{int(part):02X}" for part in rgb.split(","))


def _near(a, b):
    return all(abs(int(a[i : i + 2], 16) - int(b[i : i + 2], 16)) <= TOLERANCE for i in (0, 2, 4))


def _line_matches(side, pixels, platform):
    """Whether the strip across an edge shows ``side``: its ink, the pixels that are neither
    side's fill (each the second pixel from its end) nor the gridline, one run as wide as the
    line's weight in its color; no ink where there is no line, or where the line has a
    neighbor's color or the gridline's."""
    pixels = pixels[1:-1]
    ends = (pixels[0], pixels[-1])
    grid = GRIDLINE[platform]
    ink = [k for k, c in enumerate(pixels)
           if not any(_near(c, e) for e in ends) and not _near(c, grid)]  # fmt: skip
    if side is None:
        return not ink
    color = side.color or "000000"
    if not ink:
        return any(_near(color, e) for e in (*ends, grid))
    runs = 1 + sum(1 for a, b in itertools.pairwise(ink) if b != a + 1)
    inked = all(_near(pixels[k], color) for k in ink)
    if side.style == "double":
        return runs == 2 and inked
    return runs == 1 and len(ink) == WIDTH[platform].get(side.style, -1) and inked


def compared(platform, built):
    """Every measured cell's fill, font color and bold against the layout's, and each edge that
    no text crosses (a side edge beside a cell that shows text is not judged)."""
    from capture import tables

    records = captured(platform)
    differences = collections.defaultdict(list)
    count = collections.Counter()
    for window, path in built.items():
        rendered = sheetmosaic.read(path, sheet="Sheet", ref="A1:Z40").layout("excel")
        borders = rendered.borders
        at = {(c.row, c.column): (i, p) for i, row in enumerate(rendered.rows)
              for p, c in enumerate(row.cells)}  # fmt: skip

        for (w, _, cell), record in ((k, r) for k, r in records.items() if k[0] == window):
            where = CellRange.parse(cell)
            i, p = at[(where.min_row, where.min_col)]
            style = rendered.rows[i].cells[p].display_style
            spec = style.fill_spec
            ours = spec.foreground if spec is not None and spec.kind == "solid" else None
            excel = None if record["pattern"] in ("pattern none", "-4142") else _hex(record["fill"])
            found = {
                "fill": (excel, ours),
                "font_color": (_hex(record["font_color"]), style.font.color or "000000"),
                "bold": (record["bold"] in ("true", "1"), style.font.bold),
            }
            for key, (theirs, mine) in found.items():
                count[key] += 1
                if theirs != mine:
                    differences[(w, key)].append(f"{record['table']} {cell}: {theirs} != {mine}")
            sides = {
                "top": borders.horizontal[i][p] if borders else None,
                "left": borders.vertical[i][p] if borders else None,
                "bottom": borders.horizontal[i + 1][p] if borders else None,
                "right": borders.vertical[i][p + 1] if borders else None,
            }
            for edge, side in sides.items():
                strip = record[f"edge_{edge}"]
                beside = {"left": p - 1, "right": p + 1}.get(edge)
                if not strip or (
                    beside is not None
                    and not (_blank(rendered, i, p) and _blank(rendered, i, beside))
                ):
                    continue
                count["edge"] += 1
                if not _line_matches(side, tables.strip(strip), platform):
                    differences[(w, "edge")].append(f"{record['table']} {cell} {edge}: {side}")
    return count, differences


def _blank(rendered, i, p):
    """Whether the cell shows no text, its own or a neighbor's spilled into it."""
    cells = rendered.rows[i].cells
    return not 0 <= p < len(cells) or (not cells[p].text.strip() and cells[p].source is None)


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    folder = tmp_path_factory.mktemp("pivot_styles")
    return dict(zip(suite.WINDOWS, suite.build(folder), strict=True))


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_every_pivot_table_cell_is_displayed_as_excel_displays_it(platform, built):
    count, differences = compared(platform, built)
    unexpected = {k: v for k, v in differences.items() if k not in KNOWN}
    assert not unexpected, {k: v[:5] for k, v in unexpected.items()}
    counts = {key: len(differences.get(key, [])) for key in KNOWN}
    assert counts == {key: n for key, (n, _) in KNOWN.items()}
    REPORT[f"pivot_styles ({platform})"] = (
        f"pivot_styles, Excel for {'Mac' if platform == 'mac' else 'Windows'}: {count['fill']} "
        f"cells' fill, font color and bold and {count['edge']} edges compared, "
        f"{sum(counts.values())} known deviations, each where xlio's region map leaves out an "
        "element beneath the top one"
    )
