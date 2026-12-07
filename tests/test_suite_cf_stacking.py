"""The capture suite ``cf_stacking`` (how conditional formats combine with each other and with a
cell's own format, ARCHITECTURE.md §4.21), without Excel.

The workbook is built and laid out with sheetmosaic, whose displayed style and text for each case
must be what Excel displays in ``tests/captures/cf_stacking.tsv`` (Excel for Mac, borders not
read) and ``tests/captures/windows/cf_stacking.tsv``, but for :data:`KNOWN`.
A pattern's displayed color is its background (``Pattern.bg``), a gradient is compared by its
kind; a solid white fill and no fill read alike. Excel reports a side two cells share on both of
them: a side is compared with the cell's own and the neighbor's facing one.
"""

import pytest
from capture import cf_stacking as suite

import sheetmosaic

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "cf_stacking.tsv",
}
UNDERLINE = {
    "-4142": None, "2": "single", "-4119": "double",
    "underline style none": None, "underline style single": "single",
    "underline style double": "double",
}  # fmt: skip
"""Windows' ``xlUnderlineStyle`` numbers and the Mac's names."""
H_ALIGN = {"1": "general", "-4108": "center", "-4131": "left", "-4152": "right"}
GRADIENTS = {"4000", "4001", "pattern linear gradient", "pattern rectangular gradient"}
"""``xlPatternLinearGradient`` and ``xlPatternRectangularGradient``: the interior's color says
nothing then."""
WEIGHT = {"1": "hair", "2": "thin", "-4138": "medium", "4": "thick"}
FACING = {"left": ("right", 0, -1), "right": ("left", 0, 1), "top": ("bottom", -1, 0),
          "bottom": ("top", 1, 0)}  # fmt: skip

KNOWN = {
    (platform, cell, key): reason
    for platform in ("mac", "windows")
    for (cell, key), reason in {
        ("B29", "font_size"): "Excel gives size 16 for a rule of only a font name, the size of the "
        "rule on the row above, on both platforms: not explained yet",
        ("B30", "font_size"): "as B29, for a rule of only superscript",
    }.items()
}
"""Known deviations: (platform, cell, property) and the reason."""


def _position(cell):
    """``"F12"`` as (12, 6)."""
    letters = cell.rstrip("0123456789")
    column = 0
    for letter in letters:
        column = column * 26 + ord(letter) - 64
    return int(cell[len(letters) :]), column


def _rgb(color):
    return ",".join(str(int(color[i : i + 2], 16)) for i in (0, 2, 4)) if color else None


def _captured(platform):
    rows = [
        line.split("\t")
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if line and not line.startswith("#")
    ]
    return {r[2]: dict(zip(rows[0], r, strict=True)) for r in rows[1:]}


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    return suite.build(tmp_path_factory.mktemp("cf_stacking") / suite.WORKBOOK)


def _side(rendered, row, column, edge):
    try:
        cell = rendered.cell(row, column)
    except IndexError:  # past the range laid out: no side
        return None
    borders = cell.display_style.borders
    side = getattr(borders, edge, None) if borders else None
    return f"{side.style} {_rgb(side.color)}" if side and side.style else None


def _ours(rendered, cell):
    row, column = _position(cell)
    shown = rendered.cell(row, column)
    style, font = shown.display_style, shown.display_style.font
    spec = style.fill_spec
    kind = getattr(spec, "kind", "solid")
    if kind in ("linear", "path"):
        fill = "gradient"
    else:
        fill = _rgb(spec.bg) if kind != "solid" else _rgb(style.fill)
    found = {
        "fill": fill or "255,255,255",
        "font_color": _rgb(shown.format_color or font.color) or "0,0,0",
        "bold": str(font.bold).lower(),
        "italic": str(font.italic).lower(),
        "underline": font.underline,
        "strike": str(font.strike).lower(),
        "font_name": font.name,
        "font_size": f"{font.size:g}",
        "h_align": style.h_align,
        "text": shown.text,
    }
    for edge, (facing, dr, dc) in FACING.items():
        found[edge] = {
            _side(rendered, row, column, edge),
            _side(rendered, row + dr, column + dc, facing),
        }
    return found


def _theirs(record):
    found = {key: record[key] for key in ("fill", "font_color", "bold", "italic", "strike")}
    if record["pattern"] in GRADIENTS:
        found["fill"] = "gradient"
    found.update(
        underline=UNDERLINE.get(record["underline"], record["underline"]),
        font_name=record["font_name"],
        font_size=record["font_size"],
        h_align=H_ALIGN.get(record["h_align"], record["h_align"].removeprefix("horizontal align ")),
        text=record["text"],
    )
    for edge in suite.EDGES:
        if f"border_{edge}_line_style" not in record:  # the Mac's display format holds none
            continue
        style = record[f"border_{edge}_line_style"]
        weight = WEIGHT.get(record[f"border_{edge}_weight"])
        found[edge] = None if style == "-4142" else f"{weight} {record[f'border_{edge}_color']}"
    return found


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_sheetmosaic_displays_each_case_as_excel_does(built, platform):
    captured = _captured(platform)
    rendered = sheetmosaic.read(built, platform=platform).layout("excel")
    wrong = {}
    for _, _, cell in suite.cells():
        ours, theirs = _ours(rendered, cell), _theirs(captured[cell])
        for key, value in theirs.items():
            mine = ours[key]
            same = value in mine if isinstance(mine, set) else value == mine
            if not same:
                wrong[(platform, cell, key)] = (mine, value)
    assert set(wrong) == {k for k in KNOWN if k[0] == platform}, wrong


@pytest.mark.excel
def test_the_two_platforms_display_the_same():
    mac = {cell: _theirs(r) for cell, r in _captured("mac").items()}
    windows = {cell: _theirs(r) for cell, r in _captured("windows").items()}
    shared = [key for key in next(iter(mac.values())) if key not in suite.EDGES]
    assert {c: [v[k] for k in shared] for c, v in mac.items()} == {
        c: [v[k] for k in shared] for c, v in windows.items()
    }
