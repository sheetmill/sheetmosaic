r"""Write the bundled face: ``src/sheetmosaic/fonts/`` and ``src/sheetmosaic/_bundled_font.py``.

    uv run --group fonts python tools/bundled_font.py DIR

DIR holds Carlito's four TrueType styles as Google Fonts ships them (``google/fonts``,
``ofl/carlito/`` at ``605c9f29dd57``: Carlito-Regular.ttf, -Italic, -Bold, -BoldItalic, version
1.104), which this checks against the SHA-256s in ``NOTICE`` before reading them. Carlito (SIL Open
Font License 1.1, Reserved Font Name "Carlito") is metric-compatible with Calibri. The copy written
here is a Modified Version (renamed, converted to WOFF2, and cut into slices), so it is named
Sheetmosaic Sans; its copyright and licence fields are kept. Written once, at development time:
the package ships the result as data and needs neither fontTools nor Brotli. The font files are
read here only; the originals are never committed.

Output: each style whole (``sheetmosaic-sans-<style>.woff2``, what a page links), each style cut
into the fixed unicode-range slices of ``SLICES`` (``sheetmosaic-sans-<style>-<slice>.woff2``, what
a page embeds, only those its text uses), and ``_bundled_font.py``: every mapped code point's
advance in each style, the code points of each slice, and the vertical metrics.
"""

from __future__ import annotations

import argparse
import hashlib
import io
from pathlib import Path

from fontTools import subset
from fontTools.ttLib import TTFont

ROOT = Path(__file__).resolve().parents[1]
STYLES = {"regular": "Regular", "bold": "Bold", "italic": "Italic", "bold_italic": "BoldItalic"}
NAMES = {"regular": "Regular", "bold": "Bold", "italic": "Italic", "bold_italic": "Bold Italic"}
SHA256 = {
    "Regular": "f6418f708baede9789daef5d458c0f53d2a888af9820e8062934e504fedc6595",
    "Italic": "0b019225e58d702bfedcbd35c21696769f8ee115cb6343f84c2f240312450d1c",
    "Bold": "bb5d20f79b82599ec72983597437373a80f2d2085fa91fc144fd74e876a594db",
    "BoldItalic": "b32928186c119599e03ca6a1ffc680fdcb7fac95772f4b95d989cf6cd3861517",
}
FAMILY = "Sheetmosaic Sans"


def _ranges(*spans: tuple[int, int]) -> frozenset[int]:
    return frozenset(c for a, b in spans for c in range(a, b + 1))


# Fixed slices, as web font services cut Latin, Greek and Cyrillic; a code point goes to the first
# slice that lists it, and what none lists goes to "other".
SLICES: dict[str, frozenset[int]] = {
    "latin": _ranges((0x20, 0xFF), (0x131, 0x131), (0x152, 0x153), (0x2BB, 0x2BC), (0x2C6, 0x2C6),
                     (0x2DA, 0x2DA), (0x2DC, 0x2DC), (0x2000, 0x206F), (0x2074, 0x2074),
                     (0x20AC, 0x20AC), (0x2122, 0x2122), (0x2191, 0x2191), (0x2193, 0x2193),
                     (0x2212, 0x2212), (0x2215, 0x2215), (0xFEFF, 0xFEFF), (0xFFFD, 0xFFFD)),
    "latin_ext": _ranges((0x100, 0x24F), (0x259, 0x259), (0x1E00, 0x1EFF), (0x20A0, 0x20CF),
                         (0x2113, 0x2113), (0x2C60, 0x2C7F), (0xA720, 0xA7FF)),
    "greek": _ranges((0x370, 0x3FF), (0x1F00, 0x1FFF)),
    "cyrillic": _ranges((0x400, 0x52F), (0x1C80, 0x1C88), (0x2116, 0x2116), (0x2DE0, 0x2DFF),
                        (0xA640, 0xA69F), (0xFE2E, 0xFE2F)),
}  # fmt: skip


def _renamed(font: TTFont, style: str) -> TTFont:
    """The font under the family name Sheetmosaic Sans (OFL condition 3), other fields kept."""
    name = font["name"]
    full = FAMILY if style == "regular" else f"{FAMILY} {NAMES[style]}"
    postscript = "SheetmosaicSans-" + STYLES[style]
    for record in list(name.names):
        if record.nameID in (1, 4, 6, 16, 17, 3):
            name.removeNames(nameID=record.nameID)
    for name_id, text in (
        (1, FAMILY),
        (2, NAMES[style]),
        (3, f"1.104;sheetmosaic;{postscript}"),
        (4, full),
        (6, postscript),
    ):
        name.setName(text, name_id, 3, 1, 0x409)
        name.setName(text, name_id, 1, 0, 0)
    return font


def _woff2(font: TTFont, unicodes: set[int] | None) -> bytes:
    if unicodes is not None:
        options = subset.Options()
        options.layout_features = []  # no kerning or ligatures: the page draws neither
        options.name_IDs = ["*"]
        options.name_languages = ["*"]
        options.notdef_outline = True
        options.drop_tables += ["DSIG"]
        subsetter = subset.Subsetter(options)
        subsetter.populate(unicodes=unicodes)
        subsetter.subset(font)
    font.flavor = "woff2"
    font.recalcTimestamp = False  # the source's own dates: the same bytes at every run
    out = io.BytesIO()
    font.save(out)
    return out.getvalue()


def _span_text(codes: list[int]) -> str:
    """Code points as ``a-b`` ranges, comma-separated (the form of a CSS ``unicode-range``)."""
    spans: list[list[int]] = []
    for c in codes:
        if spans and c == spans[-1][1] + 1:
            spans[-1][1] = c
        else:
            spans.append([c, c])
    return ",".join(f"{a:X}" if a == b else f"{a:X}-{b:X}" for a, b in spans)


def main() -> None:
    """Write the fonts and the tables from the folder given."""
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("source", type=Path, help="the folder of Carlito's four TrueType styles")
    args = parser.parse_args()
    out = ROOT / "src" / "sheetmosaic" / "fonts"
    out.mkdir(exist_ok=True)
    codes: list[int] = []
    advances: dict[str, list[int]] = {}
    metrics = None
    slices: dict[str, list[int]] = {}
    for style, file_style in STYLES.items():
        path = args.source / f"Carlito-{file_style}.ttf"
        data = path.read_bytes()
        if hashlib.sha256(data).hexdigest() != SHA256[file_style]:
            raise SystemExit(f"{path}: not the copy NOTICE names (SHA-256 differs)")
        font = TTFont(io.BytesIO(data))
        cmap, hmtx = font.getBestCmap(), font["hmtx"].metrics
        mapped = sorted(c for c in cmap if c >= 0x20)
        if not codes:
            codes = mapped
            upm = font["head"].unitsPerEm
            metrics = (upm, font["hhea"].ascent, -font["hhea"].descent)
            for c in codes:
                key = next((k for k, s in SLICES.items() if c in s), "other")
                slices.setdefault(key, []).append(c)
        elif mapped != codes:
            raise SystemExit(f"{path}: maps other code points than the regular style")
        advances[style] = [hmtx[cmap[c]][0] for c in codes]
        (out / f"sheetmosaic-sans-{style}.woff2").write_bytes(
            _woff2(_renamed(TTFont(io.BytesIO(data)), style), None)
        )
        for key, members in slices.items():
            piece = _woff2(_renamed(TTFont(io.BytesIO(data)), style), set(members))
            (out / f"sheetmosaic-sans-{style}-{key}.woff2").write_bytes(piece)
    assert metrics is not None
    lines = [
        '"""The bundled face, Sheetmosaic Sans: advances, slices and vertical metrics (generated).',
        "",
        "Written by ``tools/bundled_font.py`` from Carlito 1.104 (SIL Open Font License 1.1; see",
        "``fonts/NOTICE``), which is metric-compatible with Calibri. ``CODES`` are the code points",
        "the face maps, in order; ``ADVANCES[style]`` their advances in font units, in that order.",
        "``SLICES`` names each WOFF2 slice and its ``unicode-range``. Do not edit by hand.",
        '"""',
        "",
        "# ruff: noqa: E501",
        "",
        f"UNITS_PER_EM = {metrics[0]}",
        f"ASCENT = {metrics[1]}",
        f"DESCENT = {metrics[2]}",
        f'CODES = "{_span_text(codes)}"',
        "ADVANCES: dict[str, str] = {",
    ]
    for style, values in advances.items():
        lines.append(f'    "{style}": "{" ".join(map(str, values))}",')
    lines += ["}", "SLICES: dict[str, str] = {"]
    for key, members in slices.items():
        lines.append(f'    "{key}": "{_span_text(members)}",')
    lines.append("}")
    (ROOT / "src" / "sheetmosaic" / "_bundled_font.py").write_text("\n".join(lines) + "\n")
    for path in sorted(out.glob("*.woff2")):
        print(f"{path.stat().st_size:8d} {path.name}")


if __name__ == "__main__":
    main()
