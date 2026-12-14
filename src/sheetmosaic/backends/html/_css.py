"""The page's stylesheet and the Calibri font faces (``ARCHITECTURE.md`` §7.3)."""

from __future__ import annotations

# Calibri runs use a named face that is only Calibri or Carlito, installed locally, so that the
# letter-spacing computed for Calibri lands on Calibri's glyphs; without either, a local Arial
# or Helvetica (metric-compatible with each other and with Liberation Sans) scaled to Calibri's
# widths and given its vertical metrics, as Next.js builds fallback fonts.
_CALIBRI = "'sheetmosaic-calibri', 'sheetmosaic-calibri-fallback', sans-serif"
# size-adjust: Carlito's widths over Arial's on spreadsheet text (digits, numbers, labels),
# measured once; the overrides give the fallback Calibri's ascent 0.952 em and descent 0.269 em.
_FALLBACK_SIZE = {"regular": 91.6, "bold": 90.2, "italic": 91.4, "bold italic": 90.0}
_STYLE_NAMES = {  # style -> (CSS weight, CSS style, suffixes of the local font names)
    "regular": ("400", "normal", ("", "-Regular")),
    "bold": ("700", "normal", (" Bold", "-Bold")),
    "italic": ("400", "italic", (" Italic", "-Italic", " Oblique", "-Oblique")),
    "bold italic": ("700", "italic", (" Bold Italic", "-BoldItalic", " Bold Oblique")),
}
_LOCAL = ("Calibri", "Carlito")
_LOCAL_FALLBACK = ("Arial", "Helvetica", "Liberation Sans")


def _local(families: tuple[str, ...], suffixes: tuple[str, ...]) -> str:
    return ", ".join(f'local("{f}{s}")' for f in families for s in suffixes)


def _font_faces() -> str:
    rules = []
    for style, (weight, slant, suffixes) in _STYLE_NAMES.items():
        size = _FALLBACK_SIZE[style]
        rules.append(
            f'@font-face {{ font-family: "sheetmosaic-calibri"; src: {_local(_LOCAL, suffixes)}; '
            f"font-weight: {weight}; font-style: {slant}; }}\n"
            '@font-face { font-family: "sheetmosaic-calibri-fallback"; '
            f"src: {_local(_LOCAL_FALLBACK, suffixes)}; font-weight: {weight}; "
            f"font-style: {slant}; size-adjust: {size}%; "
            f"ascent-override: {95.2 / size * 100:.2f}%; "
            f"descent-override: {26.9 / size * 100:.2f}%; line-gap-override: 0%; }}\n"
        )
    return "".join(rules)


# Heading colors (§4.14, captured, headings_grid). Dark: paper 22, text 255, separators 86.
# Light: paper 247, separators 224,223,221 (next to the cells, where they fade in from the
# paper), text 94 (the darkest pixel of its anti-aliased glyphs).

# Calibri's and Carlito's vertical metrics in em: ascent and descent, and where the baseline
# sits in a 1 em line box (half the leading above the ascent).
_ASCENT, _DESCENT = 0.952, 0.269
_BASELINE = 0.8418

CSS = (
    _font_faces()
    + """\
.sheetmosaic {
  --sheetmosaic-paper: #ffffff;
  --sheetmosaic-ink: #000000;
  --sheetmosaic-grid: #d4d4d4;
  --sheetmosaic-heading-paper: #f7f7f7;
  --sheetmosaic-heading-ink: #5e5e5e;
  --sheetmosaic-heading-grid: #e0dfdd;
  position: relative; display: inline-block; vertical-align: top;
  background: var(--sheetmosaic-paper); color-scheme: light;
}
.sheetmosaic[data-color-scheme="dark"] {
  --sheetmosaic-heading-paper: #161616;
  --sheetmosaic-heading-ink: #ffffff;
  --sheetmosaic-heading-grid: #565656;
}
.sheetmosaic.sm-nogrid { --sheetmosaic-grid: transparent; }
.sheetmosaic table {
  table-layout: fixed; border-collapse: separate; border-spacing: 0;
  border-right: 1px solid var(--sheetmosaic-grid); border-bottom: 1px solid var(--sheetmosaic-grid);
  color: var(--sheetmosaic-ink);
}
.sheetmosaic td {
  padding: 0; box-sizing: border-box;
  border-left: 1px solid var(--sheetmosaic-grid); border-top: 1px solid var(--sheetmosaic-grid);
}
.sheetmosaic th {
  padding: 0; box-sizing: border-box; overflow: hidden; white-space: nowrap;
  font-size: calc(9pt * var(--sheetmosaic-zoom, 1)); font-weight: normal;
  text-align: center; vertical-align: middle;
  background: var(--sheetmosaic-heading-paper); color: var(--sheetmosaic-heading-ink);
  border-left: 1px solid var(--sheetmosaic-heading-grid);
  border-top: 1px solid var(--sheetmosaic-heading-grid);
}
.sheetmosaic .sm-crossed { border-left-color: transparent; }
.sheetmosaic .sm-clip { position: absolute; overflow: hidden; }
.sheetmosaic .sm-run {
  position: absolute; white-space: pre; line-height: 1;
  font-kerning: none; font-variant-ligatures: none;
}
.sheetmosaic .sm-center { transform: translateX(-50%); }
.sheetmosaic .sm-rule { position: absolute; height: 1px; background: currentColor; }
.sheetmosaic .sm-rule.sm-double {
  height: 3px; box-sizing: border-box; background: none;
  border-top: 1px solid; border-bottom: 1px solid;
}
.sheetmosaic a { color: inherit; text-decoration: inherit; }
.sheetmosaic .sm-pictures { position: absolute; overflow: hidden; pointer-events: none; }
.sheetmosaic .sm-picture {
  position: absolute; display: block; max-width: none; max-height: none; margin: 0;
  pointer-events: auto;
}
.sheetmosaic .sm-placeholder { box-sizing: border-box; border: 1px solid #a6a6a6; }
.sheetmosaic .sm-notes { position: absolute; overflow: hidden; pointer-events: none; }
.sheetmosaic .sm-mark {
  position: absolute; display: block; max-width: none; margin: 0; image-rendering: pixelated;
}
.sheetmosaic .sm-note-box {
  position: absolute; box-sizing: border-box; overflow: hidden; border-style: solid;
  color: #000000; white-space: pre-wrap; overflow-wrap: break-word; line-height: 1.2;
  padding: calc(3.6pt * var(--sheetmosaic-zoom, 1)) calc(7.2pt * var(--sheetmosaic-zoom, 1));
}
.sheetmosaic .sm-note-line { position: absolute; height: 1px; transform-origin: 0 50%; }
.sheetmosaic .sm-note-cell { position: absolute; pointer-events: auto; }
.sheetmosaic .sm-hover .sm-hide { display: none; }
.sheetmosaic .sm-hover:hover .sm-hide { display: block; }
.sheetmosaic .sm-frame { position: absolute; overflow: hidden; }
.sheetmosaic .sm-shape { position: absolute; }
.sheetmosaic .sm-shape svg { position: absolute; left: 0; top: 0; width: 100%; height: 100%; }
.sheetmosaic .sm-sparklines { position: absolute; left: 0; top: 0; width: 100%; height: 100%; }
.sheetmosaic .sm-image {
  position: absolute; display: block; max-width: none; max-height: none; margin: 0;
}
"""
)
"""The stylesheet every page and fragment carries."""
