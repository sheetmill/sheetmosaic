"""The rule that picks the face drawing a run and fits it to Excel's width (§7.3)."""

import io
from importlib import resources

import pytest
import xlformat

from sheetmosaic import _bundled_font, _fit


def test_the_bundled_face_has_calibris_advances():
    # Carlito is metric-compatible with Calibri: its advances are the ones xlformat holds for
    # Calibri's own face, so a run in the bundled face is fitted exactly.
    sample = (
        "".join(chr(c) for c in range(0x20, 0x7F))
        + "\u00e9\u00fc\u00df\u20ac\u2013\u2014\u2019\u201c\u2026\u00c6\u00e5"
    )
    for bold, italic in ((False, False), (True, False), (False, True), (True, True)):
        font = xlformat.Font("Calibri", 11.0, bold, italic)
        for char in sample:
            own = xlformat.glyph_widths(char, font, platform="mac", layout="drawing", kerning=0)
            assert _fit.natural(char, "Calibri", 11.0, bold, italic) == pytest.approx(own[0]), char


def test_faces_are_drawn_by_the_bundled_face_or_their_own():
    for name in ("Calibri", "Aptos Narrow", "Aptos", "Cambria", "Arial Narrow", "No Such Face"):
        assert _fit.face(name).bundled, name
    for name in ("Arial", "times new roman", "Verdana", "Georgia", "Helvetica"):
        assert not _fit.face(name).bundled, name
    assert _fit.face("Consolas").name == "Courier New"
    assert _fit.face("Calibri").baseline == pytest.approx(0.8418, abs=1e-4)


def test_a_character_whose_width_is_not_known_leaves_the_run_unfitted():
    assert _fit.natural("\u6f22", "Calibri", 11.0, False, False) is None
    assert _fit.natural("\u03a9", "Arial", 11.0, False, False) is None  # outside cp1252
    assert _fit.natural("\u03a9", "Calibri", 11.0, False, False) is not None
    assert _fit.slices_of("a\u03a9") == {"latin", "greek"}


def test_the_shipped_face_is_renamed_and_keeps_its_licence():
    # A Modified Version may not use the Reserved Font Name "Carlito" (OFL condition 3).
    ttlib = pytest.importorskip("fontTools.ttLib")
    pytest.importorskip("brotli")
    folder = resources.files("sheetmosaic.fonts")
    names = [p.name for p in folder.iterdir() if p.name.endswith(".woff2")]
    assert len(names) == 4 + 4 * len(_bundled_font.SLICES)
    for name in names:
        font = ttlib.TTFont(io.BytesIO(folder.joinpath(name).read_bytes()))
        table = font["name"]
        assert table.getDebugName(1) == "Sheetmosaic Sans", name
        assert "Carlito" not in (table.getDebugName(4) or "") + (table.getDebugName(6) or "")
        assert "Carlito Project Authors" in table.getDebugName(0)
        assert "Open Font License" in table.getDebugName(13)


def test_the_notice_names_the_checksums_the_generator_checks():
    from pathlib import Path

    notice = resources.files("sheetmosaic.fonts").joinpath("NOTICE").read_text()
    tool = Path(__file__).resolve().parents[1] / "tools" / "bundled_font.py"
    if not tool.is_file():
        pytest.skip("no tools/ here")
    for digest in __import__("re").findall(r'"([0-9a-f]{64})"', tool.read_text()):
        assert digest in notice
