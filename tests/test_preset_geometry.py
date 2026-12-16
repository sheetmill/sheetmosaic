"""Preset shapes' outlines evaluated from Ecma's definitions (``_preset_geometry``)."""

import math

import pytest
import xlio.presets

from sheetmosaic._preset_geometry import GeometryError, paths


def _points(drawn):
    return [values[-2:] for _, values in drawn.path if values]


@pytest.mark.parametrize("box", [(80.0, 100.0), (120.0, 72.0)])
def test_every_preset_evaluates_inside_reach_of_its_box(box):
    w, h = box
    names = xlio.presets.shape_names()
    assert len(names) == 186
    for name in names:
        found = paths(name, w, h)
        assert found, name
        for drawn in found:
            assert drawn.fill in ("norm", "none", "darken", "darkenLess", "lighten", "lightenLess")
            for x, y in _points(drawn):
                assert math.isfinite(x), name
                assert math.isfinite(y), name
                assert abs(x) <= w * 3, name  # callouts reach past the box
                assert abs(y) <= h * 3, name


def test_a_rectangle_is_its_box_from_its_center():
    (drawn,) = paths("rect", 80, 40)
    assert _points(drawn) == [(-40.0, -20.0), (40.0, -20.0), (40.0, 20.0), (-40.0, 20.0)]


def test_an_ellipse_lies_on_its_box_and_curves_through_its_middles():
    (drawn,) = paths("ellipse", 100, 50)
    ends = _points(drawn)
    assert all(math.isclose((x / 50) ** 2 + (y / 25) ** 2, 1.0, abs_tol=1e-9) for x, y in ends)


def test_the_shapes_own_adjust_value_moves_its_guides():
    plain = paths("roundRect", 100, 100)[0].path
    rounder = paths("roundRect", 100, 100, (("adj", "val 50000"),))[0].path
    assert plain[0][1] == (-50.0, -50 + 100 * 16667 / 100000)
    assert rounder[0][1] == (-50.0, 0.0)  # a circle: the corner's radius half the side


def test_paths_keep_their_fill_mode_and_stroke():
    cube = paths("cube", 80, 80)
    assert [(p.fill, p.stroke) for p in cube] == [
        ("norm", False),
        ("darkenLess", False),
        ("lightenLess", False),
        ("none", True),
    ]


@pytest.mark.parametrize(
    "adjustments",
    [(("adj", "val nan"),), (("adj", "val 1e308"),), (("adj", "*/ 1 1 0"),)],
)
def test_an_adjust_value_that_is_not_a_finite_outline_refuses_the_shape(adjustments):
    with pytest.raises(GeometryError):
        paths("roundRect", 100, 100, adjustments) if "1e308" not in adjustments[0][1] else (
            paths("star5", 1e308, 1e308, adjustments))  # fmt: skip


def test_an_unknown_preset_is_refused():
    with pytest.raises(GeometryError, match="no preset"):
        paths("noSuchShape", 10, 10)
