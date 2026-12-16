"""Excel's preset shapes' outlines from Ecma's definitions (xlio's ``presets.shape``) (§4.22).

A preset (``a:prstGeom prst``) is a list of guides, formulas over the box's width and height and
the shape's adjust values, and paths drawn through them (ECMA-376 Part 1, 20.1.9). :func:`paths`
evaluates them for a box of ``w`` by ``h`` points into paths of ``ShapeDraw``'s commands, from
the box's center: each path with its fill mode (``norm``, ``none``, ``darken``, ``darkenLess``,
``lighten``, ``lightenLess``) and whether it is stroked.

Two readings of the formulas, settled by captures of every preset on both platforms: an
``arcTo``'s angles are seen from the ellipse's center in the path's own coordinate space (its
``w`` and ``h``), turned into the ellipse's parametric angles there before the path is stretched
to the box; and a command after a ``close`` starts a new subpath at the point the close returned
to. Every value a file supplies (its adjust values) goes through the same formulas: one that is
not finite, or a division by zero, refuses the shape (:class:`GeometryError`), never a wrong
outline.
"""

from __future__ import annotations

import math
import re
from collections.abc import Callable
from dataclasses import dataclass
from typing import Any

import xlio.presets

from sheetmosaic._shape_model import PathCommand

_DEGREE = math.pi / (180 * 60000)
"""A radian in a guide's angle unit (60,000ths of a degree)."""
_CONSTANTS = {"cd2": 10800000.0, "cd4": 5400000.0, "cd8": 2700000.0, "3cd4": 16200000.0,
              "3cd8": 8100000.0, "5cd8": 13500000.0, "7cd8": 18900000.0}  # fmt: skip
_DIVIDED = re.compile(r"(wd|hd|ssd)(\d+)$")
_FULL = 21600000
"""A whole turn in a guide's angle unit."""


class GeometryError(ValueError):
    """A preset that cannot be evaluated for this box and these adjust values."""


@dataclass(frozen=True, slots=True)
class PresetPathDraw:
    """One of a preset's paths, resolved for a box.

    Attributes:
        path: Its commands, in points from the box's center.
        fill: ``norm``, ``none``, ``darken``, ``darkenLess``, ``lighten`` or ``lightenLess``.
        stroke: Whether its outline is drawn.
    """

    path: tuple[PathCommand, ...]
    fill: str = "norm"
    stroke: bool = True


def known(name: str) -> bool:
    """Whether ``name`` is a preset Ecma defines."""
    return xlio.presets.shape(name) is not None


def custom(element: Any) -> xlio.presets.PresetShape | None:
    """A shape's own geometry (``a:custGeom``) in a preset's form, ``None`` where it has no path.

    A shape's own geometry is written as a preset is defined (ECMA-376 Part 1, 20.1.9.8): its
    adjust values, guides and paths, each path's points in its own coordinate space (``w``,
    ``h``) or, in a path without one, in the shape's own units (EMU), which are taken here to
    points as :func:`paths` evaluates guides (a point's coordinates and an arc's radii; a
    number inside a guide's formula is not). :func:`paths` evaluates it as it evaluates a
    preset.
    """
    parts = {_local(c): c for c in element}

    def guides(name: str) -> tuple[tuple[str, str], ...]:
        found = parts.get(name)
        return tuple((g.get("name", ""), g.get("fmla", "")) for g in (found if found is not None
                     else ()) if _local(g) == "gd")  # fmt: skip

    def command(found: Any, emu: bool) -> tuple[str, tuple[str, ...]]:
        def length(token: str) -> str:
            if not emu:
                return token
            try:
                return repr(float(token) / 12700)
            except ValueError:
                return token  # a guide's name

        name = _local(found)
        if name == "arcTo":
            radii = tuple(length(found.get(k, "")) for k in ("wR", "hR"))
            return name, (*radii, *(found.get(k, "") for k in ("stAng", "swAng")))
        points = [p for p in found if _local(p) == "pt"]
        return name, tuple(length(v) for p in points for v in (p.get("x", ""), p.get("y", "")))

    def number(text: str | None) -> int | None:
        try:
            return int(text) if text is not None else None
        except ValueError:
            return None

    found = []
    for path in parts.get("pathLst", ()):
        if _local(path) != "path":
            continue
        stroke = path.get("stroke")
        width, height = number(path.get("w")), number(path.get("h"))
        emu = not width or not height
        found.append(
            xlio.presets.PresetPath(
                None if emu else width, None if emu else height, path.get("fill"),
                None if stroke is None else stroke not in ("0", "false"), None,
                tuple(command(c, emu) for c in path),
            )
        )  # fmt: skip
    if not found:
        return None
    return xlio.presets.PresetShape("custom", guides("avLst"), guides("gdLst"), paths=tuple(found))


def _local(element: Any) -> str:
    return str(element.tag).rpartition("}")[2]


def paths(
    name: str | xlio.presets.PresetShape,
    w: float,
    h: float,
    adjustments: tuple[tuple[str, str | None], ...] = (),
) -> tuple[PresetPathDraw, ...]:
    """The preset's paths in a box of ``w`` by ``h`` points, with the shape's own adjust values.

    ``name`` is a preset's name, or a shape's own geometry (:func:`custom`).

    Raises:
        GeometryError: An unknown preset, or a guide that is not a finite number.
    """
    preset = xlio.presets.shape(name) if isinstance(name, str) else name
    if preset is None:
        raise GeometryError(f"no preset {name!r}")
    name = preset.name
    try:
        guides = _guides(preset, w, h, adjustments)
        found = tuple(_path(p, guides, w, h) for p in preset.paths)
    except (ZeroDivisionError, ValueError, OverflowError, KeyError) as error:
        raise GeometryError(f"{name}: {error}") from None
    for drawn in found:
        if not all(math.isfinite(v) for _, values in drawn.path for v in values):
            raise GeometryError(f"{name}: a point that is not finite")
    return found


def _guides(
    preset: xlio.presets.PresetShape,
    w: float,
    h: float,
    adjustments: tuple[tuple[str, str | None], ...],
) -> dict[str, float]:
    g = {"w": w, "h": h, "l": 0.0, "t": 0.0, "r": w, "b": h, "hc": w / 2, "vc": h / 2,
         "ls": max(w, h), "ss": min(w, h), **_CONSTANTS}  # fmt: skip
    for name, formula in preset.adjustments:
        g[name] = _formula(g, formula)
    own = dict(adjustments)
    for name, _ in preset.adjustments:
        given = own.get(name)
        if given:
            g[name] = _formula(g, given)
    for name, formula in preset.guides:
        g[name] = _formula(g, formula)
    return g


def _value(g: dict[str, float], token: str) -> float:
    if token in g:
        return g[token]
    divided = _DIVIDED.match(token)
    if divided:
        base = {"wd": g["w"], "hd": g["h"], "ssd": g["ss"]}[divided.group(1)]
        return base / int(divided.group(2))
    return float(token)


def _formula(g: dict[str, float], formula: str) -> float:
    """A guide's value (ECMA-376 Part 1, 20.1.9.11)."""
    op, *args = formula.split()
    x, y, z = ([_value(g, a) for a in args[:3]] + [0.0, 0.0, 0.0])[:3]
    if op == "val":
        return x
    if op == "*/":
        return x * y / z
    if op == "+-":
        return x + y - z
    if op == "+/":
        return (x + y) / z
    if op == "?:":
        return y if x > 0 else z
    if op == "abs":
        return abs(x)
    if op == "at2":
        return math.atan2(y, x) / _DEGREE
    if op == "cat2":
        return x * math.cos(math.atan2(z, y))
    if op == "sat2":
        return x * math.sin(math.atan2(z, y))
    if op == "cos":
        return x * math.cos(y * _DEGREE)
    if op == "sin":
        return x * math.sin(y * _DEGREE)
    if op == "tan":
        return x * math.tan(y * _DEGREE)
    if op == "max":
        return max(x, y)
    if op == "min":
        return min(x, y)
    if op == "mod":
        return math.sqrt(x * x + y * y + z * z)
    if op == "pin":
        return x if y < x else z if y > z else y
    if op == "sqrt":
        return math.sqrt(x)
    raise ValueError(f"unknown formula {formula!r}")


def _path(
    found: xlio.presets.PresetPath, g: dict[str, float], w: float, h: float
) -> PresetPathDraw:
    """One path for the box, its points moved to the box's center."""
    sx = w / found.width if found.width else 1.0
    sy = h / found.height if found.height else 1.0
    out: list[PathCommand] = []
    x = y = 0.0
    start: tuple[float, float] | None = None
    cx0, cy0 = w / 2, h / 2

    def point(tx: str, ty: str) -> tuple[float, float]:
        return _value(g, tx) * sx, _value(g, ty) * sy

    def at(px: float, py: float) -> tuple[float, float]:
        return px - cx0, py - cy0

    def begin() -> None:
        nonlocal start
        if start is None:
            start = (x, y)
            out.append(("move", at(x, y)))

    for command, operands in found.commands:
        if command == "moveTo":
            x, y = point(*operands[:2])
            start = None
            begin()
        elif command == "lnTo":
            begin()
            x, y = point(*operands[:2])
            out.append(("line", at(x, y)))
        elif command == "arcTo":
            begin()
            wr, hr = _value(g, operands[0]), _value(g, operands[1])
            first, sweep = _value(g, operands[2]), _value(g, operands[3])
            x, y = _arc(out, x, y, wr, hr, first, sweep, sx, sy, at)
        elif command == "quadBezTo":
            begin()
            (x1, y1), (x2, y2) = point(*operands[0:2]), point(*operands[2:4])
            c1 = (x + 2 / 3 * (x1 - x), y + 2 / 3 * (y1 - y))
            c2 = (x2 + 2 / 3 * (x1 - x2), y2 + 2 / 3 * (y1 - y2))
            out.append(("cubic", (*at(*c1), *at(*c2), *at(x2, y2))))
            x, y = x2, y2
        elif command == "cubicBezTo":
            begin()
            (x1, y1), (x2, y2), (x3, y3) = (point(*operands[k : k + 2]) for k in (0, 2, 4))
            out.append(("cubic", (*at(x1, y1), *at(x2, y2), *at(x3, y3))))
            x, y = x3, y3
        elif command == "close":
            if start is not None:
                out.append(("close", ()))
                x, y = start
            start = None
    return PresetPathDraw(tuple(out), found.fill or "norm", found.stroke is not False)


def _arc(
    out: list[PathCommand],
    x: float,
    y: float,
    wr: float,
    hr: float,
    first: float,
    sweep: float,
    sx: float,
    sy: float,
    at: Callable[[float, float], tuple[float, float]],
) -> tuple[float, float]:
    """An ``arcTo`` from (``x``, ``y``) as cubic Béziers; returns where it ends."""
    rx, ry = wr * sx, hr * sy
    t0 = _parametric(first * _DEGREE, wr, hr)
    t1 = _parametric((first + sweep) * _DEGREE, wr, hr)
    if abs(sweep) >= _FULL:
        turn = math.copysign(2 * math.pi, sweep)
    elif sweep > 0:
        turn = (t1 - t0) % (2 * math.pi)
    elif sweep < 0:
        turn = -((t0 - t1) % (2 * math.pi))
    else:
        turn = 0.0
    cx, cy = x - rx * math.cos(t0), y - ry * math.sin(t0)
    steps = max(1, math.ceil(abs(turn) / (math.pi / 2)))
    step = turn / steps
    for k in range(steps):
        a, b = t0 + k * step, t0 + (k + 1) * step
        kappa = 4 / 3 * math.tan((b - a) / 4)
        p0 = (cx + rx * math.cos(a), cy + ry * math.sin(a))
        p3 = (cx + rx * math.cos(b), cy + ry * math.sin(b))
        c1 = (p0[0] - kappa * rx * math.sin(a), p0[1] + kappa * ry * math.cos(a))
        c2 = (p3[0] + kappa * rx * math.sin(b), p3[1] - kappa * ry * math.cos(b))
        out.append(("cubic", (*at(*c1), *at(*c2), *at(*p3))))
    return cx + rx * math.cos(t0 + turn), cy + ry * math.sin(t0 + turn)


def _parametric(angle: float, rx: float, ry: float) -> float:
    """The ellipse's parametric angle for ``angle`` seen from its center."""
    if rx == 0 or ry == 0:
        return angle
    return math.atan2(rx * math.sin(angle), ry * math.cos(angle))
