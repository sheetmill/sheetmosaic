"""A chart's date axis: its ends, its base unit, its major unit and its labels' dates (§4.27).

Excel gives a date axis a slot for every day, month or year (its base unit) from the first date to
the last, and labels every so many days, months or years. Dates are serials of the workbook's
date system throughout; a time of day is left out.
"""

from __future__ import annotations

import calendar
import datetime as dt
import itertools
import math
import re
from dataclasses import dataclass, replace
from typing import Literal

Unit = Literal["days", "months", "years"]

UNITS: tuple[Unit, ...] = ("days", "months", "years")
ROOM = 1.2
"""The room a date label takes along the axis, in its own extent: its width level, its height
turned (a text axis's labels take 1)."""
DAYS = {"days": 1.0, "months": 30.4375, "years": 365.25}
"""The days of each unit, on average."""
MONTH, YEAR = 31, 366
"""The days a month and a year are taken to have where Excel chooses between units."""
NEAR = (2.1, 2.76)
"""A month's or year's room in label widths between which the choice of unit is not certain: Excel
chose months at 2.66 and 2.75 (``dates_more_switch_3``, in the United States' region and
Germany's), 7 days at 2.41 and up elsewhere."""
LAST = 2_958_465
"""The last serial Excel shows as a date, 31 December 9999 (in the 1904 system, 1,462 less)."""
_QUOTED = re.compile(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]')
"""What a number format shows as it stands, and its bracketed parts."""
_EPOCH_1900 = dt.date(1899, 12, 30)
_EPOCH_1904 = dt.date(1904, 1, 1)


def date_of(serial: float, date1904: bool = False) -> dt.date | None:
    """The date of a serial, or ``None`` for one that is no date Excel shows.

    Serial 60, the 29 February 1900 that does not exist, counts as 1 March.
    """
    if not math.isfinite(serial) or serial < 0 or serial > LAST - (1462 if date1904 else 0):
        return None
    days = math.floor(serial)
    if date1904:
        return _EPOCH_1904 + dt.timedelta(days=days)
    return _EPOCH_1900 + dt.timedelta(days=days if days > 60 else days + 1)


def shows_date(code: str) -> bool:
    """Whether a number format shows a day, month or year (its first section)."""
    first = _QUOTED.sub("", code).split(";")[0].lower()
    if "general" in first:
        return False
    return bool(re.search("[dy]", first)) or ("m" in first and not re.search("[hs]", first))


def _months(day: dt.date) -> int:
    return day.year * 12 + day.month - 1


@dataclass(frozen=True, slots=True)
class DateAxis:
    """A date axis from its first date to its last, in slots of its base unit.

    Attributes:
        first: The first date's serial.
        last: The last date's.
        base: The unit a slot holds.
        date1904: The serials are the 1904 date system's.
    """

    first: int
    last: int
    base: Unit
    date1904: bool = False

    def index(self, serial: float, unit: Unit | None = None) -> int:
        """How many units (its base's by default) after the first date a serial falls."""
        unit = unit or self.base
        if unit == "days":
            return math.floor(serial) - self.first
        a, b = date_of(self.first, self.date1904), date_of(serial, self.date1904)
        assert a is not None
        assert b is not None
        return _months(b) - _months(a) if unit == "months" else b.year - a.year

    def count(self, unit: Unit | None = None) -> int:
        """The units from the first date to the last, both included."""
        return self.index(self.last, unit) + 1

    @property
    def slots(self) -> int:
        """The slots along the axis: its base units."""
        return self.count()

    def lines(self, step: int, unit: Unit, end: bool) -> list[int]:
        """The slots whose start a line every ``step`` units stands at.

        With ``end``, the axis's end too where the next step falls on it: the slot past the last.
        """
        places = [self.index(serial) for serial in self.ticks(step, unit)]
        if not end:
            return places
        past = replace(self, last=self.last + self._length(self.last))
        after = past.ticks(step, unit)
        if len(after) > len(places) and past.index(after[-1]) == self.slots:
            places.append(self.slots)
        return places

    def _length(self, serial: int) -> int:
        """The days of the base unit a serial starts."""
        day = date_of(serial, self.date1904)
        assert day is not None
        if self.base == "days":
            return 1
        months = 1 if self.base == "months" else 12
        return sum(
            calendar.monthrange(day.year, (day.month - 1 + k) % 12 + 1)[1] for k in range(months)
        )

    def ticks(self, step: int, unit: Unit) -> list[int]:
        """The serials labeled, every ``step`` units from the first date.

        Months and years keep the first date's day, or their last day where they are shorter.
        """
        start = date_of(self.first, self.date1904)
        assert start is not None
        if unit == "days":
            return list(range(self.first, self.last + 1, step))
        step *= 12 if unit == "years" else 1
        out = []
        for month in range(_months(start), 9999 * 12 + 12, step):
            year, number = month // 12, month % 12 + 1
            day = min(start.day, calendar.monthrange(year, number)[1])
            serial = self.first + (dt.date(year, number, day) - start).days
            if serial > self.last:
                break
            out.append(serial)
        return out

    def apart(self, step: int, unit: Unit) -> float:
        """The slots from one label to the next, ``step`` units on."""
        if self.base == "months":
            return float(step * (12 if unit == "years" else 1))
        return step * DAYS[unit] if self.base == "days" else float(step)


def axis_of(serials: list[int], base: Unit, date1904: bool = False) -> DateAxis:
    """The date axis over ``serials``: from the first's day, month's or year's first day on.

    To the last's likewise: an axis of months runs from the first day of a month to the first of
    another, one of years from a 1 January to a 1 January.
    """

    def start(serial: int) -> int:
        day = date_of(serial, date1904)
        assert day is not None
        if base == "months":
            return serial - (day - day.replace(day=1)).days
        return serial - (day - day.replace(month=1, day=1)).days if base == "years" else serial

    return DateAxis(start(min(serials)), start(max(serials)), base, date1904)


def base_unit(serials: list[int], date1904: bool = False) -> Unit:
    """The base unit Excel takes by itself: by the smallest gap between two dates.

    A month from 28 days, a year from 365, else a day.
    """
    dates = sorted(set(serials))
    gap = min((b - a for a, b in itertools.pairwise(dates)), default=1)
    return "years" if gap >= 365 else "months" if gap >= 28 else "days"


def major_unit(axis: DateAxis, room: float, height: float, word: float) -> tuple[int, Unit, bool]:
    """The major unit Excel takes by itself, its scale, and whether the choice is certain.

    The first of 1, 2, 7 and 14 days, 1 to 12 months and any number of years whose labels, set
    upright, fit in ``room``: at most ``room / 1.2 H`` of them, a last part of a step counted as
    one. 7 and 14 days are taken only where a month's room holds two labels level, each 1.2 times
    ``word`` wide (the widest word of the labels), else months; over days, 2 months and more
    likewise only where a year's room does, else years (three months were hardly seen: not
    certain).

    Args:
        axis: The axis.
        room: The plot's width before its category labels move its edges.
        height: ``H`` of the labels' font.
        word: The widest word of the dates' labels.
    """
    most = max(1, math.floor(room / (ROOM * height) + 1e-9))

    def fits(step: int, unit: Unit) -> bool:
        return math.ceil(axis.count(unit) / step) <= most

    certain = True
    if axis.base == "days":
        for step in (1, 2):
            if fits(step, "days"):
                return step, "days", True
        widths = MONTH * room / axis.slots / word if word > 0 else math.inf
        for step in (7, 14):
            if fits(step, "days"):
                certain = not NEAR[0] < widths < NEAR[1]
                if widths >= 2 * ROOM:
                    return step, "days", certain
                break
        year = YEAR * room / axis.slots / word if word > 0 else math.inf
        for step in range(1, 13):
            if math.ceil(axis.slots / (step * DAYS["months"])) <= most:
                if step == 1:
                    return step, "months", certain
                certain = certain and step < 3 and not NEAR[0] < year < NEAR[1]
                if year >= 2 * ROOM:
                    return step, "months", certain
                break
    elif axis.base == "months":
        for step in range(1, 13):
            if fits(step, "months"):
                return step, "months", True
        certain = False  # 13 months were seen once where the rule gives 2 years
    return max(1, math.ceil(axis.count("years") / most)), "years", certain
