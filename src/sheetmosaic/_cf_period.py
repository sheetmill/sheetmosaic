"""The ``timePeriod`` conditional format rule: whether a cell's date lies in a period around today.

Excel decides a ``timePeriod`` rule by its attribute, not its stored formula (capture ``cf_rules``:
``today`` with the formula ``FALSE`` still marks today's date). A cell's value counts when it is
a number, a time of day counting as its date; text, logicals, blanks and errors never do. Weeks run
Sunday to Saturday in every region (``regional_cells_de``: Excel in Germany's region, whose settings
start the week on Monday, marks the same dates); ``last7Days`` is today and the six days before it.
Today is the system's date (:func:`today`), the day recalculation on opening takes too.
"""

from __future__ import annotations

import datetime as dt
import math
from typing import Any

PERIODS = (
    "today", "yesterday", "tomorrow", "last7Days", "thisWeek", "lastWeek", "nextWeek",
    "thisMonth", "lastMonth", "nextMonth",
)  # fmt: skip
"""The periods a ``timePeriod`` rule names."""
_LAST_SERIAL = 2_958_465
"""9999-12-31 in the 1900 date system: no date lies past it."""
_EPOCH_1900, _EPOCH_1904 = dt.date(1899, 12, 30), dt.date(1904, 1, 1)


def now() -> dt.datetime:
    """The one clock, for recalculation on opening and the time period rules alike.

    The system's (a test holds it still here).
    """
    return dt.datetime.now()


def today() -> dt.date:
    """The day the rules are measured from: :func:`now`'s date."""
    return now().date()


def _date(value: Any, date1904: bool) -> dt.date | None:
    """A number's date (its whole days), or ``None`` for anything that is not a date."""
    if isinstance(value, bool) or not isinstance(value, int | float):
        return None
    if not math.isfinite(value) or not 0 <= value <= _LAST_SERIAL:
        return None
    days = math.floor(value)
    if date1904:
        return _EPOCH_1904 + dt.timedelta(days=days)
    if days < 61:  # before Excel's 29 February 1900, which does not exist
        return _EPOCH_1900 + dt.timedelta(days=days + 1) if days else None
    return _EPOCH_1900 + dt.timedelta(days=days)


def _sunday(day: dt.date) -> dt.date:
    """The Sunday that starts ``day``'s week."""
    return day - dt.timedelta(days=(day.weekday() + 1) % 7)


def _month(day: dt.date, offset: int) -> tuple[int, int]:
    index = day.year * 12 + day.month - 1 + offset
    return index // 12, index % 12 + 1


def applies(period: str, value: Any, now: dt.date, date1904: bool = False) -> bool:
    """Whether ``value`` is a date in ``period`` around ``now``."""
    day = _date(value, date1904)
    if day is None:
        return False
    delta = (day - now).days
    if period in ("today", "yesterday", "tomorrow"):
        return delta == {"today": 0, "yesterday": -1, "tomorrow": 1}[period]
    if period == "last7Days":
        return -6 <= delta <= 0
    if period in ("thisWeek", "lastWeek", "nextWeek"):
        weeks = (_sunday(day) - _sunday(now)).days // 7
        return weeks == {"thisWeek": 0, "lastWeek": -1, "nextWeek": 1}[period]
    if period in ("thisMonth", "lastMonth", "nextMonth"):
        offset = {"thisMonth": 0, "lastMonth": -1, "nextMonth": 1}[period]
        return (day.year, day.month) == _month(now, offset)
    return False
