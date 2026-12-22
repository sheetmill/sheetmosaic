"""Date axes: their units, their labels' dates, what is drawn and what is reported (§4.27)."""

import datetime as dt
import re
import zipfile

import pytest

import sheetmosaic
from sheetmosaic import _chart_dates as dates
from sheetmosaic import _chart_layout as rules

openpyxl = pytest.importorskip("openpyxl")
from openpyxl.chart import BarChart, LineChart, Reference  # noqa: E402
from openpyxl.chart.axis import DateAxis  # noqa: E402

from tests.workbooks import save  # noqa: E402


def _serial(*day):
    return (dt.date(*day) - dt.date(1899, 12, 30)).days


def test_the_base_unit_follows_the_smallest_gap():
    assert dates.base_unit([1, 2, 40]) == "days"
    assert dates.base_unit([1, 29, 60]) == "months"
    assert dates.base_unit([400, 1, 800]) == "years"
    assert dates.base_unit([5, 5]) == "days"


def test_months_keep_the_first_day_or_the_months_last():
    axis = dates.DateAxis(_serial(2024, 1, 31), _serial(2024, 5, 31), "months")
    assert axis.slots == 5
    shown = [dates.date_of(serial).isoformat() for serial in axis.ticks(1, "months")]
    assert shown == ["2024-01-31", "2024-02-29", "2024-03-31", "2024-04-30", "2024-05-31"]


def test_the_1904_system_and_the_day_that_never_was():
    assert dates.date_of(0, date1904=True) == dt.date(1904, 1, 1)
    assert dates.date_of(59) == dt.date(1900, 2, 28)
    assert dates.date_of(61) == dt.date(1900, 3, 1)
    assert dates.date_of(-1) is None
    assert dates.date_of(float("nan")) is None
    assert dates.date_of(1e300) is None


def test_the_major_unit_is_the_first_whose_labels_fit():
    daily = dates.DateAxis(45000, 45029, "days")  # 30 days
    assert dates.major_unit(daily, 30 * 12, 10, 30) == (1, "days", True)
    assert dates.major_unit(daily, 30 * 12 - 1, 10, 30) == (2, "days", True)
    monthly = dates.DateAxis(_serial(2015, 1, 1), _serial(2024, 12, 1), "months")  # 120 months
    # 14 labels at most: 9 months would take 14 (13.3, a last part counting as one), 8 take 15
    assert dates.major_unit(monthly, 14 * 12, 10, 30) == (9, "months", True)


def test_a_week_is_taken_only_where_a_month_holds_two_labels():
    axis = dates.DateAxis(45000, 45099, "days")  # 100 days
    room = 300.0  # a month takes 93 points
    assert dates.major_unit(axis, room, 10, 93 / 2.8)[:2] == (7, "days")
    assert dates.major_unit(axis, room, 10, 93 / 2.0)[:2] == (1, "months")
    assert dates.major_unit(axis, room, 10, 93 / 2.4)[2] is False


def _book(tmp_path, days, kind=BarChart, edit=None, number_format="m/d/yyyy"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["", "North"])
    for k, day in enumerate(days):
        ws.append([day, 10 + k])
        ws.cell(ws.max_row, 1).number_format = "mm-dd-yy"  # id 14, the system's short date
    chart = kind()
    chart.add_data(
        Reference(ws, min_col=2, min_row=1, max_row=len(days) + 1), titles_from_data=True
    )
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=len(days) + 1))
    chart.x_axis = DateAxis(crossAx=100)
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.crossAx = 500
    chart.x_axis.number_format = number_format
    chart.width = 14
    ws.add_chart(chart, "D2")
    path = save(wb, tmp_path / "dates.xlsx")
    if edit is not None:
        with zipfile.ZipFile(path) as z:
            items = [(i, z.read(i.filename)) for i in z.infolist()]
        with zipfile.ZipFile(path, "w") as z:
            for info, data in items:
                if info.filename.startswith("xl/charts/chart"):
                    data = edit(data.decode()).encode()
                z.writestr(info, data)
    return path


def _drawn(path, platform="windows"):
    with sheetmosaic.open(path, platform=platform) as book:
        sheet = book.sheet(book.sheet_names[0])
        layout = sheet.layout("excel")
    (chart,) = sheet.charts
    return chart, layout.charts[0] if layout.charts else None, layout


def _linked(text):
    return re.sub(r"<(c:)?numFmt [^>]*formatCode=\"m/d/yyyy\"[^>]*/>",
                  '<numFmt formatCode="m/d/yyyy" sourceLinked="1"/>', text)  # fmt: skip


DAYS = [dt.date(2024, 3, d) for d in (11, 12, 14, 15)]


def test_bars_stand_at_their_dates_and_every_day_is_labeled(tmp_path):
    chart, drawn, _ = _drawn(_book(tmp_path, DAYS))
    assert chart.reason is None
    texts = [t.text for t in drawn.text]
    assert list(dict.fromkeys(t for t in texts if "/" in t)) == [
        f"3/{d}/2024" for d in range(11, 16)
    ]
    points = drawn._layout["points"]
    first, second, third = (points[f"s1.p{j}"][0] for j in (1, 2, 3))
    assert third - second == pytest.approx(2 * (second - first))


@pytest.mark.parametrize(("platform", "text"), [("windows", "3/11/2024"), ("mac", "3/11/24")])
def test_labels_linked_to_the_cells_take_the_platforms_short_date(tmp_path, platform, text):
    _, drawn, _ = _drawn(_book(tmp_path, DAYS, edit=_linked), platform)
    assert text in [t.text for t in drawn.text]


def test_a_format_typed_like_the_short_date_is_written_as_typed(tmp_path):
    wb = openpyxl.load_workbook(_book(tmp_path, DAYS, edit=_linked))
    for row in range(2, 6):
        wb.active.cell(row, 1).number_format = "m/d/yyyy"  # a custom format, not id 14
    chart = BarChart()
    chart.add_data(Reference(wb.active, min_col=2, min_row=1, max_row=5), titles_from_data=True)
    chart.set_categories(Reference(wb.active, min_col=1, min_row=2, max_row=5))
    chart.x_axis.delete = False
    wb.active._charts = [chart]
    _, drawn, _ = _drawn(save(wb, tmp_path / "typed.xlsx"), "mac")
    assert "3/11/2024" in [t.text for t in drawn.text]


def test_a_line_joins_its_points_by_date(tmp_path):
    mixed = [DAYS[k] for k in (2, 0, 3, 1)]
    _, drawn, _ = _drawn(_book(tmp_path, mixed, kind=LineChart))
    lines = [p for p in drawn.parts if p.fill is None and len(p.path) == 4]
    xs = [step[1][0] for step in lines[-1].path]
    assert xs == sorted(xs)


def test_a_date_axis_with_bounds_of_its_own_is_not_drawn(tmp_path):
    def edit(text):
        return re.sub(r"(<dateAx>.*?<scaling>)", r'\1<max val="45365"/>', text, flags=re.S)

    chart, _, _ = _drawn(_book(tmp_path, DAYS, edit=edit))
    assert chart.reason == "a date axis with bounds of its own"


@pytest.mark.parametrize("auto", ["", '<auto val="1"/>', '<auto val="0"/>'])
def test_a_text_axis_over_dates_is_a_date_axis_unless_it_says_not(tmp_path, auto):
    def edit(text):
        text = re.sub("(</?)dateAx>", r"\1catAx>", text)
        return re.sub('<auto val="[^"]*"/>', "", text).replace("</catAx>", auto + "</catAx>")

    chart, drawn, _ = _drawn(_book(tmp_path, DAYS, edit=edit))
    assert chart.reason is None
    assert (drawn._layout.get("date_scale") is None) == ("0" in auto)


def test_text_among_the_dates_makes_a_text_axis(tmp_path):
    chart, drawn, _ = _drawn(_book(tmp_path, [DAYS[0], "later", DAYS[2]]))
    assert chart.reason is None
    assert "later" in [t.text for t in drawn.text]
    assert "date_scale" not in drawn._layout


def test_cells_that_are_not_all_dates_are_not_drawn(tmp_path):
    chart, _, _ = _drawn(_book(tmp_path, [DAYS[0], None, DAYS[2]]))
    assert chart.reason == "a date axis over cells that are not all dates"
    chart, _, _ = _drawn(_book(tmp_path, [DAYS[0], -5, DAYS[2]]))
    assert chart.reason == "a date axis over cells that are not all dates"


@pytest.mark.parametrize("unit", ["1", "0", "-3", "1e300", "nan", "inf", "0.4"])
def test_a_stated_unit_of_any_size_gives_few_labels(tmp_path, unit):
    def edit(text):
        return text.replace("</dateAx>", f'<majorUnit val="{unit}"/></dateAx>')

    far = [dt.date(1901, 1, 1), dt.date(1901, 1, 2), dt.date(9000, 1, 1)]
    chart, drawn, _ = _drawn(_book(tmp_path, far, edit=edit))
    assert chart.reason is None
    assert drawn is None or len(drawn.text) < 1100


def _spec(labels, slots, step, **more):
    font = rules.Font("Aptos Narrow", 9.0)
    fonts = dict.fromkeys(("title", "category", "value", "legend", "label"), font)
    return rules.Spec(400, 208, "line", None, None, (), True, False, tuple(labels), True, True,
                      fonts, date_slots=slots, date_step=step, **more)  # fmt: skip


def test_date_labels_take_a_fifth_more_room_than_text():
    spec = _spec(["1/1/2024"] * 10, 10, 1)
    font = spec.fonts["category"]
    wide, high = rules.width("1/1/2024", font, "windows"), rules.height(font, "windows")

    def angle(room):
        return rules.date_labels(spec, 10 * room, "windows")[0].angle

    assert angle(1.21 * wide) == 0
    assert rules.date_labels(spec, 10 * 1.21 * wide, "windows")[1] is False  # near: reported
    assert rules.date_labels(spec, 10 * 1.3 * wide, "windows")[1] is True
    assert angle(1.19 * wide) == 45
    assert angle(1.21 * high * 2**0.5) == 45
    assert angle(1.19 * high * 2**0.5) == 90


def test_date_labels_not_sure_of_are_not_claimed():
    # written out, a later month's word is wider than its share
    long = _spec(["May 1, 2024", "June 1, 2024", "September 1, 2024"], 3, 1)
    september = rules.width("September", long.fonts["category"], "windows")
    assert rules.date_labels(long, 3 * (september - 1), "windows")[1] is False
    # turned labels deep in a low chart, which Excel cuts
    deep = _spec(["Wednesday,September,25,2024"] * 20, 20, 1)
    assert rules.date_labels(deep, 400, "windows")[1] is False
    # a week apart on many slots, near the room 45 degrees takes
    weeks = _spec(["1/1/24"] * 19, 130, 7)
    high = rules.height(weeks.fonts["category"], "windows")
    assert rules.date_labels(weeks, 19 * 1.2 * high * 2**0.5 * 1.05, "windows")[1] is False


def test_units_past_a_year_of_months_are_not_certain():
    axis = dates.axis_of([_serial(2000, 1, 1), _serial(2024, 12, 1)], "months")
    assert dates.major_unit(axis, 20 * 12, 10, 30) == (2, "years", False)
