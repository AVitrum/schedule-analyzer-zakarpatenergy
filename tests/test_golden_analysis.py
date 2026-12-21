"""Golden tests locking in the current output of the schedule analysis code.

NOTE: the 21.12 image contains quarter-hour outages that the code reads 15
minutes off (e.g. 1-1 is really 13:00-15:15 but is read as 13:00-15:30).
This is known and kept on purpose, so these tests expect the CURRENT output,
not the true times.
"""

import random
from datetime import datetime, timedelta
from pathlib import Path

import pytest
from icalendar import Calendar
from PIL import Image

from analyze_schedule import ScheduleConfig, analyze_row, resize_image, time_to_string
from src.utils.calendar_export import CalendarExporter
from src.utils.time_calculator import calculate_total_time, queue_sort_key

FIXTURES = Path(__file__).parent / "fixtures"

QUEUES = [f"Черга {i}-{j}" for i in range(1, 7) for j in (1, 2)]


def _o(*pairs):
    """Build an outage list from (start, end) string pairs."""
    return [{"start": s, "end": e} for s, e in pairs]


EXPECTED = {
    "2026-12-21": {
        "Черга 1-1": _o(("13:00", "15:30")),
        "Черга 1-2": _o(("08:00", "10:30"), ("18:00", "20:00")),
        "Черга 2-1": _o(("08:00", "10:30"), ("18:00", "20:00")),
        "Черга 2-2": _o(("16:00", "18:00")),
        "Черга 3-1": _o(("10:30", "13:00")),
        "Черга 3-2": _o(("10:30", "13:00")),
        "Черга 4-1": _o(("14:00", "16:00")),
        "Черга 4-2": _o(("13:00", "15:30")),
        "Черга 5-1": [],
        "Черга 5-2": _o(("15:30", "18:00")),
        "Черга 6-1": _o(("15:30", "18:00")),
        "Черга 6-2": _o(("18:00", "20:00")),
    },
    "2026-12-22": {
        "Черга 1-1": _o(("10:00", "12:00")),
        "Черга 1-2": _o(("10:00", "12:00")),
        "Черга 2-1": _o(("12:00", "14:00")),
        "Черга 2-2": _o(("12:00", "14:00")),
        "Черга 3-1": _o(("18:00", "20:00")),
        "Черга 3-2": _o(("18:00", "20:00")),
        "Черга 4-1": _o(("16:00", "18:00")),
        "Черга 4-2": _o(("16:00", "18:00")),
        "Черга 5-1": _o(("14:00", "16:00")),
        "Черга 5-2": _o(("14:00", "16:00")),
        "Черга 6-1": _o(("08:00", "10:00")),
        "Черга 6-2": _o(("08:00", "10:00")),
    },
}

# (hours, minutes, total_minutes) derived by hand from EXPECTED.
EXPECTED_TOTALS = {
    "2026-12-21": {
        "Черга 1-1": (2, 30, 150),
        "Черга 1-2": (4, 30, 270),
        "Черга 2-1": (4, 30, 270),
        "Черга 2-2": (2, 0, 120),
        "Черга 3-1": (2, 30, 150),
        "Черга 3-2": (2, 30, 150),
        "Черга 4-1": (2, 0, 120),
        "Черга 4-2": (2, 30, 150),
        "Черга 5-1": (0, 0, 0),
        "Черга 5-2": (2, 30, 150),
        "Черга 6-1": (2, 30, 150),
        "Черга 6-2": (2, 0, 120),
    },
    "2026-12-22": {q: (2, 0, 120) for q in QUEUES},
}

DATES = sorted(EXPECTED)


def analyze_queue(date: str, queue: str):
    """Run the same pipeline as the UI for one queue of one fixture image."""
    with Image.open(FIXTURES / f"{date}.png") as raw:
        img = resize_image(raw)
        y = ScheduleConfig.QUEUE_COORDINATES[queue]
        outages = analyze_row(img, y)
    return [{"start": time_to_string(s), "end": time_to_string(e)} for s, e in outages]


@pytest.mark.parametrize("date", DATES)
@pytest.mark.parametrize("queue", QUEUES)
def test_outages_per_queue(date, queue):
    """Each queue's outage list equals the recorded golden data."""
    assert analyze_queue(date, queue) == EXPECTED[date][queue]


@pytest.mark.parametrize("date", DATES)
@pytest.mark.parametrize("queue", QUEUES)
def test_totals_per_queue(date, queue):
    """Total outage time per queue equals the hand-derived literal."""
    assert calculate_total_time(analyze_queue(date, queue)) == EXPECTED_TOTALS[date][queue]


@pytest.mark.parametrize("date", DATES)
def test_queue_sort_order(date):
    """Shuffled comparison results sort back to 1-1, 1-2, ..., 6-2."""
    results = [{"queue": q, "outages": analyze_queue(date, q)} for q in QUEUES]
    random.Random(1234).shuffle(results)
    results.sort(key=queue_sort_key)
    assert [r["queue"] for r in results] == QUEUES


def _export(tmp_path, queue, outages, date=datetime(2026, 12, 21)):
    """Export to a temp .ics and return (result, path, parsed events or None)."""
    path = tmp_path / "x.ics"
    result = CalendarExporter.export_to_ics(
        {"queue": queue, "outages": outages}, date, str(path)
    )
    events = None
    if path.exists():
        cal = Calendar.from_ical(path.read_bytes())
        events = [c for c in cal.walk("VEVENT")]
    return result, path, events


def _check_event(event, queue, start, end):
    """Assert summary, times, timezone and the two alarms of one event."""
    assert str(event["SUMMARY"]) == f"[!] Відключення електроенергії - {queue}"
    for key, expected in (("DTSTART", start), ("DTEND", end)):
        prop = event[key]
        assert prop.params["TZID"] == "Europe/Kiev"
        assert prop.dt.replace(tzinfo=None) == expected
        assert prop.dt.utcoffset() == timedelta(hours=2)
    alarms = [c for c in event.walk("VALARM")]
    assert len(alarms) == 2
    by_trigger = {a["TRIGGER"].dt: str(a["DESCRIPTION"]) for a in alarms}
    assert by_trigger == {
        timedelta(minutes=-15): f"[!] Відключення через 15 хвилин - {queue}",
        timedelta(minutes=-5): f"[!] Відключення через 5 хвилин - {queue}",
    }
    assert all(str(a["ACTION"]) == "DISPLAY" for a in alarms)


def test_ics_export_multi_outage(tmp_path):
    """21.12 queue 1-2 exports two events with correct times and alarms."""
    queue = "Черга 1-2"
    outages = analyze_queue("2026-12-21", queue)
    result, path, events = _export(tmp_path, queue, outages)
    assert result == (True, str(path))
    assert len(events) == 2
    d = datetime(2026, 12, 21)
    _check_event(events[0], queue, d.replace(hour=8), d.replace(hour=10, minute=30))
    _check_event(events[1], queue, d.replace(hour=18), d.replace(hour=20))


def test_ics_export_single_outage(tmp_path):
    """21.12 queue 1-1 exports exactly one event with correct times."""
    queue = "Черга 1-1"
    outages = analyze_queue("2026-12-21", queue)
    result, path, events = _export(tmp_path, queue, outages)
    assert result == (True, str(path))
    assert len(events) == 1
    d = datetime(2026, 12, 21)
    _check_event(events[0], queue, d.replace(hour=13), d.replace(hour=15, minute=30))


def test_ics_export_no_outages_writes_nothing(tmp_path):
    """A queue without outages returns the error message and writes no file."""
    queue = "Черга 5-1"
    outages = analyze_queue("2026-12-21", queue)
    result, path, events = _export(tmp_path, queue, outages)
    assert result == (False, "Немає відключень для експорту")
    assert not path.exists()
    assert list(tmp_path.iterdir()) == []


def test_ics_export_midnight_end(tmp_path):
    """An outage ending at 24:00 gets DTEND at 00:00 of the next day."""
    queue = "Черга 1-1"
    result, _, events = _export(tmp_path, queue, _o(("22:00", "24:00")))
    assert result[0] is True
    _check_event(events[0], queue, datetime(2026, 12, 21, 22), datetime(2026, 12, 22, 0))
