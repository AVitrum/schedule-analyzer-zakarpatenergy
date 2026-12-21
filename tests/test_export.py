"""Export tests: Copy, Save and Calendar all use the stored result (offscreen Qt)."""

import json
import os
from datetime import datetime, timedelta
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
pytest.importorskip("PySide6")

from icalendar import Calendar  # noqa: E402
from PySide6.QtCore import QDate  # noqa: E402
from PySide6.QtWidgets import QApplication, QFileDialog  # noqa: E402

from src.ui.main_window import ScheduleAnalyzerWindow  # noqa: E402
from test_golden_analysis import EXPECTED  # noqa: E402

FIXTURE = Path(__file__).parent / "fixtures" / "2026-12-21.png"
GOLDEN = EXPECTED["2026-12-21"]


@pytest.fixture(scope="module")
def app():
    """Single QApplication for the module."""
    return QApplication.instance() or QApplication([])


@pytest.fixture
def window(app):
    """A window with the 21.12 fixture loaded, date 21.12.2026, queue 1-1 analysed."""
    win = ScheduleAnalyzerWindow()
    win.load_path(str(FIXTURE))
    win.date_edit.setDate(QDate(2026, 12, 21))
    win.queue_box.setCurrentText("Черга 1-1")
    win.analyze()
    return win


def _golden_events(queue, day):
    """Golden (summary, start, end) tuples for a queue on the given day."""
    events = []
    for outage in GOLDEN[queue]:
        def at(clock):
            hours, minutes = map(int, clock.split(":"))
            return day + timedelta(hours=hours, minutes=minutes)
        events.append((f"[!] Відключення електроенергії - {queue}",
                       at(outage["start"]), at(outage["end"])))
    return events


def _ics_events(path):
    """(summary, start, end) of every event, ignoring UID/DTSTAMP."""
    cal = Calendar.from_ical(Path(path).read_bytes())
    return [(str(e["SUMMARY"]), e["DTSTART"].dt.replace(tzinfo=None),
             e["DTEND"].dt.replace(tzinfo=None)) for e in cal.walk("VEVENT")]


def _save_to(monkeypatch, path):
    """Make the save dialog answer with a fixed path."""
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(path), ""))


def test_save_json_equals_stored_result(window, monkeypatch, tmp_path):
    """The saved JSON file equals the stored result dict."""
    target = tmp_path / "out.json"
    _save_to(monkeypatch, target)
    window.save_json()
    assert json.loads(target.read_text(encoding="utf-8")) == window._result


def test_copy_json_equals_stored_result(window):
    """Copy on the result tab puts the stored result JSON on the clipboard."""
    window.tabs.setCurrentIndex(0)
    window.copy_button.click()
    assert json.loads(QApplication.clipboard().text()) == window._result


def test_calendar_matches_golden(window, monkeypatch, tmp_path):
    """Exported events equal the golden events."""
    target = tmp_path / "a.ics"
    _save_to(monkeypatch, target)
    window.export_calendar()
    assert _ics_events(target) == _golden_events("Черга 1-1", datetime(2026, 12, 21))


def test_calendar_after_queue_change(window, monkeypatch, tmp_path):
    """After the queue changes, the calendar and JSON follow the new queue."""
    window.queue_box.setCurrentText("Черга 1-2")
    target = tmp_path / "b.ics"
    _save_to(monkeypatch, target)
    window.export_calendar()
    assert _ics_events(target) == _golden_events("Черга 1-2", datetime(2026, 12, 21))
    assert len(_ics_events(target)) == 2
    jpath = tmp_path / "b.json"
    _save_to(monkeypatch, jpath)
    window.save_json()
    assert json.loads(jpath.read_text(encoding="utf-8"))["queue"] == "Черга 1-2"


def test_calendar_after_date_change(window, monkeypatch, tmp_path):
    """After the date changes, events move to the new date."""
    window.date_edit.setDate(QDate(2026, 12, 25))
    target = tmp_path / "c.ics"
    _save_to(monkeypatch, target)
    window.export_calendar()
    assert _ics_events(target) == _golden_events("Черга 1-1", datetime(2026, 12, 25))
    jpath = tmp_path / "c.json"
    _save_to(monkeypatch, jpath)
    window.save_json()
    assert json.loads(jpath.read_text(encoding="utf-8"))["date"] == "25.12.2026"
