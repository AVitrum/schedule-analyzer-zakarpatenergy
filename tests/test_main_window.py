"""Qt smoke test of the main window (offscreen)."""

import os
from datetime import datetime, timedelta
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
pytest.importorskip("PySide6")

from PIL import Image  # noqa: E402
from PySide6.QtCore import QDate  # noqa: E402
from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

from analyze_schedule import ScheduleConfig  # noqa: E402
from src.ui.main_window import ScheduleAnalyzerWindow  # noqa: E402
from src.ui.result_builder import result_text  # noqa: E402

FIXTURE = Path(__file__).parent / "fixtures" / "2026-12-21.png"


@pytest.fixture(scope="module")
def app():
    """Single QApplication for the module."""
    return QApplication.instance() or QApplication([])


FIXTURE2 = Path(__file__).parent / "fixtures" / "2026-12-22.png"


@pytest.fixture
def dialogs(monkeypatch):
    """Record every QMessageBox.critical call instead of opening it."""
    calls = []
    monkeypatch.setattr(QMessageBox, "critical", lambda *args: calls.append(args))
    return calls


def _palette_image():
    """Small P-mode image that the frozen analysis cannot read."""
    return Image.new("P", (1280, 335))


def test_preview_tab_and_overlay_follow_queue(app, dialogs):
    """The preview tab exists, is empty first, and the overlay follows the queue."""
    window = ScheduleAnalyzerWindow()
    assert window.tabs.tabText(2) == "Зображення"
    assert not window.preview.has_image()
    window.queue_box.setCurrentText("Черга 2-1")
    assert window.preview.overlay_points() is None

    window.load_path(str(FIXTURE))
    assert window.preview.has_image()
    assert window.preview.overlay_points()[0][1] == ScheduleConfig.QUEUE_COORDINATES["Черга 2-1"]
    window.queue_box.setCurrentText("Черга 3-2")
    assert window.preview.overlay_points()[0][1] == ScheduleConfig.QUEUE_COORDINATES["Черга 3-2"]
    assert window._result is None
    window.preview.resize(900, 300)
    window.preview.grab()
    assert dialogs == []


def test_queue_change_reanalyses(app, dialogs):
    """A shown result is recomputed for the new queue without switching tabs."""
    window = ScheduleAnalyzerWindow()
    window.load_path(str(FIXTURE))
    window.queue_box.setCurrentText("Черга 1-1")
    window.analyze()
    window.tabs.setCurrentIndex(2)
    window.queue_box.setCurrentText("Черга 4-1")
    assert window._result["queue"] == "Черга 4-1"
    assert window.tabs.currentIndex() == 2
    assert window.result_label.text() == result_text(window._result)


def test_date_change_updates_result_and_json(app, dialogs):
    """Typed or button date changes reach the result, JSON and export name."""
    window = ScheduleAnalyzerWindow()
    window.load_path(str(FIXTURE))
    window.analyze()
    window.date_edit.setDate(QDate(2030, 1, 5))
    assert window._result["date"] == "05.01.2030"
    assert '"date": "05.01.2030"' in window._json_text()
    assert window._default_name("ics").endswith("20300105.ics")
    window.set_date_offset(0)
    assert window._result["date"] == datetime.now().strftime("%d.%m.%Y")


def test_new_image_clears_result_and_table(app, dialogs):
    """Loading another image removes the old result and comparison table."""
    window = ScheduleAnalyzerWindow()
    window.load_path(str(FIXTURE))
    window.analyze()
    window.compare_all()
    window.load_path(str(FIXTURE2))
    assert window._result is None
    assert window.result_label.text() == "Результат з’явиться тут"
    assert window.table.rowCount() == 0
    assert not window.copy_button.isEnabled()


def test_no_image_changes_show_no_dialog(app, dialogs):
    """Queue/date changes without an image are silent; the button still complains."""
    window = ScheduleAnalyzerWindow()
    window.queue_box.setCurrentText("Черга 5-1")
    window.date_edit.setDate(QDate(2031, 2, 3))
    window.set_date_offset(0)
    assert dialogs == []
    window.analyze()
    assert len(dialogs) == 1


def test_unanalysable_image_reports_once(app, dialogs):
    """A palette image does not crash the window and errors exactly once."""
    window = ScheduleAnalyzerWindow()
    window.load_image(_palette_image(), "p.gif")
    assert len(dialogs) == 1
    assert window.preview.has_image()
    assert window.preview.overlay_points() is None
    window.queue_box.setCurrentText("Черга 2-2")
    window.date_edit.setDate(QDate(2031, 2, 3))
    window.preview.resize(500, 200)
    window.preview.grab()
    assert len(dialogs) == 1


def test_analyze_fixture(app):
    """Loading a file and analyzing queue 1-1 shows the readable result."""
    window = ScheduleAnalyzerWindow()
    tomorrow = datetime.now() + timedelta(days=1)
    assert window.date_edit.date().day() == tomorrow.day
    assert not window.copy_button.isEnabled()

    assert window.load_path(str(FIXTURE))
    window.queue_box.setCurrentText("Черга 1-1")
    window.analyze()

    assert window.result_label.text() == "13:00 – 15:30\n\nЗагалом: 2 год 30 хв"
    assert window.copy_button.isEnabled()
    assert window.save_button.isEnabled()
    assert window.calendar_button.isEnabled()

    window.compare_all()
    assert window.table.rowCount() == 12
    assert window.table.item(0, 0).text() == "Черга 1-1"
    assert window.table.item(0, 2).text() == "2 год 30 хв"
