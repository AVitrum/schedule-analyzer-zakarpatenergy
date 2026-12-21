"""Qt smoke test of the main window (offscreen)."""

import os
from datetime import datetime, timedelta
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
pytest.importorskip("PySide6")

from PySide6.QtWidgets import QApplication  # noqa: E402

from src.ui.main_window import ScheduleAnalyzerWindow  # noqa: E402

FIXTURE = Path(__file__).parent / "fixtures" / "2026-12-21.png"


@pytest.fixture(scope="module")
def app():
    """Single QApplication for the module."""
    return QApplication.instance() or QApplication([])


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
