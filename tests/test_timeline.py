"""Tests for the comparison timeline, clipboard text and window wiring (offscreen)."""

import os
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
pytest.importorskip("PySide6")

from PIL import Image  # noqa: E402
from PySide6.QtCore import QPointF  # noqa: E402
from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

from src.ui.main_window import COMPARISON_TAB, ScheduleAnalyzerWindow  # noqa: E402
from src.ui.result_builder import analyze_all_queues, comparison_text  # noqa: E402
from src.ui.timeline import MIN_WIDTH, NAME_WIDTH, label_hours  # noqa: E402
from test_golden_analysis import EXPECTED  # noqa: E402

FIXTURES = Path(__file__).parent / "fixtures"
FIXTURE = FIXTURES / "2026-12-21.png"
FIXTURE2 = FIXTURES / "2026-12-22.png"


@pytest.fixture(scope="module")
def app():
    """Single QApplication for the module."""
    return QApplication.instance() or QApplication([])


@pytest.fixture(autouse=True)
def dialogs(monkeypatch):
    """Record QMessageBox.critical calls instead of opening a dialog."""
    calls = []
    monkeypatch.setattr(QMessageBox, "critical", lambda *args: calls.append(args))
    return calls


def _compared(path=FIXTURE):
    """A window with the image loaded and all queues compared."""
    window = ScheduleAnalyzerWindow()
    window.load_path(str(path))
    window.compare_all()
    return window


@pytest.mark.parametrize("name", ["2026-12-21", "2026-12-22"])
def test_timeline_matches_golden(app, name):
    """Bars, counts and totals of the window equal the golden results."""
    window = _compared(FIXTURES / f"{name}.png")
    expected = EXPECTED[name]
    bars = {}
    for queue, start, end, _rect in window.timeline.bars():
        bars.setdefault(queue, []).append({"start": start, "end": end})
    assert window.table.rowCount() == 12
    for row, data in enumerate(window._comparison):
        queue = data["queue"]
        outages = expected[queue]
        assert bars.get(queue, []) == outages
        assert window.table.item(row, 0).text() == queue
        assert window.table.item(row, 1).text() == str(len(outages))
        assert data["outages"] == outages


def test_bar_geometry_and_tooltip(app):
    """A 13:00–15:30 bar sits at the matching x range and has a tooltip."""
    window = _compared()
    window.resize(820, 840)
    timeline = window.timeline
    timeline.resize(MIN_WIDTH + 240, timeline.height())
    queue, start, end, rect = next(b for b in timeline.bars() if b[0] == "Черга 1-1")
    width = timeline.plot_width()
    assert rect.left() == pytest.approx(NAME_WIDTH + 13 / 24 * width)
    assert rect.right() == pytest.approx(NAME_WIDTH + 15.5 / 24 * width)
    assert timeline.tooltip_at(rect.center()) == "Черга 1-1: 13:00–15:30"
    assert timeline.tooltip_at(QPointF(1, 1)) is None


def test_analysis_outages_extend_rows_only(app):
    """analyze_all_queues keeps its old keys and adds the outage list."""
    rows = analyze_all_queues(_load(FIXTURE))
    for row in rows:
        assert set(row) == {"queue", "count", "hours", "minutes", "total_minutes", "outages"}
        assert row["count"] == len(row["outages"])


def _load(path):
    """Open a fixture image fully."""
    img = Image.open(path)
    img.load()
    return img


def test_selection_both_ways(app):
    """Queue box, lane click and table click all select the same queue; tab stays."""
    window = _compared()
    assert window.tabs.currentIndex() == COMPARISON_TAB
    window.queue_box.setCurrentText("Черга 3-2")
    assert window.timeline.selected() == "Черга 3-2"
    assert window.table.item(window.table.currentRow(), 0).text() == "Черга 3-2"

    window.timeline.resize(MIN_WIDTH, window.timeline.height())
    window.timeline.queue_clicked.emit("Черга 4-1")
    assert window.queue_box.currentText() == "Черга 4-1"
    assert window.timeline.selected() == "Черга 4-1"

    window.table.cellClicked.emit(1, 0)
    assert window.queue_box.currentText() == "Черга 1-2"
    assert window.timeline.selected() == "Черга 1-2"
    assert window.table.currentRow() == 1
    assert window.tabs.currentIndex() == COMPARISON_TAB

    lane = window.timeline.lane_rect(8).center()
    assert window.timeline.queue_at(lane) == window._comparison[8]["queue"]


def test_new_image_clears_comparison(app):
    """A new image removes timeline, table and stored rows; Copy turns off."""
    window = _compared()
    window.load_path(str(FIXTURE2))
    assert window._comparison is None
    assert window.table.rowCount() == 0
    assert window.timeline.bars() == []
    assert not window.timeline.has_rows()
    window.tabs.setCurrentIndex(COMPARISON_TAB)
    assert not window.copy_button.isEnabled()


def test_comparison_not_filled_by_analyze(app):
    """Single analysis never fills the comparison."""
    window = ScheduleAnalyzerWindow()
    window.load_path(str(FIXTURE))
    window.analyze()
    assert window._comparison is None
    assert window.table.rowCount() == 0


def test_comparison_text_content(app):
    """Header, one line per queue, periods joined by '; ', and the empty marker."""
    window = _compared()
    lines = comparison_text(window._comparison).split("\n")
    assert lines[0].split("\t") == ["Черга", "Відключень", "Загалом", "Періоди"]
    assert len(lines) == 13
    by_queue = {line.split("\t")[0]: line.split("\t") for line in lines[1:]}
    assert by_queue["Черга 1-2"] == ["Черга 1-2", "2", "4 год 30 хв", "08:00–10:30; 18:00–20:00"]
    assert by_queue["Черга 5-1"] == ["Черга 5-1", "0", "0 год 0 хв", "Без відключень"]


def test_copy_per_tab_and_enabled_state(app):
    """Copy yields JSON on other tabs, TSV on comparison; enabled per tab content."""
    window = ScheduleAnalyzerWindow()
    clipboard = QApplication.clipboard()
    window.tabs.setCurrentIndex(0)
    assert not window.copy_button.isEnabled()

    window.load_path(str(FIXTURE))
    window.compare_all()
    assert window.tabs.currentIndex() == COMPARISON_TAB
    assert window.copy_button.isEnabled()
    window.copy_button.click()
    assert clipboard.text() == comparison_text(window._comparison)
    assert "Порівняння скопійовано" in window.statusBar().currentMessage()

    window.tabs.setCurrentIndex(0)
    assert not window.copy_button.isEnabled()
    assert not window.save_button.isEnabled()

    window.queue_box.setCurrentText("Черга 1-1")
    window.analyze()
    assert window.copy_button.isEnabled()
    window.copy_button.click()
    assert clipboard.text() == window._json_text()
    assert clipboard.text().lstrip().startswith("{")

    window.load_path(str(FIXTURE2))
    window.compare_all()
    window.tabs.setCurrentIndex(COMPARISON_TAB)
    assert window.copy_button.isEnabled()
    assert window.save_button.isEnabled() is False


@pytest.mark.parametrize("width", [MIN_WIDTH, 560, 800])
def test_labels_never_overlap(app, width):
    """Labels at the minimum width (and wider) keep a gap and fit the plot."""
    window = ScheduleAnalyzerWindow()
    timeline = window.timeline
    timeline.resize(width, timeline.height())
    labels = timeline.axis_labels()
    assert labels[0][0] == "00:00" and labels[-1][0] == "24:00"
    for (_t1, c1, w1), (_t2, c2, w2) in zip(labels, labels[1:]):
        assert c1 + w1 / 2 < c2 - w2 / 2
    assert labels[0][1] - labels[0][2] / 2 >= 0
    assert labels[-1][1] + labels[-1][2] / 2 <= width


def test_label_hours_step_grows_when_narrow():
    """Narrow plots use a coarser step than wide ones, every label 2+ hours apart at min."""
    assert label_hours(1200, 40) == list(range(0, 25, 1))
    narrow = label_hours(380, 40)
    assert narrow[1] - narrow[0] >= 2


def test_buttons_styles(app):
    """Only Аналізувати is primary; stylesheets carry hover/focus/disabled states."""
    from src.themes.theme_manager import ModernTheme, build_stylesheet
    window = ScheduleAnalyzerWindow()
    primaries = [b.text() for b in window.findChildren(type(window.analyze_button))
                 if b.objectName() == "primary"]
    assert primaries == ["Аналізувати"]
    for dark in (False, True):
        sheet = build_stylesheet(ModernTheme.get_theme_colors(dark))
        for state in ("QPushButton:hover", "QPushButton:focus", "QPushButton:disabled",
                      "QPushButton#primary"):
            assert state in sheet
