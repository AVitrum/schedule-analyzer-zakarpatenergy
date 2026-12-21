"""Window tests for the schedule download, with a fake downloader (no network)."""

import json
import os
from datetime import datetime
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PIL import Image  # noqa: E402
from PySide6.QtCore import QSettings  # noqa: E402
from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

from src.net import config  # noqa: E402
from src.net.schedule_source import KYIV, DownloadResult, FailureKind  # noqa: E402
from src.ui.main_window import ScheduleAnalyzerWindow  # noqa: E402

FIXTURES = Path(__file__).parent / "fixtures"
IMAGE_21 = (FIXTURES / "2026-12-21.png").read_bytes()
IMAGE_22 = (FIXTURES / "2026-12-22.png").read_bytes()
NOW = datetime(2026, 12, 21, 12, 0, tzinfo=KYIV)


class FakeDownloader:
    """Answers the options and image requests from canned data, on demand."""

    def __init__(self, image=IMAGE_22, options_status=200, manual=False):
        self.urls = []
        self.image = image
        self.options_status = options_status
        self.manual = manual
        self.pending = []

    def get(self, url, max_bytes, callback):
        """Record the request and answer now, or keep it until `release`."""
        self.urls.append(url)
        if self.manual:
            self.pending.append((url, callback))
        else:
            callback(self._answer(url))

    def release(self):
        """Answer all kept requests (and any they cause)."""
        while self.pending:
            url, callback = self.pending.pop(0)
            callback(self._answer(url))

    def _answer(self, url):
        if self.options_status != 200:
            return DownloadResult(status=self.options_status)
        if "/api/options" in url:
            key = url.split("option_key=")[1]
            member = {"option_key": key, "value": "/media/a.png",
                      "date": "2026-12-21T10:00:00+00:00"}
            return DownloadResult(
                status=200, body=json.dumps({"hydra:member": [member]}).encode())
        return DownloadResult(status=200, body=self.image)


@pytest.fixture(scope="module")
def app():
    """Single QApplication for the module."""
    return QApplication.instance() or QApplication([])


@pytest.fixture(autouse=True)
def dialogs(monkeypatch):
    """Record QMessageBox.critical calls; a fetch must never open one."""
    calls = []
    monkeypatch.setattr(QMessageBox, "critical", lambda *args: calls.append(args))
    yield calls
    assert calls == []


@pytest.fixture
def make(app, tmp_path):
    """Factory for windows with isolated settings, a fake clock and a short cooldown."""
    windows = []

    def factory(downloader, auto=True, cooldown_ms=50):
        settings = QSettings(str(tmp_path / "s.ini"), QSettings.Format.IniFormat)
        settings.setValue(config.SETTINGS_AUTO_FETCH_KEY, auto)
        window = ScheduleAnalyzerWindow(
            downloader=downloader, settings=settings,
            clock=lambda: NOW, cooldown_ms=cooldown_ms)
        windows.append(window)
        return window

    yield factory
    for window in windows:
        window.close()


def test_startup_fetch_fills_everything(make):
    """The start-up download loads the image, result, comparison and date."""
    dl = FakeDownloader()
    window = make(dl)
    window.tabs.setCurrentIndex(2)
    window.fetch_on_start()
    assert window._image is not None
    assert window._result is not None
    assert window._comparison is not None and window.table.rowCount() == 12
    assert window.date_edit.date().toString("dd.MM.yyyy") == "22.12.2026"
    assert window.preview.has_image()
    assert "Перевірте дату" in window.fetch_label.text()
    assert window.tabs.currentIndex() == 2


def test_failure_keeps_image_and_shows_message(make):
    """A failed flow changes neither image nor result and shows the message."""
    window = make(FakeDownloader(), auto=False)
    window.load_image(Image.open(FIXTURES / "2026-12-21.png").copy(), "мій")
    window.analyze()
    before_image, before_result = window._image, window._result
    window._downloader = FakeDownloader(options_status=429)
    window.refresh()
    assert window._image is before_image
    assert window._result is before_result
    assert window.statusBar().currentMessage() == \
        "Сервер тимчасово відмовляє в доступі. Спробуйте пізніше."


def test_user_load_before_startup_download_wins(make):
    """An image loaded while the start-up download runs is kept."""
    dl = FakeDownloader(manual=True)
    window = make(dl)
    window.fetch_on_start()
    mine = Image.open(FIXTURES / "2026-12-21.png").copy()
    window.load_image(mine, "мій")
    dl.release()
    assert window._image is mine
    assert "відкинуто" in window.statusBar().currentMessage()


def test_refresh_replaces_user_image(make):
    """The refresh button is an explicit wish and replaces the user's image."""
    window = make(FakeDownloader(), auto=False)
    mine = Image.open(FIXTURES / "2026-12-21.png").copy()
    window.load_image(mine, "мій")
    window.refresh()
    assert window._image is not mine
    assert window._result is not None


def test_button_disabled_while_loading_and_cooldown(make, app):
    """The button is off while loading and during the cooldown, on afterwards."""
    dl = FakeDownloader(manual=True)
    window = make(dl, cooldown_ms=30)
    window.refresh_button.click()
    assert not window.refresh_button.isEnabled()
    window.refresh()  # ignored while loading
    dl.release()
    assert len(dl.urls) == 2
    assert not window.refresh_button.isEnabled()
    window.refresh()  # ignored during cooldown
    assert len(dl.urls) == 2
    deadline = datetime.now().timestamp() + 3
    while not window.refresh_button.isEnabled() and datetime.now().timestamp() < deadline:
        app.processEvents()
    assert window.refresh_button.isEnabled()


def test_option_off_makes_no_request(make):
    """With the option off, start-up sends nothing; the option is stored."""
    dl = FakeDownloader()
    window = make(dl, auto=False)
    window.fetch_on_start()
    assert dl.urls == []
    assert not window.auto_fetch_action.isChecked()
    window.auto_fetch_action.setChecked(True)
    assert window._settings.value(config.SETTINGS_AUTO_FETCH_KEY, type=bool) is True


def test_constructor_makes_no_request(make):
    """Building the window never fetches; the default option is on."""
    dl = FakeDownloader()
    window = make(dl)
    assert dl.urls == []
    assert window.auto_fetch_action.isChecked()


def test_at_most_three_requests(make):
    """Empty tomorrow and today slots end in a message after at most 3 requests."""
    class Empty(FakeDownloader):
        def _answer(self, url):
            if "/api/options" in url:
                key = url.split("option_key=")[1]
                member = {"option_key": key, "value": ""}
                return DownloadResult(
                    status=200, body=json.dumps({"hydra:member": [member]}).encode())
            return DownloadResult(error=FailureKind.UNEXPECTED)

    dl = Empty()
    window = make(dl)
    window.refresh()
    assert len(dl.urls) <= config.MAX_REQUESTS_PER_FLOW
    assert window.statusBar().currentMessage() == "На сайті поки немає зображення графіка."
    assert window._image is None


def test_default_downloader_is_lazy(make):
    """Without an injected downloader nothing is created until a fetch starts."""
    window = make(None, auto=False)
    assert window._downloader is None
    window.fetch_on_start()
    assert window._downloader is None
