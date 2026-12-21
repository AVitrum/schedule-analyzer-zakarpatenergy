"""Tests for the downloader guards; no sockets are opened."""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtNetwork import QNetworkReply  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from src.net import config
from src.net.downloader import HttpDownloader, exceeds_cap, map_network_error, url_allowed
from src.net.schedule_source import FailureKind


def test_url_allowed():
    assert url_allowed(f"https://{config.HOST}/media/a.png")
    assert not url_allowed(f"http://{config.HOST}/media/a.png")
    assert not url_allowed("https://evil.example/media/a.png")
    assert not url_allowed(f"https://{config.HOST}.evil.example/a.png")
    assert not url_allowed(f"https://user@evil.example@{config.HOST}/a")
    assert not url_allowed("file:///etc/passwd")


def test_exceeds_cap():
    assert not exceeds_cap(config.JSON_MAX_BYTES, config.JSON_MAX_BYTES)
    assert exceeds_cap(config.JSON_MAX_BYTES + 1, config.JSON_MAX_BYTES)


def test_error_mapping():
    err = QNetworkReply.NetworkError
    assert map_network_error(err.TimeoutError) == FailureKind.TIMEOUT
    assert map_network_error(err.HostNotFoundError) == FailureKind.NO_NETWORK
    assert map_network_error(err.SslHandshakeFailedError) == FailureKind.UNEXPECTED


def test_refuses_foreign_and_plain_http_without_network():
    app = QApplication.instance() or QApplication([])
    assert app is not None
    downloader = HttpDownloader()
    seen = []
    downloader.get("http://" + config.HOST + "/x", 10, seen.append)
    downloader.get("https://evil.example/x", 10, seen.append)
    assert [r.error for r in seen] == [FailureKind.REDIRECT, FailureKind.REDIRECT]
