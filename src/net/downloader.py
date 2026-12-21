"""Thin asynchronous QtNetwork wrapper implementing the flow's Downloader."""

from __future__ import annotations

from typing import Callable, Optional
from urllib.parse import urlsplit

from PySide6.QtCore import QObject, QUrl
from PySide6.QtNetwork import QNetworkAccessManager, QNetworkReply, QNetworkRequest

from src.net import config
from src.net.schedule_source import DownloadResult, FailureKind


def url_allowed(url: str) -> bool:
    """Return True for https URLs on the configured host only."""
    parts = urlsplit(url)
    return (
        parts.scheme == "https"
        and parts.hostname == config.HOST
        and "@" not in parts.netloc
    )


def exceeds_cap(received: int, max_bytes: int) -> bool:
    """Return True when the body received so far is over the cap."""
    return received > max_bytes


def map_network_error(error: QNetworkReply.NetworkError) -> FailureKind:
    """Map a Qt network error to a failure kind."""
    if error == QNetworkReply.NetworkError.TimeoutError:
        return FailureKind.TIMEOUT
    if error in (
        QNetworkReply.NetworkError.SslHandshakeFailedError,
        QNetworkReply.NetworkError.UnknownContentError,
        QNetworkReply.NetworkError.ProtocolFailure,
    ):
        return FailureKind.UNEXPECTED
    return FailureKind.NO_NETWORK


class HttpDownloader(QObject):
    """Non-blocking GET with timeout, size cap, no retries and no redirects."""

    def __init__(self, parent: Optional[QObject] = None) -> None:
        """Create the downloader with its own network manager."""
        super().__init__(parent)
        self._manager = QNetworkAccessManager(self)

    def get(
        self, url: str, max_bytes: int, callback: Callable[[DownloadResult], None]
    ) -> None:
        """Fetch ``url`` and call ``callback`` once; never blocks."""
        if not url_allowed(url):
            callback(DownloadResult(error=FailureKind.REDIRECT))
            return
        request = QNetworkRequest(QUrl(url))
        request.setRawHeader(b"User-Agent", config.USER_AGENT.encode("ascii"))
        request.setTransferTimeout(config.TIMEOUT_SECONDS * 1000)
        request.setAttribute(
            QNetworkRequest.Attribute.RedirectPolicyAttribute,
            QNetworkRequest.RedirectPolicy.ManualRedirectPolicy,
        )
        reply = self._manager.get(request)
        state = {"buf": bytearray(), "too_large": False}

        def on_ready() -> None:
            state["buf"] += bytes(reply.readAll())
            if exceeds_cap(len(state["buf"]), max_bytes) and not state["too_large"]:
                state["too_large"] = True
                reply.abort()

        def on_finished() -> None:
            status = reply.attribute(QNetworkRequest.Attribute.HttpStatusCodeAttribute)
            status = int(status) if status is not None else 0
            error = reply.error()
            reply.deleteLater()
            if state["too_large"]:
                result = DownloadResult(error=FailureKind.TOO_LARGE)
            elif 300 <= status <= 399:
                result = DownloadResult(status=status, error=FailureKind.REDIRECT)
            elif status and error != QNetworkReply.NetworkError.NoError:
                result = DownloadResult(status=status)
            elif error != QNetworkReply.NetworkError.NoError:
                result = DownloadResult(error=map_network_error(error))
            else:
                result = DownloadResult(status=status, body=bytes(state["buf"]))
            callback(result)

        reply.readyRead.connect(on_ready)
        reply.finished.connect(on_finished)
