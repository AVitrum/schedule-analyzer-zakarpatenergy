"""Qt-free rules for choosing, fetching and validating the schedule image."""

from __future__ import annotations

import io
import json
import re
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta, timezone
from enum import Enum
from typing import Any, Callable, Optional, Protocol
from zoneinfo import ZoneInfo

from PIL import Image

from src.net import config

KYIV = ZoneInfo(config.TIMEZONE)

SLOT_TODAY = "today"
SLOT_TOMORROW = "tomorrow"

_SLOT_KEYS = {
    SLOT_TODAY: config.OPTION_KEY_TODAY,
    SLOT_TOMORROW: config.OPTION_KEY_TOMORROW,
}
_SLOT_LABELS = {SLOT_TODAY: "сьогодні", SLOT_TOMORROW: "завтра"}

_SEGMENT_RE = re.compile(r"^[A-Za-z0-9_\-]+(?:\.[A-Za-z0-9_\-]+)*$")


class FailureKind(Enum):
    """Reasons why the flow could not deliver an image."""

    RATE_LIMITED = "rate_limited"
    SERVER_ERROR = "server_error"
    TIMEOUT = "timeout"
    NO_NETWORK = "no_network"
    UNEXPECTED = "unexpected"
    TOO_LARGE = "too_large"
    NOT_IMAGE = "not_image"
    NO_IMAGE = "no_image"
    REDIRECT = "redirect"


FAILURE_MESSAGES = {
    FailureKind.RATE_LIMITED: "Сервер тимчасово відмовляє в доступі. Спробуйте пізніше.",
    FailureKind.SERVER_ERROR: "Помилка на сервері постачальника. Спробуйте пізніше.",
    FailureKind.TIMEOUT: "Сервер не відповів вчасно.",
    FailureKind.NO_NETWORK: "Немає з'єднання з мережею.",
    FailureKind.UNEXPECTED: "Отримано несподівану відповідь сервера.",
    FailureKind.TOO_LARGE: "Відповідь сервера завелика.",
    FailureKind.NOT_IMAGE: "Отримані дані не є зображенням.",
    FailureKind.NO_IMAGE: "На сайті поки немає зображення графіка.",
    FailureKind.REDIRECT: "Сервер переспрямував на іншу адресу. Запит скасовано.",
}


@dataclass(frozen=True)
class DownloadResult:
    """Outcome of one request: a body with its HTTP status, or a failure."""

    status: int = 0
    body: bytes = b""
    error: Optional[FailureKind] = None


class Downloader(Protocol):
    """Asynchronous GET interface the flow depends on."""

    def get(
        self, url: str, max_bytes: int, callback: Callable[[DownloadResult], None]
    ) -> None:
        """Fetch ``url`` and call ``callback`` once with the result."""


@dataclass(frozen=True)
class SlotInfo:
    """What the options answer says about one slot."""

    value: Optional[str]
    upload_utc: Optional[datetime]


@dataclass(frozen=True)
class FlowResult:
    """Final outcome of a flow: image data or a short failure message."""

    image: Optional[bytes] = None
    slot: Optional[str] = None
    upload_utc: Optional[datetime] = None
    schedule_date: Optional[date] = None
    failure: Optional[FailureKind] = None
    requests_made: int = 0

    @property
    def ok(self) -> bool:
        """True when an image was delivered."""
        return self.image is not None

    @property
    def message(self) -> str:
        """Short Ukrainian failure message, empty on success."""
        return FAILURE_MESSAGES[self.failure] if self.failure else ""


def usable(value: Any) -> bool:
    """Return True when ``value`` can name an image (a string longer than 1 char)."""
    return isinstance(value, str) and len(value) > 1


def build_image_url(value: Any) -> Optional[str]:
    """Return the https URL for a ``/media/...`` image path, or None if unsafe."""
    if not usable(value) or not value.startswith(config.MEDIA_PREFIX):
        return None
    if not value.lower().endswith(config.IMAGE_EXTENSIONS):
        return None
    segments = value[1:].split("/")
    if not all(_SEGMENT_RE.match(s) for s in segments):
        return None
    if any(".." in s for s in segments):
        return None
    return f"https://{config.HOST}{value}"


def build_options_url(slot: str) -> str:
    """Return the options API URL for ``slot``."""
    return f"https://{config.HOST}{config.API_PATH}?option_key={_SLOT_KEYS[slot]}"


def parse_options(body: bytes, slot: str) -> Optional[SlotInfo]:
    """Parse the options answer; None means an unexpected shape. Never raises."""
    try:
        data = json.loads(body.decode("utf-8"))
        member = data["hydra:member"][0]
        if not isinstance(member, dict):
            return None
        if member.get("option_key") != _SLOT_KEYS[slot]:
            return None
        value = member.get("value")
        return SlotInfo(value if isinstance(value, str) else None,
                        _parse_upload(member.get("date")))
    except (ValueError, KeyError, IndexError, TypeError, AttributeError):
        return None


def _parse_upload(raw: Any) -> Optional[datetime]:
    if not isinstance(raw, str):
        return None
    try:
        parsed = datetime.fromisoformat(raw)
    except ValueError:
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


def schedule_date(slot: str, upload_utc: Optional[datetime], now_kyiv: datetime) -> date:
    """Return the schedule date for a slot.

    A "tomorrow" image uploaded before the start of today (Kyiv) is a stale
    image that is really today's schedule.
    """
    today = now_kyiv.astimezone(KYIV).date()
    if slot == SLOT_TODAY:
        return today
    if upload_utc is not None:
        day_start = datetime.combine(today, time.min, tzinfo=KYIV)
        if upload_utc.astimezone(KYIV) < day_start:
            return today
    return today + timedelta(days=1)


def is_image(body: bytes) -> bool:
    """Return True when ``body`` fully decodes as a PNG or JPEG image."""
    try:
        with Image.open(io.BytesIO(body)) as img:
            if img.format not in ("PNG", "JPEG"):
                return False
            img.load()
        return True
    except Exception:
        return False


def classify_status(status: int) -> Optional[FailureKind]:
    """Map an HTTP status to a failure kind; None for 200."""
    if status == 200:
        return None
    if status in (403, 429):
        return FailureKind.RATE_LIMITED
    if 500 <= status <= 599:
        return FailureKind.SERVER_ERROR
    if 300 <= status <= 399:
        return FailureKind.REDIRECT
    return FailureKind.UNEXPECTED


def source_label(slot: str, upload_utc: Optional[datetime]) -> str:
    """Ukrainian caption telling where the image came from."""
    text = f"Джерело: сайт постачальника ({_SLOT_LABELS[slot]})"
    if upload_utc is not None:
        stamp = upload_utc.astimezone(KYIV).strftime("%d.%m.%Y %H:%M")
        text += f", опубліковано {stamp}"
    return text + ". Перевірте дату в заголовку зображення."


class _Flow:
    def __init__(self, downloader: Downloader, now_kyiv: datetime,
                 on_done: Callable[[FlowResult], None]) -> None:
        self._dl = downloader
        self._now = now_kyiv
        self._on_done = on_done
        self._requests = 0
        self._finished = False

    def _request(self, url: str, cap: int, cb: Callable[[DownloadResult], None]) -> bool:
        if self._requests >= config.MAX_REQUESTS_PER_FLOW:
            self._fail(FailureKind.UNEXPECTED)
            return False
        self._requests += 1
        self._dl.get(url, cap, cb)
        return True

    def _fail(self, kind: FailureKind) -> None:
        self._finish(FlowResult(failure=kind, requests_made=self._requests))

    def _finish(self, result: FlowResult) -> None:
        if not self._finished:
            self._finished = True
            self._on_done(result)

    @staticmethod
    def _error(res: DownloadResult) -> Optional[FailureKind]:
        return res.error or classify_status(res.status)

    def start(self) -> None:
        self._ask(SLOT_TOMORROW)

    def _ask(self, slot: str) -> None:
        self._request(build_options_url(slot), config.JSON_MAX_BYTES,
                      lambda res: self._on_options(slot, res))

    def _on_options(self, slot: str, res: DownloadResult) -> None:
        err = self._error(res)
        if err:
            return self._fail(err)
        info = parse_options(res.body, slot)
        if info is None:
            return self._fail(FailureKind.UNEXPECTED)
        url = build_image_url(info.value) if usable(info.value) else None
        if url is None:
            if usable(info.value):
                return self._fail(FailureKind.UNEXPECTED)
            if slot == SLOT_TOMORROW:
                return self._ask(SLOT_TODAY)
            return self._fail(FailureKind.NO_IMAGE)
        self._request(url, config.IMAGE_MAX_BYTES,
                      lambda r: self._on_image(slot, info, r))

    def _on_image(self, slot: str, info: SlotInfo, res: DownloadResult) -> None:
        err = self._error(res)
        if err:
            return self._fail(err)
        if not is_image(res.body):
            return self._fail(FailureKind.NOT_IMAGE)
        self._finish(FlowResult(
            image=res.body, slot=slot, upload_utc=info.upload_utc,
            schedule_date=schedule_date(slot, info.upload_utc, self._now),
            requests_made=self._requests))


def plan_flow(downloader: Downloader, now_kyiv: datetime,
              on_done: Callable[[FlowResult], None]) -> None:
    """Run the fetch flow: tomorrow first, then today; at most 3 requests.

    ``on_done`` is called exactly once, possibly after the downloader answers
    asynchronously.
    """
    _Flow(downloader, now_kyiv, on_done).start()
