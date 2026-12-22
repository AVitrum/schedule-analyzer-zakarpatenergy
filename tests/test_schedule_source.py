"""Tests for the Qt-free schedule source rules, using a fake downloader."""

import json
from datetime import datetime, timezone
from pathlib import Path

import pytest

from src.net import config
from src.net.schedule_source import (
    KYIV, DownloadResult, FailureKind, build_image_url, parse_options,
    plan_flow, schedule_date, source_label, usable,
)

FIXTURE = (Path(__file__).parent / "fixtures" / "2026-12-22.png").read_bytes()
NOW = datetime(2026, 12, 22, 12, 0, tzinfo=KYIV)


def options(slot, value="/media/2026/12/a_GPV.png", date="2026-12-22T08:00:00+00:00"):
    member = {"option_key": f"pw_gpv_image_{slot}", "date": date}
    if value is not None:
        member["value"] = value
    return json.dumps({"hydra:member": [member]}).encode()


class FakeDownloader:
    """Answers by URL from a dict and records every request."""

    def __init__(self, answers):
        self.answers = answers
        self.urls = []

    def get(self, url, max_bytes, callback):
        self.urls.append(url)
        callback(self.answers[url])


def opt_url(slot):
    return f"https://{config.HOST}{config.API_PATH}?option_key=pw_gpv_image_{slot}"


def img_url(path="/media/2026/12/a_GPV.png"):
    return f"https://{config.HOST}{path}"


def ok(body):
    return DownloadResult(status=200, body=body)


def run(answers, now=NOW):
    dl = FakeDownloader(answers)
    out = []
    plan_flow(dl, now, out.append)
    assert len(out) == 1
    assert len(dl.urls) <= config.MAX_REQUESTS_PER_FLOW
    assert out[0].requests_made == len(dl.urls)
    return out[0], dl


def test_tomorrow_present():
    res, dl = run({opt_url("tomorrow"): ok(options("tomorrow")), img_url(): ok(FIXTURE)})
    assert res.ok and res.slot == "tomorrow"
    assert res.schedule_date.isoformat() == "2026-12-23"
    assert res.image == FIXTURE
    assert len(dl.urls) == 2


def test_only_today():
    res, dl = run({
        opt_url("tomorrow"): ok(options("tomorrow", value="/")),
        opt_url("today"): ok(options("today")),
        img_url(): ok(FIXTURE),
    })
    assert res.ok and res.slot == "today"
    assert res.schedule_date.isoformat() == "2026-12-22"
    assert len(dl.urls) == 3


def test_neither():
    res, _ = run({
        opt_url("tomorrow"): ok(options("tomorrow", value=None)),
        opt_url("today"): ok(options("today", value="x")),
    })
    assert res.failure == FailureKind.NO_IMAGE and res.message


def test_stale_tomorrow_is_today():
    old = "2026-12-21T20:08:06+00:00"  # 22:08 Kyiv the previous day
    res, _ = run({opt_url("tomorrow"): ok(options("tomorrow", date=old)), img_url(): ok(FIXTURE)})
    assert res.schedule_date.isoformat() == "2026-12-22"


def test_midnight_boundary():
    # 2026-12-21T22:00:00Z is exactly 00:00 on 22 Dec in Kyiv (UTC+2)
    at = datetime(2026, 12, 21, 22, 0, tzinfo=timezone.utc)
    before = datetime(2026, 12, 21, 21, 59, tzinfo=timezone.utc)
    assert schedule_date("tomorrow", at, NOW).isoformat() == "2026-12-23"
    assert schedule_date("tomorrow", before, NOW).isoformat() == "2026-12-22"


@pytest.mark.parametrize("now,upload,expected", [
    # DST start 2026-03-29: Kyiv midnight is 22:00Z on the 28th (UTC+2)
    (datetime(2026, 3, 29, 12, 0, tzinfo=KYIV),
     datetime(2026, 3, 28, 22, 0, tzinfo=timezone.utc), "2026-03-30"),
    (datetime(2026, 3, 29, 12, 0, tzinfo=KYIV),
     datetime(2026, 3, 28, 21, 59, tzinfo=timezone.utc), "2026-03-29"),
    # day after DST start: midnight is 21:00Z on the 29th (UTC+3)
    (datetime(2026, 3, 30, 12, 0, tzinfo=KYIV),
     datetime(2026, 3, 29, 21, 0, tzinfo=timezone.utc), "2026-03-31"),
    (datetime(2026, 3, 30, 12, 0, tzinfo=KYIV),
     datetime(2026, 3, 29, 20, 59, tzinfo=timezone.utc), "2026-03-30"),
    # DST end 2026-10-25: day starts at 21:00Z on the 24th (UTC+3)
    (datetime(2026, 10, 25, 12, 0, tzinfo=KYIV),
     datetime(2026, 10, 24, 21, 0, tzinfo=timezone.utc), "2026-10-26"),
    (datetime(2026, 10, 25, 12, 0, tzinfo=KYIV),
     datetime(2026, 10, 24, 20, 59, tzinfo=timezone.utc), "2026-10-25"),
    # next day starts at 22:00Z on the 25th (UTC+2)
    (datetime(2026, 10, 26, 12, 0, tzinfo=KYIV),
     datetime(2026, 10, 25, 22, 0, tzinfo=timezone.utc), "2026-10-27"),
    (datetime(2026, 10, 26, 12, 0, tzinfo=KYIV),
     datetime(2026, 10, 25, 21, 59, tzinfo=timezone.utc), "2026-10-26"),
])
def test_dst_days(now, upload, expected):
    assert schedule_date("tomorrow", upload, now).isoformat() == expected


def test_now_given_in_utc_uses_kyiv_date():
    now = datetime(2026, 12, 21, 22, 30, tzinfo=timezone.utc)
    assert schedule_date("today", None, now).isoformat() == "2026-12-22"


@pytest.mark.parametrize("status,kind", [
    (429, FailureKind.RATE_LIMITED), (403, FailureKind.RATE_LIMITED),
    (503, FailureKind.SERVER_ERROR), (404, FailureKind.UNEXPECTED),
])
def test_http_errors(status, kind):
    res, dl = run({opt_url("tomorrow"): DownloadResult(status=status)})
    assert res.failure == kind and len(dl.urls) == 1


@pytest.mark.parametrize("kind", [FailureKind.TIMEOUT, FailureKind.NO_NETWORK,
                                  FailureKind.TOO_LARGE, FailureKind.REDIRECT])
def test_transport_errors(kind):
    res, _ = run({opt_url("tomorrow"): DownloadResult(error=kind)})
    assert res.failure == kind and res.message


@pytest.mark.parametrize("body", [b"{not json", b"[]", b'{"hydra:member": []}',
                                  b'{"hydra:member": [5]}', b'{"hydra:member": 3}',
                                  b"\xff\xfe", b"null"])
def test_broken_json(body):
    res, _ = run({opt_url("tomorrow"): ok(body)})
    assert res.failure == FailureKind.UNEXPECTED


def test_image_too_large_and_not_image():
    res, _ = run({opt_url("tomorrow"): ok(options("tomorrow")),
                  img_url(): DownloadResult(error=FailureKind.TOO_LARGE)})
    assert res.failure == FailureKind.TOO_LARGE
    res, _ = run({opt_url("tomorrow"): ok(options("tomorrow")),
                  img_url(): ok(b"<html>hi</html>")})
    assert res.failure == FailureKind.NOT_IMAGE
    res, _ = run({opt_url("tomorrow"): ok(options("tomorrow")),
                  img_url(): ok(FIXTURE[:200])})
    assert res.failure == FailureKind.NOT_IMAGE


def test_caps_are_passed():
    caps = []

    class Capture(FakeDownloader):
        def get(self, url, max_bytes, callback):
            caps.append(max_bytes)
            super().get(url, max_bytes, callback)

    dl = Capture({opt_url("tomorrow"): ok(options("tomorrow")), img_url(): ok(FIXTURE)})
    plan_flow(dl, NOW, lambda r: None)
    assert caps == [config.JSON_MAX_BYTES, config.IMAGE_MAX_BYTES]


@pytest.mark.parametrize("value", [
    "../x.png", "//evil/media/a.png", "https://evil/media/a.png",
    "/media/a.png?x=1", "/media/a.png#f", "/media/%2e%2e/a.png", "/media/%2fa.png",
    "/other/a.png", "/media/a.exe", "/media/../a.png", "/media/a\\b.png",
    "/media//a.png", "/media/..png", "/", "", None, 5, ["/media/a.png"],
])
def test_hostile_values(value):
    assert build_image_url(value) is None


def test_hostile_value_in_answer_fails_safely():
    res, dl = run({opt_url("tomorrow"): ok(options("tomorrow", value="//evil/media/a.png"))})
    assert res.failure == FailureKind.UNEXPECTED and len(dl.urls) == 1


def test_good_values():
    assert build_image_url("/media/2026/12/6b296e1202209_GPV.png") == (
        f"https://{config.HOST}/media/2026/12/6b296e1202209_GPV.png")
    assert build_image_url("/media/a.JPG")
    assert not usable("x") and not usable(None) and usable("ab")


def test_parse_wrong_key_is_unexpected():
    assert parse_options(options("today"), "tomorrow") is None


def test_source_label():
    up = datetime(2026, 12, 21, 20, 8, 6, tzinfo=timezone.utc)
    text = source_label("tomorrow", up)
    assert "(завтра)" in text and "опубліковано 21.12.2026 22:08" in text
    assert "завантажено" not in text
    assert text.endswith("Перевірте дату в заголовку зображення.")
    assert "(сьогодні)" in source_label("today", None)
