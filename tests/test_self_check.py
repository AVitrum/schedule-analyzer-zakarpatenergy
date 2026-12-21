"""Tests for the window-less self-check and the start-size clamp."""

import os
from datetime import datetime
from pathlib import Path

import pytest
from icalendar import Calendar

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QRect  # noqa: E402

from main import main  # noqa: E402
from src.self_check import run_self_check  # noqa: E402
from src.ui.main_window import clamp_size  # noqa: E402
from test_golden_analysis import EXPECTED  # noqa: E402

FIXTURE = Path(__file__).parent / "fixtures" / "2026-12-21.png"


def _times(path):
    """Start and end clock times of every event in an .ics file."""
    cal = Calendar.from_ical(Path(path).read_bytes())
    return [(e["DTSTART"].dt.strftime("%H:%M"), e["DTEND"].dt.strftime("%H:%M"))
            for e in cal.walk("VEVENT")]


def test_self_check_writes_golden_events(tmp_path):
    """The self-check ICS holds exactly the golden outages."""
    out = tmp_path / "c.ics"
    assert run_self_check(str(FIXTURE), str(out), "Черга 1-2", datetime(2026, 12, 21)) == 0
    golden = EXPECTED["2026-12-21"]["Черга 1-2"]
    assert _times(out) == [(o["start"], o["end"]) for o in golden]


def test_self_check_fails_cleanly(tmp_path):
    """A missing image or a queue without outages gives exit code 1."""
    assert run_self_check(str(tmp_path / "none.png"), str(tmp_path / "x.ics")) == 1
    assert run_self_check(str(FIXTURE), str(tmp_path / "y.ics"), "Черга 5-1") == 1


def test_main_option_runs_self_check(tmp_path):
    """The hidden command-line option runs the check without a window."""
    out = tmp_path / "m.ics"
    assert main(["app", "--self-check", str(FIXTURE), str(out)]) == 0
    assert out.exists()


@pytest.mark.parametrize("available,expected", [
    (QRect(0, 0, 1366, 728), (820, 688)),
    (QRect(0, 0, 600, 500), (600, 460)),
    (QRect(0, 0, 1920, 1040), (820, 840)),
])
def test_clamp_size(available, expected):
    """The start size never exceeds the available screen area."""
    assert clamp_size(820, 840, available) == expected
