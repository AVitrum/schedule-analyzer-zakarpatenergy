"""Tests for the pure result builder, using the golden fixtures."""

from datetime import datetime
from pathlib import Path

import pytest
from PIL import Image

from src.ui.result_builder import (
    analyze_all_queues, build_result, outage_lines, result_text,
)

FIXTURES = Path(__file__).parent / "fixtures"
NOW = datetime(2026, 12, 20, 10, 5, 7)


def _o(*pairs):
    """Build an outage list from (start, end) string pairs."""
    return [{"start": s, "end": e} for s, e in pairs]


def _load(name):
    """Open a fixture image."""
    img = Image.open(FIXTURES / f"{name}.png")
    img.load()
    return img


def test_build_result_full_dict_21():
    """Whole dict for 21.12 queue 1-1, including injected timestamp."""
    result = build_result(_load("2026-12-21"), "Черга 1-1", datetime(2026, 12, 21), now=NOW)
    assert result == {
        "date": "21.12.2026",
        "queue": "Черга 1-1",
        "outages": _o(("13:00", "15:30")),
        "total_outage_time": {
            "hours": 2, "minutes": 30, "total_minutes": 150,
            "formatted": "2 год 30 хв",
        },
        "analysis_info": {"outage_count": 1, "analyzed_at": "20.12.2026 10:05:07"},
    }


@pytest.mark.parametrize("name,queue,outages,total,formatted", [
    ("2026-12-21", "Черга 1-2", _o(("08:00", "10:30"), ("18:00", "20:00")), 270, "4 год 30 хв"),
    ("2026-12-21", "Черга 5-1", [], 0, "0 год 0 хв"),
    ("2026-12-22", "Черга 3-1", _o(("18:00", "20:00")), 120, "2 год 0 хв"),
    ("2026-12-22", "Черга 6-2", _o(("08:00", "10:00")), 120, "2 год 0 хв"),
])
def test_build_result_values(name, queue, outages, total, formatted):
    """Outages, totals, count, queue and date for selected queues."""
    date = datetime.strptime(name, "%Y-%m-%d")
    result = build_result(_load(name), queue, date, now=NOW)
    assert result["outages"] == outages
    assert result["total_outage_time"]["total_minutes"] == total
    assert result["total_outage_time"]["formatted"] == formatted
    assert result["analysis_info"]["outage_count"] == len(outages)
    assert result["queue"] == queue
    assert result["date"] == date.strftime("%d.%m.%Y")


def test_all_queues_21():
    """Counts and totals for 21.12, in queue order."""
    results = analyze_all_queues(_load("2026-12-21"))
    assert [r["queue"] for r in results] == [
        f"Черга {i}-{j}" for i in range(1, 7) for j in (1, 2)
    ]
    assert [r["count"] for r in results] == [1, 2, 2, 1, 1, 1, 1, 1, 0, 1, 1, 1]
    assert [r["total_minutes"] for r in results] == [
        150, 270, 270, 120, 150, 150, 120, 150, 0, 150, 150, 120,
    ]
    assert results[1] == {
        "queue": "Черга 1-2", "count": 2, "hours": 4, "minutes": 30, "total_minutes": 270,
        "outages": _o(("08:00", "10:30"), ("18:00", "20:00")),
    }


def test_all_queues_22():
    """Every queue on 22.12 has one two-hour outage."""
    results = analyze_all_queues(_load("2026-12-22"))
    assert len(results) == 12
    assert all(r["count"] == 1 and r["total_minutes"] == 120 for r in results)
    assert results[0]["queue"] == "Черга 1-1"
    assert results[-1]["queue"] == "Черга 6-2"


def test_outage_lines_and_text():
    """Display lines use an en dash; empty result says no outages."""
    assert outage_lines(_o(("13:00", "15:30"), ("18:00", "20:00"))) == [
        "13:00 – 15:30", "18:00 – 20:00",
    ]
    result = build_result(_load("2026-12-21"), "Черга 1-1", datetime(2026, 12, 21), now=NOW)
    assert result_text(result) == "13:00 – 15:30\n\nЗагалом: 2 год 30 хв"
    empty = build_result(_load("2026-12-21"), "Черга 5-1", datetime(2026, 12, 21), now=NOW)
    assert result_text(empty) == "Без відключень"
