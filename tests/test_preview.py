"""Tests of the sample-point helper and the preview widget."""

import os
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from analyze_schedule import ScheduleConfig, analyze_row, resize_image  # noqa: E402
from PIL import Image  # noqa: E402
from src.ui.sample_points import sample_points  # noqa: E402

FIXTURES = sorted((Path(__file__).parent / "fixtures").glob("*.png"))


@pytest.mark.parametrize("path", FIXTURES, ids=lambda p: p.name)
def test_points_match_analyze_row(path):
    """Outage points equal the indices covered by analyze_row for every queue."""
    with Image.open(path) as opened:
        image = opened.copy()
    resized = resize_image(image)
    assert FIXTURES
    for queue, y in ScheduleConfig.QUEUE_COORDINATES.items():
        points = sample_points(image, queue)
        assert len(points) == 48
        from_points = {i for i, (_, _, outage) in enumerate(points) if outage}
        from_ranges = {i for start, end in analyze_row(resized, y) for i in range(start, end)}
        assert from_points == from_ranges
        assert all(py == y for _, py, _ in points)
        assert points[0][0] == ScheduleConfig.START_X + ScheduleConfig.PIXELS_PER_HALF_HOUR // 2


def test_points_fail_for_palette_image():
    """A P-mode image is not analysable by the frozen code; the helper raises."""
    image = Image.new("P", (1280, 335))
    with pytest.raises(Exception):
        sample_points(image, "Черга 1-1")
