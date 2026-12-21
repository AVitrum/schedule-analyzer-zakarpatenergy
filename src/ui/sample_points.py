"""Qt-free sampling of the 48 half-hour points of one queue row."""

from typing import List, Tuple

from PIL import Image

from analyze_schedule import ScheduleConfig, is_outage_color, resize_image

SamplePoint = Tuple[int, int, bool]


def sample_points(image: Image.Image, queue_name: str) -> List[SamplePoint]:
    """
    Return the 48 points the analysis reads for one queue.

    The colour test is the analysis' own is_outage_color, applied to the same
    pixels analyze_row reads, so the overlay can never disagree with the result.

    Args:
        image: Original (not yet resized) schedule image
        queue_name: Key of ScheduleConfig.QUEUE_COORDINATES

    Returns:
        48 tuples (x, y, is_outage) in coordinates of the resized image

    Raises:
        Exception: whatever the analysis raises for an image it cannot read
    """
    img = resize_image(image)
    y = ScheduleConfig.QUEUE_COORDINATES[queue_name]
    half = ScheduleConfig.PIXELS_PER_HALF_HOUR
    points = []
    for i in range(ScheduleConfig.TOTAL_HALF_HOURS):
        x = ScheduleConfig.START_X + i * half + half // 2
        points.append((x, y, is_outage_color(img.getpixel((x, y)))))
    return points
