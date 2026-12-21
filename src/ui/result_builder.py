"""Pure (Qt-free) helpers that turn a schedule image into result data."""

from datetime import datetime
from typing import Dict, List, Optional

from PIL import Image

from analyze_schedule import ScheduleConfig, analyze_row, resize_image, time_to_string
from src.utils.time_calculator import calculate_total_time, queue_sort_key

EN_DASH = "–"


def _outage_list(img: Image.Image, y_coord: int) -> List[Dict[str, str]]:
    """Analyze one queue row and return outages as start/end strings."""
    return [
        {"start": time_to_string(start), "end": time_to_string(end)}
        for start, end in analyze_row(img, y_coord)
    ]


def build_result(image: Image.Image, queue_name: str, date_obj: datetime,
                 now: Optional[datetime] = None) -> Dict:
    """
    Analyze one queue of a schedule image.

    Args:
        image: Original (not yet resized) schedule image
        queue_name: Key of ScheduleConfig.QUEUE_COORDINATES
        date_obj: Date the schedule applies to
        now: Analysis timestamp; defaults to the current time

    Returns:
        Result dictionary used for display, JSON and calendar export
    """
    img = resize_image(image)
    outages = _outage_list(img, ScheduleConfig.QUEUE_COORDINATES[queue_name])
    hours, minutes, total_minutes = calculate_total_time(outages)
    stamp = now or datetime.now()
    return {
        "date": date_obj.strftime("%d.%m.%Y"),
        "queue": queue_name,
        "outages": outages,
        "total_outage_time": {
            "hours": hours,
            "minutes": minutes,
            "total_minutes": total_minutes,
            "formatted": f"{hours} год {minutes} хв",
        },
        "analysis_info": {
            "outage_count": len(outages),
            "analyzed_at": stamp.strftime("%d.%m.%Y %H:%M:%S"),
        },
    }


def analyze_all_queues(image: Image.Image) -> List[Dict]:
    """
    Analyze every queue and return per-queue totals sorted by queue number.

    Args:
        image: Original (not yet resized) schedule image

    Returns:
        List of dicts with queue, count, hours, minutes, total_minutes
    """
    img = resize_image(image)
    results = []
    for queue_name, y_coord in ScheduleConfig.QUEUE_COORDINATES.items():
        outages = _outage_list(img, y_coord)
        hours, minutes, total_minutes = calculate_total_time(outages)
        results.append({
            "queue": queue_name,
            "count": len(outages),
            "hours": hours,
            "minutes": minutes,
            "total_minutes": total_minutes,
        })
    results.sort(key=queue_sort_key)
    return results


def outage_lines(outages: List[Dict[str, str]]) -> List[str]:
    """Format outages as 'HH:MM – HH:MM' lines, one per outage."""
    return [f"{o['start']} {EN_DASH} {o['end']}" for o in outages]


def result_text(result: Dict) -> str:
    """Readable multi-line text for a result dict: outage lines and the total."""
    if not result["outages"]:
        return "Без відключень"
    lines = outage_lines(result["outages"])
    lines.append("")
    lines.append(f"Загалом: {result['total_outage_time']['formatted']}")
    return "\n".join(lines)
