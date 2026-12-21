"""Window-less self-check used to prove a built executable can analyse and export."""

from datetime import datetime
from typing import Optional

from PIL import Image

from src.ui.result_builder import build_result
from src.utils.calendar_export import CalendarExporter

DEFAULT_QUEUE = "Черга 1-2"


def run_self_check(image_path: str, ics_path: str, queue: str = DEFAULT_QUEUE,
                   date_obj: Optional[datetime] = None) -> int:
    """Analyse one queue of an image and write its outages as an .ics file.

    Returns 0 when the file was written, 1 on any failure (including a queue
    without outages), so a build can be checked without opening a window.
    """
    try:
        with Image.open(image_path) as opened:
            image = opened.copy()
        day = date_obj or datetime.now()
        result = build_result(image, queue, day)
        ok, _message = CalendarExporter.export_to_ics(result, day, ics_path)
    except Exception:
        return 1
    return 0 if ok else 1
