"""
Schedule Analyzer Application Entry Point.

Desktop application for analyzing power outage schedules from images
with automatic time detection and calendar export functionality.
"""

import sys

from PySide6.QtCore import QCoreApplication
from PySide6.QtWidgets import QApplication

from src.ui.main_window import ScheduleAnalyzerWindow


SELF_CHECK_OPTION = "--self-check"
APP_ORGANIZATION = "ScheduleAnalyzer"
APP_NAME = "ScheduleAnalyzer"


def main(argv: list = None) -> int:
    """Initialize and run the application; returns the exit code.

    Hidden option: `--self-check <image> <out.ics> [queue]` analyses the image,
    writes the calendar file and exits 0 or 1 without showing a window.
    """
    argv = sys.argv if argv is None else argv
    if len(argv) >= 4 and argv[1] == SELF_CHECK_OPTION:
        from src.self_check import run_self_check
        return run_self_check(argv[2], argv[3], *argv[4:5])
    QCoreApplication.setOrganizationName(APP_ORGANIZATION)
    QCoreApplication.setApplicationName(APP_NAME)
    app = QApplication(sys.argv)
    window = ScheduleAnalyzerWindow()
    window.show()
    window.fetch_on_start()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
