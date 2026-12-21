"""
Schedule Analyzer Application Entry Point.

Desktop application for analyzing power outage schedules from images
with automatic time detection and calendar export functionality.
"""

import sys

from PySide6.QtWidgets import QApplication

from src.ui.main_window import ScheduleAnalyzerWindow


def main() -> int:
    """Initialize and run the application; returns the exit code."""
    app = QApplication(sys.argv)
    window = ScheduleAnalyzerWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
