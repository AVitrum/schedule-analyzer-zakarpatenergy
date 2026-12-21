# Code map

- `main.py` — starts the PySide6 app.
- `analyze_schedule.py` — frozen schedule analysis (config, row reading). Do not edit.
- `src/ui/main_window.py` — `ScheduleAnalyzerWindow`: tabs Результат / Порівняння черг / Зображення, Copy, Save, Calendar.
- `src/ui/timeline.py` — `QueueTimeline` painted 24-hour lanes; `label_hours` picks non-overlapping labels.
- `src/ui/preview.py` — `ImagePreview` with the sample-point overlay.
- `src/ui/result_builder.py` — Qt-free: `build_result`, `analyze_all_queues` (rows include `outages`), `comparison_text`.
- `src/ui/sample_points.py` — cell centres the analysis reads.
- `src/themes/theme_manager.py` — theme colours and `build_stylesheet`.
- `src/utils/` — time totals, calendar export (frozen).
- `tests/` — pytest; golden tests and fixtures are read-only; Qt tests run offscreen.

Skip: `.venv/`, `build/`, `dist/`, `*.log`.
