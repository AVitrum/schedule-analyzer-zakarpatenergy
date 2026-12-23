# Code map

- `main.py` — starts the PySide6 app, then calls `fetch_on_start`; hidden `--self-check <image> <out.ics> [queue]`.
- `src/self_check.py` — `run_self_check`: window-less analysis + ICS, exit code 0/1.
- `build_exe.bat` — onefile windowed PyInstaller build; python from `SCHEDULE_ANALYZER_PYTHON`, `.venv`, or PATH.
- `assets/` — icon SVGs and the generated `app.ico`; regenerate with `tools/make_icon.py`.
- `analyze_schedule.py` — frozen schedule analysis (config, row reading). Do not edit.
- `src/ui/main_window.py` — `ScheduleAnalyzerWindow`: tabs Результат / Порівняння черг / Зображення, Copy, Save, Calendar; `clamp_size` limits the start size to the screen; injectable downloader/settings/clock, `fetch_on_start`, `refresh` (button «Оновити», cooldown timer), menu switch «Завантажувати при запуску».
- `src/ui/timeline.py` — `QueueTimeline` painted 24-hour lanes; `label_hours` picks non-overlapping labels.
- `src/ui/preview.py` — `ImagePreview` with the sample-point overlay.
- `src/ui/result_builder.py` — Qt-free: `build_result`, `analyze_all_queues` (rows include `outages`), `comparison_text`.
- `src/ui/sample_points.py` — cell centres the analysis reads.
- `src/themes/theme_manager.py` — theme colours (incl. `grid`) and `build_stylesheet`.
- `src/net/config.py` — all network settings (host, keys, caps, timeout, cooldown, QSettings keys).
- `src/net/schedule_source.py` — Qt-free: URL/value rules, `schedule_date`, `plan_flow` (tomorrow, then today, max 3 requests), `source_label`.
- `src/net/downloader.py` — `HttpDownloader`: async QtNetwork GET with https-only, timeout, size cap, no redirects.
- `src/utils/` — time totals, calendar export (frozen).
- `tests/conftest.py` — session-wide isolated QSettings; `tests/test_window_fetch.py` — window download tests with a fake downloader.
- `tests/` — pytest; golden tests and fixtures are read-only; Qt tests run offscreen.

Skip: `.venv/`, `build/`, `dist/`, `*.log`.
