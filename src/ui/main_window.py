"""PySide6 main window of the schedule analyzer."""

import io
import json
import os
from datetime import datetime, timedelta
from typing import Callable, Dict, List, Optional, Tuple

from PIL import Image
from PySide6.QtCore import QBuffer, QByteArray, QDate, QIODevice, QRect, QSettings, Qt, QTimer
from PySide6.QtGui import QAction, QDragEnterEvent, QDropEvent, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication, QComboBox, QDateEdit, QFileDialog, QHBoxLayout, QLabel,
    QMainWindow, QMessageBox, QPushButton, QStatusBar, QTableWidget,
    QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget,
)

from analyze_schedule import ScheduleConfig
from src.net import config
from src.net.schedule_source import KYIV, Downloader, FlowResult, plan_flow, source_label
from src.themes.theme_manager import ModernTheme, build_stylesheet
from src.ui.preview import NO_OVERLAY_NOTE, ImagePreview
from src.ui.result_builder import analyze_all_queues, build_result, comparison_text, result_text
from src.ui.sample_points import sample_points
from src.ui.timeline import QueueTimeline
from src.utils.calendar_export import CalendarExporter

IMAGE_FILTER = "Зображення (*.png *.jpg *.jpeg *.bmp *.gif *.webp);;Всі файли (*.*)"
THEMES = ["Системна", "Світла", "Темна"]
CLIPBOARD_NAME = "Зображення з буфера"
COMPARISON_TAB = 1
ROW_HEIGHT = 22
START_SIZE = (820, 840)
FRAME_ALLOWANCE = 40  # title bar and borders around the client area
REFRESH_TEXT = "Оновити"
LOADING_TEXT = "Завантаження…"
FETCHED_NAME = "Сайт постачальника"
DROPPED_MESSAGE = "Завантажене з сайту зображення відкинуто: ви вже відкрили своє"


def clamp_size(width: int, height: int, available: QRect) -> Tuple[int, int]:
    """Limit a window size so it fits the available screen area."""
    return (min(width, available.width()),
            min(height, max(1, available.height() - FRAME_ALLOWANCE)))


class ScheduleAnalyzerWindow(QMainWindow):
    """Main window: image input, date and queue choice, readable result."""

    def __init__(
        self,
        downloader: Optional[Downloader] = None,
        settings: Optional[QSettings] = None,
        clock: Optional[Callable[[], datetime]] = None,
        cooldown_ms: int = config.COOLDOWN_SECONDS * 1000,
    ) -> None:
        """Build the widgets and show tomorrow's date by default.

        `downloader` defaults to `HttpDownloader`, created only on the first
        fetch; `settings` defaults to the application's `QSettings`; `clock`
        returns the current time (timezone-aware, Kyiv by default);
        `cooldown_ms` is how long the refresh button stays off after a fetch.
        The constructor never makes a request: see `fetch_on_start`.
        """
        super().__init__()
        self._downloader = downloader
        self._settings = settings if settings is not None else QSettings()
        self._clock = clock or (lambda: datetime.now(KYIV))
        self._cooldown_ms = cooldown_ms
        self._loading = False
        self._user_loads = 0
        self._cooldown = QTimer(self)
        self._cooldown.setSingleShot(True)
        self._cooldown.timeout.connect(self._end_cooldown)
        self.setWindowTitle("Аналізатор графіка відключень")
        screen = QApplication.primaryScreen()
        if screen is not None:
            self.resize(*clamp_size(*START_SIZE, screen.availableGeometry()))
        else:
            self.resize(*START_SIZE)
        self.setAcceptDrops(True)

        self._image: Optional[Image.Image] = None
        self._result: Optional[Dict] = None
        self._unanalysable = False
        self._comparison: Optional[List[Dict]] = None
        self._syncing = False

        self._build_ui()
        self._build_menu()
        self.set_date_offset(1)
        self.apply_theme("Системна")

        QShortcut(QKeySequence.StandardKey.Paste, self, activated=self.paste_image)

    def _build_ui(self) -> None:
        """Create and lay out all widgets."""
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)

        file_row = QHBoxLayout()
        self.pick_button = QPushButton("Вибрати файл")
        self.pick_button.clicked.connect(self.choose_file)
        self.source_label = QLabel("Файл не вибрано")
        self.source_label.setObjectName("hint")
        self.theme_box = QComboBox()
        self.theme_box.addItems(THEMES)
        self.theme_box.currentTextChanged.connect(self.apply_theme)
        file_row.addWidget(self.pick_button)
        file_row.addWidget(self.source_label, 1)
        self.refresh_button = QPushButton(REFRESH_TEXT)
        self.refresh_button.setToolTip("Завантажити поточний графік із сайту постачальника")
        self.refresh_button.clicked.connect(self.refresh)
        file_row.addWidget(self.refresh_button)
        file_row.addWidget(QLabel("Тема:"))
        file_row.addWidget(self.theme_box)
        root.addLayout(file_row)

        hint = QLabel("Ctrl+V — вставити зображення з буфера, або перетягніть файл у вікно")
        hint.setObjectName("hint")
        root.addWidget(hint)

        date_row = QHBoxLayout()
        date_row.addWidget(QLabel("Дата:"))
        self.date_edit = QDateEdit()
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setDisplayFormat("dd.MM.yyyy")
        today = QPushButton("Сьогодні")
        today.clicked.connect(lambda: self.set_date_offset(0))
        tomorrow = QPushButton("Завтра")
        tomorrow.clicked.connect(lambda: self.set_date_offset(1))
        self.date_edit.dateChanged.connect(self._on_date_changed)
        date_row.addWidget(self.date_edit)
        date_row.addWidget(today)
        date_row.addWidget(tomorrow)
        date_row.addStretch(1)
        root.addLayout(date_row)

        queue_row = QHBoxLayout()
        queue_row.addWidget(QLabel("Черга:"))
        self.queue_box = QComboBox()
        self.queue_box.addItems(list(ScheduleConfig.QUEUE_COORDINATES))
        self.analyze_button = QPushButton("Аналізувати")
        self.analyze_button.setObjectName("primary")
        self.analyze_button.clicked.connect(self.analyze)
        self.compare_button = QPushButton("Порівняти всі черги")
        self.compare_button.clicked.connect(self.compare_all)
        self.queue_box.currentTextChanged.connect(self._on_queue_changed)
        queue_row.addWidget(self.queue_box)
        queue_row.addWidget(self.analyze_button)
        queue_row.addWidget(self.compare_button)
        queue_row.addStretch(1)
        root.addLayout(queue_row)

        self.fetch_label = QLabel("")
        self.fetch_label.setObjectName("hint")
        self.fetch_label.setWordWrap(True)
        self.fetch_label.setVisible(False)
        root.addWidget(self.fetch_label)

        self.tabs = QTabWidget()
        self.result_label = QLabel("Результат з’явиться тут")
        self.result_label.setObjectName("result")
        self.result_label.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.result_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Черга", "Відключень", "Загалом"])
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(ROW_HEIGHT)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.table.currentCellChanged.connect(self._on_table_row_changed)
        # A click on the already-current row emits no currentCellChanged.
        self.table.cellClicked.connect(lambda row, _col: self._on_table_row_changed(row, 0, 0, 0))
        self.timeline = QueueTimeline()
        self.timeline.queue_clicked.connect(self._select_queue)
        comparison = QWidget()
        comparison_layout = QVBoxLayout(comparison)
        comparison_layout.setContentsMargins(6, 6, 6, 6)
        comparison_layout.addWidget(self.timeline)
        comparison_layout.addWidget(self.table, 1)
        self.tabs.addTab(self.result_label, "Результат")
        self.preview = ImagePreview()
        self.tabs.addTab(comparison, "Порівняння черг")
        self.tabs.addTab(self.preview, "Зображення")
        self.tabs.currentChanged.connect(self._update_copy_state)
        root.addWidget(self.tabs, 1)

        action_row = QHBoxLayout()
        self.copy_button = QPushButton("Копіювати")
        self.copy_button.clicked.connect(self.copy_current)
        self.save_button = QPushButton("Зберегти")
        self.save_button.clicked.connect(self.save_json)
        self.calendar_button = QPushButton("Календар")
        self.calendar_button.clicked.connect(self.export_calendar)
        for button in (self.copy_button, self.save_button, self.calendar_button):
            button.setEnabled(False)
            action_row.addWidget(button)
        action_row.addStretch(1)
        root.addLayout(action_row)

        self.setStatusBar(QStatusBar())

    def _build_menu(self) -> None:
        """Create the settings menu with the start-up download switch."""
        menu = self.menuBar().addMenu("Налаштування")
        self.auto_fetch_action = QAction("Завантажувати при запуску", self)
        self.auto_fetch_action.setCheckable(True)
        self.auto_fetch_action.setChecked(
            bool(self._settings.value(config.SETTINGS_AUTO_FETCH_KEY, True, type=bool)))
        self.auto_fetch_action.toggled.connect(self._on_auto_fetch_toggled)
        menu.addAction(self.auto_fetch_action)

    def _on_auto_fetch_toggled(self, checked: bool) -> None:
        """Remember the start-up download choice."""
        self._settings.setValue(config.SETTINGS_AUTO_FETCH_KEY, checked)
        self._settings.sync()

    # ----- download -----

    def fetch_on_start(self) -> None:
        """Run the download once at app start, only when the option is on."""
        if self.auto_fetch_action.isChecked():
            self._start_fetch(startup=True)

    def refresh(self) -> None:
        """Explicit wish ("Оновити"): download and replace the current image."""
        self._start_fetch(startup=False)

    def _start_fetch(self, startup: bool) -> None:
        """Start one flow unless one is running or the cooldown is on."""
        if self._loading or self._cooldown.isActive():
            return
        if self._downloader is None:
            from src.net.downloader import HttpDownloader
            self._downloader = HttpDownloader()
        self._loading = True
        self.refresh_button.setEnabled(False)
        self.refresh_button.setText(LOADING_TEXT)
        self.statusBar().showMessage("Завантаження графіка із сайту…")
        seen = self._user_loads
        plan_flow(self._downloader, self._clock(),
                  lambda result: self._on_fetched(result, startup, seen))

    def _on_fetched(self, result: FlowResult, startup: bool, seen: int) -> None:
        """Finish a flow: start the cooldown, then show the image or the failure."""
        self._loading = False
        self.refresh_button.setText(REFRESH_TEXT)
        self._cooldown.start(self._cooldown_ms)
        if not result.ok:
            self.statusBar().showMessage(result.message)
            return
        if startup and self._user_loads != seen:
            self.statusBar().showMessage(DROPPED_MESSAGE)
            return
        try:
            image = Image.open(io.BytesIO(result.image))
            image.load()
        except Exception:
            self.statusBar().showMessage("Отримані дані не є зображенням.")
            return
        d = result.schedule_date
        self.date_edit.setDate(QDate(d.year, d.month, d.day))
        self.load_image(image, FETCHED_NAME, fetched=True)
        self.fetch_label.setText(source_label(result.slot, result.upload_utc))
        self.fetch_label.setVisible(True)
        self._show_loaded_results()
        self.statusBar().showMessage("Графік завантажено із сайту")

    def _end_cooldown(self) -> None:
        """Enable the refresh button again."""
        self.refresh_button.setEnabled(True)

    def _show_loaded_results(self) -> None:
        """Fill the result and comparison for the loaded image; keep the current tab."""
        if self._unanalysable:
            return
        try:
            self._set_result(build_result(
                self._image, self.queue_box.currentText(), self._date_obj()))
            self._set_comparison(analyze_all_queues(self._image))
        except Exception as exc:
            self.statusBar().showMessage(f"Помилка під час аналізу: {exc}")

    # ----- theme -----

    def apply_theme(self, name: str) -> None:
        """Apply the chosen theme ('Системна', 'Світла', 'Темна') to the whole app."""
        dark = ModernTheme.detect_system_theme() if name == "Системна" else name == "Темна"
        app = QApplication.instance()
        app.setStyle("Fusion")
        colors = ModernTheme.get_theme_colors(dark)
        app.setStyleSheet(build_stylesheet(colors))
        self.timeline.set_colors(colors)

    # ----- input -----

    def set_date_offset(self, days: int) -> None:
        """Set the date to today plus the given number of days."""
        target = datetime.now() + timedelta(days=days)
        self.date_edit.setDate(QDate(target.year, target.month, target.day))

    def choose_file(self) -> None:
        """Ask for an image file and load it."""
        path, _ = QFileDialog.getOpenFileName(self, "Вибрати зображення", "", IMAGE_FILTER)
        if path:
            self.load_path(path)

    def load_path(self, path: str) -> bool:
        """Open an image file with PIL; report errors in a message box."""
        try:
            with Image.open(path) as opened:
                image = opened.copy()
        except FileNotFoundError:
            QMessageBox.critical(self, "Помилка", "Файл не знайдено!")
            return False
        except Exception as exc:
            QMessageBox.critical(self, "Помилка", f"Не вдалося відкрити зображення:\n{exc}")
            return False
        self.load_image(image, os.path.basename(path))
        return True

    def load_image(self, image: Image.Image, name: str, fetched: bool = False) -> None:
        """Keep a PIL image as the current input and clear the old result.

        Any load not marked `fetched` counts as the user's own image.
        """
        if not fetched:
            self._user_loads += 1
            self.fetch_label.setVisible(False)
        self._image = image
        self._unanalysable = False
        self.source_label.setText(name)
        self._set_result(None)
        self._set_comparison(None)
        self.preview.set_image(image)
        self._refresh_overlay(report=True)
        self.statusBar().showMessage(f"Завантажено: {name}")

    def _refresh_overlay(self, report: bool = False) -> None:
        """Redraw the overlay for the selected queue.

        An image the analysis cannot read gets a plain preview; the error dialog
        is shown only when `report` is set (once, on load), never on later refreshes.
        """
        if self._image is None:
            return
        if self._unanalysable:
            self.preview.set_overlay(None, NO_OVERLAY_NOTE)
            return
        try:
            points = sample_points(self._image, self.queue_box.currentText())
        except Exception as exc:
            self._unanalysable = True
            self.preview.set_overlay(None, NO_OVERLAY_NOTE)
            if report:
                QMessageBox.critical(self, "Помилка", f"Помилка під час аналізу:\n{exc}")
            return
        self.preview.set_overlay(points)

    def paste_image(self) -> None:
        """Take an image from the clipboard (Ctrl+V)."""
        qimage = QApplication.clipboard().image()
        if qimage.isNull():
            self.statusBar().showMessage("У буфері немає зображення")
            return
        data = QByteArray()
        buffer = QBuffer(data)
        buffer.open(QIODevice.OpenModeFlag.WriteOnly)
        qimage.save(buffer, "PNG")
        buffer.close()
        image = Image.open(io.BytesIO(data.data()))
        image.load()
        self.load_image(image, CLIPBOARD_NAME)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        """Accept drags that carry a local file."""
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent) -> None:
        """Load the first dropped file as the image."""
        urls = event.mimeData().urls()
        if urls and urls[0].isLocalFile():
            self.load_path(urls[0].toLocalFile())

    # ----- analysis -----

    def _date_obj(self) -> datetime:
        """Selected date as a datetime."""
        d = self.date_edit.date()
        return datetime(d.year(), d.month(), d.day())

    def _require_image(self) -> bool:
        """Show an error and return False when no image is loaded."""
        if self._image is None:
            QMessageBox.critical(self, "Помилка", "Спочатку виберіть зображення!")
            return False
        return True

    def _on_queue_changed(self, _text: str = "") -> None:
        """Move the overlay to the new queue; keep a shown result in step."""
        self._refresh_overlay()
        self._refresh_result()
        self._sync_selection()

    def _select_queue(self, queue: str) -> None:
        """Choose a queue from the timeline or the table; the tab stays as it is."""
        self.queue_box.setCurrentText(queue)

    def _on_table_row_changed(self, row: int, _column: int, _prev_row: int, _prev_col: int) -> None:
        """A table row became current: select its queue."""
        if self._syncing or row < 0 or self._comparison is None:
            return
        self._select_queue(self._comparison[row]["queue"])

    def _sync_selection(self) -> None:
        """Emphasise the chosen queue in the timeline and the table."""
        queue = self.queue_box.currentText()
        self.timeline.set_selected(queue)
        self._syncing = True
        try:
            for row, data in enumerate(self._comparison or []):
                if data["queue"] == queue:
                    self.table.selectRow(row)
                    break
        finally:
            self._syncing = False

    def _on_date_changed(self, _date: QDate = None) -> None:
        """Keep a shown result in step with the new date."""
        self._refresh_result()

    def _refresh_result(self) -> None:
        """Silently re-analyse when a result is shown; never opens a dialog or a tab."""
        if self._image is None or self._result is None:
            return
        try:
            result = build_result(self._image, self.queue_box.currentText(), self._date_obj())
        except Exception:
            self._set_result(None)
            return
        self._set_result(result)

    def _set_result(self, result: Optional[Dict]) -> None:
        """Store the result dict, refresh the label and button states."""
        self._result = result
        self.result_label.setText(
            result_text(result) if result else "Результат з’явиться тут")
        for button in (self.save_button, self.calendar_button):
            button.setEnabled(result is not None)
        self._update_copy_state()

    def _update_copy_state(self, _index: int = 0) -> None:
        """Enable Copy when the current tab has something to copy."""
        if self.tabs.currentIndex() == COMPARISON_TAB:
            has_data = self._comparison is not None
        else:
            has_data = self._result is not None
        self.copy_button.setEnabled(has_data)

    def analyze(self) -> None:
        """Analyze the chosen queue and show the readable result."""
        if not self._require_image():
            return
        try:
            result = build_result(self._image, self.queue_box.currentText(), self._date_obj())
        except Exception as exc:
            QMessageBox.critical(self, "Помилка", f"Помилка під час аналізу:\n{exc}")
            return
        self._set_result(result)
        self.tabs.setCurrentIndex(0)
        self.statusBar().showMessage("Аналіз завершено")

    def compare_all(self) -> None:
        """Analyze all queues and fill the comparison table."""
        if not self._require_image():
            return
        try:
            rows = analyze_all_queues(self._image)
        except Exception as exc:
            QMessageBox.critical(self, "Помилка", f"Помилка під час порівняння:\n{exc}")
            return
        self._set_comparison(rows)
        self.tabs.setCurrentIndex(COMPARISON_TAB)
        self.statusBar().showMessage(f"Порівняння завершено для {len(rows)} черг")

    def _set_comparison(self, rows: Optional[List[Dict]]) -> None:
        """Store comparison rows (None clears them) and show them in timeline and table."""
        self._comparison = rows
        self.timeline.set_rows(rows or [])
        self._syncing = True
        try:
            self.table.clearSelection()
            self.table.setRowCount(len(rows or []))
            for i, row in enumerate(rows or []):
                values = [row["queue"], str(row["count"]),
                          f"{row['hours']} год {row['minutes']} хв"]
                for j, value in enumerate(values):
                    self.table.setItem(i, j, QTableWidgetItem(value))
        finally:
            self._syncing = False
        self._sync_selection()
        self._update_copy_state()

    # ----- output -----

    def _json_text(self) -> str:
        """Stored result as JSON text."""
        return json.dumps(self._result, ensure_ascii=False, indent=2)

    def copy_json(self) -> None:
        """Copy the result JSON to the clipboard."""
        if self._result is None:
            return
        QApplication.clipboard().setText(self._json_text())
        self.statusBar().showMessage("JSON скопійовано в буфер")

    def copy_comparison(self) -> None:
        """Copy the comparison as tab-separated text to the clipboard."""
        if self._comparison is None:
            return
        QApplication.clipboard().setText(comparison_text(self._comparison))
        self.statusBar().showMessage("Порівняння скопійовано в буфер")

    def copy_current(self) -> None:
        """Copy what the current tab shows: the comparison, or else the result JSON."""
        if self.tabs.currentIndex() == COMPARISON_TAB:
            self.copy_comparison()
        else:
            self.copy_json()

    def _default_name(self, extension: str) -> str:
        """Suggested file name for the stored result."""
        queue = self._result["queue"].replace(" ", "_")
        day = datetime.strptime(self._result["date"], "%d.%m.%Y").strftime("%Y%m%d")
        return f"outages_{queue}_{day}.{extension}"

    def save_json(self) -> None:
        """Save the result JSON to a file."""
        if self._result is None:
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "Зберегти результат", self._default_name("json"),
            "JSON (*.json);;Всі файли (*.*)")
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as f:
                f.write(self._json_text())
        except OSError as exc:
            QMessageBox.critical(self, "Помилка", f"Помилка збереження:\n{exc}")
            return
        self.statusBar().showMessage(f"Збережено: {os.path.basename(path)}")

    def export_calendar(self) -> None:
        """Export the result as an .ics calendar file."""
        if self._result is None:
            return
        if not self._result["outages"]:
            self.statusBar().showMessage("Немає відключень для експорту в календар")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "Експорт у календар", self._default_name("ics"),
            "Календар (*.ics);;Всі файли (*.*)")
        if not path:
            return
        date_obj = datetime.strptime(self._result["date"], "%d.%m.%Y")
        ok, message = CalendarExporter.export_to_ics(self._result, date_obj, path)
        if ok:
            self.statusBar().showMessage(
                f"Календар експортовано: {len(self._result['outages'])} подій")
        else:
            QMessageBox.critical(self, "Помилка", f"Помилка експорту:\n{message}")
