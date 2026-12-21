"""PySide6 main window of the schedule analyzer."""

import io
import json
import os
from datetime import datetime, timedelta
from typing import Dict, List, Optional

from PIL import Image
from PySide6.QtCore import QBuffer, QByteArray, QDate, QIODevice, Qt
from PySide6.QtGui import QDragEnterEvent, QDropEvent, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication, QComboBox, QDateEdit, QFileDialog, QHBoxLayout, QLabel,
    QMainWindow, QMessageBox, QPushButton, QStatusBar, QTableWidget,
    QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget,
)

from analyze_schedule import ScheduleConfig
from src.themes.theme_manager import ModernTheme, build_stylesheet
from src.ui.preview import NO_OVERLAY_NOTE, ImagePreview
from src.ui.result_builder import analyze_all_queues, build_result, result_text
from src.ui.sample_points import sample_points
from src.utils.calendar_export import CalendarExporter

IMAGE_FILTER = "Зображення (*.png *.jpg *.jpeg *.bmp *.gif *.webp);;Всі файли (*.*)"
THEMES = ["Системна", "Світла", "Темна"]
CLIPBOARD_NAME = "Зображення з буфера"


class ScheduleAnalyzerWindow(QMainWindow):
    """Main window: image input, date and queue choice, readable result."""

    def __init__(self) -> None:
        """Build the widgets and show tomorrow's date by default."""
        super().__init__()
        self.setWindowTitle("Аналізатор графіка відключень")
        self.resize(760, 620)
        self.setAcceptDrops(True)

        self._image: Optional[Image.Image] = None
        self._result: Optional[Dict] = None
        self._unanalysable = False

        self._build_ui()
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
        self.analyze_button.clicked.connect(self.analyze)
        self.compare_button = QPushButton("Порівняти всі черги")
        self.compare_button.clicked.connect(self.compare_all)
        self.queue_box.currentTextChanged.connect(self._on_queue_changed)
        queue_row.addWidget(self.queue_box)
        queue_row.addWidget(self.analyze_button)
        queue_row.addWidget(self.compare_button)
        queue_row.addStretch(1)
        root.addLayout(queue_row)

        self.tabs = QTabWidget()
        self.result_label = QLabel("Результат з’явиться тут")
        self.result_label.setObjectName("result")
        self.result_label.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.result_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Черга", "Відключень", "Загалом"])
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.tabs.addTab(self.result_label, "Результат")
        self.preview = ImagePreview()
        self.tabs.addTab(self.table, "Порівняння черг")
        self.tabs.addTab(self.preview, "Зображення")
        root.addWidget(self.tabs, 1)

        action_row = QHBoxLayout()
        self.copy_button = QPushButton("Копіювати")
        self.copy_button.clicked.connect(self.copy_json)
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

    # ----- theme -----

    def apply_theme(self, name: str) -> None:
        """Apply the chosen theme ('Системна', 'Світла', 'Темна') to the whole app."""
        dark = ModernTheme.detect_system_theme() if name == "Системна" else name == "Темна"
        app = QApplication.instance()
        app.setStyle("Fusion")
        app.setStyleSheet(build_stylesheet(ModernTheme.get_theme_colors(dark)))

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

    def load_image(self, image: Image.Image, name: str) -> None:
        """Keep a PIL image as the current input and clear the old result."""
        self._image = image
        self._unanalysable = False
        self.source_label.setText(name)
        self._set_result(None)
        self.table.setRowCount(0)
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
        for button in (self.copy_button, self.save_button, self.calendar_button):
            button.setEnabled(result is not None)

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
        self._fill_table(rows)
        self.tabs.setCurrentIndex(1)
        self.statusBar().showMessage(f"Порівняння завершено для {len(rows)} черг")

    def _fill_table(self, rows: List[Dict]) -> None:
        """Show per-queue comparison rows in the table."""
        self.table.setRowCount(len(rows))
        for i, row in enumerate(rows):
            values = [row["queue"], str(row["count"]), f"{row['hours']} год {row['minutes']} хв"]
            for j, value in enumerate(values):
                self.table.setItem(i, j, QTableWidgetItem(value))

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
