"""Image preview widget with a row/cell overlay."""

from typing import List, Optional

from PIL import Image
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QImage, QPainter, QPen
from PySide6.QtWidgets import QSizePolicy, QWidget

from analyze_schedule import ScheduleConfig, resize_image
from src.ui.sample_points import SamplePoint

PLACEHOLDER = "Зображення не завантажено"
NO_OVERLAY_NOTE = "Накладку не можна побудувати для цього зображення"
ROW_HALF_HEIGHT = 8
POINT_RADIUS = 4.5


class ImagePreview(QWidget):
    """Shows the 1280x335 schedule image scaled to the width, with an overlay."""

    def __init__(self) -> None:
        """Create an empty preview."""
        super().__init__()
        self._qimage: Optional[QImage] = None
        self._points: Optional[List[SamplePoint]] = None
        self._note: Optional[str] = None
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.setMinimumSize(320, 90)

    def set_image(self, image: Optional[Image.Image]) -> None:
        """Show a PIL image (resized like the analysis does) or clear the preview."""
        self._points = None
        self._note = None
        if image is None:
            self._qimage = None
        else:
            rgb = resize_image(image).convert("RGB")
            width, height = rgb.size
            self._qimage = QImage(rgb.tobytes(), width, height, 3 * width,
                                  QImage.Format.Format_RGB888).copy()
        self.update()

    def set_overlay(self, points: Optional[List[SamplePoint]], note: Optional[str] = None) -> None:
        """Set the 48 sample points to draw, or None with an optional note."""
        self._points = points
        self._note = note
        self.update()

    def has_image(self) -> bool:
        """True when an image is shown."""
        return self._qimage is not None

    def overlay_points(self) -> Optional[List[SamplePoint]]:
        """The points currently drawn, or None when there is no overlay."""
        return self._points

    def paintEvent(self, event) -> None:
        """Draw the placeholder, or the scaled image with the overlay on top."""
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        if self._qimage is None:
            painter.setPen(self.palette().color(self.foregroundRole()))
            painter.drawText(self.rect(), Qt.AlignmentFlag.AlignCenter, PLACEHOLDER)
            return
        scale = self.width() / self._qimage.width()
        if self._qimage.height() * scale > self.height():
            scale = self.height() / self._qimage.height()
        left = (self.width() - self._qimage.width() * scale) / 2
        painter.translate(left, 0)
        painter.scale(scale, scale)
        painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        painter.drawImage(0, 0, self._qimage)
        if self._points:
            self._paint_overlay(painter)
        if self._note:
            painter.resetTransform()
            painter.setPen(QColor("#ffffff"))
            painter.fillRect(QRectF(0, self.height() - 22, self.width(), 22), QColor(0, 0, 0, 170))
            painter.drawText(QRectF(0, self.height() - 22, self.width(), 22),
                             Qt.AlignmentFlag.AlignCenter, self._note)

    def _paint_overlay(self, painter: QPainter) -> None:
        """Draw the row band and the points; outage = filled dot, none = hollow ring."""
        y = self._points[0][1]
        x0 = ScheduleConfig.START_X
        x1 = ScheduleConfig.END_X
        painter.setPen(QPen(QColor("#d13438"), 0))
        painter.setBrush(QColor(209, 52, 56, 45))
        painter.drawRect(QRectF(x0, y - ROW_HALF_HEIGHT, x1 - x0, 2 * ROW_HALF_HEIGHT))
        for x, py, outage in self._points:
            center = QPointF(x, py)
            painter.setPen(QPen(QColor("#ffffff"), 3))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawEllipse(center, POINT_RADIUS, POINT_RADIUS)
            painter.setPen(QPen(QColor("#000000"), 1.5))
            painter.setBrush(QColor("#000000") if outage else Qt.BrushStyle.NoBrush)
            painter.drawEllipse(center, POINT_RADIUS, POINT_RADIUS)
