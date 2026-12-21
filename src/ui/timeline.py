"""24-hour outage timeline: one lane per queue, bars taken from the analysis."""

from typing import Dict, List, Optional, Tuple

from PySide6.QtCore import QEvent, QPointF, QRectF, Qt, Signal
from PySide6.QtGui import QColor, QFont, QMouseEvent, QPainter, QPen
from PySide6.QtWidgets import QSizePolicy, QToolTip, QWidget

from src.ui.result_builder import EN_DASH, NO_OUTAGES, outage_spans

PLACEHOLDER = "Натисніть «Порівняти всі черги»"
MINUTES_PER_DAY = 1440
LANE_COUNT = 12
LANE_HEIGHT = 18
AXIS_HEIGHT = 22
NAME_WIDTH = 74
RIGHT_MARGIN = 26
MIN_WIDTH = 480
LABEL_GAP = 8
LABEL_STEPS = (1, 2, 3, 4, 6, 12)

DEFAULT_COLORS = {
    "input_bg": "#ffffff", "fg": "#2c2c2c", "border": "#d0d0d0",
    "text_secondary": "#707070", "accent": "#0078d4", "error": "#d13438",
    "grid": "#c4c4c4",
}


def label_hours(plot_width: float, label_width: float, gap: float = LABEL_GAP) -> List[int]:
    """
    Hours (0..24) that get a time label so that no two labels overlap.

    The smallest hour step whose spacing fits a label plus a gap is used; the
    labels are centred on their hour, so neighbours are `step` hours apart.
    """
    per_hour = plot_width / 24
    step = next((s for s in LABEL_STEPS if s * per_hour >= label_width + gap), LABEL_STEPS[-1])
    return list(range(0, 25, step))


class QueueTimeline(QWidget):
    """Draws a 00:00–24:00 lane for every queue; clicking a lane selects the queue."""

    queue_clicked = Signal(str)

    def __init__(self) -> None:
        """Create an empty timeline."""
        super().__init__()
        self._rows: List[Dict] = []
        self._selected: Optional[str] = None
        self._colors: Dict[str, str] = dict(DEFAULT_COLORS)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.setMinimumWidth(MIN_WIDTH)
        self.setFixedHeight(AXIS_HEIGHT + LANE_COUNT * LANE_HEIGHT + 4)
        self.setMouseTracking(True)

    # ----- state -----

    def set_rows(self, rows: List[Dict]) -> None:
        """Show comparison rows (each with 'queue' and 'outages'), in the given order."""
        self._rows = list(rows)
        self.update()

    def clear(self) -> None:
        """Remove all lanes."""
        self._rows = []
        self.update()

    def has_rows(self) -> bool:
        """True when a comparison is shown."""
        return bool(self._rows)

    def set_selected(self, queue: Optional[str]) -> None:
        """Emphasise the lane of a queue (None removes the emphasis)."""
        self._selected = queue
        self.update()

    def selected(self) -> Optional[str]:
        """The emphasised queue."""
        return self._selected

    def set_colors(self, colors: Dict[str, str]) -> None:
        """Use the colours of the active theme."""
        self._colors = {**DEFAULT_COLORS, **{k: v for k, v in colors.items() if k in DEFAULT_COLORS}}
        self.update()

    # ----- geometry (also used by tests and tooltips) -----

    def plot_left(self) -> float:
        """X of 00:00."""
        return float(NAME_WIDTH)

    def plot_width(self) -> float:
        """Width between 00:00 and 24:00."""
        # The last label is centred on 24:00, so the margin must hold half of it.
        margin = max(RIGHT_MARGIN, self.fontMetrics().horizontalAdvance("00:00") / 2 + 2)
        return max(1.0, self.width() - NAME_WIDTH - margin)

    def lane_rect(self, index: int) -> QRectF:
        """Rectangle of the lane with the given row index."""
        return QRectF(0, AXIS_HEIGHT + index * LANE_HEIGHT, self.width(), LANE_HEIGHT)

    def queue_at(self, pos: QPointF) -> Optional[str]:
        """Queue whose lane contains the point, or None."""
        index = int((pos.y() - AXIS_HEIGHT) // LANE_HEIGHT)
        if pos.y() >= AXIS_HEIGHT and 0 <= index < len(self._rows):
            return self._rows[index]["queue"]
        return None

    def bars(self) -> List[Tuple[str, str, str, QRectF]]:
        """All bars as (queue, start, end, rectangle) in widget coordinates."""
        result = []
        left, width = self.plot_left(), self.plot_width()
        for index, row in enumerate(self._rows):
            lane = self.lane_rect(index)
            spans = outage_spans(row["outages"])
            for outage, (start, end) in zip(row["outages"], spans):
                x0 = left + start / MINUTES_PER_DAY * width
                x1 = left + end / MINUTES_PER_DAY * width
                rect = QRectF(x0, lane.top() + 3, x1 - x0, LANE_HEIGHT - 6)
                result.append((row["queue"], outage["start"], outage["end"], rect))
        return result

    def tooltip_at(self, pos: QPointF) -> Optional[str]:
        """Tooltip text 'queue: start–end' for a bar under the point, else None."""
        for queue, start, end, rect in self.bars():
            if rect.contains(pos):
                return f"{queue}: {start}{EN_DASH}{end}"
        return None

    def axis_labels(self) -> List[Tuple[str, float, float]]:
        """Time labels as (text, centre x, text width) that do not overlap."""
        metrics = self.fontMetrics()
        label_width = metrics.horizontalAdvance("00:00")
        left, width = self.plot_left(), self.plot_width()
        return [
            (f"{hour:02d}:00", left + hour / 24 * width, float(label_width))
            for hour in label_hours(width, label_width)
        ]

    # ----- events -----

    def mousePressEvent(self, event: QMouseEvent) -> None:
        """Select the queue of the clicked lane."""
        queue = self.queue_at(event.position())
        if queue is not None and event.button() == Qt.MouseButton.LeftButton:
            self.queue_clicked.emit(queue)

    def event(self, event: QEvent) -> bool:
        """Show the bar tooltip on hover."""
        if event.type() == QEvent.Type.ToolTip:
            text = self.tooltip_at(QPointF(event.pos()))
            if text:
                QToolTip.showText(event.globalPos(), text, self)
            else:
                QToolTip.hideText()
            return True
        return super().event(event)

    def paintEvent(self, event) -> None:
        """Draw axis labels, grid, lanes and outage bars."""
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        c = {k: QColor(v) for k, v in self._colors.items()}
        left, width = self.plot_left(), self.plot_width()
        bottom = AXIS_HEIGHT + LANE_COUNT * LANE_HEIGHT

        painter.fillRect(QRectF(left, AXIS_HEIGHT, width, bottom - AXIS_HEIGHT), c["input_bg"])
        if not self._rows:
            painter.setPen(c["text_secondary"])
            painter.drawText(QRectF(0, AXIS_HEIGHT, self.width(), bottom - AXIS_HEIGHT),
                             Qt.AlignmentFlag.AlignCenter, PLACEHOLDER)
            return

        for index, row in enumerate(self._rows):
            if row["queue"] == self._selected:
                tint = QColor(c["accent"])
                tint.setAlpha(55)
                painter.fillRect(self.lane_rect(index), tint)

        # The border colour equals the lane fill in the dark theme, so a dedicated grid colour is used.
        grid = c["grid"]
        painter.setPen(QPen(grid, 1))
        for hour in range(25):
            x = left + hour / 24 * width
            painter.drawLine(QPointF(x, AXIS_HEIGHT), QPointF(x, bottom))
        for index in range(len(self._rows) + 1):
            y = AXIS_HEIGHT + index * LANE_HEIGHT
            painter.drawLine(QPointF(left, y), QPointF(left + width, y))

        painter.setPen(c["text_secondary"])
        for text, centre, label_width in self.axis_labels():
            painter.drawText(QRectF(centre - label_width / 2, 0, label_width, AXIS_HEIGHT - 4),
                             Qt.AlignmentFlag.AlignCenter | Qt.AlignmentFlag.AlignBottom, text)

        for index, row in enumerate(self._rows):
            lane = self.lane_rect(index)
            chosen = row["queue"] == self._selected
            font = QFont(self.font())
            font.setBold(chosen)
            painter.setFont(font)
            painter.setPen(c["fg"])
            painter.drawText(QRectF(6, lane.top(), NAME_WIDTH - 8, LANE_HEIGHT),
                             Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                             row["queue"])
            if not row["outages"]:
                painter.setFont(self.font())
                painter.setPen(c["text_secondary"])
                painter.drawText(QRectF(left + 6, lane.top(), width - 6, LANE_HEIGHT),
                                 Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                                 NO_OUTAGES)

        painter.setFont(self.font())
        for queue, _start, _end, rect in self.bars():
            chosen = queue == self._selected
            painter.setPen(QPen(c["fg"], 2) if chosen else Qt.PenStyle.NoPen)
            painter.setBrush(c["error"])
            painter.drawRoundedRect(rect, 2, 2)
