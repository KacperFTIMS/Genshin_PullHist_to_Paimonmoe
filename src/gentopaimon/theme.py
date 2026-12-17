"""Old-school Win98 / Media Player Classic pastel-pink heart theme for PySide6."""

from __future__ import annotations

from PySide6.QtCore import QPointF, QRect, Qt
from PySide6.QtGui import (
    QBrush,
    QColor,
    QIcon,
    QLinearGradient,
    QPainter,
    QPainterPath,
    QPaintEvent,
    QPen,
    QPixmap,
    QPolygonF,
)
from PySide6.QtWidgets import QComboBox

APP_STYLESHEET = """
QWidget {
    font-family: "Tahoma", "Segoe UI", sans-serif;
    font-size: 9pt;
    color: #381424;
}

QFrame#WinPanel, QFrame#MetaPanel {
    background-color: #F5D5E2;
    border-top: 2px solid #FFFFFF;
    border-left: 2px solid #FFFFFF;
    border-right: 2px solid #6E344D;
    border-bottom: 2px solid #6E344D;
}

QFrame#TitleBar {
    background: qlineargradient(
        x1: 0, y1: 0, x2: 1, y2: 0,
        stop: 0 #9E3B63,
        stop: 1 #E89AB8
    );
    border: none;
}

QLabel#TitleLabel {
    color: #FFFFFF;
    font-weight: bold;
    background: transparent;
}

QLabel#TitleIcon {
    background: transparent;
}

QLabel#HintLabel {
    color: #6B3A4E;
    font-size: 8.5pt;
}

QPushButton {
    background-color: #F9E1EB;
    color: #381424;
    border-top: 2px solid #FFFFFF;
    border-left: 2px solid #FFFFFF;
    border-right: 2px solid #6E344D;
    border-bottom: 2px solid #6E344D;
    padding: 3px 10px;
    min-height: 20px;
}

QPushButton:hover {
    background-color: #FDEBF2;
}

QPushButton:pressed {
    background-color: #ECC2D4;
    border-top: 2px solid #6E344D;
    border-left: 2px solid #6E344D;
    border-right: 2px solid #FFFFFF;
    border-bottom: 2px solid #FFFFFF;
    padding-top: 4px;
    padding-left: 11px;
    padding-right: 9px;
    padding-bottom: 2px;
}

QPushButton:disabled {
    color: #9E7888;
    background-color: #EBD0DC;
}

QPushButton#PrimaryBtn {
    color: #7D2649;
    font-weight: bold;
    background-color: #FCECF3;
    padding: 4px 20px;
}

QPushButton#TitleBtn {
    background-color: #F5D5E2;
    color: #381424;
    font-weight: bold;
    font-size: 8pt;
    padding: 0px;
    min-width: 18px;
    max-width: 18px;
    min-height: 18px;
    max-height: 18px;
}

QPushButton#TitleBtn:pressed {
    padding: 1px 0px 0px 1px;
}

QTabWidget::pane {
    background-color: #F5D5E2;
    border-top: 2px solid #FFFFFF;
    border-left: 2px solid #FFFFFF;
    border-right: 2px solid #6E344D;
    border-bottom: 2px solid #6E344D;
    top: -2px;
}

QTabBar::tab {
    background-color: #EAC4D4;
    color: #5C2D42;
    border-top: 2px solid #FFFFFF;
    border-left: 2px solid #FFFFFF;
    border-right: 2px solid #6E344D;
    padding: 4px 14px;
    margin-right: 2px;
    margin-top: 2px;
}

QTabBar::tab:selected {
    background-color: #F5D5E2;
    color: #7D2649;
    font-weight: bold;
    margin-top: 0px;
    padding-bottom: 6px;
}

QLineEdit, QComboBox {
    background-color: #FFFBFD;
    color: #381424;
    border-top: 2px solid #6E344D;
    border-left: 2px solid #6E344D;
    border-right: 2px solid #FFFFFF;
    border-bottom: 2px solid #FFFFFF;
    padding: 3px 5px;
    min-height: 20px;
    selection-background-color: #9E3B63;
    selection-color: #FFFFFF;
}

QComboBox::drop-down {
    border: none;
    width: 20px;
}

QComboBox QAbstractItemView {
    background-color: #FFFBFD;
    color: #381424;
    border: 1px solid #6E344D;
    selection-background-color: #9E3B63;
    selection-color: #FFFFFF;
}

QPlainTextEdit#LcdLog {
    background-color: #140A10;
    color: #F8CFE0;
    font-family: "Consolas", "Courier New", monospace;
    font-size: 8.5pt;
    border-top: 2px solid #6E344D;
    border-left: 2px solid #6E344D;
    border-right: 2px solid #FFFFFF;
    border-bottom: 2px solid #FFFFFF;
    padding: 4px;
    selection-background-color: #9E3B63;
    selection-color: #FFFFFF;
}

QScrollBar:vertical {
    background-color: #EAD0DC;
    width: 14px;
    margin: 0px;
    border-left: 1px solid #C48DA4;
}

QScrollBar::handle:vertical {
    background-color: #F9E1EB;
    min-height: 18px;
    border-top: 2px solid #FFFFFF;
    border-left: 2px solid #FFFFFF;
    border-right: 2px solid #6E344D;
    border-bottom: 2px solid #6E344D;
}

QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px;
}

QMessageBox {
    background-color: #F5D5E2;
    color: #381424;
}
"""


def build_heart_path(width: float, height: float, margin: float = 14.0) -> QPainterPath:
    """Create a symmetrical vector heart QPainterPath fitting inside width x height."""
    w = width - 2.0 * margin
    h = height - 2.0 * margin
    cx = width / 2.0
    top = margin
    bot = height - margin
    left = margin
    right = width - margin

    cleft = QPointF(cx, top + 0.15 * h)
    r_mid = QPointF(right, top + 0.34 * h)
    l_mid = QPointF(left, top + 0.34 * h)
    tip = QPointF(cx, bot)

    path = QPainterPath()
    path.moveTo(cleft)
    path.cubicTo(
        QPointF(cx + 0.12 * w, top - 0.06 * h),
        QPointF(right, top + 0.02 * h),
        r_mid,
    )
    path.cubicTo(
        QPointF(right, top + 0.60 * h),
        QPointF(cx + 0.22 * w, top + 0.80 * h),
        tip,
    )
    path.cubicTo(
        QPointF(cx - 0.22 * w, top + 0.80 * h),
        QPointF(left, top + 0.60 * h),
        l_mid,
    )
    path.cubicTo(
        QPointF(left, top + 0.02 * h),
        QPointF(cx - 0.12 * w, top - 0.06 * h),
        cleft,
    )
    path.closeSubpath()
    return path


def paint_heart_shell(painter: QPainter, width: int, height: int) -> None:
    """Paint an antialiased pastel-pink heart with a Y2K 3D bevel rim and dark outline."""
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    heart = build_heart_path(float(width), float(height))

    # Soft drop shadow
    painter.fillPath(heart.translated(4.0, 6.0), QColor(70, 20, 42, 70))

    # Main pastel-pink fill
    grad = QLinearGradient(0.0, 0.0, float(width), float(height))
    grad.setColorAt(0.0, QColor("#FCE6EF"))
    grad.setColorAt(0.55, QColor("#F4CEE0"))
    grad.setColorAt(1.0, QColor("#E9B7CD"))
    painter.fillPath(heart, QBrush(grad))

    # Clipped 3D bevel rim (white highlight top-left, muted shadow bottom-right)
    painter.save()
    painter.setClipPath(heart)
    painter.strokePath(heart.translated(2.5, 2.5), QPen(QColor("#FFFFFF"), 3.5))
    painter.strokePath(heart.translated(-2.5, -2.5), QPen(QColor("#B36E8B"), 3.5))
    painter.restore()

    # Crisp dark contour
    painter.strokePath(heart, QPen(QColor("#5C2D42"), 2.5))


def build_heart_icon(size: int = 32) -> QIcon:
    """Render a crisp retro pink/berry heart icon for the taskbar and title bar."""
    pixmap = QPixmap(size, size)
    pixmap.fill(Qt.GlobalColor.transparent)

    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

    heart = build_heart_path(float(size), float(size), margin=max(2.0, size * 0.08))
    grad = QLinearGradient(0.0, 0.0, float(size), float(size))
    grad.setColorAt(0.0, QColor("#FCE6EF"))
    grad.setColorAt(0.45, QColor("#E89AB8"))
    grad.setColorAt(1.0, QColor("#9E3B63"))
    painter.fillPath(heart, QBrush(grad))
    painter.strokePath(heart, QPen(QColor("#5C2D42"), max(1.2, size * 0.06)))
    painter.end()

    return QIcon(pixmap)


class RetroComboBox(QComboBox):
    """QComboBox with a Win98-style raised dropdown button and crisp triangle arrow."""

    def paintEvent(self, event: QPaintEvent) -> None:  # noqa: N802
        super().paintEvent(event)
        painter = QPainter(self)
        btn = QRect(self.width() - 20, 2, 18, self.height() - 4)
        painter.fillRect(btn, QColor("#F9E1EB"))

        # Raised 3D button borders
        painter.setPen(QColor("#FFFFFF"))
        painter.drawLine(btn.left(), btn.top(), btn.right(), btn.top())
        painter.drawLine(btn.left(), btn.top(), btn.left(), btn.bottom())
        painter.setPen(QColor("#6E344D"))
        painter.drawLine(btn.right(), btn.top(), btn.right(), btn.bottom())
        painter.drawLine(btn.left(), btn.bottom(), btn.right(), btn.bottom())

        # Crisp centered downward triangle
        cx = btn.center().x() + 0.5
        cy = btn.center().y() + 0.5
        tri = QPolygonF(
            [
                QPointF(cx - 4.0, cy - 2.0),
                QPointF(cx + 4.0, cy - 2.0),
                QPointF(cx, cy + 2.5),
            ]
        )
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor("#5C2D42"))
        painter.drawPolygon(tri)
        painter.end()
