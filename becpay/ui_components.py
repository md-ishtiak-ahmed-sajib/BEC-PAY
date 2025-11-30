import os
from PySide6 import QtCore, QtGui, QtWidgets

from becpay.settings import ASSETS_DIR
from becpay.theme import ACCENT, TEXT_PRIMARY, TEXT_SECONDARY, FONT_STACK, BORDER_COLOR


class BackgroundWidget(QtWidgets.QWidget):
    """Widget that paints a background image behind the stacked pages."""

    def __init__(self, parent=None, image_path: str | None = None):
        super().__init__(parent)
        self._pixmap: QtGui.QPixmap | None = None
        if image_path is None:
            default_path = os.path.join(ASSETS_DIR, "background.png")
            if os.path.exists(default_path):
                image_path = default_path
        if image_path:
            self.set_background(image_path)

    def set_background(self, path: str) -> None:
        if not path or not os.path.exists(path):
            return
        pixmap = QtGui.QPixmap(path)
        if pixmap.isNull():
            return
        self._pixmap = pixmap
        self.update()

    def paintEvent(self, event: QtGui.QPaintEvent) -> None:  # type: ignore[override]
        super().paintEvent(event)
        if not self._pixmap:
            return
        painter = QtGui.QPainter(self)
        painter.setRenderHint(QtGui.QPainter.RenderHint.SmoothPixmapTransform, True)
        scaled = self._pixmap.scaled(
            self.size(),
            QtCore.Qt.AspectRatioMode.IgnoreAspectRatio,
            QtCore.Qt.TransformationMode.SmoothTransformation,
        )
        painter.drawPixmap(0, 0, scaled)


class Toast(QtWidgets.QWidget):
    """Lightweight toast notification that auto-closes."""

    def __init__(self, parent, message: str, color: str = ACCENT):
        super().__init__(parent, QtCore.Qt.WindowType.Tool | QtCore.Qt.WindowType.FramelessWindowHint)
        self.setAttribute(QtCore.Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setWindowFlag(QtCore.Qt.WindowType.WindowStaysOnTopHint, True)
        layout = QtWidgets.QHBoxLayout(self)
        layout.setContentsMargins(14, 10, 14, 10)
        bubble = QtWidgets.QLabel(message)
        bubble.setStyleSheet(
            f"""
            QLabel {{
                background: {color};
                color: #0b1021;
                border-radius: 12px;
                padding: 10px 12px;
                font: 600 13px {FONT_STACK};
            }}
            """
        )
        layout.addWidget(bubble)
        QtCore.QTimer.singleShot(2800, self.close)


def show_payment_completed_dialog(parent: QtWidgets.QWidget, on_view_slip=None) -> None:
    """Polished confirmation dialog with a green check and simple summary text."""
    dialog = QtWidgets.QDialog(parent)
    dialog.setWindowTitle("Payment Completed")
    dialog.setModal(True)
    dialog.setFixedWidth(360)
    layout = QtWidgets.QVBoxLayout(dialog)
    layout.setContentsMargins(20, 20, 20, 20)
    layout.setSpacing(14)

    # Green check icon
    pix = QtGui.QPixmap(80, 80)
    pix.fill(QtCore.Qt.GlobalColor.transparent)
    painter = QtGui.QPainter(pix)
    painter.setRenderHint(QtGui.QPainter.RenderHint.Antialiasing, True)
    painter.setBrush(QtGui.QBrush(QtGui.QColor("#22c55e")))
    painter.setPen(QtCore.Qt.PenStyle.NoPen)
    painter.drawEllipse(0, 0, 80, 80)
    pen = QtGui.QPen(QtGui.QColor("#0b1021"))
    pen.setWidth(7)
    pen.setCapStyle(QtCore.Qt.PenCapStyle.RoundCap)
    painter.setPen(pen)
    painter.drawLine(22, 42, 35, 56)
    painter.drawLine(35, 56, 60, 26)
    painter.end()
    icon_lbl = QtWidgets.QLabel()
    icon_lbl.setPixmap(pix)
    icon_lbl.setAlignment(QtCore.Qt.AlignmentFlag.AlignHCenter)
    layout.addWidget(icon_lbl)

    title = QtWidgets.QLabel("Payment marked as done")
    title.setAlignment(QtCore.Qt.AlignmentFlag.AlignHCenter)
    title.setStyleSheet(f"font: 700 16px {FONT_STACK}; color: {TEXT_PRIMARY};")
    layout.addWidget(title)

    body = QtWidgets.QLabel("PDF slip generated successfully. You can open it now or later from the main window.")
    body.setWordWrap(True)
    body.setAlignment(QtCore.Qt.AlignmentFlag.AlignHCenter)
    body.setStyleSheet(f"font: 13px {FONT_STACK}; color: {TEXT_SECONDARY};")
    layout.addWidget(body)

    btns = QtWidgets.QHBoxLayout()
    btns.addStretch()
    view_btn = QtWidgets.QPushButton("Open Slip")
    view_btn.setStyleSheet(
        f"background: {ACCENT}; color: #0b1021; border: none; border-radius: 10px; padding: 10px 16px; font: 600 13px {FONT_STACK};"
    )
    close_btn = QtWidgets.QPushButton("Close")
    close_btn.setStyleSheet(
        f"background: rgba(15,23,42,0.9); color: {TEXT_PRIMARY}; border: 1px solid {BORDER_COLOR}; border-radius: 10px; padding: 10px 16px; font: 600 13px {FONT_STACK};"
    )
    btns.addWidget(view_btn)
    btns.addWidget(close_btn)
    layout.addLayout(btns)

    def _open_and_close():
        if callable(on_view_slip):
            on_view_slip()
        dialog.accept()

    view_btn.clicked.connect(_open_and_close)
    close_btn.clicked.connect(dialog.accept)
    dialog.exec()
