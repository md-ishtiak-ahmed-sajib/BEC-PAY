from PySide6 import QtCore, QtGui

# Color tokens for a consistent look
ACCENT = "#22c55e"
ACCENT_HOVER = "#16a34a"
BG_GRADIENT = "qlineargradient(x1:0 y1:0, x2:1 y2:1, stop:0 #0b1021, stop:1 #050816)"
BORDER_COLOR = "rgba(255,255,255,0.12)"
ERROR = "#ef4444"
FIELD_BG = "rgba(15,23,42,0.8)"
FONT_STACK = "Inter, 'Segoe UI', 'Helvetica Neue', Arial, sans-serif"
GLASS_BG = "rgba(17,24,39,0.72)"
TEXT_PRIMARY = "#e5e7eb"
TEXT_SECONDARY = "#9ca3af"
TEXT_MUTED = "#6b7280"


def scale_rect(rect: QtCore.QRect, factor: float) -> QtCore.QRect:
    """Return a QRect scaled from its center by a factor."""
    w = int(rect.width() * factor)
    h = int(rect.height() * factor)
    cx = rect.center().x()
    cy = rect.center().y()
    return QtCore.QRect(
        int(cx - w / 2),
        int(cy - h / 2),
        w,
        h,
    )
