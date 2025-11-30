"""
Main application entrypoint for BEC Pay (cash-only).
- Fixed users: Administrator, cashier1, cashier2, auditor (no other usernames allowed).
- All payments are signed (prefix by user) and cash-only; Slip IDs are not used for verification.
- Logs/backups carry the username; inactivity logout after 20 minutes; 3-attempt login lockout.
"""

from __future__ import annotations

import glob
import os
import sys
from datetime import datetime, timedelta
from enum import Enum
from types import ModuleType
from typing import Dict, List, Optional, Tuple, TYPE_CHECKING, Union, cast

MIN_PYTHON = (3, 13)
if sys.version_info < MIN_PYTHON:
    detected = ".".join(map(str, sys.version_info[:3]))
    raise RuntimeError(f"Python {MIN_PYTHON[0]}.{MIN_PYTHON[1]}+ required; detected {detected}")

from PIL import Image
from PIL.ImageQt import ImageQt
from PySide6 import QtCore, QtGui, QtWidgets
from PySide6.QtCore import QEasingCurve, Qt, QUrl

from becpay.io_utils import (
    create_backup_archive,
    ensure_dirs,
    extract_bill_month_from_filename,
    find_input_excel_and_bill_month,
    format_mtime,
    latest_file_in_dir,
    load_excel,
    log_event,
    restore_backup_archive,
    scan_data_quality,
    summarize_payments,
    updated_data_path,
    validate_and_normalize_df,
)
from becpay import db, signing
from becpay.settings import (
    ASSETS_DIR,
    BACKUP_DIR,
    DATA_DIR,
    HALL_ROLL_LENGTH,
    ICON_PATH,
    INPUT_BASENAME,
    LOCAL_TZ,
    LOG_DIR,
    QR_DIR,
    SAFE_MODE_FLAG,
    SLIPS_DIR,
)
from becpay.slip_outputs import (
    format_bill_month,
    format_money,
    generate_pdf,
    generate_qr_image,
)
from becpay.theme import (
    ACCENT,
    ACCENT_HOVER,
    BG_GRADIENT,
    BORDER_COLOR,
    ERROR,
    FIELD_BG,
    FONT_STACK,
    GLASS_BG,
    TEXT_MUTED,
    TEXT_PRIMARY,
    TEXT_SECONDARY,
    scale_rect,
)
from becpay.ui_components import BackgroundWidget, Toast, show_payment_completed_dialog
from becpay.auth import User, authenticate, verify_pin

if TYPE_CHECKING:
    import pandas as pd


class _LazyPandas(ModuleType):
    """Load pandas on first attribute access to reduce startup overhead in packaged builds."""

    _module: Optional[ModuleType] = None

    def _load(self) -> ModuleType:
        if self._module is None:
            import pandas as real_pd

            self._module = cast(ModuleType, real_pd)
        return self._module

    def __getattr__(self, name: str):
        module = self._load()
        return getattr(module, name)

    def __dir__(self):
        module = self._load()
        return dir(module)


pd = cast("pd", _LazyPandas("pandas"))  # type: ignore[arg-type]

# Optional PDF renderer for inline preview (provided by PyMuPDF)
try:
    import fitz  # type: ignore
except ImportError:
    fitz = None

# Optional QR decoder for verification flow
try:
    from pyzbar.pyzbar import decode as qr_decode  # type: ignore
except (ImportError, OSError):
    qr_decode = None

# Pillow compatibility for resampling mode
_RESAMPLING = getattr(Image, "Resampling", None)
if _RESAMPLING is not None and hasattr(_RESAMPLING, "LANCZOS"):
    RESAMPLE_MODE = _RESAMPLING.LANCZOS
elif hasattr(Image, "LANCZOS"):
    RESAMPLE_MODE = getattr(Image, "LANCZOS")
elif _RESAMPLING is not None and hasattr(_RESAMPLING, "BICUBIC"):
    RESAMPLE_MODE = _RESAMPLING.BICUBIC
else:
    RESAMPLE_MODE = getattr(Image, "BICUBIC", getattr(Image, "BILINEAR", None))

# Spacing tokens to keep UI gaps consistent and premium-feeling.
SPACING_XS = 4   # text-to-text, label-to-input
SPACING_S = 6    # input-to-helper, small groups
SPACING_M = 10   # between small groups
SPACING_L = 14   # between major sections
SPACING_XL = 20  # between columns / large layouts
SPACING_XXL = 28

AUDIT_PATH = os.path.join(LOG_DIR, "audit.log")


def audit_event(user: User, action: str, detail: str = "") -> None:
    """Append a concise audit line; best-effort to avoid breaking UX on I/O errors."""
    ensure_dirs()
    try:
        timestamp = datetime.now(LOCAL_TZ).isoformat(timespec="seconds")
        with open(AUDIT_PATH, "a", encoding="utf-8") as log_file:
            log_file.write(f"{timestamp} | {user.username} ({user.role}) | {action} | {detail}\n")
    except OSError:
        # Audit failures should not crash the front desk flow.
        pass


class ElidedLabel(QtWidgets.QLabel):
    """Automatically elides text with an ellipsis when space is constrained."""

    def __init__(self, text: str = "", mode: Qt.TextElideMode = Qt.TextElideMode.ElideRight, parent=None):
        super().__init__(text, parent)
        self._full_text = text
        self._elide_mode = mode
        self.setSizePolicy(QtWidgets.QSizePolicy.Policy.Expanding, QtWidgets.QSizePolicy.Policy.Preferred)

    def setText(self, text: str) -> None:  # type: ignore[override]
        self._full_text = text or ""
        self._update_elide()

    def resizeEvent(self, event: QtGui.QResizeEvent) -> None:  # type: ignore[override]
        super().resizeEvent(event)
        self._update_elide()

    def _update_elide(self) -> None:
        metrics = self.fontMetrics()
        available = self.width()
        if available <= 0:
            # Fallback to the text's natural width so we don't over-elide before layout happens.
            available = max(60, metrics.horizontalAdvance(self._full_text))
        elided = metrics.elidedText(self._full_text, self._elide_mode, available)
        super().setText(elided)
        self.setToolTip(self._full_text if elided != self._full_text else "")


class HallCompleter(QtWidgets.QCompleter):
    """Completer that shows 'Name — HallRoll' but inserts only the Hall Roll."""

    def pathFromIndex(self, index: QtCore.QModelIndex) -> str:  # type: ignore[override]
        hall = index.data(QtCore.Qt.ItemDataRole.UserRole)
        if hall:
            return str(hall)
        return super().pathFromIndex(index)


class FlexDirection(Enum):
    ROW = "row"
    COLUMN = "column"


class JustifyContent(Enum):
    FLEX_START = "start"
    CENTER = "center"
    FLEX_END = "end"
    SPACE_BETWEEN = "space-between"
    SPACE_AROUND = "space-around"
    SPACE_EVENLY = "space-evenly"


class AlignItems(Enum):
    STRETCH = "stretch"
    FLEX_START = "start"
    CENTER = "center"
    FLEX_END = "end"


class FlexItem:
    def __init__(
        self,
        item: QtWidgets.QLayoutItem,
        flex: float = 0.0,
        basis: Optional[int] = None,
        alignment: Optional[Union[Qt.AlignmentFlag, AlignItems]] = None,
        shrink: float = 1.0,
        align_self: Optional[Union[Qt.AlignmentFlag, AlignItems]] = None,
    ):
        self.item = item
        self.grow = max(0.0, float(flex))
        self.flex = self.grow  # backwards-compat alias
        self.shrink = max(0.0, float(shrink))
        self.basis = basis
        self.alignment = align_self or alignment


class FlexLayout(QtWidgets.QLayout):
    """
    A lightweight flexbox-inspired layout: supports wrap, justify-content, align-items and per-item flex grow.
    """

    def __init__(
        self,
        parent=None,
        orientation: Qt.Orientation = Qt.Orientation.Horizontal,
        wrap: bool = True,
        justify_content: Union[str, JustifyContent] = "start",
        align_items: Union[Qt.AlignmentFlag, AlignItems] = Qt.AlignmentFlag.AlignVCenter,
        spacing: int = 10,
        line_spacing: Optional[int] = None,
        gap: Optional[int] = None,
        padding: Optional[Union[int, Tuple[int, int], Tuple[int, int, int, int]]] = None,
        direction: Optional[Union[FlexDirection, Qt.Orientation]] = None,
    ):
        super().__init__(parent)
        self._items: List[FlexItem] = []
        self._orientation = self._normalize_direction(direction, orientation)
        self._wrap = wrap
        self._justify = self._normalize_justify(justify_content)
        self._align_items = align_items
        spacing_value = gap if gap is not None else spacing
        self._line_spacing = spacing_value if line_spacing is None else line_spacing
        self.setSpacing(spacing_value)
        if padding is not None:
            if isinstance(padding, tuple):
                if len(padding) == 4:
                    left, top, right, bottom = padding
                elif len(padding) == 2:
                    horizontal, vertical = padding
                    left = right = int(horizontal)
                    top = bottom = int(vertical)
                else:
                    raise ValueError("padding must be an int or a tuple of 2 or 4 ints")
                self.setContentsMargins(int(left), int(top), int(right), int(bottom))
            else:
                pad_int = int(padding)
                self.setContentsMargins(pad_int, pad_int, pad_int, pad_int)

    def addItem(self, item: QtWidgets.QLayoutItem) -> None:  # type: ignore[override]
        self._items.append(FlexItem(item))
        self.invalidate()

    def addWidget(
        self,
        widget: QtWidgets.QWidget,
        flex: float = 0.0,
        basis: Optional[int] = None,
        alignment: Optional[Union[Qt.AlignmentFlag, AlignItems]] = None,
        shrink: float = 1.0,
        align_self: Optional[Union[Qt.AlignmentFlag, AlignItems]] = None,
    ) -> None:
        self._items.append(
            FlexItem(
                QtWidgets.QWidgetItem(widget),
                flex,
                basis,
                alignment=alignment,
                shrink=shrink,
                align_self=align_self,
            )
        )
        if flex > 0:
            # Mark widget as horizontally stretchable when it participates in flex grow.
            widget.setSizePolicy(QtWidgets.QSizePolicy.Policy.Expanding, widget.sizePolicy().verticalPolicy())
        self.invalidate()

    def add_spacing(self, size: int) -> None:
        spacer = QtWidgets.QSpacerItem(
            size,
            size,
            QtWidgets.QSizePolicy.Policy.Fixed,
            QtWidgets.QSizePolicy.Policy.Fixed,
        )
        self.addItem(spacer)

    def add_stretch(self, stretch: int = 1) -> None:
        spacer = QtWidgets.QSpacerItem(
            0,
            0,
            QtWidgets.QSizePolicy.Policy.Expanding,
            QtWidgets.QSizePolicy.Policy.Minimum,
        )
        self._items.append(FlexItem(spacer, flex=max(1.0, float(stretch))))
        self.invalidate()

    def set_direction(self, direction: Union[FlexDirection, Qt.Orientation]) -> None:
        self._orientation = self._normalize_direction(direction, self._orientation)
        self.invalidate()

    def set_justify_content(self, justify: Union[str, JustifyContent]) -> None:
        self._justify = self._normalize_justify(justify)
        self.invalidate()

    def set_align_items(self, align: Union[Qt.AlignmentFlag, AlignItems]) -> None:
        self._align_items = align
        self.invalidate()

    def set_wrap(self, wrap: bool) -> None:
        self._wrap = wrap
        self.invalidate()

    # Keep Qt-style camelCase aliases for existing call sites.
    addSpacing = add_spacing
    addStretch = add_stretch
    setDirection = set_direction
    setJustifyContent = set_justify_content
    setAlignItems = set_align_items
    setWrap = set_wrap

    @staticmethod
    def _normalize_direction(
        direction: Optional[Union[FlexDirection, Qt.Orientation]],
        fallback: Qt.Orientation,
    ) -> Qt.Orientation:
        if isinstance(direction, FlexDirection):
            return Qt.Orientation.Horizontal if direction == FlexDirection.ROW else Qt.Orientation.Vertical
        if isinstance(direction, Qt.Orientation):
            return direction
        return fallback

    @staticmethod
    def _normalize_justify(justify: Union[str, JustifyContent]) -> str:
        if isinstance(justify, JustifyContent):
            return justify.value
        normalized = str(justify).lower().replace("_", "-")
        aliases = {
            "flex-start": "start",
            "flex-end": "end",
        }
        return aliases.get(normalized, normalized)

    def _resolve_align(
        self,
        align_override: Optional[Union[Qt.AlignmentFlag, AlignItems]],
    ) -> Union[Qt.AlignmentFlag, str]:
        align_value = align_override or self._align_items
        if align_value is None:
            return Qt.AlignmentFlag.AlignVCenter
        if isinstance(align_value, AlignItems):
            if align_value == AlignItems.STRETCH:
                return "stretch"
            if self._orientation == Qt.Orientation.Horizontal:
                mapping = {
                    AlignItems.FLEX_START: Qt.AlignmentFlag.AlignTop,
                    AlignItems.CENTER: Qt.AlignmentFlag.AlignVCenter,
                    AlignItems.FLEX_END: Qt.AlignmentFlag.AlignBottom,
                }
            else:
                mapping = {
                    AlignItems.FLEX_START: Qt.AlignmentFlag.AlignLeft,
                    AlignItems.CENTER: Qt.AlignmentFlag.AlignHCenter,
                    AlignItems.FLEX_END: Qt.AlignmentFlag.AlignRight,
                }
            return mapping.get(align_value, Qt.AlignmentFlag.AlignVCenter)
        return cast(Qt.AlignmentFlag, align_value)

    def count(self) -> int:  # type: ignore[override]
        return len(self._items)

    def itemAt(self, index: int) -> Optional[QtWidgets.QLayoutItem]:  # type: ignore[override]
        if 0 <= index < len(self._items):
            return self._items[index].item
        return None

    def takeAt(self, index: int) -> Optional[QtWidgets.QLayoutItem]:  # type: ignore[override]
        if 0 <= index < len(self._items):
            return self._items.pop(index).item
        return None

    def _main_cross_hint(self, item: FlexItem) -> Tuple[int, int]:
        hint = item.item.sizeHint()
        main_hint = item.basis if item.basis is not None else (
            hint.width() if self._orientation == Qt.Orientation.Horizontal else hint.height()
        )
        cross_hint = hint.height() if self._orientation == Qt.Orientation.Horizontal else hint.width()
        return main_hint, cross_hint

    def _collect_lines(
        self, main_space: int
    ) -> List[Tuple[List[Tuple[FlexItem, int, int]], int]]:
        lines: List[Tuple[List[Tuple[FlexItem, int, int]], int]] = []
        current: List[Tuple[FlexItem, int, int]] = []
        current_main = 0
        line_cross = 0
        spacing = self.spacing()
        for flex_item in self._items:
            main_hint, cross_hint = self._main_cross_hint(flex_item)
            next_main = main_hint if not current else current_main + spacing + main_hint
            if (
                self._wrap
                and current
                and 0 < main_space < next_main
            ):
                lines.append((current, line_cross))
                current = []
                current_main = 0
                line_cross = 0
            current.append((flex_item, main_hint, cross_hint))
            current_main = next_main if current_main == 0 else current_main + spacing + main_hint
            line_cross = max(line_cross, cross_hint)
        if current:
            lines.append((current, line_cross))
        return lines

    def _justify_positions(self, item_count: int, leftover: int, base_spacing: int) -> Tuple[int, int]:
        if item_count <= 1:
            return 0, base_spacing
        if self._justify == "center":
            return leftover // 2, base_spacing
        if self._justify == "end":
            return leftover, base_spacing
        if self._justify == "space-between":
            return 0, base_spacing + leftover // (item_count - 1)
        if self._justify == "space-around":
            return leftover // (2 * item_count), base_spacing + leftover // item_count
        if self._justify == "space-evenly":
            return leftover // (item_count + 1), base_spacing + leftover // (item_count + 1)
        return 0, base_spacing

    @staticmethod
    def _alignment_offset(
        align_override: Union[Qt.AlignmentFlag, str],
        line_cross: int,
        cross_len: int,
    ) -> int:
        if align_override in {Qt.AlignmentFlag.AlignVCenter, Qt.AlignmentFlag.AlignHCenter}:
            return int(max(0, (line_cross - cross_len) // 2))
        if align_override in {Qt.AlignmentFlag.AlignBottom, Qt.AlignmentFlag.AlignRight}:
            return int(max(0, line_cross - cross_len))
        return 0

    def _aligned_rect(
        self,
        main_pos: int,
        cross_pos: int,
        main_len: int,
        cross_len: int,
        line_cross: int,
        align_override: Union[Qt.AlignmentFlag, str],
    ) -> QtCore.QRect:
        cross_pos_in_line = cross_pos + self._alignment_offset(align_override, line_cross, cross_len)
        if self._orientation == Qt.Orientation.Horizontal:
            return QtCore.QRect(main_pos, cross_pos_in_line, main_len, cross_len)
        return QtCore.QRect(cross_pos_in_line, main_pos, cross_len, main_len)

    def setGeometry(self, rect: QtCore.QRect) -> None:  # type: ignore[override]
        super().setGeometry(rect)
        if not self._items:
            return
        left, top, right, bottom = self.getContentsMargins()
        inner = QtCore.QRect(
            rect.x() + left,
            rect.y() + top,
            rect.width() - left - right,
            rect.height() - top - bottom,
        )
        main_space = inner.width() if self._orientation == Qt.Orientation.Horizontal else inner.height()
        spacing = self.spacing()
        line_gap = self._line_spacing
        lines = self._collect_lines(main_space)
        cross_pos = inner.y() if self._orientation == Qt.Orientation.Horizontal else inner.x()
        for idx, (line_items, line_cross) in enumerate(lines):
            flex_total = sum(item.grow for item, _, _ in line_items)
            base_lengths = [main_length for _, main_length, _ in line_items]
            base_used = sum(base_lengths) + spacing * (len(base_lengths) - 1 if len(base_lengths) > 1 else 0)
            extra_for_flex = max(0, main_space - base_used) if flex_total > 0 else 0
            actual_mains = []
            for item, base_main, _ in line_items:
                grown = base_main + int(extra_for_flex * item.grow / flex_total) if flex_total > 0 else base_main
                actual_mains.append(grown)
            used_with_growth = sum(actual_mains) + spacing * (len(actual_mains) - 1 if len(actual_mains) > 1 else 0)
            leftover = max(0, main_space - used_with_growth)
            start_main, spacing_extra = self._justify_positions(len(actual_mains), leftover, spacing)
            main_pos = (inner.x() if self._orientation == Qt.Orientation.Horizontal else inner.y()) + start_main
            for (flex_item, _, cross_len), main_len in zip(line_items, actual_mains):
                align_override = self._resolve_align(flex_item.alignment)
                line_cross_int = int(line_cross)
                effective_cross = line_cross_int if align_override == "stretch" else int(cross_len)
                item_rect = self._aligned_rect(
                    int(main_pos),
                    int(cross_pos),
                    int(main_len),
                    effective_cross,
                    line_cross_int,
                    align_override,
                )
                flex_item.item.setGeometry(item_rect)
                main_pos += main_len + spacing_extra
            cross_pos += line_cross + (line_gap if idx < len(lines) - 1 else 0)

    def sizeHint(self) -> QtCore.QSize:  # type: ignore[override]
        return self._size_from_lines(self._collect_lines(10**6))

    def minimumSize(self) -> QtCore.QSize:  # type: ignore[override]
        return self._size_from_lines(self._collect_lines(10**6))

    def hasHeightForWidth(self) -> bool:  # type: ignore[override]
        return False

    def _size_from_lines(self, lines: List[Tuple[List[Tuple[FlexItem, int, int]], int]]) -> QtCore.QSize:
        spacing = self.spacing()
        line_gap = self._line_spacing
        max_main = 0
        cross = 0
        for idx, (items, line_cross) in enumerate(lines):
            line_main = sum(main_hint for _, main_hint, _ in items)
            if len(items) > 1:
                line_main += spacing * (len(items) - 1)
            if self._orientation == Qt.Orientation.Horizontal:
                max_main = max(max_main, line_main)
                cross += line_cross
                if idx < len(lines) - 1:
                    cross += line_gap
            else:
                max_main = max(max_main, line_cross)
                cross += line_main
                if idx < len(lines) - 1:
                    cross += line_gap
        left, top, right, bottom = self.getContentsMargins()
        if self._orientation == Qt.Orientation.Horizontal:
            return QtCore.QSize(max_main + left + right, cross + top + bottom)
        return QtCore.QSize(cross + left + right, max_main + top + bottom)


class LoginDialog(QtWidgets.QDialog):
    """Glassmorphism login gate to prevent unwanted startup access."""

    def __init__(self, parent=None):
        super().__init__(parent)
        # Fixed user allowlist; 3-attempt lockout and PIN handled elsewhere.
        self.accepted_user: Optional[User] = None
        self._failed_attempts = 0
        self._lock_until: Optional[datetime] = None
        self.setWindowFlags(
            Qt.WindowType.Dialog
            | Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.CustomizeWindowHint
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setModal(True)
        self.setFixedSize(520, 360)

        outer = QtWidgets.QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setAlignment(Qt.AlignmentFlag.AlignCenter)

        card = QtWidgets.QFrame()
        card.setMinimumSize(520, 360)
        card.setStyleSheet(
            """
            QFrame {
                background: rgba(12, 16, 28, 0.78);
                border: 1px solid rgba(255, 255, 255, 0.12);
                border-radius: 24px;
            }
            QLabel {
                background: transparent;
            }
            """
        )
        shadow = QtWidgets.QGraphicsDropShadowEffect(
            blurRadius=32, xOffset=0, yOffset=18, color=QtGui.QColor(0, 0, 0, 180)
        )
        card.setGraphicsEffect(shadow)
        outer.addWidget(card)

        layout = QtWidgets.QVBoxLayout(card)
        layout.setContentsMargins(30, 26, 30, 26)
        layout.setSpacing(18)

        title = QtWidgets.QLabel("Secure Login")
        title.setStyleSheet(f"font: 700 26px {FONT_STACK}; color: #f9fafb;")
        layout.addWidget(title, alignment=Qt.AlignmentFlag.AlignHCenter)

        subtitle = QtWidgets.QLabel("Access is restricted. Please sign in to continue.")
        subtitle.setStyleSheet(f"font: 14px {FONT_STACK}; color: rgba(229,231,235,0.8);")
        subtitle.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        layout.addWidget(subtitle)

        form = QtWidgets.QFormLayout()
        form.setLabelAlignment(Qt.AlignmentFlag.AlignLeft)
        form.setFormAlignment(Qt.AlignmentFlag.AlignHCenter)
        form.setHorizontalSpacing(12)
        form.setVerticalSpacing(12)

        self.user_input = QtWidgets.QLineEdit()
        self.user_input.setPlaceholderText("Enter username")
        self.user_input.setText("")
        self.user_input.setStyleSheet(
            f"background: {FIELD_BG}; color: {TEXT_PRIMARY}; border: 1px solid {BORDER_COLOR}; "
            f"border-radius: 12px; padding: 12px; font: 14px {FONT_STACK};"
        )
        self.pass_input = QtWidgets.QLineEdit()
        self.pass_input.setPlaceholderText("Enter password")
        self.pass_input.setEchoMode(QtWidgets.QLineEdit.EchoMode.Password)
        self.pass_input.setStyleSheet(
            f"background: {FIELD_BG}; color: {TEXT_PRIMARY}; border: 1px solid {BORDER_COLOR}; "
            f"border-radius: 12px; padding: 12px; font: 14px {FONT_STACK};"
        )
        form.addRow("Username:", self.user_input)
        form.addRow("Password:", self.pass_input)
        layout.addLayout(form)

        self.error_label = QtWidgets.QLabel("")
        self.error_label.setStyleSheet(f"font: 12px {FONT_STACK}; color: {ERROR};")
        layout.addWidget(self.error_label, alignment=Qt.AlignmentFlag.AlignHCenter)

        btn_row = QtWidgets.QHBoxLayout()
        btn_row.addStretch()
        self.login_btn = QtWidgets.QPushButton("Login")
        self.login_btn.setDefault(True)
        self.login_btn.setAutoDefault(True)
        self.login_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.login_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 #22c55e, stop:1 #16a34a);
                color: white;
                border: none;
                border-radius: 14px;
                padding: 12px 22px;
                font: 600 15px {FONT_STACK};
                box-shadow: 0 12px 30px rgba(22, 163, 74, 0.45);
            }}
            QPushButton:hover {{ background: #15803d; }}
            QPushButton:pressed {{ background: #14532d; }}
            """
        )
        self.login_btn.clicked.connect(self._try_login)
        btn_row.addWidget(self.login_btn)
        layout.addLayout(btn_row)

        self.user_input.returnPressed.connect(self._try_login)
        self.pass_input.returnPressed.connect(self._try_login)
        self.user_input.setFocus()
        self.user_input.textChanged.connect(self._handle_user_changed)
        self._handle_user_changed(self.user_input.text())

    def _try_login(self):
        username = self.user_input.text().strip()
        password = self.pass_input.text()
        if username not in {"Administrator", "cashier1", "cashier2", "auditor"}:
            self.error_label.setText("Unauthorized user.")
            self.pass_input.clear()
            self.pass_input.setFocus()
            return
        if self._lock_until:
            now = datetime.now(LOCAL_TZ)
            if now < self._lock_until:
                remaining = int((self._lock_until - now).total_seconds() // 60) + 1
                self.error_label.setText(f"Too many attempts. Try again in {remaining} minute(s).")
                self.pass_input.clear()
                self.pass_input.setEnabled(False)
                self.login_btn.setEnabled(False)
                return
            else:
                self._lock_until = None
                self._failed_attempts = 0
                self.pass_input.setEnabled(True)
                self.login_btn.setEnabled(True)
        user = authenticate(username, password)
        if user:
            self.accepted_user = user
            self.accept()
            return
        self._failed_attempts += 1
        if self._failed_attempts >= 3:
            self._lock_until = datetime.now(LOCAL_TZ) + timedelta(minutes=5)
            self.error_label.setText("Too many attempts. Locked for 5 minutes.")
            self.pass_input.setEnabled(False)
            self.login_btn.setEnabled(False)
        else:
            self.error_label.setText("Invalid credentials. Please try again.")
        self.pass_input.clear()
        self.pass_input.setFocus()

    def _handle_user_changed(self, value: str):
        allowed = value.strip() in {"Administrator", "cashier1", "cashier2", "auditor"}
        self.pass_input.setEnabled(allowed)
        self.login_btn.setEnabled(allowed)
        if not allowed:
            self.pass_input.clear()

class BECApp(QtWidgets.QMainWindow):
    def __init__(self, current_user: User):
        super().__init__()
        os.environ["BEC_CURRENT_USER"] = current_user.username
        self.current_user = current_user
        # Idle logout guard; reset on user input in event() override.
        self._inactivity_timer = QtCore.QTimer(self)
        self._inactivity_timer.setInterval(20 * 60 * 1000)  # 20 minutes
        self._inactivity_timer.setSingleShot(True)
        self._inactivity_timer.timeout.connect(self._handle_logout_timeout)
        self.df: Optional[pd.DataFrame] = None
        self.bill_month: str = ""
        self.selected_row = None
        self.excel_path: str = ""
        self._reserved_slip_ids = set()
        self._generated_pdf_path: Optional[str] = None
        self._last_slip_path: Optional[str] = None
        self._last_qr_path: Optional[str] = None
        self._current_view: str = "search"
        self._toast: Optional[Toast] = None
        self.search_card: Optional[QtWidgets.QFrame] = None
        self.background_widget: Optional[BackgroundWidget] = None
        self.safe_mode: bool = SAFE_MODE_FLAG
        self._paid_count: int = 0
        self._unpaid_count: int = 0
        self._quality_summary: str = "Not checked yet."
        self._completer_model: Optional[QtGui.QStandardItemModel] = None
        self._completer: Optional[QtWidgets.QCompleter] = None

        ensure_dirs()
        db.init_db()
        self._last_slip_path = latest_file_in_dir(SLIPS_DIR, "pdf")
        self._setup_window()
        self._build_menu()
        self._build_central_stack()
        self._init_shortcuts()
        self._load_data(show_toast=False)
        self._show_search()
        self.show()
        self._animate_card_entry()
        self._audit("login", "User signed in")
        self._inactivity_timer.start()

    # UI scaffolding
    def _setup_window(self):
        self.setWindowTitle("BEC Pay System")
        if os.path.exists(ICON_PATH):
            self.setWindowIcon(QtGui.QIcon(ICON_PATH))
        self._center_window(1366, 768)
        self.setStyleSheet(
            f"""
            QMainWindow {{
                background: {BG_GRADIENT};
                font: 14px {FONT_STACK};
            }}
            QMenuBar {{
                background: #050816;
                color: {TEXT_PRIMARY};
                border: none;
            }}
            QMenuBar::item {{
                padding: 6px 10px;
                background: transparent;
            }}
            QMenuBar::item:selected {{
                color: {ACCENT};
                background: transparent;
            }}
            QMenu {{
                background: #0b1020;
                color: {TEXT_PRIMARY};
                border: 1px solid #1f2937;
                padding: 6px 8px;
            }}
            QMenu::item {{
                padding: 8px 14px;
            }}
            QMenu::item:selected {{
                background: #111827;
                color: {ACCENT};
            }}
            QLineEdit {{
                background: {FIELD_BG};
                color: {TEXT_PRIMARY};
                border: 1px solid {BORDER_COLOR};
                border-radius: 12px;
                padding: 12px;
                selection-background-color: {ACCENT};
            }}
            QLineEdit:focus {{
                border: 2px solid {ACCENT};
            }}
            QPushButton {{
                background: {ACCENT};
                color: white;
                border: none;
                border-radius: 14px;
                padding: 12px 18px;
                font: 600 15px {FONT_STACK};
            }}
            QPushButton:disabled {{
                background: #1f2937;
                color: {TEXT_MUTED};
            }}
            QPushButton:hover {{ background: {ACCENT_HOVER}; }}
            QPushButton:pressed {{ background: #14532d; }}
            """
        )

    def _build_menu(self):
        file_menu = self.menuBar().addMenu("File")
        load_action = QtGui.QAction("Load Excel Data", self)
        load_action.triggered.connect(self._choose_excel_file)
        self.bg_action = QtGui.QAction("Change Background", self)
        self.bg_action.triggered.connect(self._choose_background_image)
        exit_action = QtGui.QAction("Exit", self)
        exit_action.triggered.connect(self.close)
        file_menu.addAction(load_action)
        file_menu.addAction(self.bg_action)
        file_menu.addSeparator()
        file_menu.addAction(exit_action)
        load_action.setEnabled(self.is_admin)
        self.bg_action.setEnabled(self.is_admin and not self.safe_mode)

        readme_menu = self.menuBar().addMenu("Help")
        how_to_action = QtGui.QAction("How to use BEC Pay?", self)
        how_to_action.triggered.connect(
            lambda: self._show_readme_dialog("How to use BEC Pay?", self._readme_how_to_text())
        )
        guarantees_action = QtGui.QAction("Why BEC Pay?", self)
        guarantees_action.triggered.connect(
            lambda: self._show_readme_dialog(" Why BEC Pay?", self._readme_guarantees_text())
        )
        features_action = QtGui.QAction("Key features", self)
        features_action.triggered.connect(
            lambda: self._show_readme_dialog("Key features", self._readme_features_text())
        )
        safe_mode_action = QtGui.QAction("What is Safe Mode?", self)
        safe_mode_action.triggered.connect(
            lambda: self._show_readme_dialog("Safe Mode", self._readme_safe_mode_text())
        )
        readme_menu.addAction(how_to_action)
        readme_menu.addAction(guarantees_action)
        readme_menu.addAction(features_action)
        readme_menu.addAction(safe_mode_action)

        about_menu = self.menuBar().addMenu("About")
        about_action = QtGui.QAction("About BEC Pay", self)
        about_action.triggered.connect(self._show_about_dialog)
        about_menu.addAction(about_action)

        tools_menu = self.menuBar().addMenu("Utilities")
        self.safe_mode_action = QtGui.QAction("Safe Mode", self)
        self.safe_mode_action.setCheckable(True)
        self.safe_mode_action.setChecked(self.safe_mode)
        self.safe_mode_action.triggered.connect(self._toggle_safe_mode)
        verify_action = QtGui.QAction("Slip Verification", self)
        verify_action.triggered.connect(self._open_verify_center)
        tools_menu.addAction(self.safe_mode_action)
        tools_menu.addAction(verify_action)
        self.safe_mode_action.setEnabled(self.is_admin)

        audit_menu = self.menuBar().addMenu("Audit Report")
        summary_action = QtGui.QAction("Export Audit Report", self)
        summary_action.triggered.connect(self._export_shift_summary)
        reconcile_action = QtGui.QAction("Session Check", self)
        reconcile_action.triggered.connect(self._open_reconciliation_dialog)
        shift_close_action = QtGui.QAction("End the Session", self)
        shift_close_action.triggered.connect(self._open_shift_closure_dialog)
        audit_menu.addAction(summary_action)
        audit_menu.addAction(reconcile_action)
        audit_menu.addAction(shift_close_action)
        summary_action.setEnabled(self.is_admin or self.is_auditor)
        reconcile_action.setEnabled(self.is_admin or self.is_auditor)
        shift_close_action.setEnabled(self.is_admin or self.is_auditor)

        backup_menu = self.menuBar().addMenu("Data Backup")
        backup_now_action = QtGui.QAction("Create Backup Now", self)
        backup_now_action.triggered.connect(self._manual_backup)
        backup_now_action.setEnabled(self.is_admin)
        restore_action = QtGui.QAction("Restore from Backup", self)
        restore_action.triggered.connect(self._restore_backup_dialog)
        restore_action.setEnabled(self.is_admin)
        backup_menu.addAction(backup_now_action)
        backup_menu.addAction(restore_action)

    def _show_readme_dialog(self, title: str, body: str):
        dialog = QtWidgets.QMessageBox(self)
        dialog.setIcon(QtWidgets.QMessageBox.Icon.Information)
        dialog.setWindowTitle(title)
        dialog.setText(body)
        dialog.setStandardButtons(QtWidgets.QMessageBox.StandardButton.Ok)
        dialog.exec()

    @staticmethod
    def _readme_how_to_text() -> str:
        steps = [
            "1) Put your Excel file in the 'data' folder and name it like input_data(November 2025).xlsx.",
            "2) Open BEC Pay; it picks the newest file automatically.",
            "3) Type a 6-digit Hall Roll and press Enter or click Find Slip.",
            "4) Check the due and bill amount shown for that person.",
            "5) Click Confirm Payment to mark it as paid and create the QR+PDF slip.",
            "6) Use View Full Payment Slip to open or print the PDF.",
            "7) To switch files, go to File -> Load Excel Data. To change the wallpaper, use File -> Change Background.",
        ]
        return "\n".join(steps)

    @staticmethod
    def _readme_guarantees_text() -> str:
        items = [
            "- Completely free to use with zero maintenance costs and no hidden charges.",
            "- Automatically updates the payment Excel sheet after each transaction so records stay real-time.",
            "- Built on a highly reliable flow that keeps errors exceptionally low, even when busy.",
            "- Generates a unique Slip ID for every payment to prevent duplication, manipulation, or fraud.",
            "- Tuned for speed and efficiency to cut processing time and keep payments moving.",
            "- Operates fully offline to avoid breaches, hacking, or unauthorized access.",
        ]
        return "\n".join(items)

    @staticmethod
    def _readme_features_text() -> str:
        items = [
            "- Friendly search screen with big buttons and clear labels.",
            "- One-click payment confirmation with an on-screen 'Payment Done' badge.",
            "- Built-in PDF preview; falls back to your default viewer if needed.",
            "- Custom background image support (File -> Change Background).",
            "- Quick keyboard flow: press Enter to search, and Enter again to confirm payment.",
            "- Works offline once your Excel file is saved in 'data'.",
        ]
        return "\n".join(items)

    @staticmethod
    def _readme_safe_mode_text() -> str:
        return (
            "Safe Mode keeps file work inside the 'data' folder and locks background changes.\n"
            "\n"
            "Q1: Why use Safe Mode?\n"
            "A1: It prevents accidental writes outside the data folder and protects shared/front-desk PCs.\n"
            "\n"
            "Q2: How to use Safe Mode?\n"
            "A2: Open File -> Safe Mode to toggle it. When on, pick Excel files only from 'data/' and the background option is disabled."
        )

    def _show_about_dialog(self):
        dialog = QtWidgets.QMessageBox(self)
        dialog.setIcon(QtWidgets.QMessageBox.Icon.Information)
        dialog.setWindowTitle("About Us")
        dialog.setTextFormat(Qt.TextFormat.RichText)
        dialog.setText(self._about_us_text())
        dialog.setStandardButtons(QtWidgets.QMessageBox.StandardButton.Ok)
        dialog.exec()

    @staticmethod
    def _about_us_text() -> str:
        return (
            "<b>About Us</b><br>"
            "Md Ishtiak Ahmed Sajib<br>"
            "Civil Department, Barishal Engineering College<br><br>"
            "<b>Phone:</b> 01783889301<br>"
            "<b>Email:</b> ishtiakahmedsajib@gmail.com<br>"
            "<b>Copyright:</b> Reserved by Sajib Construction, Inc.<br><br>"
            "<b>Mission:</b> Deliver a fast, secure, and fully offline payment experience that removes friction "
            "and protects every transaction."
        )

    def _audit(self, action: str, detail: str = "") -> None:
        if not getattr(self, "current_user", None):
            return
        audit_event(self.current_user, action, detail)

    @property
    def is_admin(self) -> bool:
        return True  # all allowed users have full privileges

    @property
    def is_auditor(self) -> bool:
        return True  # all allowed users have full privileges

    def _require_role(self, roles: Tuple[str, ...], reason: str) -> bool:
        return True  # all allowed users have full access

    def _require_admin_pin(self, reason: str, require_pin: bool = True) -> bool:
        # All allowed users share admin privileges; PIN requirement still enforced if set.
        if not require_pin or not self.current_user.pin_hash:
            return True
        text, ok = QtWidgets.QInputDialog.getText(
            self,
            "Admin PIN Required",
            f"{reason}\nEnter the admin PIN to continue:",
            QtWidgets.QLineEdit.EchoMode.Password,
        )
        if not ok:
            return False
        if not verify_pin(self.current_user, text.strip()):
            QtWidgets.QMessageBox.warning(self, "Incorrect PIN", "The PIN you entered is incorrect.")
            return False
        return True

    def _toggle_safe_mode(self, checked: bool):
        if not self._require_admin_pin("Change Safe Mode setting"):
            if hasattr(self, "safe_mode_action"):
                self.safe_mode_action.blockSignals(True)
                self.safe_mode_action.setChecked(self.safe_mode)
                self.safe_mode_action.blockSignals(False)
            return
        self.safe_mode = checked
        if hasattr(self, "bg_action"):
            self.bg_action.setEnabled(not self.safe_mode)
        mode_text = "Safe Mode ON: background changes locked; only data folder files allowed." if self.safe_mode else "Safe Mode OFF."
        self._show_toast(mode_text)
        self._audit("safe_mode_toggle", f"Safe mode set to {self.safe_mode}")
        log_event(f"Safe mode set to {self.safe_mode}")
        self._refresh_status_panel()

    def _rotate_signing_key(self):
        if not self._require_admin_pin("Rotate signing key (invalidates existing signatures)"):
            return
        confirm = QtWidgets.QMessageBox.question(
            self,
            "Rotate Signing Key",
            "This will invalidate signatures on existing slips. Continue?",
            QtWidgets.QMessageBox.StandardButton.Yes | QtWidgets.QMessageBox.StandardButton.No,
            QtWidgets.QMessageBox.StandardButton.No,
        )
        if confirm != QtWidgets.QMessageBox.StandardButton.Yes:
            return
        signing.rotate_signing_key()
        self._show_toast("Signing key rotated. Future slips will use the new key.", error=False)
        self._audit("signing_key_rotated")
        log_event("Signing key rotated by admin")

    def _build_central_stack(self):
        central = BackgroundWidget(self)
        self.background_widget = central
        self.setCentralWidget(central)
        self.stack = QtWidgets.QStackedWidget()
        layout = QtWidgets.QVBoxLayout(central)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.stack, alignment=Qt.AlignmentFlag.AlignCenter)

        self.search_page = self._build_search_page()
        self.detail_page = self._build_detail_page()
        self.stack.addWidget(self.search_page)
        self.stack.addWidget(self.detail_page)

    def _init_shortcuts(self):
        QtGui.QShortcut(QtGui.QKeySequence("Escape"), self, self.close)
        QtGui.QShortcut(QtGui.QKeySequence("Return"), self, self._handle_enter)
        QtGui.QShortcut(QtGui.QKeySequence("Enter"), self, self._handle_enter)

    def _animate_card_entry(self):
        """Fade/scale the search card on startup for a polished feel."""
        if not self.search_card:
            return
        card = self.search_card
        target_rect = card.geometry()
        start_rect = scale_rect(target_rect, 0.96)
        effect = QtWidgets.QGraphicsOpacityEffect(card)
        card.setGraphicsEffect(effect)

        fade = QtCore.QPropertyAnimation(effect, b"opacity", self)
        fade.setDuration(220)
        fade.setStartValue(0.0)
        fade.setEndValue(1.0)
        fade.setEasingCurve(QEasingCurve.Type.OutCubic)

        scale = QtCore.QPropertyAnimation(card, b"geometry", self)
        scale.setDuration(220)
        scale.setStartValue(start_rect)
        scale.setEndValue(target_rect)
        scale.setEasingCurve(QEasingCurve.Type.OutCubic)

        fade.start()
        scale.start()

    def event(self, event: QtCore.QEvent) -> bool:  # type: ignore[override]
        if event.type() in (
            QtCore.QEvent.Type.MouseButtonPress,
            QtCore.QEvent.Type.KeyPress,
            QtCore.QEvent.Type.MouseMove,
            QtCore.QEvent.Type.Wheel,
        ):
            self._reset_inactivity()
        return super().event(event)

    def _reset_inactivity(self):
        if hasattr(self, "_inactivity_timer"):
            self._inactivity_timer.start()

    def _handle_logout_timeout(self):
        QtWidgets.QMessageBox.information(self, "Session expired", "Logged out due to inactivity.")
        self.close()

    def _center_window(self, width: int, height: int):
        self.resize(width, height)
        screen = QtGui.QGuiApplication.primaryScreen()
        if screen:
            geo = screen.availableGeometry()
            self.move(
                geo.center().x() - self.width() // 2,
                geo.center().y() - self.height() // 2,
            )

    # Search view
    def _build_search_page(self):
        page = QtWidgets.QWidget()
        outer = QtWidgets.QVBoxLayout(page)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setAlignment(Qt.AlignmentFlag.AlignCenter)

        card = QtWidgets.QFrame()
        card.setFixedWidth(960)
        card.setMinimumHeight(320)
        card.setMaximumHeight(420)
        card.setSizePolicy(QtWidgets.QSizePolicy.Policy.Expanding, QtWidgets.QSizePolicy.Policy.Preferred)
        card.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        card.setStyleSheet(
            f"""
            QFrame {{
                background: {GLASS_BG};
                border: 1px solid rgba(255, 255, 255, 0.18);
                border-radius: 26px;
            }}
            """
        )
        shadow = QtWidgets.QGraphicsDropShadowEffect(
            blurRadius=60, xOffset=0, yOffset=28, color=QtGui.QColor(0, 0, 0, 204)
        )
        card.setGraphicsEffect(shadow)
        outer.addWidget(card, alignment=Qt.AlignmentFlag.AlignCenter)
        self.search_card = card

        main_layout = QtWidgets.QHBoxLayout(card)
        main_layout.setContentsMargins(32, 24, 32, 36)  # top+bottom margins yield 300px vertical content area for the card
        main_layout.setSpacing(24)

        # Left section
        left = QtWidgets.QVBoxLayout()
        left.setContentsMargins(10, 10, 10, 10)
        left.setSpacing(SPACING_M)
        left.addStretch()
        title = QtWidgets.QLabel("BEC Payment System")
        title.setStyleSheet(f"font: 700 32px {FONT_STACK}; color: #f9fafb; background: transparent; border: none;")
        left.addWidget(title, alignment=Qt.AlignmentFlag.AlignLeft)

        self.hero_paragraph = QtWidgets.QLabel()
        self.hero_paragraph.setWordWrap(True)
        self.hero_paragraph.setTextFormat(Qt.TextFormat.PlainText)
        self.hero_paragraph.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
        self.hero_paragraph.setStyleSheet(f"background: transparent; border: none; font: 15px {FONT_STACK}; color: rgba(229,231,235,0.9); line-height: 1.5;")
        self.hero_paragraph.setText(self._build_hero_paragraph("input_data.xlsx", "Not set"))
        hero_box = QtWidgets.QVBoxLayout()
        hero_box.setSpacing(SPACING_S)
        hero_box.setContentsMargins(10, 10, 10, 10)
        hero_box.addWidget(self.hero_paragraph, alignment=Qt.AlignmentFlag.AlignLeft)
        left.addLayout(hero_box)
        left.addStretch()

        # Right section
        right = QtWidgets.QVBoxLayout()
        right.setContentsMargins(10, 10, 10, 10)
        right.setSpacing(0)  # manual premium gaps applied below
        right.addStretch()
        right_heading = QtWidgets.QLabel("Enter Hall Roll")
        right_heading.setStyleSheet(f"font: 600 24px {FONT_STACK}; color: #ffffff; background: transparent; border: none;")
        right.addWidget(right_heading, alignment=Qt.AlignmentFlag.AlignLeft)
        right.addSpacing(SPACING_S)  # Title → input (6px)

        hall_group = QtWidgets.QVBoxLayout()
        hall_group.setContentsMargins(0, 0, 0, 0)
        hall_group.setSpacing(SPACING_S)

        self.roll_input = QtWidgets.QLineEdit()
        self.roll_input.setPlaceholderText("e.g. 241008")
        self.roll_input.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.roll_input.setFixedWidth(330)
        self.roll_input.setFixedHeight(44)
        self.roll_input.setStyleSheet(
            f"""
            QLineEdit {{
                background: {FIELD_BG};
                color: {TEXT_PRIMARY};
                border: 1px solid rgba(255, 255, 255, 0.4);
                border-radius: 22px;
                padding: 12px 16px;
                font: 16px {FONT_STACK};
                selection-background-color: {ACCENT};
                caret-color: {ACCENT};
            }}
            QLineEdit:focus {{
                border: 2px solid #4ade80;
                box-shadow: 0 0 0 1px rgba(74, 222, 128, 0.45);
            }}
            QLineEdit::placeholder {{
                color: rgba(255,255,255,0.65);
            }}
            """
        )
        self.roll_input.textChanged.connect(self._update_validation)
        self._setup_autocomplete()
        hall_group.addWidget(self.roll_input, alignment=Qt.AlignmentFlag.AlignLeft)

        self.error_label = QtWidgets.QLabel("")
        self.error_label.setStyleSheet(f"font: 12px {FONT_STACK}; color: {ERROR}; background: transparent; border: none;")
        hall_group.addWidget(self.error_label, alignment=Qt.AlignmentFlag.AlignLeft)
        right.addLayout(hall_group)
        right.addSpacing(5)  # Input → status row (halved from 10px)

        filter_row = FlexLayout(
            justify_content=JustifyContent.FLEX_START,
            align_items=AlignItems.CENTER,
            gap=SPACING_S,
            wrap=True,
        )
        filter_label = QtWidgets.QLabel("Status filter:")
        filter_label.setStyleSheet(f"font: 600 20px {FONT_STACK}; color: rgba(255,255,255,0.9); background: transparent; border: none;")
        self.status_filter = QtWidgets.QComboBox()
        self.status_filter.setFixedWidth(160)
        self.status_filter.addItems(["All records", "Unpaid only", "Paid only"])
        self.status_filter.currentIndexChanged.connect(self._handle_filter_changed)
        self.status_filter.setStyleSheet(
            f"""
            QComboBox {{
                background: rgba(255,255,255,0.12);
                color: #f9fafb;
                border-radius: 12px;
                padding: 6px 10px;
                border: 1px solid rgba(255,255,255,0.4);
                font: 13px {FONT_STACK};
            }}
            QComboBox::drop-down {{ border: 0; }}
            QComboBox QAbstractItemView {{
                background: #0b1020;
                color: #f9fafb;
                selection-background-color: rgba(34,197,94,0.35);
            }}
            """
        )
        self.status_summary_label = QtWidgets.QLabel("Paid: 0 | Unpaid: 0")
        self.status_summary_label.setStyleSheet(f"font: 600 20px {FONT_STACK}; color: rgba(229, 231, 235, 0.92); background: transparent; border: none;")
        filter_row.addWidget(filter_label)
        filter_row.addWidget(self.status_filter)
        filter_row.addSpacing(SPACING_M)
        filter_row.addWidget(self.status_summary_label, flex=1)
        right.addLayout(filter_row)
        right.addSpacing(SPACING_S)  # Status row → buttons (halved from 12px to 6px)

        btn_grid = QtWidgets.QGridLayout()
        btn_grid.setContentsMargins(0, 0, 0, 0)
        btn_grid.setHorizontalSpacing(12)
        btn_grid.setVerticalSpacing(8)

        self.find_btn = QtWidgets.QPushButton("Find Slip")
        self.find_btn.setFixedWidth(220)
        self.find_btn.setFixedHeight(44)
        self.find_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 rgba(34,197,94,0.55), stop:1 rgba(22,163,74,0.85));
                color: #f9fafb;
                border: 1px solid rgba(34,197,94,0.95);
                border-radius: 22px;
                padding: 12px 18px;
                font: 600 16px {FONT_STACK};
                box-shadow: 0 10px 25px rgba(22, 163, 74, 0.6);
                transition: all 180ms ease;
            }}
            QPushButton:hover {{ background: #15803d; border-color: #15803d; }}
            QPushButton:pressed {{ background: #14532d; border-color: #14532d; transform: scale(0.97); }}
            QPushButton:disabled {{
                background: rgba(34, 197, 94, 0.3);
                color: rgba(249, 250, 251, 0.6);
            }}
            """
        )
        self.find_btn.clicked.connect(self._verify_roll)
        self.find_btn.setEnabled(False)

        cancel_btn = QtWidgets.QPushButton("Cancel")
        cancel_btn.setFixedWidth(220)
        cancel_btn.setFixedHeight(44)
        cancel_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 rgba(248,113,113,0.55), stop:1 rgba(220,38,38,0.85));
                color: #f9fafb;
                border: 1px solid rgba(248,113,113,0.95);
                border-radius: 22px;
                padding: 12px 18px;
                font: 600 16px {FONT_STACK};
                box-shadow: 0 10px 25px rgba(220,38,38,0.6);
                transition: all 180ms ease;
            }}
            QPushButton:hover {{ background: #b91c1c; border-color: #b91c1c; }}
            QPushButton:pressed {{ background: #991b1b; border-color: #991b1b; transform: scale(0.97); }}
            """
        )
        cancel_btn.clicked.connect(self._clear_entry)
        self.last_slip_btn = QtWidgets.QPushButton("Open Last Slip")
        self.last_slip_btn.setFixedWidth(220)
        self.last_slip_btn.setFixedHeight(44)
        self.last_slip_btn.setEnabled(False)
        self.last_slip_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: rgba(15,23,42,0.9);
                color: {TEXT_SECONDARY};
                border: 1px solid rgba(148,163,184,0.7);
                border-radius: 22px;
                padding: 12px 18px;
                font: 600 15px {FONT_STACK};
            }}
            QPushButton:hover {{ background: #0b1224; border-color: #cbd5e1; }}
            QPushButton:pressed {{ background: #070d1a; }}
            QPushButton:disabled {{ color: rgba(255,255,255,0.5); border-color: rgba(148,163,184,0.3); }}
            """
        )
        self.last_slip_btn.clicked.connect(self._open_last_slip)
        self.verify_btn = QtWidgets.QPushButton("Slip Verification")
        self.verify_btn.setFixedWidth(220)
        self.verify_btn.setFixedHeight(44)
        self.verify_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: rgba(99,102,241,0.85);
                color: #f9fafb;
                border: 1px solid rgba(99,102,241,0.95);
                border-radius: 22px;
                padding: 12px 18px;
                font: 600 15px {FONT_STACK};
            }}
            QPushButton:hover {{ background: #4338ca; border-color: #4338ca; }}
            QPushButton:pressed {{ background: #312e81; border-color: #312e81; }}
            """
        )
        self.verify_btn.clicked.connect(self._open_verify_center)
        btn_grid.addWidget(self.find_btn, 0, 0)
        btn_grid.addWidget(cancel_btn, 0, 1)
        btn_grid.addWidget(self.last_slip_btn, 1, 0)
        btn_grid.addWidget(self.verify_btn, 1, 1)
        btn_row_wrapper = QtWidgets.QHBoxLayout()
        btn_row_wrapper.setContentsMargins(0, 0, 0, 0)
        btn_row_wrapper.setSpacing(0)
        btn_row_wrapper.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        btn_row_wrapper.addLayout(btn_grid)
        right.addSpacing(SPACING_XS)
        right.addLayout(btn_row_wrapper)
        right.addStretch()

        # Vertical separator
        separator = QtWidgets.QFrame()
        separator.setFrameShape(QtWidgets.QFrame.Shape.VLine)
        separator.setStyleSheet("background-color: rgba(255,255,255,0.6);")
        separator.setLineWidth(2)
        separator.setFixedWidth(2)
        separator.setFixedHeight(int(card.height() * 0.8))

        main_layout.addLayout(left, stretch=52)
        main_layout.addWidget(separator)
        main_layout.addLayout(right, stretch=48)
        main_layout.setAlignment(Qt.AlignmentFlag.AlignTop)

        self._build_status_panel(outer)
        self._set_last_slip_path(self._last_slip_path)
        return page

    def _build_status_panel(self, parent_layout: QtWidgets.QVBoxLayout):
        panel = QtWidgets.QFrame()
        panel.setFixedWidth(960)
        panel.setMinimumHeight(60)
        panel.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        panel.setStyleSheet(
            """
            QFrame {
                background: rgba(12, 16, 28, 0.82);
                border: 1px solid rgba(255, 255, 255, 0.10);
                border-radius: 18px;
            }
            """
        )
        layout = QtWidgets.QVBoxLayout(panel)
        layout.setContentsMargins(40, 8, 40, 12)
        layout.setSpacing(8)

        def make_label(bold=False):
            weight = "600" if bold else "400"
            lbl = QtWidgets.QLabel()
            lbl.setWordWrap(True)
            return lbl, f"font: {weight} 13px {FONT_STACK}; color: rgba(229,231,235,0.9); background: transparent; border: none;"

        title = QtWidgets.QLabel("Data Status:")
        title.setStyleSheet(f"font: 700 15px {FONT_STACK}; color: #f9fafb; background: transparent; border: none;")
        layout.addWidget(title, alignment=Qt.AlignmentFlag.AlignLeft)

        grid = QtWidgets.QGridLayout()
        # Align grid content with the title by relying on the parent layout's margins
        grid.setContentsMargins(0, 0, 0, 4)
        grid.setHorizontalSpacing(24)  # gutter between halves
        grid.setVerticalSpacing(4)
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, 1)

        self.status_loaded_file, style = make_label()
        self.status_loaded_file.setStyleSheet(style)
        grid.addWidget(self.status_loaded_file, 0, 0, alignment=Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)

        self.status_updated_file, style = make_label()
        self.status_updated_file.setStyleSheet(style)
        grid.addWidget(self.status_updated_file, 0, 1, alignment=Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)

        btn_row = QtWidgets.QHBoxLayout()
        btn_row.setContentsMargins(0, 0, 0, 0)
        btn_row.setSpacing(10)
        btn_row.addStretch()
        self.summary_btn = QtWidgets.QPushButton("Export Audit Report")
        self.summary_btn.clicked.connect(self._export_shift_summary)
        self.summary_btn.setFixedHeight(32)
        self.summary_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: rgba(34,197,94,0.16);
                color: #f9fafb;
                border: 1px solid rgba(34,197,94,0.55);
                border-radius: 10px;
                padding: 6px 12px;
                font: 600 12px {FONT_STACK};
            }}
            QPushButton:hover {{ background: #15803d; border-color: #15803d; }}
            QPushButton:pressed {{ background: #14532d; border-color: #14532d; }}
            """
        )
        btn_row.addWidget(self.summary_btn, alignment=Qt.AlignmentFlag.AlignRight)
        self.backup_btn = QtWidgets.QPushButton("Backup Now")
        self.backup_btn.clicked.connect(self._manual_backup)
        self.backup_btn.setFixedHeight(32)
        self.backup_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: rgba(59,130,246,0.16);
                color: #f9fafb;
                border: 1px solid rgba(59,130,246,0.55);
                border-radius: 10px;
                padding: 6px 12px;
                font: 600 12px {FONT_STACK};
            }}
            QPushButton:hover {{ background: #1d4ed8; border-color: #1d4ed8; }}
            QPushButton:pressed {{ background: #1e40af; border-color: #1e40af; }}
            """
        )
        btn_row.addWidget(self.backup_btn, alignment=Qt.AlignmentFlag.AlignRight)
        grid.addLayout(btn_row, 1, 0, 1, 2)

        layout.addLayout(grid)

        parent_layout.addSpacing(8)
        parent_layout.addWidget(panel, alignment=Qt.AlignmentFlag.AlignCenter)
        parent_layout.addSpacing(8)

    # Detail view
    def _build_detail_page(self):
        page = QtWidgets.QWidget()
        layout = QtWidgets.QVBoxLayout(page)
        layout.setContentsMargins(12, 12, 12, 16)
        layout.setSpacing(12)
        layout.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignHCenter)

        def make_card(width=960):
            frame = QtWidgets.QFrame()
            frame.setMaximumWidth(width)
            frame.setMinimumWidth(width)
            frame.setFixedWidth(width)
            frame.setSizePolicy(QtWidgets.QSizePolicy.Policy.Fixed, QtWidgets.QSizePolicy.Policy.Preferred)
            frame.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
            frame.setStyleSheet(
                """
                QFrame {
                    background: rgba(10, 10, 20, 0.55);
                    border: 1px solid rgba(255, 255, 255, 0.18);
                    border-radius: 22px;
                }
                """
            )
            shadow = QtWidgets.QGraphicsDropShadowEffect(
                blurRadius=20, xOffset=0, yOffset=14, color=QtGui.QColor(0, 0, 0, 190)
            )
            frame.setGraphicsEffect(shadow)
            return frame

        # Header card
        header_card = make_card()
        header_layout = QtWidgets.QVBoxLayout(header_card)
        header_layout.setContentsMargins(24, 24, 24, 16)
        header_layout.setSpacing(8)
        self.detail_title = ElidedLabel("Name")
        self.detail_title.setStyleSheet(f"font: 600 30px {FONT_STACK}; color: #f9fafb; background: transparent; border: none;")
        header_layout.addWidget(self.detail_title)
        self.detail_subtitle = ElidedLabel("Hall Roll: -")
        self.detail_subtitle.setStyleSheet(f"font: 16px {FONT_STACK}; color: rgba(249,250,251,0.85); background: transparent; border: none;")
        header_layout.addWidget(self.detail_subtitle)
        layout.addWidget(header_card, alignment=Qt.AlignmentFlag.AlignHCenter)

        # Bill summary card
        summary_card = make_card()
        summary_layout = QtWidgets.QGridLayout(summary_card)
        summary_layout.setContentsMargins(24, 24, 24, 24)
        summary_layout.setHorizontalSpacing(24)
        summary_layout.setVerticalSpacing(10)

        labels = ["Bill Month:", "Previous Due:", "Bill Amount:", "Total Payable:", "Status:"]
        self.summary_values = {}
        for row, text in enumerate(labels):
            lbl = QtWidgets.QLabel(text)
            lbl.setStyleSheet(f"font: 600 16px {FONT_STACK}; color: rgba(249,250,251,0.88); background: transparent; border: none;")
            val = QtWidgets.QLabel("-")
            val.setStyleSheet(f"font: 16px {FONT_STACK}; color: #e5e7eb; background: transparent; border: none;")
            summary_layout.addWidget(lbl, row, 0, alignment=Qt.AlignmentFlag.AlignLeft)
            summary_layout.addWidget(val, row, 1, alignment=Qt.AlignmentFlag.AlignLeft)
            self.summary_values[text] = val
        self.status_chip = QtWidgets.QLabel("-")
        self.status_chip.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.status_chip.setStyleSheet(
            f"""
            QLabel {{
                padding: 6px 14px;
                border-radius: 9999px;
                background: rgba(255,255,255,0.1);
                color: #e5e7eb;
                border: 1px solid rgba(255,255,255,0.2);
                font: 600 14px {FONT_STACK};
            }}
            """
        )
        summary_layout.addWidget(self.status_chip, 4, 1, alignment=Qt.AlignmentFlag.AlignLeft)
        layout.addWidget(summary_card, alignment=Qt.AlignmentFlag.AlignHCenter)

        # QR card
        qr_card = make_card()
        qr_card.setStyleSheet(
            f"""
            QFrame {{
                background: {GLASS_BG};
                border: 1px solid rgba(255, 255, 255, 0.18);
                border-radius: 22px;
            }}
            """
        )
        qr_layout = QtWidgets.QVBoxLayout(qr_card)
        qr_layout.setContentsMargins(16, 16, 16, 16)
        qr_layout.setSpacing(6)
        self.qr_label = QtWidgets.QLabel()
        self.qr_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        qr_layout.addWidget(self.qr_label, alignment=Qt.AlignmentFlag.AlignCenter)
        self.qr_meta_primary = ElidedLabel("Name | Hall Roll | Bill Month")
        self.qr_meta_primary.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.qr_meta_primary.setWordWrap(True)
        self.qr_meta_primary.setStyleSheet(
            f"font: 14px {FONT_STACK}; color: rgba(229, 231, 235, 0.88); background: transparent; border: none;"
        )
        self.qr_meta_primary.setMinimumHeight(self.qr_meta_primary.fontMetrics().height() * 2)
        qr_layout.addWidget(self.qr_meta_primary)
        self.qr_meta_secondary = ElidedLabel("Signature: -")
        self.qr_meta_secondary.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.qr_meta_secondary.setWordWrap(True)
        self.qr_meta_secondary.setStyleSheet(
            f"font: 12px {FONT_STACK}; color: rgba(229, 231, 235, 0.72); background: transparent; border: none;"
        )
        self.qr_meta_secondary.setMinimumHeight(self.qr_meta_secondary.fontMetrics().height() + 4)
        qr_layout.addWidget(self.qr_meta_secondary)
        layout.addWidget(qr_card, alignment=Qt.AlignmentFlag.AlignHCenter)

        # Buttons section
        layout.addSpacing(16)
        btn_frame = QtWidgets.QFrame()
        btn_frame.setFixedWidth(960)
        btn_frame.setSizePolicy(QtWidgets.QSizePolicy.Policy.Fixed, QtWidgets.QSizePolicy.Policy.Preferred)
        btn_layout = QtWidgets.QHBoxLayout(btn_frame)
        btn_layout.setContentsMargins(0, 0, 0, 0)
        btn_layout.setSpacing(18)
        btn_layout.setAlignment(Qt.AlignmentFlag.AlignHCenter)

        column_padding = "padding: 12px 18px;"
        button_w, button_h, radius = 280, 44, 22

        self.confirm_btn = QtWidgets.QPushButton("Confirm Payment")
        self.confirm_btn.setFixedSize(button_w, button_h)
        self.confirm_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 rgba(34,197,94,0.55), stop:1 rgba(22,163,74,0.85));
                color: #f9fafb;
                border: 1px solid rgba(34,197,94,0.95);
                border-radius: {radius}px;
                font: 600 16px {FONT_STACK};
                {column_padding}
                box-shadow: 0 12px 30px rgba(22,163,74,0.6);
            }}
            QPushButton:hover {{ background: #15803d; border-color: #15803d; }}
            QPushButton:pressed {{ background: #14532d; border-color: #14532d; transform: scale(0.97); }}
            """
        )
        self.confirm_btn.clicked.connect(self._confirm_payment)

        self.view_btn = QtWidgets.QPushButton("View Full Payment Slip")
        self.view_btn.setEnabled(False)
        self.view_btn.setFixedSize(button_w, button_h)
        self.view_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: rgba(99,102,241,0.9);
                color: #f9fafb;
                border: 1px solid rgba(99,102,241,0.95);
                border-radius: {radius}px;
                font: 600 16px {FONT_STACK};
                {column_padding}
            }}
            QPushButton:hover {{ background: #4338ca; border-color: #4338ca; }}
            QPushButton:pressed {{ background: #312e81; border-color: #312e81; }}
            QPushButton:disabled {{
                background: rgba(99,102,241,0.32);
                color: rgba(249,250,251,0.65);
                border: 1px solid rgba(99,102,241,0.45);
            }}
            """
        )
        self.view_btn.clicked.connect(self._open_generated_pdf)

        left_col = QtWidgets.QVBoxLayout()
        left_col.setContentsMargins(0, 0, 0, 0)
        left_col.setSpacing(10)
        left_col.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        left_col.addWidget(self.confirm_btn, alignment=Qt.AlignmentFlag.AlignHCenter)
        left_col.addWidget(self.view_btn, alignment=Qt.AlignmentFlag.AlignHCenter)

        self.cancel_btn = QtWidgets.QPushButton("Cancel Payment")
        self.cancel_btn.setFixedSize(button_w, button_h)
        self.cancel_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 rgba(248,113,113,0.55), stop:1 rgba(220,38,38,0.85));
                color: #f9fafb;
                border: 1px solid rgba(248,113,113,0.95);
                border-radius: {radius}px;
                font: 600 16px {FONT_STACK};
                {column_padding}
                box-shadow: 0 12px 30px rgba(220,38,38,0.6);
            }}
            QPushButton:hover {{ background: #b91c1c; border-color: #b91c1c; }}
            QPushButton:pressed {{ background: #991b1b; border-color: #991b1b; transform: scale(0.97); }}
            """
        )
        self.cancel_btn.clicked.connect(self._cancel_payment)

        exit_btn = QtWidgets.QPushButton("Exit the App")
        exit_btn.setFixedSize(button_w, button_h)
        exit_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: rgba(15,23,42,0.9);
                color: #e5e7eb;
                border: 1px solid rgba(148,163,184,0.7);
                border-radius: {radius}px;
                font: 600 16px {FONT_STACK};
                {column_padding}
            }}
            QPushButton:hover {{ background: #0b1224; border-color: #cbd5e1; }}
            QPushButton:pressed {{ background: #070d1a; }}
            """
        )
        exit_btn.clicked.connect(self.close)

        back_btn = QtWidgets.QPushButton("Back to Search")
        back_btn.setFixedSize(button_w, button_h)
        back_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: rgba(15,23,42,0.9);
                color: #e5e7eb;
                border: 1px solid rgba(148,163,184,0.7);
                border-radius: {radius}px;
                font: 600 16px {FONT_STACK};
                {column_padding}
            }}
            QPushButton:hover {{ background: #0b1224; border-color: #cbd5e1; }}
            QPushButton:pressed {{ background: #070d1a; }}
            """
        )
        back_btn.clicked.connect(self._show_search)

        right_col = QtWidgets.QVBoxLayout()
        right_col.setContentsMargins(0, 0, 0, 0)
        right_col.setSpacing(10)
        right_col.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        self.correct_btn = QtWidgets.QPushButton("Mark as Unpaid / Correct")
        self.correct_btn.setFixedSize(button_w, button_h)
        self.correct_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 rgba(251,191,36,0.55), stop:1 rgba(217,119,6,0.85));
                color: #0f172a;
                border: 1px solid rgba(217,119,6,0.95);
                border-radius: {radius}px;
                font: 600 16px {FONT_STACK};
                {column_padding}
                box-shadow: 0 12px 30px rgba(217,119,6,0.5);
            }}
            QPushButton:hover {{ background: #b45309; border-color: #b45309; }}
            QPushButton:pressed {{ background: #92400e; border-color: #92400e; transform: scale(0.97); }}
            """
        )
        self.correct_btn.clicked.connect(self._correct_payment_status)
        right_col.addWidget(self.correct_btn, alignment=Qt.AlignmentFlag.AlignHCenter)
        right_col.addWidget(self.cancel_btn, alignment=Qt.AlignmentFlag.AlignHCenter)

        col3 = QtWidgets.QVBoxLayout()
        col3.setContentsMargins(0, 0, 0, 0)
        col3.setSpacing(10)
        col3.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        col3.addWidget(back_btn, alignment=Qt.AlignmentFlag.AlignHCenter)
        col3.addWidget(exit_btn, alignment=Qt.AlignmentFlag.AlignHCenter)

        btn_layout.addLayout(left_col, stretch=1)
        btn_layout.addLayout(right_col, stretch=1)
        btn_layout.addLayout(col3, stretch=1)

        layout.addWidget(btn_frame, alignment=Qt.AlignmentFlag.AlignHCenter)
        layout.addStretch()
        return page

    # Data loading
    def _choose_excel_file(self):
        if not self._require_admin_pin("Load a different Excel data file"):
            return
        data_dir = os.path.abspath(DATA_DIR)
        dialog = QtWidgets.QFileDialog(
            self,
            "Select Excel file",
            data_dir,
            "Excel files (*.xlsx *.xls)",
        )
        dialog.setDirectory(data_dir)  # Force starting location to data folder
        dialog.setFileMode(QtWidgets.QFileDialog.FileMode.ExistingFile)
        if dialog.exec() != QtWidgets.QDialog.DialogCode.Accepted:
            return
        selected = dialog.selectedFiles()
        if not selected:
            return
        path = selected[0]
        if self.safe_mode:
            data_root = data_dir
            chosen = os.path.abspath(path)
            if os.path.commonpath([data_root, chosen]) != data_root:
                QtWidgets.QMessageBox.information(
                    self,
                    "Safe Mode",
                    f"Safe Mode is on. Please choose a file inside the data folder:\n{data_root}",
                )
                log_event(f"Blocked Excel load outside data dir in safe mode: {path}", level="WARN")
                return
        self._load_data(path_override=path, show_toast=True)
        self._audit("load_excel", f"Loaded {os.path.basename(path)}")
        self._show_search()

    def _choose_background_image(self):
        if self.safe_mode:
            self._show_toast("Safe Mode is on. Background changes are locked.", error=True)
            return
        if not self._require_admin_pin("Change the background image"):
            return
        path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            "Select Background Image",
            os.path.abspath(ASSETS_DIR),
            "Images (*.png *.jpg *.jpeg *.bmp)",
        )
        if path and self.background_widget:
            self.background_widget.set_background(path)
            self._show_toast("Background updated.")
            self._audit("background_changed", os.path.basename(path))
            log_event(f"Background changed to {path}")

    def _load_data(self, path_override=None, show_toast=True):
        try:
            if path_override:
                self.excel_path = path_override
                self.bill_month = extract_bill_month_from_filename(path_override)
            else:
                self.excel_path, self.bill_month = find_input_excel_and_bill_month()
            if not os.path.exists(self.excel_path):
                raise FileNotFoundError(f"Input Excel not found at {self.excel_path}")

            df = load_excel(self.excel_path)
            df = validate_and_normalize_df(df)
            df, quality_summary = scan_data_quality(df)
            self._quality_summary = quality_summary
            if show_toast and quality_summary and "No data quality issues" not in quality_summary:
                self._show_toast(quality_summary)
            source_slip_ids = df["Slip ID"] if "Slip ID" in df.columns else pd.Series([None] * len(df), index=df.index)
            if "Signature" not in df.columns:
                df["Signature"] = ""
            df["Signature"] = df["Signature"].fillna("")
            if "Payment Method" not in df.columns:
                df["Payment Method"] = "offline"

            status_path = updated_data_path(self.bill_month)
            slip_id_map = {}
            if os.path.exists(status_path):
                existing_df = pd.read_excel(status_path, dtype={"Hall Roll": str})
                existing_df["Hall Roll"] = (
                    existing_df["Hall Roll"].astype(str).str.strip().str.zfill(HALL_ROLL_LENGTH)
                )
                if "Payment Status" in existing_df.columns:
                    status_map = dict(zip(existing_df["Hall Roll"], existing_df["Payment Status"]))
                    df["Payment Status"] = df["Hall Roll"].astype(str).str.zfill(HALL_ROLL_LENGTH).map(status_map).fillna("Pay Now")
                else:
                    df["Payment Status"] = "Pay Now"
                if "Slip ID" in existing_df.columns:
                    slip_id_map = dict(zip(existing_df["Hall Roll"], existing_df["Slip ID"]))
            else:
                df["Payment Status"] = "Pay Now"

            mapped_slip_ids = (
                df["Hall Roll"].map(slip_id_map) if slip_id_map else pd.Series([None] * len(df), index=df.index)
            )
            df["Slip ID"] = mapped_slip_ids.combine_first(source_slip_ids)

            # Ensure every record has a signature (cash-only, signed verification).
            if "Payment Status" not in df.columns:
                df["Payment Status"] = "Pay Now"
            needs_sign_mask = (df["Signature"].astype(str).str.len() == 0)
            if needs_sign_mask.any():
                for idx, row in df.loc[needs_sign_mask].iterrows():
                    try:
                        sig = signing.sign_slip(row, self.bill_month, prefix=signing.signature_prefix(self.current_user.username))
                        df.at[idx, "Signature"] = sig
                    except Exception:
                        pass

            # Persist into SQLite for transactional writes, then reload from DB as source of truth.
            db.import_dataframe(df, self.bill_month)
            self.df = db.load_dataframe(self.bill_month)
            db.export_updated_excel(self.bill_month)
            self._refresh_autocomplete_options()
            self._update_loaded_labels()
            self._refresh_status_panel()
            if show_toast:
                month_display = format_bill_month(self.bill_month) if self.bill_month else "No month set"
                self._show_toast(f"Data loaded successfully for {month_display}")
            log_event(f"Loaded data file: {self.excel_path} (records: {len(df)})")
        except Exception as exc:
            self.df = None
            self._quality_summary = "Data not loaded."
            if show_toast:
                self._show_toast(str(exc), error=True)
            else:
                QtWidgets.QMessageBox.critical(self, "Data Load Error", str(exc))
            log_event(f"Data load failed: {exc}", level="ERROR")

    def _update_loaded_labels(self):
        filename = os.path.basename(self.excel_path) if self.excel_path else f"{INPUT_BASENAME}.xlsx"
        month_display = format_bill_month(self.bill_month) if self.bill_month else "Not set"
        if hasattr(self, "hero_paragraph"):
            self.hero_paragraph.setText(self._build_hero_paragraph(filename, month_display))
        self._refresh_status_panel()

    @staticmethod
    def _build_hero_paragraph(filename: str, month_display: str) -> str:
        return (
            f"Loaded: {filename}\n"
            f"Bill Month: {month_display}\n"
            f"BEC Payment Slips\n"
            f"Fast, Accurate, Effortless.\n"
            f"Developed by Sajib CE-06"
        )

    def _setup_autocomplete(self):
        self._completer_model = QtGui.QStandardItemModel(self)
        self._completer = HallCompleter(self._completer_model, self)
        self._completer.setFilterMode(Qt.MatchFlag.MatchContains)
        self._completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self.roll_input.setCompleter(self._completer)

    def _refresh_autocomplete_options(self):
        model = self._completer_model
        if model is None or self.df is None:
            return
        model.clear()
        df_opt = cast(pd.DataFrame, self.df)
        filter_choice = self.status_filter.currentText() if hasattr(self, "status_filter") else "All records"
        for _, row in df_opt.iterrows():
            hall = str(row["Hall Roll"]).zfill(HALL_ROLL_LENGTH)
            name = str(row.get("Name", "")).strip()
            status_text = str(row.get("Payment Status", "Pay Now")).lower()
            if filter_choice == "Unpaid only" and ("done" in status_text):
                continue
            if filter_choice == "Paid only" and ("done" not in status_text):
                continue
            display = f"{name} - {hall}" if name else hall
            item = QtGui.QStandardItem(display)
            item.setData(hall, QtCore.Qt.ItemDataRole.UserRole)
            model.appendRow(item)

    def _refresh_counts(self):
        df_opt = self.df
        if df_opt is None:
            self._paid_count = 0
            self._unpaid_count = 0
        else:
            df_typed = cast(pd.DataFrame, df_opt)
            status_col = df_typed.get("Payment Status", pd.Series([], dtype=str)).astype(str).str.lower()
            self._paid_count = int((status_col == "payment done").sum())
            self._unpaid_count = int(len(df_typed) - self._paid_count)
        if hasattr(self, "status_summary_label"):
            self.status_summary_label.setText(f"Paid: {self._paid_count} | Unpaid: {self._unpaid_count}")

    def _refresh_status_panel(self):
        if not hasattr(self, "status_loaded_file"):
            return
        self._refresh_counts()
        if self.excel_path and os.path.exists(self.excel_path):
            excel_text = f"Excel: {os.path.basename(self.excel_path)}\n(modified: {format_mtime(self.excel_path)})"
        else:
            excel_text = f"Excel: {os.path.basename(self.excel_path) if self.excel_path else INPUT_BASENAME + '.xlsx'}\n(not found)"
        updated_path = updated_data_path(self.bill_month)
        if os.path.exists(updated_path):
            updated_text = f"Updated file: {os.path.basename(updated_path)}\n(saved: {format_mtime(updated_path)})"
        else:
            updated_text = f"Updated file: {os.path.basename(updated_path)} (not created yet)"
        safe_label = "ON" if self.safe_mode else "OFF"
        df_opt = self.df
        summary = summarize_payments(df_opt) if df_opt is not None else {}
        paid_amount = summary.get("total_paid", 0.0)
        total_amount = summary.get("total_due", 0.0)
        outstanding_line = ""
        if df_opt is not None:
            df_typed = cast(pd.DataFrame, df_opt)
            paid_mask = df_typed.get("Payment Status", pd.Series([], dtype=str)).astype(str).str.lower().str.contains("done")
            paid_amount = float((df_typed.loc[paid_mask, "Previous Due"] + df_typed.loc[paid_mask, "Bill Amount"]).sum())
            total_payable = float((df_typed["Previous Due"] + df_typed["Bill Amount"]).sum())
            outstanding = total_payable - paid_amount
            outstanding_line = f"Outstanding: {format_money(outstanding)}"
            if outstanding > 0:
                outstanding_line = f"ALERT Outstanding: {format_money(outstanding)}"
        signed = 0
        total_records = len(df_opt) if df_opt is not None else 0
        if df_opt is not None and "Signature" in df_opt.columns:
            df_typed = cast(pd.DataFrame, df_opt)
            sig_col = df_typed["Signature"].astype(str)
            signed = int((sig_col.str.len() > 0).sum())
        signature_line = f"Signatures: {signed}/{total_records}"
        combined_left = (
            f"Safe Mode: {safe_label}\n"
            f"{excel_text}\n"
            f"Totals - Paid: {format_money(paid_amount)}\n"
            f"All bills: {format_money(total_amount)}\n"
            f"{outstanding_line}\n"
            f"{signature_line}\n"
            f"Data Quality: {self._quality_summary}"
        )
        self.status_loaded_file.setText(combined_left)
        filter_text = self.status_filter.currentText() if hasattr(self, "status_filter") else "All records"
        last_slip = os.path.basename(self._last_slip_path) if self._last_slip_path else "None yet"
        self.status_updated_file.setText(
            f"{updated_text}\nLast slip: {last_slip}\nPaid: {self._paid_count} | Unpaid: {self._unpaid_count}\nFilter: {filter_text}"
        )
        if hasattr(self, "status_quality_label"):
            self.status_quality_label.setText("")

    def _set_last_slip_path(self, path: Optional[str]):
        self._last_slip_path = path
        if hasattr(self, "last_slip_btn"):
            self.last_slip_btn.setEnabled(bool(path))
        self._refresh_status_panel()

    # Validation and search
    def _clear_entry(self):
        self.roll_input.setText("")
        self.error_label.setText("")
        self.roll_input.setFocus()

    def _handle_filter_changed(self):
        self.error_label.setText("")
        self._refresh_status_panel()

    def _update_validation(self):
        value = self.roll_input.text().strip()
        is_valid = value.isdigit() and len(value) == HALL_ROLL_LENGTH
        self.find_btn.setEnabled(is_valid)
        if not value:
            self.error_label.setText("")
            return
        if not value.isdigit():
            self.error_label.setText("Hall Roll must be numeric.")
            return
        if len(value) != HALL_ROLL_LENGTH:
            self.error_label.setText(f"Hall Roll must be {HALL_ROLL_LENGTH} digits.")
            return
        self.error_label.setText("")

    def _verify_roll(self):
        df_opt = self.df
        if df_opt is None:
            self.error_label.setText("No data file loaded. Please load an Excel file first.")
            return
        df = cast(pd.DataFrame, df_opt)
        value = self.roll_input.text().strip()
        if not (value.isdigit() and len(value) == HALL_ROLL_LENGTH):
            return
        matched = df[df["Hall Roll"] == value]
        if matched.empty:
            self.error_label.setText("No record found for this Hall Roll.")
            return
        self.selected_row = matched.iloc[0]
        status_text = str(self.selected_row.get("Payment Status", "Pay Now"))
        filter_choice = self.status_filter.currentText() if hasattr(self, "status_filter") else "All records"
        status_lower = status_text.lower()
        if filter_choice == "Unpaid only" and "done" in status_lower:
            self.error_label.setText("This record is already marked paid. Switch filter to view it.")
            self.selected_row = None
            return
        if filter_choice == "Paid only" and "done" not in status_lower:
            self.error_label.setText("This record is unpaid. Change filter to work on it.")
            self.selected_row = None
            return
        ensure_dirs()
        qr_path = os.path.join(QR_DIR, f"{self.selected_row['Hall Roll']}.png")
        generate_qr_image(self.selected_row, qr_path, self.bill_month)
        self._last_qr_path = qr_path
        log_event(f"Searched hall roll {value} (status: {status_text})")
        self._show_details(qr_path)

    def _lookup_record(self, hall_roll: Optional[str]):
        df_opt = self.df
        if df_opt is None:
            record = db.fetch_record(None, hall_roll, self.bill_month)
            if record:
                pdf_path = self._find_pdf_for_roll(str(record["Hall Roll"]).zfill(HALL_ROLL_LENGTH))
                return record, pdf_path
            return None, None
        df = cast(pd.DataFrame, df_opt)
        match = pd.DataFrame()
        normalized = str(hall_roll).strip().zfill(HALL_ROLL_LENGTH) if hall_roll else None
        if normalized:
            match = df[df["Hall Roll"] == normalized]
        if match is None or match.empty:
            return None, None
        row = match.iloc[0]
        pdf_path = self._find_pdf_for_roll(str(row["Hall Roll"]).zfill(HALL_ROLL_LENGTH))
        return row, pdf_path

    def _ensure_slip_id(self, row):
        # Slip ID is no longer required; keep existing value if present.
        return str(row.get("Slip ID", "") or "").strip()

    # Detail view updates
    def _show_details(self, qr_path):
        self._current_view = "details"
        self.showFullScreen()
        self.stack.setCurrentWidget(self.detail_page)

        self.detail_title.setText(str(self.selected_row["Name"]))
        self.detail_subtitle.setText(f"Hall Roll: {self.selected_row['Hall Roll']}")

        bill_month_display = format_bill_month(self.bill_month) if self.bill_month else "Not provided"
        total = float(self.selected_row["Previous Due"]) + float(self.selected_row["Bill Amount"])
        info_values = {
            "Bill Month:": bill_month_display,
            "Previous Due:": format_money(self.selected_row["Previous Due"]),
            "Bill Amount:": format_money(self.selected_row["Bill Amount"]),
            "Total Payable:": format_money(total),
        }
        for key, label in self.summary_values.items():
            if key == "Status:":
                continue
            label.setText(str(info_values.get(key, "-")))

        status_text = str(self.selected_row.get("Payment Status", "Pay Now"))
        self._set_status_chip(status_text)

        self._generated_pdf_path = None
        self.view_btn.setEnabled(False)

        if hasattr(self, "qr_meta_primary"):
            primary_bits = [
                str(self.selected_row["Name"]),
                f"Hall Roll: {self.selected_row['Hall Roll']}",
            ]
            if bill_month_display:
                primary_bits.append(f"Bill Month: {bill_month_display}")
            self.qr_meta_primary.setText("  |  ".join(primary_bits))
        if hasattr(self, "qr_meta_secondary"):
            sig = str(self.selected_row.get("Signature", "")) or "-"
            sig_display = sig if len(sig) <= 16 else sig[: len(sig) // 2] + "..."
            self.qr_meta_secondary.setText(f"Signature: {sig_display}")

        self._load_qr_image(qr_path)

        self._update_confirm_btn_state(status_text)
        self._sync_view_button(status_text)

    def _load_qr_image(self, qr_path):
        try:
            img = Image.open(qr_path).convert("RGBA").resize((240, 240), RESAMPLE_MODE)
            qimg = ImageQt(img)
            pixmap = QtGui.QPixmap.fromImage(qimg)
            self.qr_label.clear()
            self.qr_label.setPixmap(pixmap)
        except (OSError, ValueError) as exc:
            self.qr_label.setText(f"QR load error: {exc}")

    @staticmethod
    def _is_payment_done(status_text: str) -> bool:
        return "done" in status_text.lower() or "paid" in status_text.lower()

    def _update_confirm_btn_state(self, status_text: str):
        is_paid = self._is_payment_done(status_text)
        if hasattr(self, "confirm_btn"):
            self.confirm_btn.setEnabled(not is_paid)
            tooltip = "Payment already completed; Pay is locked." if is_paid else "Confirm payment and generate slip."
            self.confirm_btn.setToolTip(tooltip)

    def _sync_view_button(self, status_text: str):
        if not hasattr(self, "view_btn"):
            return
        is_paid = self._is_payment_done(status_text)
        if is_paid:
            hall = str(self.selected_row["Hall Roll"]).zfill(HALL_ROLL_LENGTH) if self.selected_row is not None else ""
            pdf_path = self._find_pdf_for_roll(hall) if hall else None
            self._generated_pdf_path = pdf_path
            self.view_btn.setEnabled(bool(pdf_path))
            if pdf_path:
                self.view_btn.setToolTip("Open the existing payment slip.")
                self._set_last_slip_path(pdf_path)
            else:
                self.view_btn.setToolTip("Slip not found yet for this record.")
        else:
            self._generated_pdf_path = None
            self.view_btn.setEnabled(False)
            self.view_btn.setToolTip("Available after payment is completed.")

    def _set_status_chip(self, status_text: str):
        status_lower = status_text.lower()
        if self._is_payment_done(status_text):
            bg = "rgba(34,197,94,0.22)"
            border = "rgba(34,197,94,0.8)"
            color = "#bbf7d0"
            text = "Payment Done"
        elif "cancel" in status_lower or "fail" in status_lower:
            bg = "rgba(248,113,113,0.22)"
            border = "rgba(248,113,113,0.8)"
            color = "#fecdd3"
            text = status_text
        else:
            bg = "rgba(251,191,36,0.22)"
            border = "rgba(251,191,36,0.8)"
            color = "#fef9c3"
            text = status_text
        self.status_chip.setText(text)
        self.status_chip.setStyleSheet(
            f"""
            QLabel {{
                padding: 6px 14px;
                border-radius: 9999px;
                background: {bg};
                color: {color};
                border: 1px solid {border};
                font: 600 14px {FONT_STACK};
            }}
            """
        )

    # Payment flows
    def _confirm_payment(self):
        if self.df is None:
            QtWidgets.QMessageBox.warning(self, "No Data", "Load an Excel file before confirming payment.")
            return
        assert self.df is not None
        if self.selected_row is None:
            QtWidgets.QMessageBox.warning(self, "No Record", "Search and select a record before confirming payment.")
            return

        hall_roll = str(self.selected_row.get("Hall Roll", "")).zfill(HALL_ROLL_LENGTH)
        sig_prefix = signing.signature_prefix(self.current_user.username)
        signature = signing.sign_slip(self.selected_row, self.bill_month, prefix=sig_prefix)
        self.selected_row["Signature"] = signature
        payment_method = "cash"
        if self.df is not None:
            self.df.loc[self.df["Hall Roll"] == hall_roll, "Signature"] = signature
            self.df.loc[self.df["Hall Roll"] == hall_roll, "Payment Method"] = payment_method
        status_text = str(self.selected_row.get("Payment Status", "Pay Now"))
        if self._is_payment_done(status_text):
            self._show_toast("Payment already marked done; Pay is disabled.", error=True)
            self._update_confirm_btn_state(status_text)
            return
        self.selected_row["Payment Method"] = "cash"

        self.raise_()
        self.activateWindow()
        confirm = QtWidgets.QMessageBox.question(
            self,
            "Confirm Payment",
            "Has the payment been made?",
            QtWidgets.QMessageBox.StandardButton.Yes | QtWidgets.QMessageBox.StandardButton.No,
            QtWidgets.QMessageBox.StandardButton.Yes,
        )
        if confirm != QtWidgets.QMessageBox.StandardButton.Yes:
            self._generated_pdf_path = None
            self.view_btn.setEnabled(False)
            self._show_toast("Payment not confirmed; no slip generated.", error=True)
            return

        try:
            pdf_path = generate_pdf(self.selected_row, self.bill_month)
            db.update_payment(
                hall_roll,
                self.bill_month,
                status="Payment Done",
                slip_id=None,
                signature=signature,
                payment_method=payment_method,
            )
            self.df = db.load_dataframe(self.bill_month)
            db.export_updated_excel(self.bill_month)
            refreshed_row = self.df[self.df["Hall Roll"] == hall_roll]
            if not refreshed_row.empty:
                self.selected_row = refreshed_row.iloc[0]
            self.selected_row["Payment Status"] = "Payment Done"
            self._set_status_chip("Payment Done")
            self._update_confirm_btn_state("Payment Done")
            self._generated_pdf_path = pdf_path
            self._set_last_slip_path(pdf_path)
            self._refresh_counts()
            self.view_btn.setEnabled(True)
            show_payment_completed_dialog(self, on_view_slip=self._open_generated_pdf)
            self._show_toast(f"Slip saved to {pdf_path}.")
            log_event(f"Payment confirmed for Hall Roll {self.selected_row['Hall Roll']}; slip saved to {pdf_path}")
            self._audit("payment_confirmed", f"hall_roll={hall_roll} slip={self.selected_row.get('Slip ID', '')}")
            self._backup_after_payment(str(self.selected_row["Hall Roll"]))
            self._refresh_status_panel()
        except Exception as exc:
            QtWidgets.QMessageBox.critical(self, "Payment Error", f"Could not complete payment: {exc}")
            self._show_toast("Payment failed; check Excel file and try again.", error=True)
            log_event(f"Payment failed for Hall Roll {self.selected_row.get('Hall Roll')}: {exc}", level="ERROR")

    def _correct_payment_status(self):
        if self.df is None:
            QtWidgets.QMessageBox.warning(self, "No Data", "Load an Excel file before correcting payment status.")
            return
        if self.selected_row is None:
            QtWidgets.QMessageBox.warning(self, "No Record", "Search and select a record before correcting payment.")
            return
        note, ok = QtWidgets.QInputDialog.getText(
            self,
            "Correct Payment Status",
            "Enter a reason for marking this record unpaid:",
        )
        if not ok:
            return
        hall_roll = str(self.selected_row["Hall Roll"]).zfill(HALL_ROLL_LENGTH)
        note_text = note.strip() or "Marked unpaid without note."
        self.selected_row["Payment Status"] = "Pay Now"
        self.selected_row["Status Note"] = note_text
        self.df.loc[self.df["Hall Roll"] == hall_roll, "Payment Status"] = "Pay Now"
        self.df.loc[self.df["Hall Roll"] == hall_roll, "Status Note"] = note_text
        db.update_payment(hall_roll, self.bill_month, status="Pay Now", note=note_text)
        self.df = db.load_dataframe(self.bill_month)
        db.export_updated_excel(self.bill_month)
        refreshed_row = self.df[self.df["Hall Roll"] == hall_roll]
        if not refreshed_row.empty:
            self.selected_row = refreshed_row.iloc[0]
        self._set_status_chip("Pay Now")
        self._update_confirm_btn_state("Pay Now")
        self._show_toast("Status corrected to unpaid.")
        log_event(f"Payment status corrected to unpaid for {hall_roll}: {note_text}", level="WARN")
        self._audit("payment_mark_unpaid", f"hall_roll={hall_roll} note={note_text}")
        self._refresh_status_panel()

    def _cancel_payment(self):
        if self.df is None:
            QtWidgets.QMessageBox.warning(self, "No Data", "Load an Excel file before cancelling payment.")
            return
        assert self.df is not None
        if self.selected_row is None:
            QtWidgets.QMessageBox.warning(self, "No Record", "Search and select a record before cancelling payment.")
            return
        confirm = QtWidgets.QMessageBox.question(
            self,
            "Cancel Payment",
            "Cancel this payment attempt?",
            QtWidgets.QMessageBox.StandardButton.Yes | QtWidgets.QMessageBox.StandardButton.No,
            QtWidgets.QMessageBox.StandardButton.No,
        )
        if confirm != QtWidgets.QMessageBox.StandardButton.Yes:
            return
        self._generated_pdf_path = None
        self.view_btn.setEnabled(False)
        self._show_toast("Payment cancelled; no slip generated.", error=True)
        log_event("Payment flow cancelled by user")
        self._audit("payment_cancelled", f"hall_roll={self.selected_row.get('Hall Roll', '')}")

    # PDF handling
    def _open_generated_pdf(self):
        if not self._generated_pdf_path or not os.path.exists(self._generated_pdf_path):
            self._show_toast("No payment slip generated yet.", error=True)
            return
        self._open_pdf_viewer(self._generated_pdf_path)
        log_event(f"Opened generated slip: {self._generated_pdf_path}")

    def _open_last_slip(self):
        path = self._last_slip_path
        if not path or not os.path.exists(path):
            fallback = latest_file_in_dir(SLIPS_DIR, "pdf")
            if not fallback:
                self._show_toast("No slip found yet. Confirm a payment first.", error=True)
                log_event("Open last slip attempted with no slips available", level="WARN")
                return
            path = fallback
            self._set_last_slip_path(fallback)
        self._open_pdf_viewer(path)
        log_event(f"Opened last slip: {path}")

    @staticmethod
    def _find_pdf_for_roll(hall_roll: str) -> Optional[str]:
        pattern = os.path.join(SLIPS_DIR, f"Slip_{hall_roll}*.pdf")
        matches = glob.glob(pattern)
        if not matches:
            return None
        return max(matches, key=os.path.getmtime)

    @staticmethod
    def _find_qr_for_roll(hall_roll: str) -> Optional[str]:
        pattern = os.path.join(QR_DIR, f"{hall_roll}*.png")
        matches = glob.glob(pattern)
        if not matches:
            return None
        return max(matches, key=os.path.getmtime)

    @staticmethod
    def _decode_qr_file(path: str) -> Tuple[Optional[str], Optional[str]]:
        if qr_decode is None:
            return None, None
        try:
            img = Image.open(path)
            results = qr_decode(img)
            if not results:
                return None, None
            data = results[0].data.decode("utf-8", errors="ignore")
            slip_id = None
            hall_roll = None
            for line in data.splitlines():
                lower = line.lower()
                if "hall roll" in lower:
                    digits = "".join(ch for ch in line if ch.isdigit())
                    if digits:
                        hall_roll = digits[-HALL_ROLL_LENGTH:]
                if "slip id" in lower:
                    parts = line.split(":", 1)
                    if len(parts) == 2:
                        slip_id = parts[1].strip()
            return slip_id, hall_roll
        except (OSError, ValueError):
            return None, None

    def _open_verify_center(self):
        dialog = QtWidgets.QDialog(self)
        dialog.setWindowTitle("Slip Verification")
        dialog.setModal(True)
        dialog.resize(520, 360)
        layout = QtWidgets.QVBoxLayout(dialog)
        layout.setContentsMargins(18, 18, 18, 18)
        layout.setSpacing(10)

        info_text = "Enter Hall Roll to validate and re-open the saved PDF."
        if qr_decode is None:
            info_text += " (Install 'pyzbar' to decode QR contents; otherwise filename is used.)"
        info = QtWidgets.QLabel(info_text)
        info.setWordWrap(True)
        info.setStyleSheet(f"font: 13px {FONT_STACK}; color: {TEXT_SECONDARY};")
        layout.addWidget(info)

        hall_input = QtWidgets.QLineEdit()
        hall_input.setPlaceholderText("Hall Roll (6 digits)")
        for widget in (hall_input,):
            widget.setStyleSheet(
                f"background: {FIELD_BG}; color: {TEXT_PRIMARY}; border: 1px solid {BORDER_COLOR}; border-radius: 10px; padding: 10px; font: 14px {FONT_STACK};"
            )
        pick_qr_btn = QtWidgets.QPushButton("Scan from QR file")
        pick_qr_btn.setStyleSheet(
            f"background: rgba(59,130,246,0.12); color: {TEXT_PRIMARY}; border: 1px solid rgba(59,130,246,0.6); border-radius: 10px; padding: 8px 12px; font: 13px {FONT_STACK};"
        )

        form = QtWidgets.QFormLayout()
        form.setLabelAlignment(Qt.AlignmentFlag.AlignLeft)
        form.setFormAlignment(Qt.AlignmentFlag.AlignLeft)
        form.addRow("Hall Roll:", hall_input)
        form.addRow("QR File:", pick_qr_btn)
        layout.addLayout(form)

        result = QtWidgets.QLabel("")
        result.setWordWrap(True)
        result.setStyleSheet(f"font: 13px {FONT_STACK}; color: {TEXT_PRIMARY}; background: transparent; border: none;")
        layout.addWidget(result)

        found: Dict[str, Optional[str]] = {"pdf": None}

        def do_lookup():
            hall = hall_input.text().strip()
            row, pdf_path = self._lookup_record(hall or None)
            if row is None:
                result.setText("No record found for that Slip ID or Hall Roll.")
                found["pdf"] = None
                open_btn.setEnabled(False)
                return
            bill_month_display = format_bill_month(self.bill_month) if self.bill_month else "Not set"
            status_text = str(row.get("Payment Status", "Pay Now"))
            total = float(row.get("Previous Due", 0)) + float(row.get("Bill Amount", 0))
            signature = str(row.get("Signature", "")).strip()
            sig_bill_month = self.bill_month or str(row.get("Bill Month", ""))
            sig_valid = signing.verify_signature(row, sig_bill_month, signature) if signature else False
            sig_display = signature
            if signature and len(signature) > 12:
                sig_display = signature[: len(signature) // 2] + "..."
            sig_line = (
                f"Signature: OK ({sig_display})"
                if sig_valid
                else ("Signature: MISSING" if not signature else f"Signature: INVALID ({sig_display})")
            )
            summary = (
                f"Name: {row.get('Name', '-')}\n"
                f"Hall Roll: {row.get('Hall Roll', '-')}\n"
                f"Bill Month: {bill_month_display}\n"
                f"Status: {status_text}\n"
                f"Total Payable: {format_money(total)}\n"
                f"{sig_line}"
            )
            result.setText(summary)
            found["pdf"] = pdf_path
            open_btn.setEnabled(bool(pdf_path))
            if not pdf_path:
                open_btn.setText("PDF not found")
            else:
                open_btn.setText("Open PDF")

        def pick_qr():
            path, _ = QtWidgets.QFileDialog.getOpenFileName(
                self,
                "Select QR image",
                os.path.abspath(QR_DIR),
                "Images (*.png *.jpg *.jpeg *.bmp *.webp)",
            )
            if not path:
                return
            name = os.path.basename(path)
            slip_decoded, hall_decoded = self._decode_qr_file(path)
            parts = [f"Loaded QR file: {name}."]
            if hall_decoded:
                hall_input.setText(hall_decoded)
                parts.append(f"Hall Roll: {hall_decoded}")
            if not slip_decoded and not hall_decoded:
                if qr_decode is None:
                    parts.append("Install 'pyzbar' to decode QR content; falling back to filename parsing.")
                digits = "".join(ch for ch in name if ch.isdigit())
                if digits:
                    hall_input.setText(digits[-HALL_ROLL_LENGTH:])
                    parts.append(f"Fallback Hall Roll from filename: {hall_input.text()}")
                else:
                    parts.append("Could not detect Hall Roll or Slip ID from QR.")
            result.setText(" ".join(parts))

        pick_qr_btn.clicked.connect(pick_qr)

        btns = QtWidgets.QHBoxLayout()
        btns.addStretch()
        lookup_btn = QtWidgets.QPushButton("Lookup")
        lookup_btn.clicked.connect(do_lookup)
        lookup_btn.setStyleSheet(
            f"background: {ACCENT}; color: white; border: none; border-radius: 10px; padding: 10px 18px; font: 600 14px {FONT_STACK};"
        )
        open_btn = QtWidgets.QPushButton("Open PDF")
        open_btn.setEnabled(False)
        open_btn.setStyleSheet(
            f"background: rgba(15,23,42,0.9); color: {TEXT_PRIMARY}; border: 1px solid {BORDER_COLOR}; border-radius: 10px; padding: 10px 18px; font: 600 14px {FONT_STACK};"
        )

        def open_pdf():
            path = found.get("pdf")
            if not path:
                QtWidgets.QMessageBox.information(dialog, "PDF Missing", "No PDF found for this record.")
                return
            assert path is not None
            self._set_last_slip_path(path)
            self._open_pdf_viewer(path)

        open_btn.clicked.connect(open_pdf)
        btns.addWidget(lookup_btn)
        btns.addWidget(open_btn)
        layout.addLayout(btns)
        dialog.exec()

    def _open_reconciliation_dialog(self):
        if not self._require_role(("admin", "auditor"), "View shift reconciliation"):
            return
        stats = db.payment_stats(self.bill_month)
        df_opt = self.df
        total_records = len(df_opt) if df_opt is not None else int(stats.get("count_total", 0) or 0)
        signed = 0
        if df_opt is not None and "Signature" in df_opt.columns:
            df_typed = cast(pd.DataFrame, df_opt)
            signed = int((df_typed["Signature"].astype(str).str.len() > 0).sum())
        sig_line = f"Signature coverage: {signed}/{total_records}"
        paid_count = int(stats.get("count_paid", 0) or 0)
        count_total = int(stats.get("count_total", 0) or 0)
        unpaid_count = max(0, count_total - paid_count)
        total_prev = float(stats.get("total_prev", 0) or 0)
        total_bill = float(stats.get("total_bill", 0) or 0)
        total_payable = float(stats.get("total_payable", 0) or 0)
        total_paid = float(stats.get("total_paid", 0) or 0)
        outstanding = total_payable - total_paid
        outstanding_text = f"Outstanding: {format_money(outstanding)}"
        if outstanding > 0:
            outstanding_text = f"ALERT Outstanding: {format_money(outstanding)}"

        dialog = QtWidgets.QDialog(self)
        dialog.setWindowTitle("Session Check")
        dialog.resize(620, 520)
        layout = QtWidgets.QVBoxLayout(dialog)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        title = QtWidgets.QLabel("Shift Reconciliation Summary")
        title.setStyleSheet(f"font: 700 18px {FONT_STACK}; color: {TEXT_PRIMARY};")
        layout.addWidget(title)

        summary_lbl = QtWidgets.QLabel(
            f"Paid: {paid_count} / {count_total}   Unpaid: {unpaid_count}\n"
            f"Previous Due Total: {format_money(total_prev)}\n"
            f"Bill Amount Total: {format_money(total_bill)}\n"
            f"Total Payable: {format_money(total_payable)}\n"
            f"Collected (marked paid): {format_money(total_paid)}\n"
            f"{outstanding_text}\n"
            f"{sig_line}"
        )
        summary_lbl.setStyleSheet(f"font: 13px {FONT_STACK}; color: {TEXT_SECONDARY};")
        summary_lbl.setAlignment(Qt.AlignmentFlag.AlignLeft)
        layout.addWidget(summary_lbl)

        recent_lbl = QtWidgets.QLabel("Recent payments (latest 12):")
        recent_lbl.setStyleSheet(f"font: 600 14px {FONT_STACK}; color: {TEXT_PRIMARY};")
        layout.addWidget(recent_lbl)

        recent_table = QtWidgets.QTableWidget()
        recent_table.setColumnCount(4)
        recent_table.setHorizontalHeaderLabels(["Hall Roll", "Name", "Amount", "Signature"])
        recent_rows = stats.get("recent", []) or []
        recent_table.setRowCount(len(recent_rows))
        for idx, rec in enumerate(recent_rows):
            hall = str(rec.get("Hall Roll", "")).zfill(HALL_ROLL_LENGTH)
            name = str(rec.get("Name", ""))
            amount = float(rec.get("Previous Due", 0) or 0) + float(rec.get("Bill Amount", 0) or 0)
            signature = str(rec.get("Signature", "")).strip()
            sig_valid = signing.verify_signature(rec, rec.get("Bill Month", ""), signature) if signature else False
            sig_text = "OK" if sig_valid else ("Missing" if not signature else "Invalid")
            for col, val in enumerate([hall, name, format_money(amount), sig_text]):
                item = QtWidgets.QTableWidgetItem(val)
                recent_table.setItem(idx, col, item)
        recent_table.horizontalHeader().setStretchLastSection(True)
        recent_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.ResizeMode.Stretch)
        recent_table.setSelectionMode(QtWidgets.QAbstractItemView.SelectionMode.NoSelection)
        recent_table.setEditTriggers(QtWidgets.QAbstractItemView.EditTrigger.NoEditTriggers)
        layout.addWidget(recent_table)

        btns = QtWidgets.QHBoxLayout()
        btns.addStretch()
        close_btn = QtWidgets.QPushButton("Close")
        close_btn.clicked.connect(dialog.accept)
        btns.addWidget(close_btn)
        layout.addLayout(btns)
        dialog.exec()

    def _open_shift_closure_dialog(self):
        if not self._require_role(("admin", "auditor"), "Run shift closure"):
            return
        self._reset_inactivity()
        stats = db.payment_stats(self.bill_month)
        total_paid = float(stats.get("total_paid", 0) or 0)

        dialog = QtWidgets.QDialog(self)
        dialog.setWindowTitle("End the Session")
        dialog.resize(420, 320)
        vbox = QtWidgets.QVBoxLayout(dialog)
        vbox.setContentsMargins(16, 16, 16, 16)
        vbox.setSpacing(10)

        info = QtWidgets.QLabel(
            f"Recorded collected amount (paid): {format_money(total_paid)}\nEnter counted cash to check for discrepancies."
        )
        info.setStyleSheet(f"font: 13px {FONT_STACK}; color: {TEXT_PRIMARY};")
        info.setWordWrap(True)
        vbox.addWidget(info)

        cash_input = QtWidgets.QLineEdit()
        cash_input.setPlaceholderText("Cash on hand (e.g., 12345.67)")
        cash_input.setStyleSheet(
            f"background: {FIELD_BG}; color: {TEXT_PRIMARY}; border: 1px solid {BORDER_COLOR}; border-radius: 10px; padding: 10px; font: 14px {FONT_STACK};"
        )
        note_input = QtWidgets.QLineEdit()
        note_input.setPlaceholderText("Notes (optional)")
        note_input.setStyleSheet(
            f"background: {FIELD_BG}; color: {TEXT_PRIMARY}; border: 1px solid {BORDER_COLOR}; border-radius: 10px; padding: 10px; font: 13px {FONT_STACK};"
        )

        discrepancy_lbl = QtWidgets.QLabel("")
        discrepancy_lbl.setStyleSheet(f"font: 13px {FONT_STACK}; color: {TEXT_PRIMARY};")
        vbox.addWidget(cash_input)
        vbox.addWidget(note_input)
        vbox.addWidget(discrepancy_lbl)

        def calculate():
            try:
                cash_val = float(cash_input.text().strip() or 0)
            except ValueError:
                discrepancy_lbl.setText("Enter a valid number for cash on hand.")
                return
            diff = cash_val - total_paid
            status = "balanced" if abs(diff) < 0.01 else ("over" if diff > 0 else "short")
            discrepancy_lbl.setText(f"Difference: {format_money(diff)} ({status})")
            return cash_val, diff, status

        cash_input.textChanged.connect(calculate)

        btns = QtWidgets.QHBoxLayout()
        btns.addStretch()
        export_btn = QtWidgets.QPushButton("Export Closure Report")
        close_btn = QtWidgets.QPushButton("Close")
        btns.addWidget(export_btn)
        btns.addWidget(close_btn)
        vbox.addLayout(btns)

        def export():
            self._reset_inactivity()
            result = calculate()
            if not result:
                return
            cash_val, diff, status = result
            ensure_dirs()
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            path = os.path.join(BACKUP_DIR, f"shift_closure_{ts}.csv")
            lines = [
                "metric,value",
                f"bill_month,{self.bill_month}",
                f"recorded_paid,{total_paid}",
                f"cash_counted,{cash_val}",
                f"difference,{diff}",
                f"status,{status}",
                f"note,{note_input.text().strip()}",
            ]
            with open(path, "w", encoding="utf-8") as fh:
                fh.write("\n".join(lines))
            self._show_toast(f"Shift closure saved: {os.path.basename(path)}")
            self._audit("shift_closure_export", os.path.basename(path))

        export_btn.clicked.connect(export)
        close_btn.clicked.connect(dialog.accept)
        dialog.exec()

    @staticmethod
    def _open_pdf_external(pdf_path: str):
        QtGui.QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.abspath(pdf_path)))

    @staticmethod
    def _render_pdf_pixmap(pdf_path: str) -> Optional[QtGui.QPixmap]:
        if fitz is None:
            return None
        try:
            doc = fitz.open(pdf_path)
            if doc.page_count == 0:
                return None
            page = doc.load_page(0)
            # Render at moderate scale to avoid over-zoomed previews
            pix = page.get_pixmap(matrix=fitz.Matrix(1.6, 1.6), alpha=False)
            image_format = (
                QtGui.QImage.Format.Format_RGBA8888
                if pix.alpha
                else QtGui.QImage.Format.Format_RGB888
            )
            qimg = QtGui.QImage(pix.samples, pix.width, pix.height, pix.stride, image_format)
            return QtGui.QPixmap.fromImage(qimg.copy())
        except (RuntimeError, OSError, ValueError):
            return None

    def _open_pdf_viewer(self, pdf_path: str):
        if not os.path.exists(pdf_path):
            self._show_toast("PDF missing; cannot preview.", error=True)
            log_event(f"PDF missing for viewer: {pdf_path}", level="WARN")
            return
        pixmap = self._render_pdf_pixmap(pdf_path)
        if pixmap is None:
            QtWidgets.QMessageBox.information(
                self,
                "PDF Preview Unavailable",
                "Inline preview requires PyMuPDF (fitz). Opening externally instead.",
            )
            self._open_pdf_external(pdf_path)
            log_event(f"Opened PDF externally (no inline renderer): {pdf_path}")
            return

        dialog = QtWidgets.QDialog(self)
        dialog.setWindowTitle("Payment Slip Preview")
        dialog.setWindowModality(Qt.WindowModality.ApplicationModal)
        dialog.setSizeGripEnabled(True)
        vbox = QtWidgets.QVBoxLayout(dialog)
        vbox.setContentsMargins(16, 16, 16, 16)
        lbl = QtWidgets.QLabel()
        lbl.setPixmap(pixmap)
        lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        scroll = QtWidgets.QScrollArea()
        scroll.setWidget(lbl)
        scroll.setWidgetResizable(True)
        scroll.setStyleSheet("background: #0f0f0f;")
        vbox.addWidget(scroll)

        btn_row = QtWidgets.QHBoxLayout()
        btn_row.addStretch()
        print_btn = QtWidgets.QPushButton("Open Externally")
        print_btn.clicked.connect(lambda: self._open_pdf_external(pdf_path))
        btn_row.addWidget(print_btn)
        close_btn = QtWidgets.QPushButton("Close")
        close_btn.clicked.connect(dialog.accept)
        btn_row.addWidget(close_btn)
        vbox.addLayout(btn_row)

        # Adapt dialog size to available screen so content remains visible on small displays
        screen = QtGui.QGuiApplication.primaryScreen()
        avail = screen.availableGeometry() if screen else QtCore.QRect(0, 0, 1280, 720)
        target_w = min(pixmap.width() + 80, avail.width() - 80)
        target_h = min(pixmap.height() + 160, avail.height() - 80)
        dialog.resize(max(480, target_w), max(360, target_h))
        dialog.exec()

    def _backup_after_payment(self, hall_roll: str):
        try:
            backup_path = create_backup_archive(
                self.bill_month,
                self._last_slip_path,
                self._last_qr_path,
                username=self.current_user.username,
            )
            if backup_path:
                self._audit("backup_auto", f"hall_roll={hall_roll} file={os.path.basename(backup_path)}")
                log_event(f"Auto-backup created after payment {hall_roll}: {backup_path}")
        except (OSError, ValueError) as exc:
            log_event(f"Backup failed after payment for {hall_roll}: {exc}", level="ERROR")

    def _manual_backup(self):
        if not self._require_admin_pin("Create a manual backup now"):
            return
        path = create_backup_archive(
            self.bill_month,
            self._last_slip_path,
            self._last_qr_path,
            username=self.current_user.username,
        )
        if path:
            self._show_toast(f"Backup saved to {os.path.basename(path)}")
            self._audit("backup_manual", os.path.basename(path))
        else:
            self._show_toast("No files to back up yet.", error=True)

    def _restore_backup_dialog(self):
        if not self._require_admin_pin("Restore from backup (overwrites recent files)"):
            return
        path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            "Select backup zip",
            os.path.abspath(BACKUP_DIR),
            "Zip files (*.zip)",
        )
        if not path:
            return
        try:
            restore_backup_archive(path)
            QtWidgets.QMessageBox.information(
                self,
                "Restore complete",
                f"Backup restored from:\n{path}\n\nReloading data from updated file.",
            )
            self._audit("restore_backup", os.path.basename(path))
            self._load_data(show_toast=True)
        except (OSError, ValueError) as exc:
            QtWidgets.QMessageBox.critical(self, "Restore failed", str(exc))
            log_event(f"Restore failed for {path}: {exc}", level="ERROR")

    def _export_shift_summary(self):
        if self.current_user.username.lower() != "auditor":
            QtWidgets.QMessageBox.warning(self, "Access denied", "Only the auditor can export the audit report.")
            return
        password, ok = QtWidgets.QInputDialog.getText(
            self,
            "Auditor Password",
            "Enter auditor password to export report:",
            QtWidgets.QLineEdit.EchoMode.Password,
        )
        if not ok:
            return
        auditor = authenticate("auditor", password)
        if not auditor:
            QtWidgets.QMessageBox.warning(self, "Incorrect password", "Auditor password is incorrect.")
            return
        if self.df is None:
            self._show_toast("Load data before exporting a summary.", error=True)
            return
        df_opt = cast(pd.DataFrame, self.df)
        ensure_dirs()
        timestamp = datetime.now(LOCAL_TZ).strftime("%Y%m%d_%H%M%S")
        csv_path = os.path.join(BACKUP_DIR, f"audit_report_{timestamp}.csv")
        pdf_path = os.path.join(BACKUP_DIR, f"audit_report_{timestamp}.pdf")
        export_df = df_opt.copy()
        export_df["Total Payable"] = export_df["Previous Due"] + export_df["Bill Amount"]
        export_df["Paid Amount"] = export_df.apply(
            lambda record: record["Total Payable"]
            if self._is_payment_done(str(record.get("Payment Status", "")))
            else 0,
            axis=1,
        )
        if "Updated At" not in export_df.columns:
            export_df["Updated At"] = datetime.now(LOCAL_TZ).isoformat(timespec="seconds")
        if "Signature" not in export_df.columns:
            export_df["Signature"] = ""
        needs_sign = (export_df["Signature"].astype(str).str.len() == 0)
        if needs_sign.any():
            for idx, row in export_df.loc[needs_sign].iterrows():
                try:
                    # Auditor-only export; still uses current user's prefix for consistency.
                    sig = signing.sign_slip(row, self.bill_month, prefix=signing.signature_prefix(self.current_user.username))
                    export_df.at[idx, "Signature"] = sig
                except Exception:
                    pass
        export_df.to_csv(csv_path, index=False)

        summary = summarize_payments(export_df)
        total_prev = float(export_df["Previous Due"].sum())
        total_bill = float(export_df["Bill Amount"].sum())
        total_payable = float(export_df["Total Payable"].sum())
        paid_amount = float(export_df["Paid Amount"].sum())
        unpaid_amount = total_payable - paid_amount
        recent_paid = export_df[export_df["Paid Amount"] > 0].tail(10)
        sig_col = export_df["Signature"].astype(str) if "Signature" in export_df.columns else pd.Series([], dtype=str)
        sig_missing = int((sig_col.str.len() == 0).sum())
        sig_total = len(export_df)
        sig_line = f"Signature coverage: {sig_total - sig_missing}/{sig_total}"
        key_fingerprint = signing.load_signing_key()
        key_fingerprint_hex = key_fingerprint.hex()[:8] if key_fingerprint else "unknown"
        old_unpaid: List[str] = []
        try:
            now = datetime.now(LOCAL_TZ)
            seven_days_ago = now - timedelta(days=7)
        except Exception:
            seven_days_ago = None
        if seven_days_ago:
            def _is_old(row: pd.Series) -> bool:
                status = str(row.get("Payment Status", "")).lower()
                if "done" in status:
                    return False
                try:
                    ts = datetime.fromisoformat(str(row.get("Updated At", "")))
                except Exception:
                    return False
                return ts < seven_days_ago
            old_unpaid_rows = export_df[export_df.apply(_is_old, axis=1)]
            old_unpaid = [str(r["Hall Roll"]) for _, r in old_unpaid_rows.iterrows()]
        try:
            from fpdf import FPDF
            from fpdf.errors import FPDFException
        except ImportError as exc:
            self._show_toast(f"Install fpdf2 to export PDF: {exc}", error=True)
            log_event(f"Audit report PDF failed (missing fpdf2): {exc}", level="ERROR")
            return

        try:
            pdf = FPDF(orientation="P", unit="mm", format="A4")
            pdf.set_margins(20, 20, 20)
            pdf.add_page()
            pdf.set_font("Helvetica", "B", 18)
            pdf.cell(0, 12, "Audit Report", ln=1)
            pdf.set_font("Helvetica", "", 12)
            pdf.cell(0, 8, f"Bill Month: {format_bill_month(self.bill_month) or 'Not set'}", ln=1)
            pdf.cell(0, 8, f"Generated: {datetime.now(LOCAL_TZ).strftime('%Y-%m-%d %H:%M:%S')}", ln=1)
            pdf.cell(0, 8, f"Signing key fingerprint: {key_fingerprint_hex}", ln=1)
            pdf.ln(6)
            pdf.set_font("Helvetica", "B", 13)
            pdf.cell(0, 8, "Totals", ln=1)
            pdf.set_font("Helvetica", "", 12)
            pdf.cell(0, 7, f"Paid: {summary.get('count_paid', 0)}", ln=1)
            pdf.cell(0, 7, f"Unpaid: {summary.get('count_unpaid', 0)}", ln=1)
            pdf.cell(0, 7, f"Total records: {summary.get('count_total', 0)}", ln=1)
            pdf.cell(0, 7, f"Previous due total: {format_money(total_prev)}", ln=1)
            pdf.cell(0, 7, f"Bill amount total: {format_money(total_bill)}", ln=1)
            pdf.cell(0, 7, f"Total payable: {format_money(total_payable)}", ln=1)
            pdf.cell(0, 7, f"Paid amount: {format_money(paid_amount)}", ln=1)
            pdf.cell(0, 7, f"Outstanding (unpaid): {format_money(unpaid_amount)}", ln=1)
            pdf.cell(0, 7, sig_line, ln=1)
            if not recent_paid.empty:
                pdf.ln(6)
                pdf.set_font("Helvetica", "B", 13)
                pdf.cell(0, 8, "Recent payments", ln=1)
                pdf.set_font("Helvetica", "", 11)
                for _, payment_row in recent_paid.iterrows():
                    hall = str(payment_row["Hall Roll"]).zfill(HALL_ROLL_LENGTH)
                    name = str(payment_row.get("Name", ""))
                    amount = format_money(payment_row.get("Total Payable", 0))
                    slip = str(payment_row.get("Slip ID", ""))
                    line = f"{hall} | {name} | {amount}"
                    pdf.cell(0, 6, line, ln=1)
                    if slip:
                        pdf.set_font("Helvetica", "", 10)
                        pdf.cell(0, 5, f"Slip ID: {slip}", ln=1)
                        pdf.set_font("Helvetica", "", 11)
            pdf.ln(6)
            pdf.set_font("Helvetica", "B", 13)
            pdf.cell(0, 8, "Exceptions", ln=1)
            pdf.set_font("Helvetica", "", 11)
            if sig_missing:
                pdf.cell(0, 6, f"Missing signatures: {sig_missing}", ln=1)
            if old_unpaid:
                snippet = ", ".join(old_unpaid[:10])
                more = "..." if len(old_unpaid) > 10 else ""
                pdf.cell(0, 6, f"Old unpaid (>7d): {snippet}{more}", ln=1)
            if not sig_missing and not old_unpaid:
                pdf.cell(0, 6, "No exceptions detected.", ln=1)
            pdf.output(pdf_path)
            self._show_toast(f"Audit report saved: {os.path.basename(pdf_path)}")
            self._audit("export_audit_report", os.path.basename(pdf_path))
            log_event(f"Audit report exported to {pdf_path} and {csv_path}")
        except (FPDFException, OSError, ValueError) as exc:
            self._show_toast(f"Audit report PDF failed: {exc}", error=True)
            log_event(f"Audit report PDF failed: {exc}", level="ERROR")

    # Toast helper
    def _show_toast(self, message: str, error: bool = False):
        color = "#d9534f" if error else "#2bb673"
        if self._toast:
            self._toast.close()
        self._toast = Toast(self, message, color)
        geo = self.geometry()
        x = geo.x() + geo.width() - self._toast.sizeHint().width() - 32
        y = geo.y() + geo.height() - self._toast.sizeHint().height() - 32
        self._toast.move(x, y)
        self._toast.show()
        QtCore.QTimer.singleShot(2500, self._toast.close)

    # Navigation
    def _show_search(self):
        self._current_view = "search"
        # Always present search view full-screen for maximum visibility
        self.showFullScreen()
        self.stack.setCurrentWidget(self.search_page)
        self.roll_input.setFocus()

    def _handle_enter(self):
        if self._current_view == "details":
            self._confirm_payment()
        else:
            self._verify_roll()


def main():
    import sys

    QtWidgets.QApplication.setAttribute(QtCore.Qt.ApplicationAttribute.AA_EnableHighDpiScaling, True)
    QtWidgets.QApplication.setAttribute(QtCore.Qt.ApplicationAttribute.AA_UseHighDpiPixmaps, True)
    app = QtWidgets.QApplication(sys.argv)
    login = LoginDialog()
    if login.exec() != QtWidgets.QDialog.DialogCode.Accepted:
        sys.exit(0)
    if not login.accepted_user:
        sys.exit(0)
    window = BECApp(login.accepted_user)
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
