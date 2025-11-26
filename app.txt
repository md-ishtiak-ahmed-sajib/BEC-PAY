import glob
import hashlib
import os
import re
from datetime import datetime
from typing import Optional, cast

import pandas as pd
import qrcode
from qrcode.main import QRCode
from PIL import Image
from PIL.ImageQt import ImageQt
from fpdf import FPDF, XPos, YPos
from PySide6 import QtCore, QtGui, QtWidgets
from PySide6.QtCore import QEasingCurve, Qt, QUrl

# Optional PDF renderer for inline preview
try:
    import fitz  # type: ignore
except ImportError:
    fitz = None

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

# ---------------------------
# Configuration
# ---------------------------
ASSETS_DIR = "assets"
DATA_DIR = "data"
QR_DIR = "qr_codes"
SLIPS_DIR = "slips"
BACKGROUND_IMAGE = os.path.join(ASSETS_DIR, "background.png")
FOOTER_TEXT = ""
INPUT_BASENAME = "input_data"
HALL_ROLL_LENGTH = 6
ICON_PATH = os.path.join(os.path.abspath(os.path.dirname(__file__)), "assets", "BEC.ico")
DEFAULT_BG_IMAGE = os.path.join(os.path.abspath(os.path.dirname(__file__)), "assets", "background.png")

# ---------------------------
# Helpers
# ---------------------------
def ensure_dirs():
    os.makedirs(ASSETS_DIR, exist_ok=True)
    os.makedirs(DATA_DIR, exist_ok=True)
    os.makedirs(QR_DIR, exist_ok=True)
    os.makedirs(SLIPS_DIR, exist_ok=True)


def find_input_excel_and_bill_month():
    """
    Find the newest Excel file under data/ that matches input_data*.xlsx.
    If it contains parentheses like input_data(<token>).xlsx,
    extract <token> as bill_month. Otherwise, try dash/underscore tokens.
    Returns (excel_path, bill_month_token)
    """
    pattern = os.path.join(DATA_DIR, f"{INPUT_BASENAME}*.xlsx")
    matches = sorted(glob.glob(pattern), key=lambda p: os.path.getmtime(p), reverse=True)
    if not matches:
        fallback = os.path.join(DATA_DIR, f"{INPUT_BASENAME}.xlsx")
        return fallback, ""

    paren_re = re.compile(rf"{re.escape(INPUT_BASENAME)}\((.*?)\)\.xlsx$")
    for path_entry in matches:
        filename = os.path.basename(path_entry)
        m = paren_re.search(filename)
        if m:
            return path_entry, m.group(1)

    first = matches[0]
    other_re = re.compile(rf"{re.escape(INPUT_BASENAME)}[_\-](.+?)\.xlsx$")
    m2 = other_re.search(os.path.basename(first))
    if m2:
        return first, m2.group(1)
    return first, ""


def extract_bill_month_from_filename(path: str) -> str:
    filename = os.path.basename(path)
    paren_re = re.compile(rf"{re.escape(INPUT_BASENAME)}\((.*?)\)\.xlsx$")
    m = paren_re.search(filename)
    if m:
        return m.group(1)
    other_re = re.compile(rf"{re.escape(INPUT_BASENAME)}[_\-](.+?)\.xlsx$")
    m2 = other_re.search(filename)
    if m2:
        return m2.group(1)
    return ""


def load_excel(path):
    df = pd.read_excel(path)
    df.columns = df.columns.str.strip()
    return df


def updated_data_path(bill_month_token: str) -> str:
    """Centralized path builder to keep updated_data aligned with the loaded input_data token."""
    safe_token = f"_{bill_month_token}" if bill_month_token else ""
    return os.path.join(DATA_DIR, f"updated_data{safe_token}.xlsx")


def validate_and_normalize_df(df):
    required = {"Name", "Hall Roll", "Previous Due", "Bill Amount"}
    if not required.issubset(df.columns):
        raise ValueError(f"Excel must contain columns: {required}. Found: {list(df.columns)}")

    try:
        df["Hall Roll"] = df["Hall Roll"].astype(str).str.strip()
        df["Hall Roll"] = df["Hall Roll"].astype(int).astype(str)
    except Exception:
        raise ValueError("All Hall Roll values must be numeric.")

    df["Bill Amount"] = pd.to_numeric(df["Bill Amount"], errors="raise")
    df["Previous Due"] = pd.to_numeric(df["Previous Due"], errors="raise")
    return df


def generate_slip_id(hall_roll, bill_amount, bill_month_token: str = ""):
    raw = f"{hall_roll}-{bill_amount}-{bill_month_token}"
    return hashlib.sha256(raw.encode()).hexdigest()[:12]


def format_money(value) -> str:
    """Format numeric values with two decimals for slip rendering."""
    try:
        numeric = float(value)
    except (TypeError, ValueError):
        return str(value)
    return f"{numeric:,.2f}"


def format_bill_month(token: str) -> str:
    """
    Turn compact tokens like 'October25' or 'Oct-2025' into 'October 2025'.
    Falls back to the original token (title-cased) when parsing fails.
    """
    if not token:
        return ""

    normalized = token.replace("_", " ").replace("-", " ").strip()
    match = re.match(r"^([A-Za-z]+)\s*(\d{2,4})$", normalized)
    if match:
        month_txt, year_txt = match.groups()
        if len(year_txt) == 2:
            year_txt = f"20{year_txt}"
        return f"{month_txt.title()} {year_txt}"
    return normalized.title()


def _format_issue_dt(dt: datetime) -> str:
    return dt.strftime("%Y-%m-%d %I:%M:%S %p")


def qr_text_for_row(row, bill_month_token):
    issued_at = datetime.now()
    bill_month_display = format_bill_month(bill_month_token)
    bill_month_line = f"Bill Month: {bill_month_display}" if bill_month_display else ""
    footer_line = f"\n{FOOTER_TEXT}" if FOOTER_TEXT else ""
    return (
        f"Name: {row['Name']}\n"
        f"Hall Roll: {row['Hall Roll']}\n"
        f"{bill_month_line}\n"
        f"Previous Due: {format_money(row['Previous Due'])}\n"
        f"Bill Amount: {format_money(row['Bill Amount'])}\n"
        f"Slip ID: {row['Slip ID']}\n"
        f"Date Issued: {issued_at.strftime('%Y-%m-%d')}\n"
        f"Time Issued: {issued_at.strftime('%I:%M:%S %p')}\n"
        f"{FOOTER_TEXT}{footer_line}"
    )


def generate_qr_image(row, qr_path, bill_month_token):
    data = qr_text_for_row(row, bill_month_token)
    qr: QRCode = QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M)  # type: ignore[attr-defined]
    qr.border = 2
    qr.box_size = 10
    qr.add_data(data)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white").convert("RGBA")  # type: ignore[call-arg]
    img.save(qr_path)


def generate_pdf(row, bill_month_token):
    os.makedirs(SLIPS_DIR, exist_ok=True)
    bill_month_display = format_bill_month(bill_month_token)
    issued_at = datetime.now()
    slip_id = row.get("Slip ID") or generate_slip_id(row["Hall Roll"], row["Bill Amount"], bill_month_token)

    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_margins(25, 25, 25)  # ~20-25px equivalent padding
    pdf.set_auto_page_break(auto=True, margin=20)
    pdf.add_page()
    pdf.set_draw_color(170, 170, 170)
    pdf.set_line_width(0.3)

    pdf.set_font("Times", "B", 22)
    pdf.cell(0, 12, text="Payment Slip", new_x=XPos.LMARGIN, new_y=YPos.NEXT, align="C")
    header_y = pdf.get_y()
    pdf.line(pdf.l_margin, header_y, pdf.w - pdf.r_margin, header_y)
    pdf.ln(6)

    def add_label_value(label: str, value: str):
        pdf.set_font("Times", "B", 13)
        pdf.cell(45, 9, text=label, new_x=XPos.RIGHT, new_y=YPos.TOP)
        pdf.set_font("Times", "", 13)
        pdf.cell(0, 9, text=value, new_x=XPos.LMARGIN, new_y=YPos.NEXT)

    add_label_value("Name:", str(row["Name"]))
    add_label_value("Hall Roll:", str(row["Hall Roll"]))
    if bill_month_display:
        add_label_value("Bill Month:", bill_month_display)
    add_label_value("Previous Due:", format_money(row["Previous Due"]))
    add_label_value("Bill Amount:", format_money(row["Bill Amount"]))
    add_label_value("Date Issued:", issued_at.strftime("%Y-%m-%d"))
    add_label_value("Time Issued:", issued_at.strftime("%I:%M:%S %p"))
    add_label_value("Slip ID:", slip_id)

    pdf.ln(10)
    if FOOTER_TEXT:
        pdf.set_font("Times", "I", 11)
        pdf.set_text_color(90, 90, 90)
        pdf.cell(0, 8, text=FOOTER_TEXT, ln=1, align="L")
        pdf.set_text_color(0, 0, 0)

    safe_token = f"_{bill_month_token}" if bill_month_token else ""
    out_path = os.path.join(SLIPS_DIR, f"Slip_{row['Hall Roll']}{safe_token}.pdf")

    if os.path.exists(out_path):
        os.remove(out_path)

    pdf.output(out_path)
    return out_path


def update_payment_status(df, hall_roll, bill_month_token):
    """
    Maintain a single updated_data.xlsx (optionally suffixed by bill month).
    Preserve previous Payment Status; only set selected Hall Roll to Payment Done.
    """
    out_path = updated_data_path(bill_month_token)

    if os.path.exists(out_path):
        existing_df = pd.read_excel(out_path)
        existing_df["Hall Roll"] = existing_df["Hall Roll"].astype(str)
        if "Payment Status" in existing_df.columns:
            status_map = dict(zip(existing_df["Hall Roll"], existing_df["Payment Status"]))
            df["Payment Status"] = df["Hall Roll"].map(status_map).fillna("Pay Now")
        else:
            df["Payment Status"] = "Pay Now"
    else:
        df["Payment Status"] = "Pay Now"

    df.loc[df["Hall Roll"] == hall_roll, "Payment Status"] = "Payment Done"
    df.to_excel(out_path, index=False)
    return out_path


# ---------------------------
# PySide6 UI
# ---------------------------
# Shared geometry helper
def scale_rect(rect: QtCore.QRect, factor: float) -> QtCore.QRect:
    new_w = int(rect.width() * factor)
    new_h = int(rect.height() * factor)
    return QtCore.QRect(
        rect.center().x() - new_w // 2,
        rect.center().y() - new_h // 2,
        new_w,
        new_h,
    )

# Theme tokens (glassmorphism palette)
BG_GRADIENT = "qlineargradient(x1:0 y1:0, x2:1 y2:1, stop:0 #020617, stop:1 #020814)"
GLASS_BG = "rgba(10, 10, 20, 0.55)"
FIELD_BG = "rgba(255, 255, 255, 0.16)"
BORDER_COLOR = "rgba(255, 255, 255, 0.4)"
TEXT_PRIMARY = "#f9fafb"
TEXT_SECONDARY = "#e5e7eb"
TEXT_MUTED = "#9ca3af"
ACCENT = "#22c55e"
ACCENT_HOVER = "#16a34a"
ACCENT_ALT = "#3b82f6"
ERROR = "#ef4444"
SHADOW_COLOR = "rgba(0, 0, 0, 0.75)"

class Backdrop(QtWidgets.QWidget):
    """Semi-transparent overlay that blocks interaction behind the dialog."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_NoSystemBackground, False)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, False)
        self.setWindowFlags(Qt.WindowType.Dialog | Qt.WindowType.FramelessWindowHint)
        self.setWindowModality(Qt.WindowModality.ApplicationModal)
        self.setStyleSheet("background-color: rgba(15, 23, 42, 180);")  # ~70% opacity

    def resizeEvent(self, event):  # noqa: N802
        if self.parent():
            self.resize(self.parent().size())
        super().resizeEvent(event)


class PaymentCompletedDialog(QtWidgets.QDialog):
    """Modern, animated dialog for payment confirmation."""

    def __init__(self, parent=None, on_view_slip=None):
        super().__init__(parent)
        self.on_view_slip = on_view_slip
        self.setWindowFlags(
            Qt.WindowType.Dialog
            | Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.CustomizeWindowHint
        )
        self.setWindowModality(Qt.WindowModality.ApplicationModal)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setFixedSize(500, 240)

        outer = QtWidgets.QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setAlignment(Qt.AlignmentFlag.AlignCenter)

        card = QtWidgets.QFrame()
        card.setObjectName("card")
        card.setMinimumSize(500, 240)
        card.setStyleSheet(
            """
            #card {
                background: rgba(15, 23, 42, 0.78);
                border: 1px solid rgba(255, 255, 255, 0.16);
                border-radius: 24px;
            }
            """
        )
        shadow = QtWidgets.QGraphicsDropShadowEffect(
            blurRadius=30, xOffset=0, yOffset=14, color=QtGui.QColor(15, 23, 42, 230)
        )
        card.setGraphicsEffect(shadow)
        outer.addWidget(card)

        layout = QtWidgets.QVBoxLayout(card)
        layout.setContentsMargins(28, 24, 28, 24)
        layout.setSpacing(16)

        header = QtWidgets.QHBoxLayout()
        header.setSpacing(12)

        icon = QtWidgets.QLabel()
        icon.setFixedSize(48, 48)
        icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        icon.setStyleSheet(
            """
            QLabel {
                background: #22c55e;
                color: white;
                border-radius: 24px;
                font: 600 24px 'SF Pro Display';
            }
            """
        )
        icon.setText("✓")
        header.addWidget(icon)

        title = QtWidgets.QLabel("Payment Completed")
        title.setStyleSheet(f"font: 600 22px 'SF Pro Display'; color: {TEXT_PRIMARY};")
        header.addWidget(title)
        header.addStretch()
        layout.addLayout(header)

        body = QtWidgets.QLabel(
            "Everything is ready! Your payment has been confirmed, "
            "the payment slip is available, and all records have been updated."
        )
        body.setWordWrap(True)
        body.setStyleSheet(f"font: 15px 'SF Pro Display'; color: {TEXT_SECONDARY}; line-height: 1.5;")
        layout.addWidget(body)

        layout.addStretch()

        buttons = QtWidgets.QHBoxLayout()
        buttons.addStretch()

        if on_view_slip:
            view_btn = QtWidgets.QPushButton("View Slip")
            view_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            view_btn.setStyleSheet(
                """
                QPushButton {
                    background: transparent;
                    color: #e5e7eb;
                    border: 1px solid #4b5563;
                    border-radius: 14px;
                    padding: 12px 20px;
                    font: 600 15px 'SF Pro Display';
                }
                QPushButton:hover { background: rgba(31,41,55,0.9); border-color: rgba(209,213,219,0.9); }
                QPushButton:pressed { background: rgba(17,24,39,0.95); }
                """
            )
            view_btn.clicked.connect(self._handle_view_slip)
            buttons.addWidget(view_btn)

        ok_btn = QtWidgets.QPushButton("Done")
        ok_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        ok_btn.setDefault(True)
        ok_btn.setAutoDefault(True)
        ok_btn.setStyleSheet(
            """
            QPushButton {
                background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 #22c55e, stop:1 #16a34a);
                color: white;
                border: none;
                border-radius: 9999px;
                padding: 12px 24px;
                font: 600 15px 'SF Pro Display';
                box-shadow: 0 12px 30px rgba(22, 163, 74, 0.45);
            }
            QPushButton:hover { background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 #16a34a, stop:1 #15803d); }
            QPushButton:pressed { background: #15803d; }
            """
        )
        ok_btn.clicked.connect(self.accept)
        buttons.addWidget(ok_btn)

        layout.addLayout(buttons)

        self._opacity_effect = QtWidgets.QGraphicsOpacityEffect(self)
        self.setGraphicsEffect(self._opacity_effect)
        self._fade_in = QtCore.QPropertyAnimation(self._opacity_effect, b"opacity", self)
        self._fade_out = QtCore.QPropertyAnimation(self._opacity_effect, b"opacity", self)
        for anim in (self._fade_in, self._fade_out):
            anim.setEasingCurve(QEasingCurve.Type.OutCubic)
            anim.setDuration(180)

        self._scale_in = QtCore.QPropertyAnimation(self, b"geometry", self)
        self._scale_out = QtCore.QPropertyAnimation(self, b"geometry", self)
        for anim in (self._scale_in, self._scale_out):
            anim.setEasingCurve(QEasingCurve.Type.OutCubic)
            anim.setDuration(180)

    def _handle_view_slip(self):
        if self.on_view_slip:
            self.on_view_slip()
        self.accept()

    def showEvent(self, event):  # noqa: N802
        super().showEvent(event)
        self._run_show_animation()

    def _run_show_animation(self):
        parent_rect = (
            self.parent().geometry()
            if self.parent()
            else QtWidgets.QApplication.primaryScreen().geometry()
        )
        target = QtCore.QRect(
            parent_rect.center().x() - self.width() // 2,
            parent_rect.center().y() - self.height() // 2,
            self.width(),
            self.height(),
        )
        start = scale_rect(target, 0.96)
        self.setGeometry(start)

        self._fade_in.stop()
        self._scale_in.stop()
        self._opacity_effect.setOpacity(0.0)
        self._fade_in.setStartValue(0.0)
        self._fade_in.setEndValue(1.0)
        self._scale_in.setStartValue(start)
        self._scale_in.setEndValue(target)
        self._fade_in.start()
        self._scale_in.start()

    def reject(self):  # noqa: N802
        target = self.geometry()
        end = scale_rect(target, 0.96)
        self._fade_out.stop()
        self._scale_out.stop()
        self._fade_out.setStartValue(self._opacity_effect.opacity())
        self._fade_out.setEndValue(0.0)
        self._scale_out.setStartValue(target)
        self._scale_out.setEndValue(end)

        def finish():
            super(PaymentCompletedDialog, self).reject()

        self._fade_out.finished.connect(finish)
        self._fade_out.start()
        self._scale_out.start()

    def accept(self):  # noqa: N802
        super().accept()


def show_payment_completed_dialog(parent: QtWidgets.QWidget, on_view_slip=None):
    """Show the dialog with a blocking backdrop. Returns dialog result."""
    backdrop = Backdrop(parent)
    backdrop.resize(parent.size())
    backdrop.show()

    dlg = PaymentCompletedDialog(parent=backdrop, on_view_slip=on_view_slip)
    dlg.move(
        parent.geometry().center().x() - dlg.width() // 2,
        parent.geometry().center().y() - dlg.height() // 2,
    )
    result = dlg.exec()
    backdrop.close()
    return result


class Toast(QtWidgets.QWidget):
    """Small floating toast message in bottom-right corner."""

    def __init__(self, parent: QtWidgets.QWidget, message: str, color: str):
        super().__init__(parent)
        self.setWindowFlags(Qt.WindowType.ToolTip | Qt.WindowType.FramelessWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        layout = QtWidgets.QHBoxLayout(self)
        layout.setContentsMargins(12, 8, 12, 8)
        self.label = QtWidgets.QLabel(message)
        self.label.setStyleSheet(
            f"color: #f9f9f9; font: 13px 'Segoe UI'; background-color: {color};"
            "padding: 2px;"
        )
        layout.addWidget(self.label)


class BackgroundWidget(QtWidgets.QWidget):
    """Paints either a background image with dim overlay or a gradient."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._bg_path: Optional[str] = DEFAULT_BG_IMAGE if os.path.exists(DEFAULT_BG_IMAGE) else None
        self._pixmap: Optional[QtGui.QPixmap] = None
        if self._bg_path:
            self._load_pixmap(self._bg_path)

    def set_background(self, path: Optional[str]):
        self._bg_path = path
        self._load_pixmap(path) if path else None
        self.update()

    def _load_pixmap(self, path: str):
        pix = QtGui.QPixmap(path)
        if pix.isNull():
            self._pixmap = None
        else:
            self._pixmap = pix

    def paintEvent(self, event: QtGui.QPaintEvent):
        painter = QtGui.QPainter(self)
        painter.setRenderHint(QtGui.QPainter.RenderHint.SmoothPixmapTransform)
        if self._pixmap:
            pix = self._pixmap
            target = self.rect()
            scaled = pix.scaled(target.size(), Qt.AspectRatioMode.KeepAspectRatioByExpanding, Qt.TransformationMode.SmoothTransformation)
            x = (target.width() - scaled.width()) // 2
            y = (target.height() - scaled.height()) // 2
            painter.drawPixmap(QtCore.QPoint(x, y), scaled)
            overlay = QtGui.QColor(0, 0, 0, int(255 * 0.25))
            painter.fillRect(target, overlay)
        else:
            grad = QtGui.QLinearGradient(0, 0, self.width(), self.height())
            grad.setColorAt(0, QtGui.QColor("#020617"))
            grad.setColorAt(1, QtGui.QColor("#020814"))
            painter.fillRect(self.rect(), grad)


class BECApp(QtWidgets.QMainWindow):
    def __init__(self):
        super().__init__()
        self.df: Optional[pd.DataFrame] = None
        self.bill_month: str = ""
        self.selected_row = None
        self.excel_path: str = ""
        self._generated_pdf_path: Optional[str] = None
        self._current_view: str = "search"
        self._toast: Optional[Toast] = None
        self.search_card: Optional[QtWidgets.QFrame] = None
        self.background_widget: Optional[BackgroundWidget] = None

        ensure_dirs()
        self._setup_window()
        self._build_menu()
        self._build_central_stack()
        self._init_shortcuts()
        self._load_data(show_toast=False)
        self._show_search()
        self.show()
        self._animate_card_entry()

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
                font: 14px 'SF Pro Display';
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
                font: 600 15px 'Segoe UI';
            }}
            QPushButton:disabled {{
                background: #1f2937;
                color: {TEXT_MUTED};
            }}
            QPushButton:hover {{ background: {ACCENT_HOVER}; }}
            QPushButton:pressed {{ background: #1d4ed8; }}
            """
        )

    def _build_menu(self):
        file_menu = self.menuBar().addMenu("File")
        load_action = QtGui.QAction("Load Excel Data...", self)
        load_action.triggered.connect(self._choose_excel_file)
        bg_action = QtGui.QAction("Change Background...", self)
        bg_action.triggered.connect(self._choose_background_image)
        exit_action = QtGui.QAction("Exit", self)
        exit_action.triggered.connect(self.close)
        file_menu.addAction(load_action)
        file_menu.addAction(bg_action)
        file_menu.addSeparator()
        file_menu.addAction(exit_action)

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
        card.setFixedSize(900, 420)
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
        main_layout.setContentsMargins(32, 24, 32, 20)
        main_layout.setSpacing(24)

        # Left section
        left = QtWidgets.QVBoxLayout()
        left.setContentsMargins(0, 32, 0, 0)
        left.setSpacing(10)
        title = QtWidgets.QLabel("BEC Payment System")
        title.setStyleSheet("font: 700 32px 'SF Pro Display'; color: #f9fafb; background: transparent; border: none;")
        left.addWidget(title, alignment=Qt.AlignmentFlag.AlignLeft)

        self.loaded_label = QtWidgets.QLabel()
        self.loaded_label.setStyleSheet("font: 16px 'SF Pro Display'; color: rgba(255,255,255,0.85); background: transparent; border: none;")
        left.addWidget(self.loaded_label, alignment=Qt.AlignmentFlag.AlignLeft)

        self.month_label = QtWidgets.QLabel()
        self.month_label.setStyleSheet("font: 16px 'SF Pro Display'; color: rgba(255,255,255,0.85); background: transparent; border: none;")
        left.addWidget(self.month_label, alignment=Qt.AlignmentFlag.AlignLeft)

        desc = QtWidgets.QLabel("Search and generate slips for BEC payments\nquickly and accurately.")
        desc.setWordWrap(True)
        desc.setStyleSheet("font: 14px 'SF Pro Display'; color: rgba(229, 231, 235, 0.8); background: transparent; border: none;")
        left.addSpacing(4)
        left.addWidget(desc, alignment=Qt.AlignmentFlag.AlignLeft)
        signature = QtWidgets.QLabel("Developed by Sajib CE-06")
        signature.setStyleSheet("font: italic 13px 'SF Pro Display'; color: rgba(255,255,255,0.75); background: transparent; border: none;")
        left.addSpacing(6)
        left.addWidget(signature, alignment=Qt.AlignmentFlag.AlignLeft)
        left.addStretch()

        # Right section
        right = QtWidgets.QVBoxLayout()
        right.setContentsMargins(0, 40, 0, 0)
        right.setSpacing(12)
        right_heading = QtWidgets.QLabel("Enter Hall Roll")
        right_heading.setStyleSheet("font: 600 24px 'SF Pro Display'; color: #ffffff; background: transparent; border: none;")
        right.addWidget(right_heading, alignment=Qt.AlignmentFlag.AlignLeft)
        right.addSpacing(8)

        entry_label = QtWidgets.QLabel("Hall Roll")
        entry_label.setStyleSheet("font: 600 15px 'SF Pro Display'; color: rgba(255,255,255,0.85); background: transparent; border: none;")
        right.addWidget(entry_label, alignment=Qt.AlignmentFlag.AlignLeft)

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
                font: 16px 'SF Pro Display';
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
        right.addWidget(self.roll_input, alignment=Qt.AlignmentFlag.AlignLeft)

        self.error_label = QtWidgets.QLabel("")
        self.error_label.setStyleSheet(f"font: 12px 'SF Pro Display'; color: {ERROR}; background: transparent; border: none;")
        right.addWidget(self.error_label, alignment=Qt.AlignmentFlag.AlignLeft)

        btn_row = QtWidgets.QHBoxLayout()
        btn_row.setSpacing(14)

        self.find_btn = QtWidgets.QPushButton("Find Slip")
        self.find_btn.setFixedWidth(160)
        self.find_btn.setFixedHeight(44)
        self.find_btn.setStyleSheet(
            """
            QPushButton {
                background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 rgba(74,222,128,0.40), stop:1 rgba(22,163,74,0.65));
                color: #f9fafb;
                border: 1px solid rgba(74, 222, 128, 0.9);
                border-radius: 22px;
                padding: 12px 18px;
                font: 600 16px 'SF Pro Display';
                box-shadow: 0 10px 25px rgba(22, 163, 74, 0.6);
                transition: all 180ms ease;
            }
            QPushButton:hover { background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 rgba(22,163,74,0.55), stop:1 rgba(21,128,61,0.85)); }
            QPushButton:pressed { background: rgba(21,128,61,0.85); transform: scale(0.97); }
            QPushButton:disabled {
                background: rgba(34, 197, 94, 0.3);
                color: rgba(249, 250, 251, 0.6);
            }
            """
        )
        self.find_btn.clicked.connect(self._verify_roll)
        self.find_btn.setEnabled(False)

        cancel_btn = QtWidgets.QPushButton("Cancel")
        cancel_btn.setFixedWidth(160)
        cancel_btn.setFixedHeight(44)
        cancel_btn.setStyleSheet(
            f"""
            QPushButton {{
                background: rgba(255, 255, 255, 0.10);
                color: {TEXT_SECONDARY};
                border: 1px solid rgba(255, 255, 255, 0.45);
                border-radius: 22px;
                padding: 12px 18px;
                font: 600 16px 'SF Pro Display';
                transition: all 180ms ease;
            }}
            QPushButton:hover {{ background: rgba(255, 255, 255, 0.18); border-color: rgba(255, 255, 255, 0.55); }}
            QPushButton:pressed {{ background: rgba(255, 255, 255, 0.16); transform: scale(0.97); }}
            """
        )
        cancel_btn.clicked.connect(self._clear_entry)
        btn_row.addWidget(self.find_btn, alignment=Qt.AlignmentFlag.AlignLeft)
        btn_row.addWidget(cancel_btn, alignment=Qt.AlignmentFlag.AlignLeft)
        btn_row.addStretch()
        right.addSpacing(12)
        right.addLayout(btn_row)
        right.addStretch()

        # Vertical separator
        separator = QtWidgets.QFrame()
        separator.setFrameShape(QtWidgets.QFrame.Shape.VLine)
        separator.setStyleSheet("background-color: rgba(255,255,255,0.6);")
        separator.setLineWidth(2)
        separator.setFixedWidth(2)
        separator.setFixedHeight(int(card.height() * 0.8))

        main_layout.addLayout(left, stretch=45)
        main_layout.addWidget(separator)
        main_layout.addLayout(right, stretch=55)
        main_layout.setAlignment(Qt.AlignmentFlag.AlignVCenter)

        return page

    # Detail view
    def _build_detail_page(self):
        page = QtWidgets.QWidget()
        layout = QtWidgets.QVBoxLayout(page)
        layout.setContentsMargins(0, 12, 0, 12)
        layout.setSpacing(18)
        layout.setAlignment(Qt.AlignmentFlag.AlignHCenter)

        def make_card(width=780):
            frame = QtWidgets.QFrame()
            frame.setFixedWidth(width)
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
        self.detail_title = QtWidgets.QLabel("Name")
        self.detail_title.setStyleSheet("font: 600 30px 'SF Pro Display'; color: #f9fafb; background: transparent; border: none;")
        header_layout.addWidget(self.detail_title, alignment=Qt.AlignmentFlag.AlignLeft)
        self.detail_subtitle = QtWidgets.QLabel("Hall Roll: -")
        self.detail_subtitle.setStyleSheet("font: 16px 'SF Pro Display'; color: rgba(249,250,251,0.85); background: transparent; border: none;")
        header_layout.addWidget(self.detail_subtitle, alignment=Qt.AlignmentFlag.AlignLeft)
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
            lbl.setStyleSheet("font: 600 16px 'SF Pro Display'; color: rgba(249,250,251,0.88); background: transparent; border: none;")
            val = QtWidgets.QLabel("-")
            val.setStyleSheet("font: 16px 'SF Pro Display'; color: #e5e7eb; background: transparent; border: none;")
            summary_layout.addWidget(lbl, row, 0, alignment=Qt.AlignmentFlag.AlignLeft)
            summary_layout.addWidget(val, row, 1, alignment=Qt.AlignmentFlag.AlignLeft)
            self.summary_values[text] = val
        self.status_chip = QtWidgets.QLabel("-")
        self.status_chip.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.status_chip.setStyleSheet(
            """
            QLabel {
                padding: 6px 14px;
                border-radius: 9999px;
                background: rgba(255,255,255,0.1);
                color: #e5e7eb;
                border: 1px solid rgba(255,255,255,0.2);
                font: 600 14px 'SF Pro Display';
            }
            """
        )
        summary_layout.addWidget(self.status_chip, 4, 1, alignment=Qt.AlignmentFlag.AlignLeft)
        layout.addWidget(summary_card, alignment=Qt.AlignmentFlag.AlignHCenter)

        # QR card
        qr_card = make_card()
        qr_layout = QtWidgets.QVBoxLayout(qr_card)
        qr_layout.setContentsMargins(24, 24, 24, 24)
        qr_layout.setSpacing(8)
        self.qr_label = QtWidgets.QLabel()
        self.qr_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        qr_layout.addWidget(self.qr_label, alignment=Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(qr_card, alignment=Qt.AlignmentFlag.AlignHCenter)

        # Buttons section
        btn_frame = QtWidgets.QFrame()
        btn_frame.setFixedWidth(780)
        btn_layout = QtWidgets.QVBoxLayout(btn_frame)
        btn_layout.setContentsMargins(0, 0, 0, 0)
        btn_layout.setSpacing(12)

        primary_row = QtWidgets.QHBoxLayout()
        primary_row.setSpacing(14)

        self.confirm_btn = QtWidgets.QPushButton("Confirm Payment")
        self.confirm_btn.setMinimumHeight(46)
        self.confirm_btn.setStyleSheet(
            """
            QPushButton {
                background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 rgba(34,197,94,0.55), stop:1 rgba(22,163,74,0.85));
                color: #f9fafb;
                border: 1px solid rgba(34,197,94,0.95);
                border-radius: 22px;
                font: 600 16px 'SF Pro Display';
                padding: 12px 18px;
                box-shadow: 0 12px 30px rgba(22,163,74,0.6);
            }
            QPushButton:hover { background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 rgba(34,197,94,0.65), stop:1 rgba(22,163,74,0.9)); }
            QPushButton:pressed { background: rgba(22,163,74,0.9); transform: scale(0.97); }
            """
        )
        self.confirm_btn.clicked.connect(self._confirm_payment)

        self.cancel_btn = QtWidgets.QPushButton("Cancel Payment")
        self.cancel_btn.setMinimumHeight(46)
        self.cancel_btn.setStyleSheet(
            """
            QPushButton {
                background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 rgba(248,113,113,0.55), stop:1 rgba(220,38,38,0.85));
                color: #f9fafb;
                border: 1px solid rgba(248,113,113,0.95);
                border-radius: 22px;
                font: 600 16px 'SF Pro Display';
                padding: 12px 18px;
                box-shadow: 0 12px 30px rgba(220,38,38,0.6);
            }
            QPushButton:hover { background: qlineargradient(x1:0 y1:0, x2:0 y2:1, stop:0 rgba(248,113,113,0.65), stop:1 rgba(220,38,38,0.9)); }
            QPushButton:pressed { background: rgba(220,38,38,0.9); transform: scale(0.97); }
            """
        )
        self.cancel_btn.clicked.connect(self._cancel_payment)

        primary_row.addWidget(self.confirm_btn)
        primary_row.addWidget(self.cancel_btn)
        btn_layout.addLayout(primary_row)

        secondary_row = QtWidgets.QHBoxLayout()
        secondary_row.setSpacing(14)

        self.view_btn = QtWidgets.QPushButton("View Full Payment Slip")
        self.view_btn.setEnabled(False)
        self.view_btn.setMinimumHeight(46)
        self.view_btn.setStyleSheet(
            """
            QPushButton {
                background: rgba(15,23,42,0.9);
                color: #e5e7eb;
                border: 1px solid rgba(148,163,184,0.7);
                border-radius: 22px;
                font: 600 16px 'SF Pro Display';
                padding: 12px 18px;
            }
            QPushButton:hover { background: rgba(31, 41, 55, 0.9); border-color: rgba(209, 213, 219, 0.9); }
            QPushButton:pressed { background: rgba(17, 24, 39, 0.95); }
            """
        )
        self.view_btn.clicked.connect(self._open_generated_pdf)

        back_btn = QtWidgets.QPushButton("Back to Search")
        back_btn.setMinimumHeight(46)
        back_btn.setStyleSheet(
            """
            QPushButton {
                background: rgba(15,23,42,0.9);
                color: #e5e7eb;
                border: 1px solid rgba(148,163,184,0.7);
                border-radius: 22px;
                font: 600 16px 'SF Pro Display';
                padding: 12px 18px;
            }
            QPushButton:hover { background: rgba(31, 41, 55, 0.9); border-color: rgba(209, 213, 219, 0.9); }
            QPushButton:pressed { background: rgba(17, 24, 39, 0.95); }
            """
        )
        back_btn.clicked.connect(self._show_search)

        secondary_row.addWidget(self.view_btn)
        secondary_row.addWidget(back_btn)
        btn_layout.addLayout(secondary_row)

        layout.addWidget(btn_frame, alignment=Qt.AlignmentFlag.AlignHCenter)
        layout.addStretch()
        return page

    # Data loading
    def _choose_excel_file(self):
        path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            "Select Excel file",
            os.path.abspath(DATA_DIR),
            "Excel files (*.xlsx *.xls)",
        )
        if path:
            self._load_data(path_override=path, show_toast=True)
            self._show_search()

    def _choose_background_image(self):
        path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            "Select Background Image",
            os.path.abspath("."),
            "Images (*.png *.jpg *.jpeg *.bmp)",
        )
        if path and self.background_widget:
            self.background_widget.set_background(path)
            self._show_toast("Background updated.")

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

            status_path = updated_data_path(self.bill_month)
            if os.path.exists(status_path):
                existing_df = pd.read_excel(status_path)
                if "Payment Status" in existing_df.columns:
                    status_map = dict(zip(existing_df["Hall Roll"].astype(str), existing_df["Payment Status"]))
                    df["Payment Status"] = df["Hall Roll"].astype(str).map(status_map).fillna("Pay Now")
                else:
                    df["Payment Status"] = "Pay Now"
            else:
                df["Payment Status"] = "Pay Now"

            df["Slip ID"] = df.apply(lambda r: generate_slip_id(r["Hall Roll"], r["Bill Amount"], self.bill_month), axis=1)
            self.df = df
            self._update_loaded_labels()
            if show_toast:
                month_display = format_bill_month(self.bill_month) if self.bill_month else "No month set"
                self._show_toast(f"Data loaded successfully for {month_display}")
        except Exception as exc:
            self.df = None
            if show_toast:
                self._show_toast(str(exc), error=True)
            else:
                QtWidgets.QMessageBox.critical(self, "Data Load Error", str(exc))

    def _update_loaded_labels(self):
        filename = os.path.basename(self.excel_path) if self.excel_path else f"{INPUT_BASENAME}.xlsx"
        month_display = format_bill_month(self.bill_month) if self.bill_month else "Not set"
        self.loaded_label.setText(f"Loaded: {filename}")
        self.month_label.setText(f"Bill Month: {month_display}")

    # Validation and search
    def _clear_entry(self):
        self.roll_input.setText("")
        self.error_label.setText("")
        self.roll_input.setFocus()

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
        ensure_dirs()
        qr_path = os.path.join(QR_DIR, f"{self.selected_row['Hall Roll']}.png")
        generate_qr_image(self.selected_row, qr_path, self.bill_month)
        self._show_details(qr_path)

    # Detail view updates
    def _show_details(self, qr_path):
        self._current_view = "details"
        self.showFullScreen()
        self.stack.setCurrentWidget(self.detail_page)

        self.detail_title.setText(str(self.selected_row["Name"]))
        self.detail_subtitle.setText(f"Hall Roll: {self.selected_row['Hall Roll']}")

        total = float(self.selected_row["Previous Due"]) + float(self.selected_row["Bill Amount"])
        info_values = {
            "Bill Month:": self.bill_month if self.bill_month else "Not provided",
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
        self._load_qr_image(qr_path)

    def _load_qr_image(self, qr_path):
        try:
            img = Image.open(qr_path).convert("RGBA").resize((280, 280), RESAMPLE_MODE)
            qimg = ImageQt(img)
            pixmap = QtGui.QPixmap.fromImage(qimg)
            self.qr_label.setPixmap(pixmap)
        except Exception as exc:
            self.qr_label.setText(f"QR load error: {exc}")

    def _set_status_chip(self, status_text: str):
        status_lower = status_text.lower()
        if "done" in status_lower or "paid" in status_lower:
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
                font: 600 14px 'SF Pro Display';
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
            update_payment_status(self.df, self.selected_row["Hall Roll"], self.bill_month)
            self.selected_row["Payment Status"] = "Payment Done"
            self._set_status_chip("Payment Done")
            self._generated_pdf_path = pdf_path
            self.view_btn.setEnabled(True)
            show_payment_completed_dialog(self, on_view_slip=self._open_generated_pdf)
            self._show_toast(f"Slip saved to {pdf_path}.")
        except Exception as exc:
            QtWidgets.QMessageBox.critical(self, "Payment Error", f"Could not complete payment: {exc}")
            self._show_toast("Payment failed; check Excel file and try again.", error=True)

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

    # PDF handling
    def _open_generated_pdf(self):
        if not self._generated_pdf_path or not os.path.exists(self._generated_pdf_path):
            self._show_toast("No payment slip generated yet.", error=True)
            return
        self._open_pdf_viewer(self._generated_pdf_path)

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
            # Render at higher scale for crisper preview (similar to browser quality)
            pix = page.get_pixmap(matrix=fitz.Matrix(3, 3), alpha=False)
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
            return
        pixmap = self._render_pdf_pixmap(pdf_path)
        if pixmap is None:
            QtWidgets.QMessageBox.information(
                self,
                "PDF Preview Unavailable",
                "Inline preview requires PyMuPDF (fitz). Opening externally instead.",
            )
            self._open_pdf_external(pdf_path)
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
        # Return to normal windowed mode and recenter
        self.showNormal()
        self._center_window(1366, 768)
        self.stack.setCurrentWidget(self.search_page)
        self.roll_input.setFocus()

    def _handle_enter(self):
        if self._current_view == "details":
            self._confirm_payment()
        else:
            self._verify_roll()


def main():
    import sys

    app = QtWidgets.QApplication(sys.argv)
    window = BECApp()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
