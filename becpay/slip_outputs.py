import os
import uuid
from datetime import datetime
from typing import Optional, Tuple

from fpdf import FPDF
from PIL import Image
import qrcode

from becpay.settings import (
    HALL_ROLL_LENGTH,
    LOCAL_TZ,
    QR_DIR,
    SLIPS_DIR,
    PREMIUM_FONT_REGULAR,
    PREMIUM_FONT_BOLD,
)


def format_bill_month(bill_month: Optional[str]) -> str:
    if not bill_month:
        return ""
    text = str(bill_month).strip()
    for ch in "_-":
        text = text.replace(ch, " ")
    return " ".join(text.split())


def format_money(value) -> str:
    try:
        num = float(value)
    except Exception:
        num = 0.0
    return f"{num:,.2f}"


def _ensure_dirs():
    os.makedirs(QR_DIR, exist_ok=True)
    os.makedirs(SLIPS_DIR, exist_ok=True)


def _register_premium_fonts(pdf: FPDF) -> Tuple[str, str]:
    """
    Attempt to register premium fonts if TTFs exist in assets/.
    Returns (regular_family, bold_family) to use with set_font.
    Falls back to Helvetica if missing.
    """
    regular_family = "Helvetica"
    bold_family = "Helvetica"
    try:
        if os.path.exists(PREMIUM_FONT_REGULAR):
            pdf.add_font("Premium", "", PREMIUM_FONT_REGULAR, uni=True)
            regular_family = "Premium"
        if os.path.exists(PREMIUM_FONT_BOLD):
            pdf.add_font("PremiumBold", "", PREMIUM_FONT_BOLD, uni=True)
            bold_family = "PremiumBold"
        elif os.path.exists(PREMIUM_FONT_REGULAR):
            # Use regular font for bold style if only one file is provided.
            bold_family = "Premium"
    except Exception:
        # On any font load issue, stick with core fonts.
        regular_family = "Helvetica"
        bold_family = "Helvetica"
    return regular_family, bold_family


def generate_qr_image(record, path: str, bill_month: Optional[str]) -> str:
    _ensure_dirs()
    hall = str(record.get("Hall Roll", "")).zfill(HALL_ROLL_LENGTH)
    data = {
        "hall_roll": hall,
        "name": str(record.get("Name", "")),
        "bill_month": format_bill_month(bill_month),
        "status": str(record.get("Payment Status", "")),
        "signature": str(record.get("Signature", "")),
    }
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M)
    qr.add_data(data)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white")
    img.save(path)
    return path


def _slip_path(hall_roll: str, bill_month: Optional[str]) -> str:
    month = format_bill_month(bill_month) or "data"
    month_slug = month.replace(" ", "_")
    return os.path.join(SLIPS_DIR, f"Slip_{hall_roll}_{month_slug}.pdf")


def generate_pdf(record, bill_month: Optional[str]) -> str:
    _ensure_dirs()
    hall = str(record.get("Hall Roll", "")).zfill(HALL_ROLL_LENGTH)
    slip_id = str(record.get("Slip ID", "") or "")
    if not slip_id:
        slip_id = uuid.uuid4().hex
        try:
            record["Slip ID"] = slip_id
        except Exception:
            pass
    qr_path = os.path.join(QR_DIR, f"{hall}.png")
    if not os.path.exists(qr_path):
        generate_qr_image(record, qr_path, bill_month)

    total_payable = float(record.get("Previous Due", 0) or 0) + float(record.get("Bill Amount", 0) or 0)
    pdf_path = _slip_path(hall, bill_month)

    pdf = FPDF(orientation="P", unit="mm", format="A4")
    regular_font, bold_font = _register_premium_fonts(pdf)
    pdf.add_page()
    pdf.set_margins(16, 16, 16)
    heading_style = "" if bold_font != "Helvetica" else "B"
    pdf.set_font(bold_font, heading_style, 18)
    pdf.cell(0, 12, "BEC Payment Slip", ln=1)
    pdf.set_font(regular_font, "", 12)
    pdf.cell(0, 8, f"Hall Roll: {hall}", ln=1)
    pdf.cell(0, 8, f"Name: {record.get('Name', '')}", ln=1)
    pdf.cell(0, 8, f"Bill Month: {format_bill_month(bill_month) or 'Not set'}", ln=1)
    pdf.cell(0, 8, f"Slip ID: {slip_id}", ln=1)
    pdf.cell(0, 8, f"Previous Due: {format_money(record.get('Previous Due', 0))}", ln=1)
    pdf.cell(0, 8, f"Bill Amount: {format_money(record.get('Bill Amount', 0))}", ln=1)
    pdf.cell(0, 8, f"Total Payable: {format_money(total_payable)}", ln=1)
    pdf.cell(0, 8, f"Status: {record.get('Payment Status', '')}", ln=1)
    pdf.cell(0, 8, f"Payment Method: {record.get('Payment Method', 'cash')}", ln=1)
    pdf.cell(0, 8, f"Signature: {str(record.get('Signature', ''))[:32]}", ln=1)
    pdf.cell(0, 8, f"Generated: {datetime.now(LOCAL_TZ).strftime('%Y-%m-%d %H:%M:%S')}", ln=1)

    if os.path.exists(qr_path):
        try:
            # Place QR in the upper-right corner
            img = Image.open(qr_path)
            qr_temp = os.path.join(QR_DIR, f"{hall}_tmp.png")
            img.save(qr_temp)
            pdf.image(qr_temp, x=160, y=20, w=40, h=40)
            os.remove(qr_temp)
        except Exception:
            pass

    pdf.output(pdf_path)
    return pdf_path
