import os
import glob
import re
import hashlib
from datetime import datetime
import pandas as pd
from PIL import Image, ImageTk
import qrcode
from fpdf import FPDF, XPos, YPos

import tkinter as tk
from tkinter import messagebox
import customtkinter

# ---------------------------
# Configuration
# ---------------------------
ASSETS_DIR = "assets"
DATA_DIR = "data"
QR_DIR = "qr_codes"
SLIPS_DIR = "slips"
BACKGROUND_IMAGE = os.path.join(ASSETS_DIR, "background.png")
FOOTER_TEXT = "Developed by Sajib CE-06"
INPUT_BASENAME = "input_data"

# ---------------------------
# Appearance / Theme
# ---------------------------
customtkinter.set_appearance_mode("System")
customtkinter.set_default_color_theme("blue")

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
    Find Excel file under data/ that matches input_data*.xlsx.
    If it contains parentheses like input_data(<token>).xlsx,
    extract <token> as bill_month. Otherwise try dash/underscore tokens.
    Returns (excel_path, bill_month_token)
    """
    pattern = os.path.join(DATA_DIR, f"{INPUT_BASENAME}*.xlsx")
    matches = sorted(glob.glob(pattern))
    if not matches:
        fallback = os.path.join(DATA_DIR, f"{INPUT_BASENAME}.xlsx")
        return fallback, ""

    paren_re = re.compile(rf"{re.escape(INPUT_BASENAME)}\((.*?)\)\.xlsx$")
    for p in matches:
        filename = os.path.basename(p)
        m = paren_re.search(filename)
        if m:
            return p, m.group(1)

    first = matches[0]
    other_re = re.compile(rf"{re.escape(INPUT_BASENAME)}[_\-](.+?)\.xlsx$")
    m2 = other_re.search(os.path.basename(first))
    if m2:
        return first, m2.group(1)
    return first, ""


def load_excel(path):
    df = pd.read_excel(path)
    df.columns = df.columns.str.strip()
    return df


def validate_and_normalize_df(df):
    required = {"Name", "Hall Roll", "Previous Due", "Bill Amount"}
    if not required.issubset(df.columns):
        raise ValueError(f"Excel must contain columns: {required}. Found: {list(df.columns)}")

    try:
        df["Hall Roll"] = df["Hall Roll"].astype(int).astype(str)
    except Exception:
        raise ValueError("All Hall Roll values must be numeric.")

    df["Bill Amount"] = pd.to_numeric(df["Bill Amount"], errors="raise")
    df["Previous Due"] = pd.to_numeric(df["Previous Due"], errors="raise")
    return df


def generate_slip_id(hall_roll, bill_amount):
    raw = f"{hall_roll}-{bill_amount}"
    return hashlib.sha256(raw.encode()).hexdigest()[:12]


def qr_text_for_row(row, bill_month_token):
    bill_month_line = f"Bill Month: ({bill_month_token})" if bill_month_token else ""
    return (
        f"Name: {row['Name']}\n"
        f"Hall Roll: {row['Hall Roll']}\n"
        f"{bill_month_line}\n"
        f"Previous Due: {row['Previous Due']}\n"
        f"Bill Amount: {row['Bill Amount']}\n"
        f"Slip ID: {row['Slip ID']}\n"
        f"Payment Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
        f"{FOOTER_TEXT}"
    )


def generate_qr_image(row, qr_path, bill_month_token):
    data = qr_text_for_row(row, bill_month_token)
    qr = qrcode.QRCode(border=2, box_size=10)
    qr.add_data(data)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white").convert("RGBA")
    img.save(qr_path)


def generate_pdf(row, bill_month_token):
    os.makedirs(SLIPS_DIR, exist_ok=True)
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Helvetica", size=12)

    pdf.cell(200, 10, text="Payment Slip", align="C",
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.ln(4)
    pdf.cell(200, 8, text=f"Name: {row['Name']}",
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.cell(200, 8, text=f"Hall Roll: {row['Hall Roll']}",
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    if bill_month_token:
        pdf.cell(200, 8, text=f"Bill Month: ({bill_month_token})",
                 new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.cell(200, 8, text=f"Previous Due: {row['Previous Due']}",
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.cell(200, 8, text=f"Bill Amount: {row['Bill Amount']}",
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.ln(4)
    pdf.cell(200, 8, text=f"Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.ln(6)
    pdf.cell(200, 8, text=FOOTER_TEXT,
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)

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
    safe_token = f"_{bill_month_token}" if bill_month_token else ""
    out_path = os.path.join(DATA_DIR, f"updated_data{safe_token}.xlsx")

    # Preserve previous statuses if file exists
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

    # Update only the selected hall_roll
    df.loc[df["Hall Roll"] == hall_roll, "Payment Status"] = "Payment Done"

    df.to_excel(out_path, index=False)
    return out_path

# ---------------------------
# GUI App (CustomTkinter)
# ---------------------------
class BECApp(customtkinter.CTk):
    def __init__(self):
        super().__init__()
        self.title("BEC Pay System")
        self.geometry("1000x700")
        self.df = None
        self.bill_month = ""
        self.selected_row = None

        ensure_dirs()
        self._build_landing()

    def _build_landing(self):
        self.main_frame = customtkinter.CTkFrame(self, corner_radius=12)
        self.main_frame.pack(expand=True, fill="both", padx=40, pady=40)

        title = customtkinter.CTkLabel(
            self.main_frame,
            text="BEC Pay System",
            font=customtkinter.CTkFont(size=36, weight="bold")
        )
        title.pack(pady=(40, 20))

        start_btn = customtkinter.CTkButton(
            self.main_frame,
            text="Start",
            font=customtkinter.CTkFont(size=22, weight="bold"),
            fg_color="#007ACC",
            hover_color="#005A99",
            command=self._start_flow
        )
        start_btn.pack(pady=(0, 40))

        controls = customtkinter.CTkFrame(self.main_frame)
        controls.pack(pady=20)

        appearance_option = customtkinter.CTkOptionMenu(
            controls, values=["Light", "Dark", "System"],
            command=lambda m: customtkinter.set_appearance_mode(m)
        )
        appearance_option.set("System")
        appearance_option.grid(row=0, column=0, padx=20, pady=(10, 10))

        scaling_option = customtkinter.CTkOptionMenu(
            controls, values=["80%", "90%", "100%", "110%", "120%"],
            command=self._change_scaling
        )
        scaling_option.set("100%")
        scaling_option.grid(row=0, column=1, padx=20, pady=(10, 10))

        footer = customtkinter.CTkLabel(
            self.main_frame, text=FOOTER_TEXT,
            font=customtkinter.CTkFont(size=14, weight="normal", slant="italic"),
            text_color="#FFD966"
        )
        footer.pack(side="bottom", pady=10)

    def _change_scaling(self, new_scaling: str):
        val = int(new_scaling.replace("%", "")) / 100
        customtkinter.set_widget_scaling(val)

    def _start_flow(self):
        excel_path, self.bill_month = find_input_excel_and_bill_month()
        if not os.path.exists(excel_path):
            messagebox.showerror("Missing Excel", f"Input Excel not found at {excel_path}")
            return

        df = load_excel(excel_path)
        try:
            df = validate_and_normalize_df(df)
        except ValueError as e:
            messagebox.showerror("Excel Error", str(e))
            return

        df["Slip ID"] = df.apply(lambda r: generate_slip_id(r["Hall Roll"], r["Bill Amount"]), axis=1)
        self.df = df

        self._show_roll_input()

    def _show_roll_input(self):
        for w in self.winfo_children():
            w.destroy()

        frame = customtkinter.CTkFrame(self, corner_radius=12)
        frame.pack(expand=True)

        label = customtkinter.CTkLabel(
            frame, text="Hall Roll",
            font=customtkinter.CTkFont(size=28, weight="bold")
        )
        label.pack(pady=(40, 16))

        self.entry_var = customtkinter.StringVar()
        entry = customtkinter.CTkEntry(
            frame, textvariable=self.entry_var,
            font=customtkinter.CTkFont(size=22),
            width=280, justify="center"
        )
        entry.pack(pady=(0, 20))
        entry.focus_set()

        verify_btn = customtkinter.CTkButton(
            frame, text="Verify Payment",
            font=customtkinter.CTkFont(size=18, weight="bold"),
            fg_color="#007ACC", hover_color="#005A99",
            command=self._verify_roll
        )
        verify_btn.pack(pady=8)

        cancel_btn = customtkinter.CTkButton(
            frame, text="Cancel", fg_color="#6c6c6c",
            command=self._back_to_landing
        )
        cancel_btn.pack(pady=8)

        self.bind("<Return>", lambda e: self._verify_roll())
        self.bind("<Escape>", lambda e: self._back_to_landing())

    def _back_to_landing(self):
        for w in self.winfo_children():
            w.destroy()
        self._build_landing()

    def _verify_roll(self):
        hall_roll = self.entry_var.get().strip()
        if not hall_roll.isdigit():
            messagebox.showerror("Invalid Input", "Hall Roll must be numeric.")
            return

        matched = self.df[self.df["Hall Roll"] == hall_roll]
        if matched.empty:
            messagebox.showerror("Not Found", f"Hall Roll {hall_roll} not found.")
            return

        self.selected_row = matched.iloc[0]

        ensure_dirs()
        qr_path = os.path.join(QR_DIR, f"{self.selected_row['Hall Roll']}.png")
        generate_qr_image(self.selected_row, qr_path, self.bill_month)

        self._show_details_panel(qr_path)

    def _show_details_panel(self, qr_path):
        for w in self.winfo_children():
            w.destroy()

        frame = customtkinter.CTkFrame(self, corner_radius=20)
        frame.pack(expand=True, fill="both", padx=40, pady=40)

        customtkinter.CTkLabel(
            frame, text=self.selected_row["Name"],
            font=customtkinter.CTkFont(size=30, weight="bold")
        ).pack(pady=(10, 8))

        customtkinter.CTkLabel(
            frame, text=f"Hall Roll: {self.selected_row['Hall Roll']}",
            font=customtkinter.CTkFont(size=22)
        ).pack(pady=4)

        if self.bill_month:
            customtkinter.CTkLabel(
                frame, text=f"Bill Month: ({self.bill_month})",
                font=customtkinter.CTkFont(size=22)
            ).pack(pady=4)

        customtkinter.CTkLabel(
            frame, text=f"Previous Due: {self.selected_row['Previous Due']}",
            font=customtkinter.CTkFont(size=22)
        ).pack(pady=4)

        customtkinter.CTkLabel(
            frame, text=f"Bill Amount: {self.selected_row['Bill Amount']}",
            font=customtkinter.CTkFont(size=22)
        ).pack(pady=4)

        try:
            img = Image.open(qr_path).convert("RGBA").resize((240, 240), Image.LANCZOS)
            qr_tk = ImageTk.PhotoImage(img)
            qr_label = customtkinter.CTkLabel(frame, image=qr_tk, text="")
            qr_label.image = qr_tk
            qr_label.pack(pady=22)
        except Exception as e:
            customtkinter.CTkLabel(frame, text=f"QR load error: {e}").pack(pady=10)

        footer = customtkinter.CTkLabel(
            frame, text=FOOTER_TEXT,
            font=customtkinter.CTkFont(size=16, weight="normal", slant="italic"),
            text_color="#FFD966"
        )
        footer.pack(pady=(10, 6))

        self.bind("<Return>", lambda e: self._confirm_payment())
        self.bind("<Escape>", lambda e: self._show_roll_input())

    def _confirm_payment(self):
        confirmed = messagebox.askyesno("Confirm Payment", "Has the payment been made?")
        if confirmed:
            pdf_path = generate_pdf(self.selected_row, self.bill_month)
            out_path = update_payment_status(self.df, self.selected_row["Hall Roll"], self.bill_month)
            messagebox.showinfo("Payment Confirmed", "Payment confirmed. PDF generated and Excel updated.")
            self._show_roll_input()
        else:
            messagebox.showinfo("Payment Not Confirmed", "Payment not confirmed. Status unchanged.")
            self._show_roll_input()


# ---------------------------
# Entry Point
# ---------------------------
if __name__ == "__main__":
    app = BECApp()
    app.mainloop()
