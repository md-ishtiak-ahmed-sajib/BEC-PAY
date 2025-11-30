import glob
import os
import re
import shutil
import zipfile
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import pandas as pd

from becpay.settings import (
    ASSETS_DIR,
    BACKUP_DIR,
    DATA_DIR,
    HALL_ROLL_LENGTH,
    INPUT_BASENAME,
    LOCAL_TZ,
    LOG_DIR,
    QR_DIR,
    SLIPS_DIR,
)


LOG_PATH = os.path.join(LOG_DIR, "app.log")


def ensure_dirs() -> None:
    """Create expected project directories."""
    for path in (DATA_DIR, LOG_DIR, BACKUP_DIR, QR_DIR, SLIPS_DIR, ASSETS_DIR):
        os.makedirs(path, exist_ok=True)


def log_event(message: str, level: str = "INFO") -> None:
    ensure_dirs()
    ts = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as fh:
            fh.write(f"{ts} [{level.upper()}] {message}\n")
    except OSError:
        pass


def extract_bill_month_from_filename(path: str) -> Optional[str]:
    """Extract a bill month from a filename like input_data(November 2025).xlsx."""
    name = os.path.basename(path)
    match = re.search(r"\(([^)]+)\)", name)
    if match:
        return match.group(1).strip()
    name = re.sub(r"\.[^.]+$", "", name)
    name = name.replace(INPUT_BASENAME, "").strip(" _-")
    return name or None


def find_input_excel_and_bill_month() -> Tuple[str, Optional[str]]:
    pattern = os.path.join(DATA_DIR, f"{INPUT_BASENAME}*.xlsx")
    matches = glob.glob(pattern)
    if not matches:
        # fallback to default name for first-run
        fallback = os.path.join(DATA_DIR, f"{INPUT_BASENAME}.xlsx")
        return fallback, extract_bill_month_from_filename(fallback)
    latest = max(matches, key=os.path.getmtime)
    return latest, extract_bill_month_from_filename(latest)


def format_mtime(path: str) -> str:
    try:
        ts = datetime.fromtimestamp(os.path.getmtime(path), tz=LOCAL_TZ)
        return ts.strftime("%Y-%m-%d %H:%M:%S")
    except OSError:
        return "unknown"


def latest_file_in_dir(directory: str, extension: str) -> Optional[str]:
    pattern = os.path.join(directory, f"*.{extension.lstrip('.')}")
    matches = glob.glob(pattern)
    if not matches:
        return None
    return max(matches, key=os.path.getmtime)


def load_excel(path: str) -> pd.DataFrame:
    ensure_dirs()
    if not os.path.exists(path):
        raise FileNotFoundError(f"Excel file not found: {path}")
    df = pd.read_excel(path, dtype={"Hall Roll": str})
    return df


def validate_and_normalize_df(df: pd.DataFrame) -> pd.DataFrame:
    required = ["Name", "Hall Roll", "Previous Due", "Bill Amount"]
    for col in required:
        if col not in df.columns:
            df[col] = "" if col == "Name" else 0
    df["Name"] = df["Name"].fillna("").astype(str).str.strip().replace("", "Unknown")
    df["Hall Roll"] = df["Hall Roll"].fillna("").astype(str).str.strip().str.zfill(HALL_ROLL_LENGTH)
    df["Previous Due"] = pd.to_numeric(df["Previous Due"], errors="coerce").fillna(0.0)
    df["Bill Amount"] = pd.to_numeric(df["Bill Amount"], errors="coerce").fillna(0.0)
    if "Payment Status" not in df.columns:
        df["Payment Status"] = "Pay Now"
    df["Payment Status"] = df["Payment Status"].fillna("Pay Now").astype(str)
    if "Status Note" not in df.columns:
        df["Status Note"] = ""
    return df


def scan_data_quality(df: pd.DataFrame) -> Tuple[pd.DataFrame, str]:
    notes: List[str] = []
    dup_mask = df["Hall Roll"].duplicated(keep=False)
    dup_count = int(dup_mask.sum())
    if dup_count:
        notes.append(f"Duplicate Hall Rolls: {dup_count}")
    missing_names = int((df["Name"].astype(str).str.strip() == "").sum())
    if missing_names:
        notes.append(f"Blank names: {missing_names}")
    negative_amounts = int(((df["Previous Due"] < 0) | (df["Bill Amount"] < 0)).sum())
    if negative_amounts:
        notes.append(f"Negative amounts: {negative_amounts}")
    summary = "; ".join(notes) if notes else "No data quality issues"
    return df, summary


def summarize_payments(df_opt) -> Dict[str, float]:
    if df_opt is None or len(df_opt) == 0:
        return {
            "count_total": 0,
            "count_paid": 0,
            "count_unpaid": 0,
            "total_prev": 0.0,
            "total_bill": 0.0,
            "total_payable": 0.0,
            "total_paid": 0.0,
            "total_due": 0.0,
        }
    df = df_opt.copy()
    df["Total Payable"] = df["Previous Due"] + df["Bill Amount"]
    status = df.get("Payment Status", pd.Series([], dtype=str)).astype(str).str.lower()
    paid_mask = status.str.contains("done") | status.str.contains("paid")
    count_paid = int(paid_mask.sum())
    count_total = int(len(df))
    total_prev = float(df["Previous Due"].sum())
    total_bill = float(df["Bill Amount"].sum())
    total_payable = float(df["Total Payable"].sum())
    total_paid = float(df.loc[paid_mask, "Total Payable"].sum())
    return {
        "count_total": count_total,
        "count_paid": count_paid,
        "count_unpaid": max(0, count_total - count_paid),
        "total_prev": total_prev,
        "total_bill": total_bill,
        "total_payable": total_payable,
        "total_paid": total_paid,
        "total_due": total_payable,
    }


def updated_data_path(bill_month: Optional[str]) -> str:
    month_part = ""
    if bill_month:
        month_part = bill_month.replace("/", "-").replace("\\", "-").replace(" ", "_")
        month_part = f"({month_part})"
    filename = f"updated_data{month_part}.xlsx"
    return os.path.join(DATA_DIR, filename)


def create_backup_archive(
    bill_month: Optional[str],
    slip_path: Optional[str] = None,
    qr_path: Optional[str] = None,
    username: Optional[str] = None,
) -> Optional[str]:
    ensure_dirs()
    updated_path = updated_data_path(bill_month)
    files: List[Tuple[str, str]] = []
    if os.path.exists(updated_path):
        files.append((updated_path, os.path.join("data", os.path.basename(updated_path))))
    if slip_path and os.path.exists(slip_path):
        files.append((slip_path, os.path.join("slips", os.path.basename(slip_path))))
    if qr_path and os.path.exists(qr_path):
        files.append((qr_path, os.path.join("qr_codes", os.path.basename(qr_path))))
    if os.path.exists(LOG_PATH):
        files.append((LOG_PATH, os.path.join("logs", os.path.basename(LOG_PATH))))
    if not files:
        return None
    stamp = datetime.now(LOCAL_TZ).strftime("%Y%m%d_%H%M%S")
    month_slug = (bill_month or "data").replace(" ", "_")
    user_slug = (username or "user").replace(" ", "_")
    archive_name = f"backup_{month_slug}_{user_slug}_{stamp}.zip"
    archive_path = os.path.join(BACKUP_DIR, archive_name)
    with zipfile.ZipFile(archive_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for src, arcname in files:
            zf.write(src, arcname)
    return archive_path


def restore_backup_archive(archive_path: str) -> None:
    if not os.path.exists(archive_path):
        raise FileNotFoundError(f"Backup not found: {archive_path}")
    ensure_dirs()
    base_dir = os.path.abspath(os.path.join(DATA_DIR, os.pardir))
    with zipfile.ZipFile(archive_path, "r") as zf:
        members = zf.namelist()
        for member in members:
            if member.startswith(("data/", "logs/", "qr_codes/", "slips/")):
                zf.extract(member, base_dir)


def updated_excel_exists(bill_month: Optional[str]) -> bool:
    return os.path.exists(updated_data_path(bill_month))
