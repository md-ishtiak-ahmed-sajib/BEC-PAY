import os
import sqlite3
from datetime import datetime
from typing import Dict, Optional

import pandas as pd

from becpay.io_utils import ensure_dirs, updated_data_path
from becpay.settings import DATA_DIR, HALL_ROLL_LENGTH, LOCAL_TZ


DB_PATH = os.path.join(DATA_DIR, "becpay.sqlite3")


def _connect():
    ensure_dirs()
    return sqlite3.connect(DB_PATH)


def init_db() -> None:
    with _connect() as conn:
        exists = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name='payments'"
        ).fetchone()
        if not exists:
            _create_schema(conn)
            conn.commit()
            return
        if _needs_migration(conn):
            _migrate_schema(conn)
        conn.commit()


def _create_schema(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS payments (
            hall_roll TEXT NOT NULL,
            name TEXT NOT NULL,
            previous_due REAL NOT NULL,
            bill_amount REAL NOT NULL,
            payment_status TEXT NOT NULL,
            status_note TEXT,
            slip_id TEXT,
            signature TEXT,
            payment_method TEXT,
            created_at TEXT,
            updated_at TEXT,
            bill_month TEXT,
            PRIMARY KEY (hall_roll, bill_month)
        )
        """
    )


def _needs_migration(conn: sqlite3.Connection) -> bool:
    info = conn.execute("PRAGMA table_info(payments)").fetchall()
    cols = {row[1] for row in info}
    expected_cols = {
        "hall_roll",
        "name",
        "previous_due",
        "bill_amount",
        "payment_status",
        "status_note",
        "slip_id",
        "signature",
        "payment_method",
        "created_at",
        "updated_at",
        "bill_month",
    }
    if cols != expected_cols:
        return True
    pk_cols = [row[1] for row in info if row[5] > 0]
    if pk_cols != ["hall_roll", "bill_month"]:
        return True
    return False


def _migrate_schema(conn: sqlite3.Connection) -> None:
    # Preserve existing data while moving to the composite PK (hall_roll, bill_month)
    conn.execute("ALTER TABLE payments RENAME TO payments_legacy")
    _create_schema(conn)

    cur = conn.execute("SELECT * FROM payments_legacy")
    col_names = [desc[0] for desc in cur.description]
    now = datetime.now(LOCAL_TZ).isoformat(timespec="seconds")
    for row in cur.fetchall():
        rec = dict(zip(col_names, row))
        hall = str(rec.get("hall_roll") or rec.get("Hall Roll") or "").zfill(HALL_ROLL_LENGTH)
        bill_month = rec.get("bill_month") or rec.get("Bill Month")
        created_at = rec.get("created_at") or rec.get("Created At") or rec.get("updated_at") or now
        updated_at = rec.get("updated_at") or rec.get("Updated At") or created_at or now
        payment_method = rec.get("payment_method") or rec.get("Payment Method") or "offline"
        conn.execute(
            """
            INSERT OR REPLACE INTO payments
            (hall_roll, name, previous_due, bill_amount, payment_status, status_note, slip_id, signature, payment_method, created_at, updated_at, bill_month)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                hall,
                rec.get("name") or rec.get("Name") or "",
                float(rec.get("previous_due") or rec.get("Previous Due") or 0),
                float(rec.get("bill_amount") or rec.get("Bill Amount") or 0),
                rec.get("payment_status") or rec.get("Payment Status") or "Pay Now",
                rec.get("status_note") or rec.get("Status Note") or "",
                rec.get("slip_id") or rec.get("Slip ID") or "",
                rec.get("signature") or rec.get("Signature") or "",
                payment_method,
                created_at,
                updated_at,
                bill_month,
            ),
        )
    conn.execute("DROP TABLE payments_legacy")


def import_dataframe(df: pd.DataFrame, bill_month: Optional[str]) -> None:
    init_db()
    with _connect() as conn:
        cur = conn.cursor()
        cur.execute("DELETE FROM payments WHERE bill_month = ?", (bill_month,))
        now = datetime.now(LOCAL_TZ).isoformat(timespec="seconds")
        for _, row in df.iterrows():
            cur.execute(
                """
                INSERT OR REPLACE INTO payments
                (hall_roll, name, previous_due, bill_amount, payment_status, status_note, slip_id, signature, payment_method, created_at, updated_at, bill_month)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    str(row.get("Hall Roll", "")).zfill(HALL_ROLL_LENGTH),
                    str(row.get("Name", "")),
                    float(row.get("Previous Due", 0) or 0),
                    float(row.get("Bill Amount", 0) or 0),
                    str(row.get("Payment Status", "Pay Now")),
                    str(row.get("Status Note", "")),
                    str(row.get("Slip ID", "")),
                    str(row.get("Signature", "")),
                    str(row.get("Payment Method", "offline")),
                    str(row.get("Created At", now)),
                    str(row.get("Updated At", now)),
                    bill_month,
                ),
            )
        conn.commit()


def load_dataframe(bill_month: Optional[str]) -> pd.DataFrame:
    init_db()
    with _connect() as conn:
        query = (
            "SELECT hall_roll AS 'Hall Roll', name AS 'Name', previous_due AS 'Previous Due', "
            "bill_amount AS 'Bill Amount', payment_status AS 'Payment Status', status_note AS 'Status Note', "
            "slip_id AS 'Slip ID', signature AS Signature, payment_method AS 'Payment Method', "
            "created_at AS 'Created At', updated_at AS 'Updated At', bill_month AS 'Bill Month' "
            "FROM payments WHERE bill_month = ?"
        )
        df = pd.read_sql_query(query, conn, params=(bill_month,))
    if not df.empty:
        df["Hall Roll"] = df["Hall Roll"].astype(str).str.zfill(HALL_ROLL_LENGTH)
    return df


def fetch_record(slip_id: Optional[str], hall_roll: Optional[str], bill_month: Optional[str]):
    init_db()
    with _connect() as conn:
        cur = conn.cursor()
        if slip_id:
            row = cur.execute(
                "SELECT * FROM payments WHERE slip_id = ? AND bill_month = ?",
                (slip_id, bill_month),
            ).fetchone()
        else:
            row = cur.execute(
                "SELECT * FROM payments WHERE hall_roll = ? AND bill_month = ?",
                (str(hall_roll).zfill(HALL_ROLL_LENGTH), bill_month),
            ).fetchone()
        if not row:
            return None
        columns = [c[0] for c in cur.description]
        return dict(zip(columns, row))


def update_payment(
    hall_roll: str,
    bill_month: Optional[str],
    status: str,
    slip_id: Optional[str] = None,
    signature: Optional[str] = None,
    payment_method: Optional[str] = None,
    note: Optional[str] = None,
) -> None:
    init_db()
    with _connect() as conn:
        cur = conn.cursor()
        now = datetime.now(LOCAL_TZ).isoformat(timespec="seconds")
        cur.execute(
            """
            UPDATE payments
            SET payment_status = COALESCE(?, payment_status),
                slip_id = COALESCE(?, slip_id),
                signature = COALESCE(?, signature),
                payment_method = COALESCE(?, payment_method),
                status_note = COALESCE(?, status_note),
                updated_at = ?
            WHERE hall_roll = ? AND bill_month = ?
            """,
            (
                status,
                slip_id,
                signature,
                payment_method,
                note,
                now,
                str(hall_roll).zfill(HALL_ROLL_LENGTH),
                bill_month,
            ),
        )
        conn.commit()


def export_updated_excel(bill_month: Optional[str]) -> str:
    df = load_dataframe(bill_month)
    path = updated_data_path(bill_month)
    ensure_dirs()
    df.to_excel(path, index=False)
    return path


def payment_stats(bill_month: Optional[str]) -> Dict[str, object]:
    df = load_dataframe(bill_month)
    if df.empty:
        return {
            "count_total": 0,
            "count_paid": 0,
            "total_prev": 0.0,
            "total_bill": 0.0,
            "total_payable": 0.0,
            "total_paid": 0.0,
            "recent": [],
        }
    df["Total Payable"] = df["Previous Due"] + df["Bill Amount"]
    status = df.get("Payment Status", pd.Series([], dtype=str)).astype(str).str.lower()
    paid_mask = status.str.contains("done") | status.str.contains("paid")
    recent = (
        df.loc[paid_mask]
        .sort_values(by="Updated At", ascending=False)
        .head(12)
        .to_dict(orient="records")
    )
    total_prev = float(df["Previous Due"].sum())
    total_bill = float(df["Bill Amount"].sum())
    total_payable = float(df["Total Payable"].sum())
    total_paid = float(df.loc[paid_mask, "Total Payable"].sum())
    return {
        "count_total": int(len(df)),
        "count_paid": int(paid_mask.sum()),
        "total_prev": total_prev,
        "total_bill": total_bill,
        "total_payable": total_payable,
        "total_paid": total_paid,
        "recent": recent,
    }
