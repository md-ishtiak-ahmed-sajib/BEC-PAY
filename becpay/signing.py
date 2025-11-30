import hmac
import os
from hashlib import sha256
from typing import Optional

from becpay.settings import DATA_DIR

KEY_PATH = os.path.join(DATA_DIR, "signing.key")


def load_signing_key() -> bytes:
    if not os.path.exists(KEY_PATH):
        rotate_signing_key()
    with open(KEY_PATH, "rb") as fh:
        return fh.read()


def rotate_signing_key() -> bytes:
    os.makedirs(DATA_DIR, exist_ok=True)
    key = os.urandom(32)
    with open(KEY_PATH, "wb") as fh:
        fh.write(key)
    return key


def signature_prefix(username: str) -> str:
    return f"{username.strip().lower()}:"


def _payload_from_row(row, bill_month: Optional[str]) -> str:
    hall = str(row.get("Hall Roll", "")).strip()
    name = str(row.get("Name", "")).strip()
    prev = float(row.get("Previous Due", 0) or 0)
    bill = float(row.get("Bill Amount", 0) or 0)
    status = str(row.get("Payment Status", "")).strip()
    slip_id = str(row.get("Slip ID", "")).strip()
    return "|".join(
        [
            hall,
            name,
            f"{prev:.2f}",
            f"{bill:.2f}",
            status,
            bill_month or "",
            slip_id,
        ]
    )


def sign_slip(row, bill_month: Optional[str], prefix: Optional[str] = None) -> str:
    key = load_signing_key()
    payload = _payload_from_row(row, bill_month)
    digest = hmac.new(key, payload.encode("utf-8"), sha256).hexdigest()
    return f"{prefix or ''}{digest}"


def verify_signature(row, bill_month: Optional[str], signature: str) -> bool:
    if not signature:
        return False
    known_prefixes = [""]
    if ":" in signature:
        _, _, rest = signature.partition(":")
        signature = rest
    key = load_signing_key()
    payload = _payload_from_row(row, bill_month)
    expected = hmac.new(key, payload.encode("utf-8"), sha256).hexdigest()
    return hmac.compare_digest(signature, expected)
