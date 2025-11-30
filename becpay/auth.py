import json
import os
from dataclasses import dataclass
from hashlib import sha256
from typing import Dict, Optional

from becpay.settings import DATA_DIR

AUTH_PATH = os.path.join(DATA_DIR, "auth_store.json")


@dataclass
class User:
    username: str
    password_hash: str
    role: str
    pin_hash: Optional[str] = None


def _default_users() -> Dict[str, Dict[str, Optional[str]]]:
    # Default accounts mirror the README defaults.
    return {
        "Administrator": {
            "password": _hash_secret("change-me-now"),
            "role": "admin",
            "pin": None,
        },
        "cashier1": {
            "password": _hash_secret("password"),
            "role": "cashier",
            "pin": None,
        },
        "cashier2": {
            "password": _hash_secret("password"),
            "role": "cashier",
            "pin": None,
        },
        "auditor": {
            "password": _hash_secret("password"),
            "role": "auditor",
            "pin": None,
        },
    }


def _hash_secret(secret: str) -> str:
    return sha256(secret.encode("utf-8")).hexdigest()


def load_auth_store() -> Dict[str, Dict[str, Optional[str]]]:
    os.makedirs(DATA_DIR, exist_ok=True)
    if not os.path.exists(AUTH_PATH):
        with open(AUTH_PATH, "w", encoding="utf-8") as fh:
            json.dump(_default_users(), fh, indent=2)
    with open(AUTH_PATH, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _save_auth_store(store: Dict[str, Dict[str, Optional[str]]]) -> None:
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(AUTH_PATH, "w", encoding="utf-8") as fh:
        json.dump(store, fh, indent=2)


def authenticate(username: str, password: str) -> Optional[User]:
    store = load_auth_store()
    record = store.get(username)
    if not record:
        return None
    expected = str(record.get("password", ""))
    if expected != _hash_secret(password):
        return None
    return User(
        username=username,
        password_hash=expected,
        role=str(record.get("role", "cashier")),
        pin_hash=record.get("pin"),
    )


def verify_pin(user: User, pin: str) -> bool:
    if not user.pin_hash:
        return False
    return user.pin_hash == _hash_secret(pin)


def upsert_user(username: str, password: str, role: str = "cashier", pin: Optional[str] = None) -> User:
    store = load_auth_store()
    store[username] = {
        "password": _hash_secret(password),
        "role": role,
        "pin": _hash_secret(pin) if pin else None,
    }
    _save_auth_store(store)
    return User(username=username, password_hash=store[username]["password"], role=role, pin_hash=store[username]["pin"])
