import os
import shutil
import time
import uuid
from pathlib import Path

import pandas as pd
import pytest

import app


@pytest.fixture
def workspace_tmp():
    base = Path("tests/.tmp")
    base.mkdir(parents=True, exist_ok=True)
    path = base / str(uuid.uuid4())
    path.mkdir(parents=True, exist_ok=True)
    try:
        yield path
    finally:
        shutil.rmtree(path, ignore_errors=True)


def test_format_money_and_bill_month_formatting():
    assert app.format_money(1234.5) == "1,234.50"
    assert app.format_money("12.3") == "12.30"
    assert app.format_money("not-a-number") == "not-a-number"

    assert app.format_bill_month("October25") == "October 2025"
    assert app.format_bill_month("Oct-2025") == "Oct 2025"
    assert app.format_bill_month("feb_24") == "Feb 2024"
    assert app.format_bill_month("") == ""


def test_extract_bill_month_from_filename_patterns():
    assert app.extract_bill_month_from_filename("data/input_data(Oct25).xlsx") == "Oct25"
    assert app.extract_bill_month_from_filename("data/input_data-Dec2025.xlsx") == "Dec2025"
    assert app.extract_bill_month_from_filename("data/input_data.xlsx") == ""


def test_updated_data_path_respects_token(monkeypatch, workspace_tmp):
    monkeypatch.setattr(app, "DATA_DIR", str(workspace_tmp))
    assert app.updated_data_path("") == os.path.join(str(workspace_tmp), "updated_data.xlsx")
    assert app.updated_data_path("Oct25") == os.path.join(str(workspace_tmp), "updated_data_Oct25.xlsx")


def test_generate_slip_id_is_deterministic():
    slip_a = app.generate_slip_id("123456", 50, "Oct25")
    slip_b = app.generate_slip_id("123456", 50, "Oct25")
    slip_c = app.generate_slip_id("123456", 55, "Oct25")
    assert slip_a == slip_b
    assert slip_a != slip_c
    assert len(slip_a) == 12


def test_validate_and_normalize_df_success_and_errors():
    base = pd.DataFrame(
        [
            {"Name": "Alice", "Hall Roll": "241008", "Previous Due": "10", "Bill Amount": "20.5"},
            {"Name": "Bob", "Hall Roll": 241009, "Previous Due": 0, "Bill Amount": 30},
        ]
    )
    normalized = app.validate_and_normalize_df(base.copy())
    assert list(normalized["Hall Roll"]) == ["241008", "241009"]
    assert float(normalized.loc[0, "Bill Amount"]) == 20.5
    assert float(normalized.loc[1, "Previous Due"]) == 0

    with pytest.raises(ValueError):
        app.validate_and_normalize_df(pd.DataFrame([{"Name": "OnlyName"}]))

    with pytest.raises(ValueError):
        app.validate_and_normalize_df(
            pd.DataFrame([{"Name": "Bad", "Hall Roll": "ABC", "Previous Due": 0, "Bill Amount": 10}])
        )


def test_find_input_excel_and_bill_month_prefers_newest(monkeypatch, workspace_tmp):
    monkeypatch.setattr(app, "DATA_DIR", str(workspace_tmp))
    now = time.time()
    older = workspace_tmp / "input_data-Nov25.xlsx"
    older.write_text("")
    os.utime(older, (now - 40, now - 40))

    newest_with_token = workspace_tmp / "input_data(Dec25).xlsx"
    newest_with_token.write_text("")
    os.utime(newest_with_token, (now + 40, now + 40))

    path, token = app.find_input_excel_and_bill_month()
    assert os.path.abspath(path) == os.path.abspath(newest_with_token)
    assert token == "Dec25"


def test_find_input_excel_and_bill_month_fallback(monkeypatch, workspace_tmp):
    monkeypatch.setattr(app, "DATA_DIR", str(workspace_tmp))
    path, token = app.find_input_excel_and_bill_month()
    assert path == os.path.join(str(workspace_tmp), "input_data.xlsx")
    assert token == ""


def test_update_payment_status_creates_file_and_sets_done(monkeypatch, workspace_tmp):
    monkeypatch.setattr(app, "DATA_DIR", str(workspace_tmp))
    df = pd.DataFrame(
        [
            {"Name": "Alice", "Hall Roll": "241008", "Previous Due": 10, "Bill Amount": 20},
            {"Name": "Bob", "Hall Roll": "241009", "Previous Due": 0, "Bill Amount": 30},
        ]
    )
    out_path = app.update_payment_status(df.copy(), "241009", "Oct25")
    saved = pd.read_excel(out_path)
    status_map = dict(zip(saved["Hall Roll"].astype(str), saved["Payment Status"]))
    assert status_map["241009"] == "Payment Done"
    assert status_map["241008"] == "Pay Now"
    assert os.path.basename(out_path) == "updated_data_Oct25.xlsx"


def test_update_payment_status_preserves_existing_status(monkeypatch, workspace_tmp):
    monkeypatch.setattr(app, "DATA_DIR", str(workspace_tmp))
    existing = pd.DataFrame(
        [
            {"Hall Roll": "241008", "Payment Status": "Payment Done"},
            {"Hall Roll": "241009", "Payment Status": "Pay Now"},
        ]
    )
    existing.to_excel(app.updated_data_path("Jan25"), index=False)

    df = pd.DataFrame(
        [
            {"Name": "Alice", "Hall Roll": "241008", "Previous Due": 10, "Bill Amount": 20},
            {"Name": "Bob", "Hall Roll": "241009", "Previous Due": 0, "Bill Amount": 30},
        ]
    )
    out_path = app.update_payment_status(df.copy(), "241009", "Jan25")
    saved = pd.read_excel(out_path)
    status_map = dict(zip(saved["Hall Roll"].astype(str), saved["Payment Status"]))
    assert status_map["241008"] == "Payment Done"
    assert status_map["241009"] == "Payment Done"
