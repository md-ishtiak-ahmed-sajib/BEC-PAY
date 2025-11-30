# BEC Pay System

Desktop app for front-desk cashiers to look up a Hall Roll, confirm payment, and produce a QR-coded PDF slip while keeping the original Excel data untouched.

## What the app does
- Loads the newest `data/input_data*.xlsx`; any text in parentheses/dash/underscore becomes the bill month shown on slips.
- Normalizes data on load (pads 6-digit Hall Roll, coerces amounts to numbers, fills blank names, flags duplicates) and shows a quick quality summary.
- Gives a search screen with autocomplete and paid/unpaid filters; pressing Enter jumps between search and confirm.
- Generates a unique Slip ID, QR image, and PDF slip on confirmation, and writes `updated_data(<month>).xlsx` with `Payment Status` and optional `Status Note`.
- Lets you verify or re-open slips by Slip ID, Hall Roll, or QR image (Slip Verification center); opens inline if PyMuPDF is installed, otherwise in your default viewer.
- Works offline and local; writes logs to `logs/app.log` and backs up updated data plus the latest slip/QR when payments are completed.

## Install and run
1. Install Python 3.13+.
2. From the project root:
   ```
   python -m venv .venv
   .\.venv\Scripts\activate
   python -m pip install --upgrade pip
   pip install -r requirements.txt
   python app.py
   ```
3. Packaged executable (if provided): `dist-nuitka/app.dist/app.exe`. See `nuitka-setup.md` to build your own.
4. First login: default admin user `Administrator` with password `change-me-now` (auto-created in `becpay/auth_store.json`). Change it immediately:
   ```
   python -c "from becpay.auth import upsert_user; upsert_user('Administrator','<new-password>', role='admin', pin='<optional-pin>')"
   ```
5. Admin PIN is per-user and optional; set one via `upsert_user(..., pin="1234")` if you want PIN prompts on sensitive actions.
6. Data now also lives in SQLite (`data/becpay.sqlite3`) for durability; the app imports Excel automatically. To import manually: 
   ```
   python -m becpay.db "data/input_data(November 2025).xlsx" --bill-month "November 2025"
   ```

## Prepare your data
- Place the Excel file in `data/` and name it `input_data(<Month>).xlsx` (for example `input_data(November 2025).xlsx`). The newest file is loaded automatically.
- Required columns: `Name`, `Hall Roll` (6 digits), `Previous Due`, `Bill Amount`. Optional: `Payment Status`, `Status Note`, `Slip ID`.
- Hall Rolls are padded to 6 digits and invalid amounts are set to 0; duplicate Hall Rolls are surfaced in the data quality summary.

## Daily use
1. Launch the app and log in.
2. On the search screen, pick a filter (All/Unpaid/Paid), start typing a Hall Roll (autocomplete helps), then press Enter or click `Find Slip`.
3. Review the details; press Enter again or click `Confirm Payment` to mark paid, generate QR+PDF, and update `updated_data(<Month>).xlsx`.
4. Click `View Full Payment Slip` to open/print the PDF. `Open Last Slip` re-opens the most recent one.
5. To verify or reprint later, use `Slip Verification` (home button or Tools menu) to search by Slip ID/Hall Roll or by loading a QR image.

## Outputs and storage
- Updated Excel: `data/updated_data(<Month>).xlsx` (adds `Payment Status` and `Status Note`).
- SQLite (primary storage): `data/becpay.sqlite3` (auto-managed; imports your Excel on load).
- PDF slips: `slips/Slip_<HallRoll>_<Month>.pdf`.
- QR codes: `qr_codes/<HallRoll>.png`.
- Backups and audit exports: `backups/` (zip, csv, pdf).
- Logs: `logs/app.log`.
- Audit trail (per user/action): `logs/audit.log`.
- Background image: `assets/background.png` (changeable unless Safe Mode is on).
- Signing key (HMAC for slip authenticity): `data/signing.key` (auto-generated; protect/rotate if needed).

## Key features
- Security and auditability: fixed user set (Administrator, cashier1/2, auditor) with hashed passwords, optional PIN prompts, 3-attempt lockout, 20-minute inactivity logout, and per-user audit logging with tagged backups/logs.
- Payment integrity: cash-only flow that assigns a unique Slip ID, signs every record with user-prefixed HMAC, and produces both QR and PDF slips; verification works by Hall Roll or Slip ID plus signature.
- Durable data and recovery: SQLite-first storage with Excel import/export, signatures added before saving/exporting, automatic backup after each payment, and admin-PIN restore with Safe Mode to restrict visuals/external writes.
- Operations and reconciliation: Session Check, End the Session (closure report), outstanding alerts, signature coverage, recent payments, and mark-as-unpaid/correction with Status Note.
- Cashier-friendly UI: autocomplete search with paid/unpaid filters, keyboard shortcuts (Enter to search/confirm, Escape to close), inline/external PDF preview, optional QR decoding via pyzbar, toast notifications, and background selection when Safe Mode allows.

## User access (fixed accounts)
- Preconfigured users: `Administrator`, `cashier1`, `cashier2`, `auditor`.
- Credentials (passwords/PINs) Contact the Administrator.

## Slip Verification center
- Open via Tools -> Slip Verification or the home button.
- Enter a Slip ID (32 chars) or Hall Roll; optionally pick a QR image (auto-decoded when `pyzbar` is installed; otherwise the filename is used as a fallback for Hall Roll).
- The dialog shows record details and enables `Open PDF` when the slip is found.

## Backups and restore
- Auto: runs after each successful payment and includes `updated_data`, the newest slip + QR, and `logs/app.log`.
- Manual: Tools -> Create Backup Now.
- Restore: Tools -> Restore from Backup (Admin PIN required), then data reloads from the restored files.

## Support
Md Ishtiak Ahmed Sajib (CE-06)  
Phone: 01783889301  
Email: ishtiakahmedsajib@gmail.com
