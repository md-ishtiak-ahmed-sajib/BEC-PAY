# Setup

Prepare the virtual environment and install dependencies from `requirements.txt`:

```powershell
python -m venv .venv
.\.venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
```

# What this app does (plain English)

- Looks up payment details from the Excel sheet in `data/` (it auto-picks the newest `input_data*.xlsx`).
- Lets you type a 6-digit Hall Roll to instantly see that person's dues, bill amount, and total payable.
- Generates a QR code and a printable PDF slip for each payment so receipts are consistent.
- Saves every QR image to `qr_codes/` and every slip PDF to `slips/` for easy sharing or printing.
- Keeps an `updated_data*.xlsx` file alongside your original sheet so you know who has already paid.

# Key features for everyday use

- Friendly search screen with big buttons and clear labels.
- One-click payment confirmation with an on-screen "Payment Done" badge.
- Built-in PDF preview (falls back to opening in your default viewer if the preview add-on is missing).
- Custom background image support (File -> Change Background).
- Quick keyboard flow: Enter searches, and Enter again confirms payment.
- Works offline once your Excel file is saved in `data/`.

# How to use it (step-by-step)

1) Put your Excel file in `data/` and name it like `input_data(October25).xlsx` (the app reads the newest one automatically).  
   - The sheet should have columns: `Name`, `Hall Roll` (6 digits), `Previous Due`, and `Bill Amount`.
2) Start the app (either double-click `dist/app/app.exe` if you have the packaged build, or run the commands below).
3) On the home screen, type the 6-digit Hall Roll and click **Find Slip**.
4) Review the details shown: bill month, previous due, bill amount, and total payable.
5) Click **Confirm Payment** to mark it as paid. The app will:
   - Save a QR code image to `qr_codes/<HallRoll>.png`.
   - Save the PDF slip to `slips/Slip_<HallRoll>_(BillMonth).pdf`.
   - Update `data/updated_data_(BillMonth).xlsx` with the status "Payment Done".
6) Use **View Full Payment Slip** to open the PDF, or **Back to Search** to look up another Hall Roll.
7) To use a different Excel file, go to File -> Load Excel Data. To change the wallpaper, use File -> Change Background.

# Why use it?

- Cuts down on manual mistakes; amounts, names, and dates are pulled straight from your Excel sheet.
- Every receipt looks the same and includes a QR code for quick verification.
- Keeps a separate status file so you never lose the original data.
- Faster front-desk workflow: type a roll number, confirm, print/share the slip.
- Easy to run on any Windows PC with Python or the packaged `.exe`.

# Run the app

With the virtual environment activated and required data/assets in place, start the GUI:

```powershell
.\.venv\Scripts\activate
python app.py
```
