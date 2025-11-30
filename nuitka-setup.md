# Nuitka build notes for BEC Pay

Nuitka compiles the app to C/C++; it usually starts faster than PyInstaller and can improve runtime speed. Keep the build onedir (no self-extract step) for quickest startup.

## Prerequisites (Windows)
- Python and `.venv` activated: `.\.venv\Scripts\activate`
- MSVC Build Tools (Desktop C++ workload) or full Visual Studio; ensure `cl.exe` is on PATH (start from a "Developer Command Prompt" if needed).
- Install build deps:
  ```powershell
  python -m pip install --upgrade pip wheel setuptools
  python -m pip install -U "https://github.com/Nuitka/Nuitka/archive/develop.zip"
  python -m pip install -U zstandard
  python -m pip install -r requirements.txt
  ```

## Build command (recommended, onedir)
Run from repo root:
```powershell
python -m nuitka app.py ^
  --standalone ^
  --assume-yes-for-downloads ^
  --enable-plugin=pyside6 ^
  --windows-disable-console ^
  --windows-icon-from-ico=assets/BEC.ico ^
  --nofollow-import-to=pytest ^
  --nofollow-import-to=pyinstaller ^
  --include-data-dir=assets=assets ^
  --include-data-dir=data=data ^
  --include-data-dir=qr_codes=qr_codes ^
  --include-data-dir=slips=slips ^
  --include-data-dir=logs=logs ^
  --output-dir=dist-nuitka
```

Notes:
- `assets` is required for the icon/backgrounds. Remove `data/qr_codes/slips/logs` includes if you prefer a clean install; the app recreates missing runtime directories.
- Pillow is handled by Nuitka package configuration; no explicit pillow plugin flag is available/needed.
- Keep `--standalone` (onedir) for faster start. Use `--onefile` only if distribution convenience outweighs startup speed.
- Add `--jobs=4` (or your CPU count) to parallelize, and `--lto=yes` if you want maximum optimization (slower build).

## Test the build
- Run `dist-nuitka\app.dist\app.exe` (or `app.onefile.exe` if you used `--onefile`).
- Ensure login, data load, PDF/QR flows work. Compare startup time against `python app.py`.

## Packaging with Inno Setup
- Point Inno Setup to the Nuitka output (`dist-nuitka\app.dist`) instead of the PyInstaller `dist` folder.
- Keep the same shortcuts/icon settings; no other script changes are required.
