# Repository Guidelines

## Project Structure & Module Organization
- Root `app.py` is the GUI/logic entry; packaged via `app.spec`. If you relocate it, update the `Analysis(['...'])` path in `app.spec` or regenerate with `pyi-makespec app.py`.
- Packaged artifacts live in `build/` (intermediate) and `dist/app/app.exe`.
- `data/` holds spreadsheets (e.g., `input_data(October25).xlsx`); keep inputs here.
- `qr_codes/` (PNG outputs) and `slips/` (PDF outputs) are generated artifacts; clean before release if size matters.
- `assets/` stores UI assets/icons (e.g., `BEC.ico`).
- `.venv/` is the local Python 3.13 environment; do not commit it.

## Build, Test, and Development Commands
- `.\\.venv\\Scripts\\activate` — activate the virtual environment for installs/runs.
- `python app.py` — run from source; ensure required data files are present.
- `pyinstaller app.spec` — rebuild the packaged executable from the spec.
- `pyi-makespec app.py` — regenerate `app.spec` if the entry script moves or datas/hidden imports change.
- `.\\dist\\app\\app.exe` — smoke-test the packaged output; verify it reads/writes the expected folders.

## Dependency & Packaging Updates
- Install new libraries inside the venv (`pip install <pkg>`); rerun `pyinstaller app.spec` so binaries include them.
- If data files or assets are required at runtime, add them to `datas` in `app.spec` (or pass `--add-data` when recreating the spec).
- After moving directories, adjust paths in scripts and packaging commands to match the new layout.

## Coding Style & Naming Conventions
- PEP 8: 4-space indentation; snake_case for functions/variables; CamelCase for classes; UPPER_SNAKE_CASE for constants.
- Use type hints on data/parsing helpers and file IO boundaries.
- Keep UI strings and file naming prefixes centralized in `app.py` for reuse; avoid duplicating patterns.
- Run formatters/linters if configured (e.g., `black`, `ruff`).

## Testing Guidelines
- No automated suite yet; add `pytest` tests under `tests/` named `test_*.py` when introduced.
- Cover data parsing and QR/PDF generation with fixtures under `tests/fixtures/`.
- Manual check: run `app.exe`, generate a sample QR and slip, confirm outputs land in `qr_codes/` and `slips/` with expected names.

## Commit & Pull Request Guidelines
- Commit messages: concise, imperative (e.g., "Add QR generation fallback"); reference issue IDs when relevant.
- PRs: describe the change, note impacted data files, include before/after screenshots for UI tweaks, and list executed build/test steps.
- Call out any manual steps (data refreshes, directory cleanups) needed after merge.
