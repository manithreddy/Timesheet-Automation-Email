# Timesheet Automation – Deployment Dependencies

Use this checklist when moving the project to a fresh Windows host. It covers both Python packages and external tooling that the pipeline relies on.

## Operating System
- Windows 10/11 64-bit (current pipeline scripts assume Windows paths and PowerShell).

## Python Toolchain
- Install Python 3.11 or later (the reference environment uses 3.14.0 from `C:\Users\<user>\AppData\Local\Programs\Python\Python314`).
- Enable the "Add to PATH" option during installation so `python` and `pip` are available from PowerShell.
- (Optional) Install the "Desktop development with C++" workload or the Microsoft Visual C++ Redistributable if you plan to build native wheels; prebuilt wheels are available for the dependencies listed, so this is rarely required.

### Virtual Environment
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

### Python Packages
Install the base requirements from the project root:
```powershell
pip install --upgrade pip
pip install -r requirements.txt
```

The `requirements.txt` file includes:
- `pypdf`
- `openpyxl`
- `python-docx`
- `reportlab`
- `pillow`
- `lxml`
- `dropbox`
- `boxsdk`
- `pandas`
- `streamlit`
- `PyJWT[crypto]`

Additional packages you may need:
- `boxsdk[jwt]` – optional alias for installing Box JWT extras (`pip install "boxsdk[jwt]"`).
- `python-dotenv` – only needed if you prefer to load environment variables from `.env` files automatically.

## External Applications
These tools are used for document conversion and must be available on the host:

| Tool | Purpose | Notes |
|------|---------|-------|
| LibreOffice (fresh build) | Required for converting `.docx` / `.xlsx` into PDF | Install the standard LibreOffice distribution from [https://www.libreoffice.org](https://www.libreoffice.org). |
| `unoconv` | Headless bridge used by the pipeline to drive LibreOffice | Bundled with LibreOffice. Ensure `unoconv` (or `unoconv.py`) is reachable via `PATH`, or set `LIBREOFFICE_PROGRAM_DIR` to the LibreOffice `program` directory. |
|
After installing LibreOffice, verify the tooling with:
```powershell
soffice --headless --version
unoconv --version
```
If `unoconv` is not on `PATH`, point `LIBREOFFICE_PROGRAM_DIR` to the `program` folder (for example `C:\Program Files\LibreOffice\program`). The project also ships `deployment_checks.py`; run it to validate the conversion stack:
```powershell
python deployment_checks.py
```

## Configuration Files & Secrets
When moving to a new system, copy or recreate the following files:

| File | Description |
|------|-------------|
| `config.env` / `.env` | Stores environment variables referenced by `timesheet_automation.py`. See `config.env.example` for the required keys (IMAP credentials, Box/Dropbox tokens, etc.). |
| `timesheet_automation/VALID_SENDERS.csv` | Whitelisted sender email addresses. |
| `timesheet_automation/employee_registry.json` & `timesheet_automation/employee_aliases.json` | Optional caches/overrides for employee name canonicalization. |
| `timesheet_automation/submissions_index.csv` | Duplicate-detection ledger (optional; the pipeline regenerates the file if absent). |

## Optional Integrations
- **Box**: set `BOX_DEVELOPER_TOKEN` (or OAuth credentials) and ensure `TS_STORAGE_PROVIDER=BOX`. Install `boxsdk[jwt]` as noted above.
- **Dropbox**: set `DROPBOX_ACCESS_TOKEN` and ensure `TS_STORAGE_PROVIDER=DROPBOX` (default is Box).

## Running the Application
1. Activate the virtual environment.
2. Ensure configuration files are in place and environment variables loaded.
3. For CLI usage, run `python timesheet_automation.py` (uses email pipeline by default).
4. For the desktop UI, start `python desktop_app.py`.

Re-run `pip install -r requirements.txt` and `deployment_checks.py` whenever you upgrade LibreOffice or move to a new machine to confirm dependencies are satisfied.
