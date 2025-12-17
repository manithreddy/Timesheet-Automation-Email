# Timesheet Automation Platform

Unified toolkit for collecting, validating, and archiving weekly timesheets and status reports. The system ingests email attachments or files dropped into a local inbox, enforces strict business rules (including client-name checks and signature validation), converts everything to PDF, and uploads the final assets to Box or Dropbox. A Tkinter desktop app and Streamlit dashboard provide operations visibility.

---

## 1. Key Features
- Dual storage support with runtime selection (Box or Dropbox).
- Email ingestion (IMAP) or filesystem drop-box processing.
- Deterministic PDF conversion for XLSX/DOCX/CSV inputs.
- Strict+LLM hybrid validation covering employee, client, week ending, hours, and signature.
- Intelligent employee name canonicalization with alias registry to avoid duplicate folders when a sender misspells their name.
- Detailed run logs, CSV reports, and rejection paths for auditing.
- Tkinter desktop launcher with credential management, provider token helpers, live log viewer, and report filters.
- Optional Streamlit dashboard (`dashboard.py`) for visualization.

---

## 2. Repository Layout

```
timesheet_automation.py        Core pipeline (ingest, validate, upload)
desktop_app.py                 Tkinter front-end for operators
dashboard.py                   Streamlit dashboard (optional)
timesheet_automation/          Runtime artifacts (logs, tmp, archives)
  logs/
  tmp/
dropbox_inbox/, dropbox_archive/    Local drop-box workflow
employee_aliases.json (optional)    Manual alias configuration
employee_registry.json (runtime)    Auto-generated canonical names
requirements.txt
config.env.example
INSTALLATION.md                 Legacy quick-start (kept for reference)
```

---

## 3. Prerequisites
- Windows/macOS/Linux with Python 3.9 or newer.
- IMAP mailbox (Gmail recommended) with an app password.
- Box developer token (short-lived) or Dropbox app-scoped access token, depending on storage provider.
- Microsoft C++ Build Tools (Windows) if building `pypdf` from source (usually resolved via wheels).

---

## 4. Setup

### 4.1 Clone and enter the project

```powershell
git clone <repo-url> "Timesheet Automation Email"
cd "Timesheet Automation Email"
```

### 4.2 Create and activate a virtual environment

```powershell
python -m venv .venv
& .\.venv\Scripts\Activate.ps1
```

```bash
python3 -m venv .venv
source .venv/bin/activate
```

### 4.3 Install dependencies

```bash
pip install -r requirements.txt
```

---

## 5. Configuration

The pipeline automatically reads `config.env` and `.env` (if present) before execution.

### 5.1 Create a config file

```powershell
copy config.env.example config.env   # Windows
cp config.env.example config.env     # macOS/Linux
```

### 5.2 Core variables

| Variable | Purpose | Sample |
| --- | --- | --- |
| `TS_EMAIL_USER` | IMAP username | `automation@company.com` |
| `TS_EMAIL_PASS` | IMAP app password | `abcd-efgh-ijkl-mnop` |
| `TS_IMAP_SERVER` | IMAP host | `imap.gmail.com` |
| `TS_IMAP_FOLDER` | Mailbox to scan | `INBOX` |
| `TS_DAYS_BACK` | Email lookback window | `7` |
| `TS_STORAGE_PROVIDER` | `BOX` or `DROPBOX` (desktop app sets this automatically) | `BOX` |
| `PIPELINE_SOURCE` | `EMAIL` or `DROPBOX` for ingestion mode | `EMAIL` |
| `TS_BASE_DIR` | Working directory root | `./timesheet_automation` |
| `TS_MIN_HOURS` / `TS_MAX_HOURS` | Hour validation bounds | `8` / `80` |
| `TS_SUBJECT_KEYWORD` | Keyword for subject parsing | `Timesheet` |

### 5.3 Storage-specific variables

| Provider | Variable | Description | Example |
| --- | --- | --- | --- |
| Box | `BOX_DEVELOPER_TOKEN` | Short-lived developer token | `abcd...` |
| Box | `TS_BOX_TIMESHEET_ROOT` | Destination folder root | `/Timesheet` |
| Box | `TS_BOX_STATUS_ROOT` | Status report root | `/Status_report` |
| Box | `TS_BOX_REJECTED_ROOT` | Rejected uploads root | `/Rejected` |
| Dropbox | `DROPBOX_ACCESS_TOKEN` | OAuth token with files.content.write | `sl.BC...` |
| Dropbox | `TS_DROPBOX_TIMESHEET_ROOT` | Destination folder root | `/Timesheet` |
| Dropbox | `TS_DROPBOX_STATUS_ROOT` | Status report root | `/Status_report` |
| Dropbox | `TS_DROPBOX_REJECTED_ROOT` | Rejected uploads root | `/Rejected` |
| Local drop-box | `TS_DROPBOX_INBOX` | Intake directory when `PIPELINE_SOURCE=DROPBOX` | `./dropbox_inbox` |
| Local drop-box | `TS_DROPBOX_ARCHIVE` | Archive directory after processing | `./dropbox_archive` |

### 5.4 Employee name normalization (optional)

- `TS_EMPLOYEE_ALIAS_FILE` (default `timesheet_automation/employee_aliases.json`): JSON object mapping canonical names to lists of aliases.
- `TS_EMPLOYEE_REGISTRY_FILE` (default `timesheet_automation/employee_registry.json`): Auto-generated JSON storing canonical names plus persisted aliases.

Example `employee_aliases.json`:

```json
{
  "Reddy Kongala": ["Reddy K.", "Reddi Kongala"],
  "Jane Doe": ["Jane D", "Jnae Doe"]
}
```

Aliases in this file always override fuzzy matching.

---

## 6. Obtaining API Tokens

- **Box:** use the developer console (`https://app.box.com/developers/console/app/2484220/configuration`) to generate a developer token. Tokens expire after 60 minutes; refresh as needed.
- **Dropbox:** create an app (Scoped Access, App folder) and grab the short-lived token from `https://www.dropbox.com/developers/apps/info/3bxvr56my7k3rgw#settings`. Ensure the `files.content.write` and `files.content.read` scopes are enabled.

The desktop app exposes provider-specific links beside the credential field for quick access.

---

## 7. Running the System

### 7.1 Command-line pipeline

```bash
python timesheet_automation.py
```

Behavior depends on `PIPELINE_SOURCE`:

- `EMAIL`: connects to IMAP, fetches the last `TS_DAYS_BACK` days, processes attachments, and uploads to the selected storage provider.
- `DROPBOX`: scans the local folder configured by `TS_DROPBOX_INBOX`, processes each file, archives it to `TS_DROPBOX_ARCHIVE`, and uploads the output.

### 7.2 Desktop operations console (`desktop_app.py`)

- Run `python desktop_app.py` (virtual environment activated).
- Provides fields for IMAP credentials, days-back, storage provider, and token entry.
- Displays a live status label, filtered report table (sourced from `logs/timesheet_report.csv`), and the most recent pipeline log contents.
- “Run Pipeline” executes the backend pipeline and refreshes the UI.

### 7.3 Streamlit dashboard (optional)

```bash
streamlit run dashboard.py
```

The dashboard reads `logs/timesheet_report.csv` and visualizes processing outcomes.

---

## 8. Validation Rules (Highlights)

- Document classification into `TIMESHEET` or `STATUS_REPORT` based on filename/text markers.
- A document is **valid** only when every required field passes its checks; otherwise it is rejected with detailed reasons.
- **Timesheet requirements:**
  - Employee name field present and non-placeholder.
  - Name matches the inferred employee (from filename/subject) after canonicalization.
  - Client name present and non-placeholder.
  - Week ending date present and formatted as `MM/DD/YY(YY)`.
  - Total billable hours present and between `TS_MIN_HOURS` and `TS_MAX_HOURS`.
  - Signature detected (line following “Signature” / “Employee Signature”).
- **Status report requirements:**
  - Employee name present and matching.
  - Client name present and non-placeholder.
  - Week ending date present and valid.
  - Total hours worked present and numeric within the same bounds.
- Any missing/invalid field triggers an `INVALID` outcome; non-timesheet/status documents return `SKIPPED` and are not uploaded.
- Hybrid validator uses deterministic Python extraction with optional LLM assistance (`hybrid_document_validator.py` if available). Fallback is `strict_document_validator.py`.

Rejected files are uploaded to the configured rejected root; diagnostic messages are stored in `timesheet_report.csv` and the pipeline log.

---

## 9. Employee Name Canonicalization

- Initial name is inferred from the filename or email subject.
- `canonicalize_employee_name` normalizes casing and spacing, then:
  1. Looks for an exact alias in `employee_aliases.json`.
  2. Performs fuzzy matching (`difflib.get_close_matches` with 0.90 cutoff) against stored canonical names.
  3. Treats the normalized value as a candidate when no match is found; the name is only committed once the document validates.
- After a TIMESHEET/STATUS_REPORT passes validation, the canonical name and observed aliases (filename, subject, document body) persist to `employee_registry.json`.
- Entries in `employee_aliases.json` are loaded after the registry and therefore override previously learned aliases when conflicts arise.
- Resulting canonical name drives folder creation, preventing path proliferation from typos.

To correct a mistaken canonical entry, edit `employee_registry.json` and optionally add explicit aliases before the next run.

---

## 10. Outputs and File Layout

- `timesheet_automation/logs/timesheet_pipeline.log`: chronological log for each run (mirrored in the desktop UI).
- `timesheet_automation/logs/timesheet_report.csv`: structured report consumed by UI and dashboards.
- `timesheet_automation/tmp/`: temporary conversion workspace (cleaned per run).
- `timesheet_automation/rejected/` + remote rejected root: copies of invalid documents.
- `dropbox_archive/` and `remote_archive/`: archives for drop-box and remote inbox workflows.
- Remote storage layout:

```
Timesheet/<EmployeeSlug>/Timesheet/<Year>/<Month>/week-<ISOWeek>/<employee_slug>_<weekEnding>.pdf
Status_report/<EmployeeSlug>/<Year>/<Month>/week-<ISOWeek>/<employee_slug>_<weekEnding>.pdf
```

The slug preserves the full employee identifier from the best available source (filename first, then document field, then canonical name), swapping non-alphanumeric characters for underscores; `Manith_reddy_kongala` stays intact in the folder structure.

---

## 11. Troubleshooting

- **Authentication errors:** regenerate IMAP or storage tokens; update the desktop app fields or env file.
- **Missing uploads:** ensure `TS_STORAGE_PROVIDER` matches the intended destination; inspect the pipeline log to confirm `storage=BOX` or `storage=DROPBOX`.
- **Dropbox App folder location:** uploads reside under `Dropbox/Apps/<App Name>/` when using an App Folder token.
- **Document rejected unexpectedly:** check `timesheet_report.csv` `reason_for_rejection` and the log; validate fields like week ending date, client name, or signature.
- **Fuzzy name mismatch:** add explicit aliases to `employee_aliases.json` to nail down the mapping.
- **Large log file:** rotate manually or archive as needed; the desktop app shows the last 400 lines by default.

---

## 12. Maintenance Tasks

- Review `employee_registry.json` periodically to merge or delete obsolete names.
- Update `employee_aliases.json` when onboarding new consultants or common typos emerge.
- Refresh Box developer tokens regularly (they expire every 60 minutes).
- Purge `dropbox_archive/` and `remote_archive/` on a schedule if space becomes an issue.
- Commit `config.env` and registry files with caution (they often contain secrets and should typically remain local/untracked).

---

## 13. Testing

- Run unit tests (subset available in `tests/`):

```bash
pytest
```

- Integration smoke test:
  1. Set `PIPELINE_SOURCE=DROPBOX`.
  2. Drop sample files into `dropbox_inbox/`.
  3. Run `python timesheet_automation.py` and verify `timesheet_report.csv` plus remote uploads.

---

## 14. Scheduling (Optional)

### Windows Task Scheduler
1. Create task → run whether user is logged on or not.
2. Program/script: `C:\path\to\repo\.venv\Scripts\python.exe`.
3. Arguments: `C:\path\to\repo\timesheet_automation.py`.
4. Start in: `C:\path\to\repo`.
5. Set up triggers (e.g., every weekday at 7 PM).

### macOS/Linux cron

```
0 7 * * 1-5 /path/to/repo/.venv/bin/python /path/to/repo/timesheet_automation.py
```

Load any required environment variables within the job (e.g., `source /path/to/config.env`).

---

## 15. Support Channels

- Check `logs/timesheet_pipeline.log` and the desktop app status for real-time diagnostics.
- For provider issues, consult Box or Dropbox developer dashboards to inspect recent API calls.
- For IMAP troubleshooting, enable less-secure app access or app passwords as required by the mail provider.

Happy automating!
