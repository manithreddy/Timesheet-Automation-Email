"""Timesheet automation pipeline.

Steps handled:
- Pull email attachments over IMAP
- Validate content with Python/LLM hybrid rules
- Convert everything to PDF
- Organize outputs into Box folder hierarchies
- Record every action to a CSV report
"""

# TODO: GAP PLAN
# - [ ] Valid sender whitelist enforcement (Req 2.1)
# - [~] Mandatory field validation (Req 3.1) – missing Weekly Project Status & generic Date
# - [ ] Week ending date must not be future-dated (Req 3.2)
# - [x] Total hours numeric within limits (Req 3.3)
# - [ ] Duplicate submission check (Req 7.1)
# - [ ] Cross-document consistency (Req 7.2)
# - [~] PDF-only output (Req 4.1) – falls back to original on failure
# - [~] File naming convention (Req 5.1) – slug format differs from spec
# - [~] Folder structure (Req 5.2) – paths do not match spec
# - [~] Audit logging completeness (Req 6.1)
# - [~] Security guarantees (Req 2.2)

from __future__ import annotations

import csv
import json
import imaplib
import os
import re
import shutil
import subprocess
import sys
from datetime import date, datetime, timedelta
from email import message_from_bytes
from email.header import decode_header
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple
from uuid import uuid4

from difflib import get_close_matches

from openpyxl import Workbook, load_workbook
from pypdf import PdfReader
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle
try:
    from boxsdk import Client, OAuth2
    from boxsdk.exception import BoxAPIException
except ImportError:  # pragma: no cover - Box optional until configured
    Client = None  # type: ignore
    OAuth2 = None  # type: ignore
    BoxAPIException = None  # type: ignore

try:
    import dropbox
    from dropbox.exceptions import ApiError as DropboxApiError
    from dropbox.files import UploadWriteFailed, WriteMode
except ImportError:  # pragma: no cover - Dropbox optional until configured
    dropbox = None  # type: ignore
    DropboxApiError = None  # type: ignore
    UploadWriteFailed = None  # type: ignore
    WriteMode = None  # type: ignore

from deployment_checks import discover_tooling_fingerprint, run_checks


def _load_env_files() -> None:
    """Populate os.environ from config.env/.env if present."""
    for candidate in ("config.env", ".env"):
        env_path = Path(candidate)
        if not env_path.exists():
            continue
        for raw_line in env_path.read_text(encoding="utf-8").splitlines():
            line = raw_line.strip()
            if not line or line.startswith("#"):
                continue
            if "=" not in line:
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip()
            if key and key not in os.environ:
                os.environ[key] = value


_load_env_files()



IMAP_SERVER = os.getenv("TS_IMAP_SERVER", "imap.gmail.com")
EMAIL_USER = os.getenv("TS_EMAIL_USER", "")
EMAIL_PASS = os.getenv("TS_EMAIL_PASS", "")
IMAP_FOLDER = os.getenv("TS_IMAP_FOLDER", "INBOX")
DAYS_BACK = int(os.getenv("TS_DAYS_BACK", "7"))

BASE_DIR = Path(os.getenv("TS_BASE_DIR", "./timesheet_automation")).resolve()
TEMP_DIR = BASE_DIR / "tmp"
REJECTED_DIR = BASE_DIR / "rejected"
LOG_DIR = BASE_DIR / "logs"
LOG_FILE = LOG_DIR / "timesheet_pipeline.log"
REPORT_FILE = LOG_DIR / "timesheet_report.csv"
TOOLING_STATE_FILE = LOG_DIR / "conversion_tooling_state.json"

BOX_DEVELOPER_TOKEN = os.getenv("BOX_DEVELOPER_TOKEN", os.getenv("DROPBOX_ACCESS_TOKEN", "")).strip()
DEFAULT_REMOTE_BASE = "/Timesheet_Status_report_auto"
BOX_BASE_ROOT_RAW = os.getenv("TS_BOX_BASE_ROOT", os.getenv("TS_DROPBOX_BASE_ROOT", DEFAULT_REMOTE_BASE))
BOX_TIMESHEET_ROOT_RAW = os.getenv("TS_BOX_TIMESHEET_ROOT", BOX_BASE_ROOT_RAW)
BOX_STATUS_ROOT_RAW = os.getenv("TS_BOX_STATUS_ROOT", BOX_BASE_ROOT_RAW)
BOX_REJECTED_ROOT_RAW = os.getenv("TS_BOX_REJECTED_ROOT", os.getenv("TS_DROPBOX_REJECTED_ROOT", "/Rejected"))
BOX_LOG_ROOT_RAW = os.getenv("TS_BOX_LOG_ROOT", "/logs")
DROPBOX_ACCESS_TOKEN = os.getenv("DROPBOX_ACCESS_TOKEN", "").strip()
DROPBOX_BASE_ROOT_RAW = os.getenv("TS_DROPBOX_BASE_ROOT", DEFAULT_REMOTE_BASE)
DROPBOX_TIMESHEET_ROOT_RAW = os.getenv("TS_DROPBOX_TIMESHEET_ROOT", DROPBOX_BASE_ROOT_RAW)
DROPBOX_STATUS_ROOT_RAW = os.getenv("TS_DROPBOX_STATUS_ROOT", DROPBOX_BASE_ROOT_RAW)
DROPBOX_REJECTED_ROOT_RAW = os.getenv("TS_DROPBOX_REJECTED_ROOT", "/Rejected")
DROPBOX_LOG_ROOT_RAW = os.getenv("TS_DROPBOX_LOG_ROOT", "/logs")
REMOTE_INBOX_ROOT = Path(os.getenv("TS_BOX_INBOX", os.getenv("TS_DROPBOX_INBOX", "./remote_inbox"))).resolve()
REMOTE_ARCHIVE_ROOT = Path(os.getenv("TS_BOX_ARCHIVE", os.getenv("TS_DROPBOX_ARCHIVE", "./remote_archive"))).resolve()

MIN_HOURS = float(os.getenv("TS_MIN_HOURS", "8"))
MAX_HOURS = float(os.getenv("TS_MAX_HOURS", "80"))
SUBJECT_KEYWORD = os.getenv("TS_SUBJECT_KEYWORD", "Timesheet")

REPORT_HEADERS = [
    "timestamp",
    "filename",
    "employee_name",
    "doc_type",
    "week_ending_date",
    "file_type",
    "status",
    "validation_message",
    "destination",
    "reason_for_rejection",
    "email_sender",
    "total_hours",
]

SUPPORTED_SUFFIXES = {".pdf", ".doc", ".docx", ".xlsx", ".csv"}

VALID_SENDERS_FILE = Path(
    os.getenv("TS_VALID_SENDERS_FILE", str(BASE_DIR / "VALID_SENDERS.csv"))
).resolve()
EMPLOYEE_REGISTRY_FILE = Path(
    os.getenv("TS_EMPLOYEE_REGISTRY_FILE", str(BASE_DIR / "employee_registry.json"))
).resolve()
EMPLOYEE_ALIASES_FILE = Path(
    os.getenv("TS_EMPLOYEE_ALIAS_FILE", str(BASE_DIR / "employee_aliases.json"))
).resolve()
SUBMISSION_INDEX_FILE = Path(
    os.getenv("TS_SUBMISSION_INDEX_FILE", str(BASE_DIR / "submissions_index.csv"))
).resolve()

_VALID_SENDER_CACHE: Optional[Set[str]] = None
_VALID_SENDER_WARNING_EMITTED = False
_REGISTRY_DIRTY = False
_REGISTRY_IMMUTABLE = False
ALIASES_BY_CANONICAL: Dict[str, Set[str]] = {}
EMPLOYEE_ALIAS_LOOKUP: Dict[str, str] = {}
EMPLOYEE_CANONICAL_KEYS: Dict[str, str] = {}
_SUBMISSION_CACHE: Optional[List[Dict[str, Any]]] = None

_NAME_STOP_WORDS = {
    "timesheet",
    "status",
    "report",
    "week",
    "ending",
    "for",
    "employee",
    "name",
    "sheet",
    "client",
    "submission",
    "copy",
    "invalid",
    "valid",
}

_CLIENT_FALLBACK_EXCLUSIONS = {
    "actual",
    "billable",
    "work",
    "total",
    "hours",
    "approved",
    "signature",
    "manager",
    "week",
    "ending",
    "vacation",
    "illness",
    "holidays",
    "other",
    "mon",
    "tue",
    "wed",
    "thu",
    "fri",
    "sat",
    "sun",
}


def _alias_key(value: str) -> str:
    cleaned = re.sub(r"[^a-z]", "", (value or "").lower())
    return cleaned


def _normalized_display_name(value: str) -> str:
    if not value:
        return ""
    collapsed = re.sub(r"\s+", " ", value).strip()
    return collapsed.title()


def _register_canonical_name(name: str, mark_dirty: bool = False) -> None:
    global _REGISTRY_DIRTY
    display = _normalized_display_name(name)
    if not display:
        return
    key = _alias_key(display)
    if not key:
        return
    existing = display in ALIASES_BY_CANONICAL
    if _REGISTRY_IMMUTABLE and not existing:
        return
    ALIASES_BY_CANONICAL.setdefault(display, set()).add(display)
    EMPLOYEE_ALIAS_LOOKUP[key] = display
    EMPLOYEE_CANONICAL_KEYS[key] = display
    if mark_dirty and not _REGISTRY_IMMUTABLE:
        _REGISTRY_DIRTY = True


def _register_alias(canonical: str, alias: str, mark_dirty: bool = False) -> None:
    global _REGISTRY_DIRTY
    canonical_display = _normalized_display_name(canonical)
    alias_display = _normalized_display_name(alias)
    if not canonical_display or not alias_display or alias_display == "Unknown":
        return
    _register_canonical_name(canonical_display, mark_dirty=mark_dirty)
    key = _alias_key(alias_display)
    if not key:
        return
    existing = alias_display in ALIASES_BY_CANONICAL.get(canonical_display, set())
    if _REGISTRY_IMMUTABLE and not existing:
        return
    ALIASES_BY_CANONICAL.setdefault(canonical_display, set()).add(alias_display)
    EMPLOYEE_ALIAS_LOOKUP[key] = canonical_display
    if mark_dirty and not _REGISTRY_IMMUTABLE:
        _REGISTRY_DIRTY = True


def _load_employee_registry() -> None:
    global ALIASES_BY_CANONICAL, EMPLOYEE_ALIAS_LOOKUP, EMPLOYEE_CANONICAL_KEYS, _REGISTRY_DIRTY, _REGISTRY_IMMUTABLE
    _REGISTRY_IMMUTABLE = False
    ALIASES_BY_CANONICAL = {}
    EMPLOYEE_ALIAS_LOOKUP = {}
    EMPLOYEE_CANONICAL_KEYS = {}
    if not EMPLOYEE_REGISTRY_FILE.exists():
        _REGISTRY_DIRTY = False
        _REGISTRY_IMMUTABLE = True
        return
    try:
        payload = json.loads(EMPLOYEE_REGISTRY_FILE.read_text(encoding="utf-8"))
    except Exception as exc:
        print(f"[WARN] Unable to read employee registry {EMPLOYEE_REGISTRY_FILE}: {exc}")
        _REGISTRY_DIRTY = False
        return
    canonical_names = payload.get("canonical_names", [])
    if isinstance(canonical_names, list):
        for name in canonical_names:
            if isinstance(name, str):
                _register_canonical_name(name, mark_dirty=False)
    alias_map = payload.get("aliases", {})
    if isinstance(alias_map, dict):
        for canonical, aliases in alias_map.items():
            canonical_display = _normalized_display_name(canonical)
            if not canonical_display:
                continue
            _register_canonical_name(canonical_display, mark_dirty=False)
            if isinstance(aliases, list):
                for alias in aliases:
                    if isinstance(alias, str):
                        _register_alias(canonical_display, alias, mark_dirty=False)
            elif isinstance(aliases, str):
                _register_alias(canonical_display, aliases, mark_dirty=False)
            elif isinstance(aliases, dict):
                for alias_key in aliases.keys():
                    if isinstance(alias_key, str):
                        _register_alias(canonical_display, alias_key, mark_dirty=False)
    _REGISTRY_DIRTY = False
    _REGISTRY_IMMUTABLE = True


def _load_employee_aliases() -> None:
    global _REGISTRY_IMMUTABLE
    original_state = _REGISTRY_IMMUTABLE
    _REGISTRY_IMMUTABLE = False
    if not EMPLOYEE_ALIASES_FILE.exists():
        _REGISTRY_IMMUTABLE = original_state or True
        return
    try:
        payload = json.loads(EMPLOYEE_ALIASES_FILE.read_text(encoding="utf-8"))
    except Exception as exc:
        print(f"[WARN] Unable to read employee aliases {EMPLOYEE_ALIASES_FILE}: {exc}")
        return
    if not isinstance(payload, dict):
        return
    for canonical, alias_values in payload.items():
        canonical_display = _normalized_display_name(canonical)
        if not canonical_display:
            continue
        _register_canonical_name(canonical_display, mark_dirty=False)
        if isinstance(alias_values, list):
            for alias in alias_values:
                if isinstance(alias, str):
                    _register_alias(canonical_display, alias, mark_dirty=False)
        elif isinstance(alias_values, str):
            _register_alias(canonical_display, alias_values, mark_dirty=False)
        elif isinstance(alias_values, dict):
            for alias_key in alias_values.keys():
                if isinstance(alias_key, str):
                    _register_alias(canonical_display, alias_key, mark_dirty=False)
    _REGISTRY_IMMUTABLE = True


def _persist_employee_registry() -> None:
    global _REGISTRY_DIRTY
    if _REGISTRY_IMMUTABLE or not _REGISTRY_DIRTY:
        return
    try:
        EMPLOYEE_REGISTRY_FILE.parent.mkdir(parents=True, exist_ok=True)
        canonical_names = sorted(ALIASES_BY_CANONICAL.keys())
        alias_payload = {}
        for canonical, alias_set in sorted(ALIASES_BY_CANONICAL.items()):
            extras = sorted(alias for alias in alias_set if alias != canonical)
            if extras:
                alias_payload[canonical] = extras
        payload = {
            "canonical_names": canonical_names,
            "aliases": alias_payload,
        }
        EMPLOYEE_REGISTRY_FILE.write_text(json.dumps(payload, indent=2), encoding="utf-8")
        _REGISTRY_DIRTY = False
    except OSError as exc:
        print(f"[WARN] Unable to write employee registry {EMPLOYEE_REGISTRY_FILE}: {exc}")


_load_employee_registry()
_load_employee_aliases()


def load_valid_senders() -> Set[str]:
    """Load the sender whitelist from VALID_SENDERS.CSV or env (Req 2.1)."""
    global _VALID_SENDER_CACHE
    if _VALID_SENDER_CACHE is not None:
        return _VALID_SENDER_CACHE
    senders: Set[str] = set()
    env_value = os.getenv("VALID_SENDERS", "")
    if env_value:
        for candidate in re.split(r"[;,]", env_value):
            email = candidate.strip().casefold()
            if email:
                senders.add(email)
    if VALID_SENDERS_FILE.exists():
        try:
            with VALID_SENDERS_FILE.open("r", encoding="utf-8") as fh:
                reader = csv.reader(fh)
                for row in reader:
                    for cell in row:
                        email = (cell or "").strip().casefold()
                        if not email or email.startswith("#"):
                            continue
                        senders.add(email)
        except OSError as exc:
            print(f"[WARN] Unable to read valid sender list {VALID_SENDERS_FILE}: {exc}")
    _VALID_SENDER_CACHE = senders
    return senders


def is_sender_allowed(sender_email: str) -> bool:
    """Check if the sender passes the whitelist (Req 2.1 / Req 2.2)."""
    global _VALID_SENDER_WARNING_EMITTED
    email = (sender_email or "").strip().casefold()
    if not email:
        return False
    allowed = load_valid_senders()
    if not allowed:
        if not _VALID_SENDER_WARNING_EMITTED:
            log("Valid sender whitelist empty; allowing all senders (configure VALID_SENDERS.CSV)", "WARN")
            _VALID_SENDER_WARNING_EMITTED = True
        return True
    return email in allowed


def _normalize_box_path(path: str) -> str:
    if not path:
        return "/"
    path = path.replace("\\", "/")
    if not path.startswith("/"):
        path = f"/{path}"
    while "//" in path:
        path = path.replace("//", "/")
    return path.rstrip("/") or "/"


BOX_BASE_ROOT = _normalize_box_path(BOX_BASE_ROOT_RAW)
BOX_TIMESHEET_ROOT = _normalize_box_path(BOX_TIMESHEET_ROOT_RAW)
BOX_STATUS_ROOT = _normalize_box_path(BOX_STATUS_ROOT_RAW)
BOX_REJECTED_ROOT = _normalize_box_path(BOX_REJECTED_ROOT_RAW)
BOX_LOG_ROOT = _normalize_box_path(BOX_LOG_ROOT_RAW)


def _normalize_dropbox_path(path: str) -> str:
    if not path:
        return "/"
    path = path.replace("\\", "/")
    if not path.startswith("/"):
        path = f"/{path}"
    while "//" in path:
        path = path.replace("//", "/")
    return path.rstrip("/") or "/"


DROPBOX_BASE_ROOT = _normalize_dropbox_path(DROPBOX_BASE_ROOT_RAW)
DROPBOX_TIMESHEET_ROOT = _normalize_dropbox_path(DROPBOX_TIMESHEET_ROOT_RAW)
DROPBOX_STATUS_ROOT = _normalize_dropbox_path(DROPBOX_STATUS_ROOT_RAW)
DROPBOX_REJECTED_ROOT = _normalize_dropbox_path(DROPBOX_REJECTED_ROOT_RAW)
DROPBOX_LOG_ROOT = _normalize_dropbox_path(DROPBOX_LOG_ROOT_RAW)

_box_client: Optional[Client] = None
BOX_FOLDER_CACHE: Dict[str, str] = {"/": "0"}


def _extract_box_conflict_id(exc: BoxAPIException, expected_type: str) -> Optional[str]:
    context = getattr(exc, "context_info", {}) or {}
    conflicts = context.get("conflicts")
    if isinstance(conflicts, dict):
        if conflicts.get("type") == expected_type:
            return conflicts.get("id")
        return None
    if isinstance(conflicts, list):
        for conflict in conflicts:
            if isinstance(conflict, dict) and conflict.get("type") == expected_type:
                return conflict.get("id")
    return None


def get_box_client() -> Client:
    if Client is None or OAuth2 is None:
        raise RuntimeError("boxsdk package not installed. Run 'pip install boxsdk'.")
    if not BOX_DEVELOPER_TOKEN:
        raise RuntimeError("BOX_DEVELOPER_TOKEN environment variable is required for Box operations.")
    global _box_client
    if _box_client is None:
        oauth = OAuth2(client_id=None, client_secret=None, access_token=BOX_DEVELOPER_TOKEN)
        _box_client = Client(oauth)
    return _box_client


def ensure_box_folder(path: str) -> str:
    path = _normalize_box_path(path)
    if path in BOX_FOLDER_CACHE:
        return BOX_FOLDER_CACHE[path]
    client = get_box_client()
    segments = [segment for segment in path.split("/") if segment]
    parent_id = "0"
    current = ""
    for segment in segments:
        current += f"/{segment}"
        cached_id = BOX_FOLDER_CACHE.get(current)
        if cached_id:
            parent_id = cached_id
            continue
        folder_id: Optional[str] = None
        try:
            items = client.folder(parent_id).get_items(limit=1000)
            for item in items:
                if item.type == "folder" and item.name == segment:
                    folder_id = item.id
                    break
        except Exception as exc:  # pragma: no cover - defensive logging
            log(f"Failed to list Box folder '{current}' ({exc})", "WARN")
        if folder_id is None:
            try:
                folder_id = client.folder(parent_id).create_subfolder(segment).id
            except BoxAPIException as exc:  # pragma: no cover - Box conflict recovery
                if getattr(exc, "code", "") == "item_name_in_use":
                    conflict_id = _extract_box_conflict_id(exc, "folder")
                    if conflict_id:
                        folder_id = conflict_id
                    if not folder_id:
                        try:
                            items = client.folder(parent_id).get_items(limit=1000)
                            for item in items:
                                if item.type == "folder" and item.name == segment:
                                    folder_id = item.id
                                    break
                        except Exception:
                            pass
                if not folder_id:
                    raise RuntimeError(f"Unable to create Box folder '{current}': {exc}") from exc
            except Exception as exc:  # pragma: no cover - fallback retry cache
                raise RuntimeError(f"Unable to create Box folder '{current}': {exc}") from exc
        BOX_FOLDER_CACHE[current] = folder_id
        parent_id = folder_id
    BOX_FOLDER_CACHE[path] = parent_id
    return parent_id


def ensure_unique_box_filename(parent_id: str, filename: str) -> str:
    client = get_box_client()
    base, ext = os.path.splitext(filename)
    existing_names = set()
    try:
        items = client.folder(parent_id).get_items(limit=1000)
        existing_names = {item.name for item in items if item.type == "file"}
    except Exception as exc:  # pragma: no cover - defensive logging
        log(f"Failed to inspect Box folder for duplicates ({exc})", "WARN")
    if filename not in existing_names:
        return filename
    counter = 1
    while True:
        suffix = datetime.now().strftime("_%H%M%S") if counter == 1 else f"_{counter}"
        candidate = f"{base}{suffix}{ext}"
        if candidate not in existing_names:
            return candidate
        existing_names.add(candidate)
        counter += 1


def upload_file_to_box(local_path: Path, box_path: str) -> str:
    box_path = _normalize_box_path(box_path)
    segments = [segment for segment in box_path.split("/") if segment]
    if not segments:
        raise ValueError("Box path must include a filename")
    *folder_segments, file_name = segments
    folder_path = "/" + "/".join(folder_segments) if folder_segments else "/"
    parent_id = ensure_box_folder(folder_path)
    unique_name = ensure_unique_box_filename(parent_id, file_name)
    client = get_box_client()
    uploaded = None
    try:
        with local_path.open("rb") as fh:
            try:
                uploaded = client.folder(parent_id).upload_stream(fh, unique_name)
            except BoxAPIException as exc:  # pragma: no cover - Box SDK specific
                if getattr(exc, "code", "") == "item_name_in_use":
                    conflict_id = _extract_box_conflict_id(exc, "file")
                    if conflict_id:
                        fh.seek(0)
                        uploaded = client.file(conflict_id).update_contents_with_stream(fh)
                    else:
                        raise RuntimeError(f"Box upload failed for '{box_path}': {exc}") from exc
                else:
                    raise RuntimeError(f"Box upload failed for '{box_path}': {exc}") from exc
    except Exception as exc:  # pragma: no cover - general fallback
        raise RuntimeError(f"Unexpected error uploading '{box_path}' to Box: {exc}") from exc
    if uploaded is None:
        raise RuntimeError(f"Box upload returned no file reference for '{box_path}'")
    final_path = f"{folder_path.rstrip('/')}/{uploaded.name}" if folder_segments else f"/{uploaded.name}"
    return _normalize_box_path(final_path)


_dropbox_client: Optional[dropbox.Dropbox] = None


def get_dropbox_client() -> "dropbox.Dropbox":
    if dropbox is None:
        raise RuntimeError("dropbox package not installed. Run 'pip install dropbox'.")
    if not DROPBOX_ACCESS_TOKEN:
        raise RuntimeError("DROPBOX_ACCESS_TOKEN environment variable is required for Dropbox operations.")
    global _dropbox_client
    if _dropbox_client is None:
        _dropbox_client = dropbox.Dropbox(DROPBOX_ACCESS_TOKEN)
    return _dropbox_client


def ensure_dropbox_folder(path: str) -> None:
    path = _normalize_dropbox_path(path)
    if path == "/":
        return
    client = get_dropbox_client()
    segments = [segment for segment in path.split("/") if segment]
    current = ""
    for segment in segments:
        current += f"/{segment}"
        try:
            client.files_get_metadata(current)
        except DropboxApiError as exc:  # pragma: no cover - defensive logging
            if exc.error.is_path() and exc.error.get_path().is_not_found():
                try:
                    client.files_create_folder_v2(current)
                except DropboxApiError as create_exc:  # pragma: no cover - defensive logging
                    if (
                        create_exc.error.is_path()
                        and create_exc.error.get_path().is_conflict()
                    ):
                        continue
                    raise RuntimeError(f"Unable to create Dropbox folder '{current}': {create_exc}") from create_exc
            else:
                raise RuntimeError(f"Unable to access Dropbox folder '{current}': {exc}") from exc


def upload_file_to_dropbox(local_path: Path, dropbox_path: str) -> str:
    dropbox_path = _normalize_dropbox_path(dropbox_path)
    segments = [segment for segment in dropbox_path.split("/") if segment]
    if not segments:
        raise ValueError("Dropbox path must include a filename")
    *folder_segments, file_name = segments
    folder_path = "/" + "/".join(folder_segments) if folder_segments else "/"
    ensure_dropbox_folder(folder_path)
    data = local_path.read_bytes()
    client = get_dropbox_client()
    base_name, ext = os.path.splitext(file_name)
    attempt = 0
    while True:
        candidate_name = file_name if attempt == 0 else f"{base_name}_{datetime.now().strftime('%H%M%S') if attempt == 1 else attempt}{ext}"
        if folder_path == "/":
            target_path = f"/{candidate_name}"
        else:
            target_path = f"{folder_path.rstrip('/')}/{candidate_name}"
        try:
            client.files_upload(data, target_path, mode=WriteMode.add, autorename=False, mute=True)
            return _normalize_dropbox_path(target_path)
        except DropboxApiError as exc:  # pragma: no cover - Dropbox SDK specific
            if exc.error.is_path():
                path_error = exc.error.get_path()
                reason = getattr(path_error, "reason", None)
                if reason is None and UploadWriteFailed is not None and isinstance(path_error, UploadWriteFailed):
                    reason = path_error.reason
                if reason is not None and hasattr(reason, "is_conflict") and reason.is_conflict():
                    attempt += 1
                    if attempt > 20:
                        raise RuntimeError(
                            f"Unable to resolve name conflict for '{dropbox_path}' in Dropbox"
                        ) from exc
                    continue
            raise RuntimeError(f"Dropbox upload failed for '{dropbox_path}': {exc}") from exc


SUPPORTED_STORAGE_PROVIDERS = {"BOX", "DROPBOX"}
_storage_env = os.getenv("TS_STORAGE_PROVIDER", "BOX").upper()
if _storage_env not in SUPPORTED_STORAGE_PROVIDERS:
    print(f"[WARN] Unknown TS_STORAGE_PROVIDER '{_storage_env}', defaulting to BOX")
    _storage_env = "BOX"
STORAGE_PROVIDER = _storage_env

if STORAGE_PROVIDER == "BOX":
    REMOTE_BASE_ROOT = BOX_BASE_ROOT
    REMOTE_TIMESHEET_ROOT = BOX_TIMESHEET_ROOT
    REMOTE_STATUS_ROOT = BOX_STATUS_ROOT
    REMOTE_REJECTED_ROOT = BOX_REJECTED_ROOT
    REMOTE_LOG_ROOT = BOX_LOG_ROOT
else:
    REMOTE_BASE_ROOT = DROPBOX_BASE_ROOT
    REMOTE_TIMESHEET_ROOT = DROPBOX_TIMESHEET_ROOT
    REMOTE_STATUS_ROOT = DROPBOX_STATUS_ROOT
    REMOTE_REJECTED_ROOT = DROPBOX_REJECTED_ROOT
    REMOTE_LOG_ROOT = DROPBOX_LOG_ROOT


def normalize_remote_path(path: str) -> str:
    return _normalize_box_path(path) if STORAGE_PROVIDER == "BOX" else _normalize_dropbox_path(path)


def ensure_remote_folder(path: str) -> None:
    if STORAGE_PROVIDER == "BOX":
        ensure_box_folder(path)
    else:
        ensure_dropbox_folder(path)


def upload_file_to_remote(local_path: Path, remote_path: str) -> str:
    if STORAGE_PROVIDER == "BOX":
        return upload_file_to_box(local_path, remote_path)
    return upload_file_to_dropbox(local_path, remote_path)


def ensure_directories() -> None:
    for directory in [TEMP_DIR, REJECTED_DIR, LOG_DIR, REMOTE_INBOX_ROOT, REMOTE_ARCHIVE_ROOT]:
        directory.mkdir(parents=True, exist_ok=True)


def reset_log_file() -> None:
    ensure_directories()
    try:
        LOG_FILE.unlink(missing_ok=True)
    except OSError as exc:
        print(f"[WARN] Unable to reset log file: {exc}")


def log(message: str, level: str = "INFO") -> None:
    ensure_directories()
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{now}] {level.upper():5} {message}"
    print(line)
    with LOG_FILE.open("a", encoding="utf-8") as fh:
        fh.write(line + "\n")


def ensure_conversion_tooling_ready(force: bool = False) -> None:
    """Run deployment readiness checks when tooling locations change."""
    ensure_directories()
    fingerprint = discover_tooling_fingerprint()
    cached: Dict[str, Any] = {}
    if TOOLING_STATE_FILE.exists():
        try:
            cached = json.loads(TOOLING_STATE_FILE.read_text(encoding="utf-8"))
        except Exception as exc:
            log(f"Unable to read tooling cache: {exc}", "WARN")
            cached = {}
    previous = cached.get("fingerprint") if isinstance(cached, dict) else None
    if force or previous != fingerprint:
        passed, results = run_checks()
        if not passed:
            issues = "; ".join(
                f"{name}: {detail}" for name, status, detail in results if not status
            )
            raise RuntimeError(f"Deployment readiness checks failed: {issues}")
        payload = {
            "fingerprint": fingerprint,
            "checked_at": datetime.now().isoformat(),
            "results": [
                {"name": name, "status": "OK" if status else "FAIL", "detail": detail}
                for name, status, detail in results
            ],
        }
        try:
            TOOLING_STATE_FILE.write_text(json.dumps(payload, indent=2), encoding="utf-8")
        except OSError as exc:
            log(f"Unable to write tooling cache: {exc}", "WARN")
        log("Deployment readiness checks refreshed", "INFO")


def decode_str(value: Optional[str]) -> str:
    if not value:
        return ""
    decoded, charset = decode_header(value)[0]
    if isinstance(decoded, bytes):
        try:
            return decoded.decode(charset or "utf-8", errors="ignore")
        except (LookupError, TypeError):
            return decoded.decode("utf-8", errors="ignore")
    return decoded


def get_since_date_string(days_back: int) -> str:
    since_date = datetime.now() - timedelta(days=days_back)
    return since_date.strftime("%d-%b-%Y")


def normalize_name(name: str) -> List[str]:
    tokens = re.findall(r"[a-zA-Z']+", name or "")
    return [token.lower() for token in tokens if token.lower() not in _NAME_STOP_WORDS]


def employee_name_matches(expected: str, document_value: str) -> bool:
    if not expected or expected.strip().lower() == "unknown":
        return True
    exp_tokens_set = set(normalize_name(expected))
    doc_tokens_set = set(normalize_name(document_value))
    if not exp_tokens_set:
        return True
    if not doc_tokens_set:
        return True
    if exp_tokens_set.issubset(doc_tokens_set) or doc_tokens_set.issubset(exp_tokens_set):
        return True
    if len(exp_tokens_set.intersection(doc_tokens_set)) >= 2:
        return True
    return False


def extract_employee_name_from_filename(filename: str) -> str:
    name_part = Path(filename or "").stem
    for sep in ["_", "-", "."]:
        name_part = name_part.replace(sep, " ")
    tokens = name_part.split()
    ignore = {
        "timesheet",
        "status",
        "report",
        "week",
        "ending",
        "we",
        "ts",
        "sr",
        "sheet",
        "client",
        "name",
        "for",
        "employee",
        "pdf",
        "xlsx",
        "doc",
        "docx",
        "csv",
    }
    months = {"jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"}
    filtered: List[str] = []
    for token in tokens:
        alpha = re.sub(r"[^A-Za-z]", "", token)
        if not alpha:
            continue
        low = alpha.lower()
        if low in ignore or low in months:
            continue
        if any(ch.isdigit() for ch in token):
            continue
        if re.fullmatch(r"\d+(st|nd|rd|th)", low):
            continue
        filtered.append(alpha)
    if filtered:
        return _normalized_display_name(" ".join(filtered[:3]))
    return "Unknown"


def extract_employee_name_from_subject(subject: str) -> str:
    subject = subject or ""
    parts = [segment.strip() for segment in subject.split("-")]
    if len(parts) >= 2 and parts[0].lower().startswith(SUBJECT_KEYWORD.lower()):
        return parts[1]
    return "Unknown"


def canonicalize_employee_name(raw_name: str) -> Tuple[str, bool]:
    display = _normalized_display_name(raw_name)
    if not display:
        return "Unknown", False
    key = _alias_key(display)
    canonical = EMPLOYEE_ALIAS_LOOKUP.get(key)
    if canonical:
        return canonical, True
    if EMPLOYEE_CANONICAL_KEYS:
        candidates = get_close_matches(key, list(EMPLOYEE_CANONICAL_KEYS.keys()), n=1, cutoff=0.9)
        if candidates:
            canonical_name = EMPLOYEE_CANONICAL_KEYS[candidates[0]]
            return canonical_name, True
    return display, False


def register_employee_aliases(canonical: str, *aliases: str) -> None:
    canonical_display = _normalized_display_name(canonical)
    if not canonical_display or canonical_display == "Unknown":
        return
    _register_canonical_name(canonical_display, mark_dirty=True)
    for alias in aliases:
        alias_display = _normalized_display_name(alias)
        if not alias_display or alias_display == "Unknown":
            continue
        if alias_display == canonical_display:
            continue
        _register_alias(canonical_display, alias_display, mark_dirty=True)


def _clean_name_tokens(value: str) -> List[str]:
    display = _normalized_display_name(value)
    if not display:
        return []
    cleaned: List[str] = []
    for token in display.split():
        stripped = re.sub(r"[^A-Za-z0-9]", "", token)
        if not stripped:
            continue
        lowered = stripped.lower()
        if lowered in _NAME_STOP_WORDS:
            continue
        cleaned.append(stripped)
        if len(cleaned) == 2:
            break
    return cleaned


def _has_two_or_more_tokens(value: str) -> bool:
    """Return True when at least two name tokens are available."""
    return len(_clean_name_tokens(value)) >= 2


_STATUS_FILENAME_KEYWORDS = {"status", "statusreport", "weekly_status"}
_STATUS_CONTENT_PATTERNS = [
    r"status\s*report",
    r"weekly\s*status",
    r"status\s*summary",
    r"weekly\s*project\s*status",
]
_TIMESHEET_FILENAME_KEYWORDS = {"timesheet", "time_sheet", "time-sheet", "tsheet"}
_TIMESHEET_CONTENT_PATTERNS = [
    r"weekly\s*time\s*sheet",
    r"total\s*billable\s*hours",
    r"hours\s*worked",
    r"mon\w*\s+.*tue\w*",
]
_PLACEHOLDER_RE = re.compile(r"^(?:n/?a|na|none|n\\.?/?a|#|[-_\s]+)$", re.IGNORECASE)


def classify_document(filename: str, full_text: str) -> str:
    filename_lower = (filename or "").lower()
    text = full_text or ""
    if any(keyword in filename_lower for keyword in _STATUS_FILENAME_KEYWORDS):
        return "STATUS_REPORT"
    for pattern in _STATUS_CONTENT_PATTERNS:
        if re.search(pattern, text, re.IGNORECASE):
            return "STATUS_REPORT"
    if any(keyword in filename_lower for keyword in _TIMESHEET_FILENAME_KEYWORDS):
        return "TIMESHEET"
    for pattern in _TIMESHEET_CONTENT_PATTERNS:
        if re.search(pattern, text, re.IGNORECASE):
            return "TIMESHEET"
    return "OTHER"


def _is_placeholder(value: str) -> bool:
    if value is None:
        return True
    stripped = value.strip()
    return not stripped or bool(_PLACEHOLDER_RE.fullmatch(stripped))


def _is_probable_client_value(value: Optional[str]) -> bool:
    if not value:
        return False
    candidate = (value or "").strip()
    if not candidate or _is_placeholder(candidate):
        return False
    tokens = re.findall(r"[A-Za-z]+", candidate)
    if not tokens:
        return False
    lowered = [token.lower() for token in tokens]
    if all(token in _CLIENT_FALLBACK_EXCLUSIONS for token in lowered):
        return False
    if lowered[0] in _CLIENT_FALLBACK_EXCLUSIONS:
        return False
    return True


def _extract_field(text: str, patterns: Iterable[str]) -> str:
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            candidate = match.group(1).strip()
            if candidate:
                return candidate
    return ""


def _extract_label_block(
    text: str,
    label_patterns: Iterable[str],
    lookahead: int = 2,
    validator: Optional[Any] = None,
) -> str:
    lines = text.splitlines()
    for index, raw_line in enumerate(lines):
        line = raw_line.strip()
        for pattern in label_patterns:
            match = re.search(pattern, line, re.IGNORECASE)
            if not match:
                continue
            remainder = line[match.end():].strip(" :\t-" )
            if remainder and (validator is None or validator(remainder)):
                return remainder
            for offset in range(1, lookahead + 1):
                if index + offset >= len(lines):
                    break
                candidate = lines[index + offset].strip(" :\t-")
                if not candidate:
                    continue
                if validator is None or validator(candidate):
                    return candidate
    return ""


def _sanitize_employee_name(value: str) -> str:
    cleaned = re.sub(r"for\s+week\s+ending.*$", "", value or "", flags=re.IGNORECASE)
    # Guard against documents that omit the employee value and roll straight into the client label.
    cleaned = re.split(r"\bclient\s*[:\-]", cleaned, maxsplit=1, flags=re.IGNORECASE)[0]
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" -:\t")
    return cleaned


def _extract_employee_name(text: str) -> str:
    name = _extract_field(
        text,
        [
            r"employee\s*name\s*[:\-]\s*(\S.+)",
            r"employeename\s*[:\-]?\s*(\S.+)",
        ],
    )
    if not name:
        name = _extract_label_block(
            text,
            [r"employee\s*name", r"employee"],
            validator=lambda candidate: not _is_placeholder(candidate),
        )
    sanitized = _sanitize_employee_name(name)
    if sanitized and not _has_two_or_more_tokens(sanitized):
        log(
            f"[EMPLOYEE_NAME] Discarding candidate '{sanitized}' because it is not a valid full name (first + last required).",
            "WARN",
        )
        return ""
    if sanitized:
        return sanitized
    block_match = re.search(
        r"employee\s*name\s*[:\-]\s*(.*?)\s*(?=client\s*[:\-])",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if block_match:
        candidate = _sanitize_employee_name(block_match.group(1))
        if candidate and _has_two_or_more_tokens(candidate):
            return candidate
        if candidate:
            log(
                f"[EMPLOYEE_NAME] Discarding candidate '{candidate}' because it is not a valid full name (first + last required).",
                "WARN",
            )
    return ""


def _extract_client_name(text: str) -> str:
    client = _extract_field(
        text,
        [
            r"client\s*name\s*[:\-]\s*(\S.+)",
            r"client\s*[:\-]\s*(\S.+)",
        ],
    )
    if not client:
        client = _extract_label_block(
            text,
            [r"client\s*name", r"client"],
            validator=_is_probable_client_value,
        )
    if _is_probable_client_value(client):
        return client.strip()
    return ""


def _extract_week_ending(text: str) -> str:
    week = _extract_field(
        text,
        [
            r"week\s*ending\s*[:\-]?\s*(\d{1,2}/\d{1,2}/\d{2,4})",
            r"status\s*report\s*week\s*ending\s*[:\-]?\s*(\d{1,2}/\d{1,2}/\d{2,4})",
        ],
    )
    if not week:
        week = _extract_label_block(
            text,
            [r"for\s*week\s*ending", r"week\s*ending"],
            validator=lambda candidate: bool(re.fullmatch(r"\d{1,2}/\d{1,2}/\d{2,4}", candidate.strip())),
        )
    return week.strip()


def _extract_total_billable_hours(text: str) -> str:
    patterns = [
        r"total\s*billable\s*hours\s*[:\-]?\s*(.*)",
        r"billable\s*hours\s*[:\-]?\s*(.*)",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if not match:
            continue
        trailing = match.group(1)
        numbers = re.findall(r"\d+\.?\d*", trailing)
        if numbers:
            non_zero = [num for num in numbers if float(num) > 0]
            return non_zero[-1] if non_zero else numbers[-1]
    billable = _extract_field(
        text,
        [
            r"total\s*billable\s*hours\s*[:\-]?\s*(\d+\.?\d*)",
            r"billable\s*hours\s*[:\-]?\s*(\d+\.?\d*)",
        ],
    )
    if billable:
        return billable
    return ""


def _extract_total_hours_worked(text: str) -> str:
    worked = _extract_field(
        text,
        [
            r"total\s*hours\s*worked\s*[:\-]?\s*(\d+\.?\d*)",
            r"total\s*hours\s*[:\-]?\s*(\d+\.?\d*)",
            r"hours\s*worked\s*[:\-]?\s*(\d+\.?\d*)",
        ],
    )
    if not worked:
        worked = _extract_label_block(
            text,
            [r"total\s*hours\s*worked", r"total\s*hours"],
            validator=lambda candidate: bool(re.fullmatch(r"\d+(?:\.\d+)?", candidate.strip())),
        )
    return worked.strip()


def _extract_weekly_status(text: str) -> str:
    return _extract_label_block(
        text,
        [
            r"weekly\s*project\s*status",
            r"status\s*summary",
            r"project\s*status",
        ],
        validator=lambda candidate: not _is_placeholder(candidate),
    ).strip()


def _parse_hours(value: str) -> Optional[float]:
    try:
        return float(value.strip())
    except (ValueError, AttributeError):
        return None


def _within_hours_range(hours: Optional[float]) -> bool:
    if hours is None:
        return False
    return MIN_HOURS <= hours <= MAX_HOURS


def _detect_signature(full_text: str) -> bool:
    pattern = re.compile(r"(employee\s+signature|signature)\s*[:\-]?\s*(\S.+)", re.IGNORECASE)
    for match in pattern.finditer(full_text):
        value = match.group(2).strip().replace("_", "").replace("-", "").strip()
        if not _is_placeholder(value):
            return True
    lines = full_text.splitlines()
    for index, line in enumerate(lines):
        if re.search(r"employee\s+signature|signature", line, re.IGNORECASE):
            if index + 1 < len(lines):
                candidate = lines[index + 1].strip()
                if candidate and not _is_placeholder(candidate):
                    return True
    return False


def _normalize_week_ending_output(raw_value: str) -> str:
    parsed = parse_week_ending_datetime(raw_value)
    if parsed:
        return parsed.strftime("%m/%d/%Y")
    return raw_value.strip()


def validate_timesheet(file_path: Path, full_text: str) -> Dict[str, Any]:
    errors: List[str] = []
    employee = _extract_employee_name(full_text)
    client = _extract_client_name(full_text)
    week_ending = _extract_week_ending(full_text)
    billable_raw = _extract_total_billable_hours(full_text)
    billable_hours = _parse_hours(billable_raw)
    signature_present = _detect_signature(full_text)
    if not employee or _is_placeholder(employee):
        errors.append("Missing or invalid Employee Name (must include first and last name)")
    if not client or _is_placeholder(client):
        errors.append("Missing or invalid Client Name")
    parsed_week = parse_week_ending_datetime(week_ending)
    if not parsed_week:
        errors.append("Missing or invalid Week Ending Date")
    if billable_hours is None or not _within_hours_range(billable_hours):
        errors.append("Missing or invalid Total Billable Hours")
    if not signature_present:
        errors.append("Missing or invalid Signature")
    normalized_week = _normalize_week_ending_output(week_ending)
    fields = {
        "employee_name": employee,
        "client_name": client,
        "week_ending_date": normalized_week,
        "total_billable_hours": billable_raw,
        "signature_present": signature_present,
    }
    return {
        "is_valid": not errors,
        "fields": fields,
        "errors": errors,
    }


def validate_status_report(file_path: Path, full_text: str) -> Dict[str, Any]:
    errors: List[str] = []
    employee = _extract_employee_name(full_text)
    client = _extract_client_name(full_text)
    week_ending = _extract_week_ending(full_text)
    total_hours_raw = _extract_total_hours_worked(full_text)
    total_hours = _parse_hours(total_hours_raw)
    weekly_status = _extract_weekly_status(full_text)
    if not employee or _is_placeholder(employee):
        errors.append("Missing or invalid Employee Name (must include first and last name)")
    if not client or _is_placeholder(client):
        errors.append("Missing or invalid Client Name")
    parsed_week = parse_week_ending_datetime(week_ending)
    if not parsed_week:
        errors.append("Missing or invalid Week Ending Date")
    if total_hours is None or not _within_hours_range(total_hours):
        errors.append("Missing or invalid Total Hours Worked")
    normalized_week = _normalize_week_ending_output(week_ending)
    fields = {
        "employee_name": employee,
        "client_name": client,
        "week_ending_date": normalized_week,
        "total_hours_worked": total_hours_raw,
        "weekly_project_status": weekly_status,
    }
    return {
        "is_valid": not errors,
        "fields": fields,
        "errors": errors,
    }


def build_employee_slug(*candidates: str) -> str:
    for candidate in candidates:
        if not candidate:
            continue
        tokens = _clean_name_tokens(candidate)
        if tokens:
            trimmed = tokens[:3]
            slug = "_".join(trimmed)
            if slug:
                return slug
    return "Unknown"


def parse_week_ending_datetime(value: str) -> Optional[datetime]:
    if not value:
        return None
    trimmed = value.strip()
    if not trimmed:
        return None
    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(trimmed, fmt)
        except ValueError:
            continue
    return None


def parse_week_ending_date(value: str) -> Tuple[int, int, int]:
    parsed = parse_week_ending_datetime(value)
    if parsed:
        iso = parsed.isocalendar()
        return parsed.year, parsed.month, iso.week
    now = datetime.now()
    iso_now = now.isocalendar()
    return now.year, now.month, iso_now.week


def build_output_filename(employee_name: str, week_ending: str, doc_type: str) -> str:
    """Construct canonical PDF filename (Req 5.1)."""
    name_tokens = _clean_name_tokens(employee_name)
    if len(name_tokens) < 2:
        raise ValueError("Employee name must include first and last token before building filename")
    name_part = "_".join(name_tokens[:2])
    parsed = parse_week_ending_datetime(week_ending) or datetime.now()
    month_part = parsed.strftime("%B")
    day_part = str(parsed.day)
    return f"{name_part}_{month_part}_{day_part}_{parsed.year}.pdf"


def build_remote_path(employee_name: str, week_ending: str, doc_type: str) -> str:
    """Build remote folder path for storage providers (Req 5.2)."""
    name_tokens = _clean_name_tokens(employee_name)
    doc_type_upper = (doc_type or "").upper()
    if doc_type_upper != "REJECTED" and len(name_tokens) < 2:
        raise ValueError("Employee name must include first and last token before building remote path")
    employee_segment = "_".join(name_tokens[:2]) if len(name_tokens) >= 2 else ""
    parsed = parse_week_ending_datetime(week_ending) or datetime.now()
    year_segment = str(parsed.year)
    month_segment = parsed.strftime("%B")
    if doc_type_upper == "TIMESHEET":
        base_root = REMOTE_BASE_ROOT
        sub_segments = [employee_segment, "Timesheets", year_segment, month_segment]
    elif doc_type_upper == "STATUS_REPORT":
        base_root = REMOTE_BASE_ROOT
        sub_segments = [employee_segment, "Status Reports", year_segment, month_segment]
    elif doc_type_upper == "REJECTED":
        base_root = REMOTE_REJECTED_ROOT
        sub_segments = []
    else:
        base_root = REMOTE_BASE_ROOT
        sub_segments = [employee_segment, doc_type.title().replace("_", " "), year_segment, month_segment]
    base_segments = [segment for segment in base_root.split("/") if segment]
    full_segments = base_segments + sub_segments
    return normalize_remote_path("/".join(full_segments))


def _normalize_employee_key(name: str) -> str:
    return (_normalized_display_name(name) or "Unknown").lower()


def _normalize_week_key(week_ending: str) -> str:
    parsed = parse_week_ending_datetime(week_ending)
    if parsed:
        return parsed.strftime("%Y-%m-%d")
    return (week_ending or "").strip().lower()


def _load_submission_index() -> List[Dict[str, Any]]:
    global _SUBMISSION_CACHE
    if _SUBMISSION_CACHE is not None:
        return _SUBMISSION_CACHE
    records: List[Dict[str, Any]] = []
    if SUBMISSION_INDEX_FILE.exists():
        try:
            with SUBMISSION_INDEX_FILE.open("r", newline="", encoding="utf-8") as fh:
                reader = csv.DictReader(fh)
                for row in reader:
                    records.append(row)
        except OSError as exc:
            log(f"Unable to read submissions index: {exc}", "WARN")
    _SUBMISSION_CACHE = records
    return records


def _write_submission_record(record: Dict[str, Any]) -> None:
    records = _load_submission_index()
    records.append(record)
    write_header = not SUBMISSION_INDEX_FILE.exists()
    try:
        SUBMISSION_INDEX_FILE.parent.mkdir(parents=True, exist_ok=True)
        with SUBMISSION_INDEX_FILE.open("a", newline="", encoding="utf-8") as fh:
            writer = csv.DictWriter(fh, fieldnames=[
                "employee_name",
                "doc_type",
                "week_ending_date",
                "storage_path",
                "timestamp",
                "total_hours",
            ])
            if write_header:
                writer.writeheader()
            writer.writerow(record)
    except OSError as exc:
        log(f"Unable to update submissions index: {exc}", "WARN")


def is_duplicate_submission(employee_name: str, doc_type: str, week_ending: str) -> bool:
    normalized_employee = _normalize_employee_key(employee_name)
    week_key = _normalize_week_key(week_ending)
    for record in _load_submission_index():
        if (
            _normalize_employee_key(record.get("employee_name", "")) == normalized_employee
            and (record.get("doc_type") or "").upper() == doc_type.upper()
            and _normalize_week_key(record.get("week_ending_date", "")) == week_key
        ):
            return True
    return False


def store_submission_entry(employee_name: str, doc_type: str, week_ending: str, storage_path: str, total_hours: float) -> None:
    record = {
        "employee_name": _normalized_display_name(employee_name) or employee_name or "Unknown",
        "doc_type": doc_type,
        "week_ending_date": _normalize_week_key(week_ending) or week_ending,
        "storage_path": storage_path,
        "timestamp": datetime.now().isoformat(),
        "total_hours": f"{total_hours:.2f}",
    }
    _write_submission_record(record)


def get_counterpart_hours(employee_name: str, doc_type: str, week_ending: str) -> Optional[float]:
    target_type = "STATUS_REPORT" if doc_type == "TIMESHEET" else "TIMESHEET"
    normalized_employee = _normalize_employee_key(employee_name)
    week_key = _normalize_week_key(week_ending)
    for record in _load_submission_index():
        if (
            _normalize_employee_key(record.get("employee_name", "")) == normalized_employee
            and (record.get("doc_type") or "").upper() == target_type
            and _normalize_week_key(record.get("week_ending_date", "")) == week_key
        ):
            try:
                return float(record.get("total_hours", "0") or 0)
            except ValueError:
                return None
    return None


def read_text_from_file(path: Path, suffix: str) -> str:
    if suffix == ".pdf":
        reader = PdfReader(str(path))
        return "\n".join([page.extract_text() or "" for page in reader.pages])
    if suffix == ".xlsx":
        workbook = load_workbook(filename=str(path), data_only=True)
        sheet = workbook.active
        collected: List[str] = []
        for row in sheet.iter_rows(values_only=True):
            row_cells: List[str] = []
            for cell in row:
                if cell is None:
                    continue
                if isinstance(cell, datetime):
                    row_cells.append(cell.strftime("%m/%d/%Y"))
                elif isinstance(cell, date):
                    row_cells.append(cell.strftime("%m/%d/%Y"))
                else:
                    text = str(cell).strip()
                    if text:
                        row_cells.append(text)
            if row_cells:
                collected.append(" ".join(row_cells))
        return "\n".join(collected)
    if suffix in {".doc", ".docx"}:
        from docx import Document

        document = Document(str(path))
        return "\n".join(paragraph.text for paragraph in document.paragraphs)
    if suffix == ".csv":
        with path.open(encoding="utf-8") as fh:
            return fh.read()
    raise ValueError(f"Unsupported suffix {suffix}")


def convert_xlsx_to_pdf(source: Path, target: Path) -> bool:
    return _convert_with_unoconv(source, target, "spreadsheet")


def convert_docx_to_pdf(source: Path, target: Path) -> bool:
    return _convert_with_unoconv(source, target, "document")


def convert_csv_to_pdf(source: Path, target: Path) -> bool:
    data: List[List[str]] = []
    with source.open(encoding="utf-8") as fh:
        reader = csv.reader(fh)
        for row in reader:
            data.append([str(cell) for cell in row])
    doc = SimpleDocTemplate(str(target), pagesize=letter)
    table = Table(data)
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.grey),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 10),
                ("BOTTOMPADDING", (0, 0), (-1, 0), 12),
                ("BACKGROUND", (0, 1), (-1, -1), colors.beige),
                ("GRID", (0, 0), (-1, -1), 1, colors.black),
            ]
        )
    )
    doc.build([table])
    return target.exists()


def _discover_unoconv_invocation() -> List[str]:
    """Locate the unoconv CLI or script and return the invocation prefix."""
    direct = shutil.which("unoconv")
    if direct:
        return [direct]
    search_dirs: List[Path] = []
    env_program = os.environ.get("LIBREOFFICE_PROGRAM_DIR")
    if env_program:
        search_dirs.append(Path(env_program))
    search_dirs.extend(
        [
            Path(r"C:\Program Files\LibreOffice\program"),
            Path(r"C:\Program Files (x86)\LibreOffice\program"),
        ]
    )
    own_dir = Path(__file__).resolve().parent
    search_dirs.append(own_dir)
    for folder in search_dirs:
        script_path = folder / "unoconv.py"
        if script_path.exists():
            return [sys.executable, str(script_path)]
    raise RuntimeError(
        "unoconv (LibreOffice headless) is required for high-fidelity conversions."
    )


def _convert_with_unoconv(source: Path, target: Path, app: str) -> bool:
    """Use LibreOffice/unoconv to convert Office documents with layout intact."""
    target.parent.mkdir(parents=True, exist_ok=True)
    command = _discover_unoconv_invocation()
    command.extend(
        [
            "--format",
            "pdf",
            "--output",
            str(target),
        ]
    )
    if app:
        command.extend(["--doctype", app])
    command.append(str(source))
    completed = subprocess.run(command, capture_output=True, text=True, check=False)
    if completed.returncode != 0:
        raise RuntimeError(
            f"unoconv failed (code {completed.returncode}): {completed.stderr.strip()}"
        )
    return target.exists()


def convert_to_pdf(source: Path, suffix: str, target: Path) -> bool:
    target.parent.mkdir(parents=True, exist_ok=True)
    if suffix == ".pdf":
        shutil.copy2(source, target)
        return target.exists()
    if suffix == ".xlsx":
        return convert_xlsx_to_pdf(source, target)
    if suffix in {".doc", ".docx"}:
        return convert_docx_to_pdf(source, target)
    if suffix == ".csv":
        return convert_csv_to_pdf(source, target)
    shutil.copy2(source, target)
    return target.exists()


def compose_report_row(
    filename: str,
    employee_name: str,
    doc_type: str,
    week_ending: str,
    suffix: str,
    status: str,
    validation_message: str,
    destination: Any,
    rejection_reason: str,
    sender_email: Optional[str],
    total_hours: Optional[float] = None,
) -> Dict[str, Any]:
    total_hours_value = ""
    if isinstance(total_hours, (int, float)):
        total_hours_value = f"{float(total_hours):.2f}"
    elif isinstance(total_hours, str) and total_hours.strip():
        total_hours_value = total_hours.strip()
    return {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "filename": filename,
        "employee_name": employee_name,
        "doc_type": doc_type,
        "week_ending_date": week_ending,
        "file_type": suffix.upper().replace(".", ""),
        "status": status,
        "validation_message": validation_message,
        "destination": str(destination) if destination else "",
        "reason_for_rejection": rejection_reason,
        "email_sender": (sender_email or "").lower(),
        "total_hours": total_hours_value,
    }


def resolve_output_path(
    doc_type: str,
    employee_name: str,
    week_ending: str,
    original_filename: Optional[str] = None,
) -> str:
    folder_path = build_remote_path(employee_name, week_ending, doc_type)
    ensure_remote_folder(folder_path)
    doc_type_upper = (doc_type or "").upper()
    if doc_type_upper == "REJECTED" and original_filename:
        filename = Path(original_filename).name
    else:
        filename = build_output_filename(employee_name, week_ending, doc_type)
    return normalize_remote_path(f"{folder_path}/{filename}")


def process_file_on_disk(
    file_path: Path,
    source: str,
    sender_email: Optional[str] = None,
    context_employee_name: str = "Unknown",
) -> Dict[str, Any]:
    ensure_directories()
    path = Path(file_path)
    suffix = path.suffix.lower()
    normalized_source = (source or "LOCAL").upper()
    sender_normalized = (sender_email or "").strip()
    if not path.exists():
        return compose_report_row(
            path.name,
            _normalized_display_name(context_employee_name) or "Unknown",
            "UNKNOWN",
            "",
            suffix or path.suffix,
            "INVALID",
            "File does not exist",
            str(path),
            "File does not exist",
            sender_normalized,
        )
    if suffix not in SUPPORTED_SUFFIXES:
        message = f"Unsupported file type: {suffix}"
        return compose_report_row(
            path.name,
            _normalized_display_name(context_employee_name) or "Unknown",
            "UNKNOWN",
            "",
            suffix,
            "SKIPPED",
            message,
            str(path),
            message,
            sender_normalized,
        )
    employee_name = extract_employee_name_from_filename(path.name)
    if employee_name == "Unknown" and context_employee_name and context_employee_name != "Unknown":
        employee_name = context_employee_name
    raw_employee_name = employee_name
    canonical_employee_name, _ = canonicalize_employee_name(employee_name)
    try:
        full_text = read_text_from_file(path, suffix)
    except Exception as exc:
        log(f"Read failure for {path.name}: {exc}", "ERROR")
        message = f"Read error: {exc}"
        return compose_report_row(
            path.name,
            canonical_employee_name,
            "UNKNOWN",
            "",
            suffix,
            "INVALID",
            message,
            str(path),
            message,
            sender_normalized,
        )
    doc_type = classify_document(path.name, full_text)
    if doc_type == "OTHER":
        message = "Not a timesheet or status report"
        return compose_report_row(
            path.name,
            canonical_employee_name,
            doc_type,
            "",
            suffix,
            "SKIPPED",
            message,
            str(path),
            message,
            sender_normalized,
        )
    if doc_type == "TIMESHEET":
        validation = validate_timesheet(path, full_text)
    else:
        validation = validate_status_report(path, full_text)
    errors: List[str] = list(validation.get("errors", []))
    fields: Dict[str, Any] = validation.get("fields", {})
    doc_employee_value = fields.get("employee_name", "") or ""
    if doc_employee_value and not _is_placeholder(doc_employee_value):
        canonical_from_doc, _ = canonicalize_employee_name(doc_employee_value)
        if canonical_from_doc:
            register_employee_aliases(
                canonical_from_doc,
                doc_employee_value,
                raw_employee_name,
                context_employee_name,
            )
            canonical_employee_name = canonical_from_doc
            raw_employee_name = doc_employee_value
    week_ending = fields.get("week_ending_date", "") or ""
    total_hours_key = "total_billable_hours" if doc_type == "TIMESHEET" else "total_hours_worked"
    total_hours_raw = fields.get(total_hours_key, "") or ""
    total_hours_value = _parse_hours(total_hours_raw) if isinstance(total_hours_raw, str) else None
    whitelist_ok = True
    if normalized_source == "EMAIL":
        whitelist_ok = is_sender_allowed(sender_normalized)
        if not whitelist_ok:
            errors.append("Sender not in valid sender list")
    is_valid = bool(validation.get("is_valid")) and whitelist_ok
    if is_valid and week_ending and is_duplicate_submission(canonical_employee_name, doc_type, week_ending):
        errors.append("Duplicate submission detected")
        is_valid = False
    final_status = "PROCESSED" if is_valid else "INVALID"
    if is_valid:
        register_employee_aliases(
            canonical_employee_name,
            raw_employee_name,
            context_employee_name,
            doc_employee_value,
        )
    week_for_output = week_ending or datetime.now().strftime("%m/%d/%Y")
    pdf_source: Optional[Path]
    cleanup: List[Path] = []
    upload_error_message: Optional[str] = None
    if suffix == ".pdf":
        pdf_source = path
    else:
        temp_pdf = TEMP_DIR / f"{uuid4().hex}.pdf"
        try:
            convert_to_pdf(path, suffix, temp_pdf)
            pdf_source = temp_pdf
            cleanup.append(temp_pdf)
        except Exception as exc:
            log(f"Failed to convert {path.name} to PDF: {exc}", "ERROR")
            errors.append("Failed to convert to PDF")
            pdf_source = None
            final_status = "INVALID"
    destination = str(path)
    rejection_reason = ""
    validation_message = "Processed successfully" if final_status == "PROCESSED" else "; ".join(errors) or "Validation failed"
    if final_status == "PROCESSED":
        if pdf_source is None:
            errors.append("Unable to prepare PDF output")
            final_status = "INVALID"
            rejection_reason = "; ".join(errors)
            validation_message = rejection_reason
        else:
            try:
                remote_path = resolve_output_path(doc_type, canonical_employee_name, week_for_output)
                destination = upload_file_to_remote(pdf_source, remote_path)
                store_submission_entry(
                    canonical_employee_name,
                    doc_type,
                    week_for_output,
                    destination,
                    total_hours_value or 0.0,
                )
            except Exception as exc:
                log(f"Upload failed for {path.name}: {exc}", "ERROR")
                errors.append(f"Upload failed: {exc}")
                if upload_error_message is None:
                    upload_error_message = f"Upload failed: {exc}"
                final_status = "INVALID"
                validation_message = "; ".join(errors)
    if final_status != "PROCESSED":
        rejection_reason = "; ".join(errors) or "Validation failed"
        try:
            rejected_path = resolve_output_path(
                "REJECTED",
                canonical_employee_name,
                week_for_output,
                original_filename=path.name,
            )
            destination = upload_file_to_remote(path, rejected_path)
        except Exception as exc:
            log(f"Failed to upload rejected copy for {path.name}: {exc}", "WARN")
            destination = str(path)
            if upload_error_message is None:
                upload_error_message = f"Failed to upload rejected copy: {exc}"
    row_data = compose_report_row(
        path.name,
        canonical_employee_name,
        doc_type,
        week_for_output,
        suffix,
        final_status,
        validation_message,
        destination,
        rejection_reason,
        sender_normalized,
        total_hours_value if total_hours_value is not None else total_hours_raw,
    )
    for temp in cleanup:
        try:
            temp.unlink(missing_ok=True)
        except OSError:
            pass
    if final_status == "PROCESSED":
        log(
            f"[RESULT] {path.name}: status=PROCESSED; doc_type={doc_type}; destination={destination}",
            "INFO",
        )
    else:
        log(
            f"[RESULT] {path.name}: status=INVALID; doc_type={doc_type}; reason={rejection_reason or validation_message}",
            "WARN",
        )
    if upload_error_message and final_status == "PROCESSED":
        raise RuntimeError(upload_error_message)
    return row_data
def connect_imap() -> imaplib.IMAP4_SSL:
    mail = imaplib.IMAP4_SSL(IMAP_SERVER, 993)
    mail.login(EMAIL_USER, EMAIL_PASS)
    return mail


def parse_sender_address(sender_field: str) -> str:
    match = re.search(r"<(.+?)>", sender_field or "")
    if match:
        return match.group(1)
    parts = sender_field.split()
    for part in parts:
        if "@" in part:
            return part
    return sender_field


def process_attachment(part, employee_name_from_subject: str, sender: str = "") -> Optional[Dict[str, Any]]:
    filename_raw = part.get_filename()
    if not filename_raw:
        log("Attachment without filename skipped", "WARN")
        return None
    filename = decode_str(filename_raw)
    TEMP_DIR.mkdir(parents=True, exist_ok=True)
    temp_path = TEMP_DIR / filename
    with temp_path.open("wb") as fh:
        fh.write(part.get_payload(decode=True) or b"")
    context_name = extract_employee_name_from_filename(filename)
    if context_name == "Unknown":
        context_name = employee_name_from_subject
    result = process_file_on_disk(
        temp_path,
        source="EMAIL",
        sender_email=sender,
        context_employee_name=context_name,
    )
    try:
        temp_path.unlink(missing_ok=True)
    except OSError:
        pass
    return result


def process_timesheet_emails() -> None:
    ensure_directories()
    log("Starting email pipeline run")
    report_rows: List[Dict[str, Any]] = []
    mail = connect_imap()
    log(f"Connected to IMAP {IMAP_SERVER} as {EMAIL_USER}")
    mail.select(IMAP_FOLDER)
    since_str = get_since_date_string(DAYS_BACK)
    status, data = mail.search(None, f'(SINCE "{since_str}")')
    if status != "OK":
        log(f"IMAP search failed: {status} {data}", "ERROR")
        mail.close()
        mail.logout()
        return
    email_ids = data[0].split() if data and data[0] else []
    log(f"Found {len(email_ids)} emails since {since_str}")
    for eid in email_ids:
        status, payload = mail.fetch(eid, "(RFC822)")
        if status != "OK":
            log(f"Failed to fetch email id {eid}", "WARN")
            continue
        raw_email = payload[0][1]
        message = message_from_bytes(raw_email)
        subject = decode_str(message.get("Subject", ""))
        sender_full = decode_str(message.get("From", ""))
        sender = parse_sender_address(sender_full)
        sender_allowed = is_sender_allowed(sender)
        if not sender_allowed:
            continue
        employee_from_subject = extract_employee_name_from_subject(subject)
        log(
            f"Email {eid.decode() if isinstance(eid, bytes) else eid}: subject='{subject}' sender='{sender}'"
        )
        attachments_in_email = 0
        had_attachments = False
        if message.is_multipart():
            for part in message.walk():
                content_disposition = str(part.get("Content-Disposition", ""))
                filename = part.get_filename()
                content_type = part.get_content_type()
                is_attachment = False
                if filename or "attachment" in content_disposition.lower():
                    is_attachment = True
                elif content_type not in {
                    "text/plain",
                    "text/html",
                    "multipart/alternative",
                    "multipart/related",
                    "multipart/mixed",
                }:
                    is_attachment = True
                if is_attachment:
                    had_attachments = True
                    decoded_name = decode_str(filename or "")
                    result = process_attachment(part, employee_from_subject, sender)
                    if result:
                        report_rows.append(result)
                        attachments_in_email += 1
        else:
            content_disposition = str(message.get("Content-Disposition", ""))
            if message.get_filename() or "attachment" in content_disposition.lower():
                had_attachments = True
                result = process_attachment(message, employee_from_subject, sender)
                if result:
                    report_rows.append(result)
                    attachments_in_email += 1
        if attachments_in_email == 0 and not had_attachments:
            log("No attachments found in this email", "INFO")
    mail.close()
    mail.logout()
    generate_report(report_rows)
    log("Email pipeline run complete")


def archive_incoming_file(source: Path) -> None:
    if not source.exists():
        return
    rel_path = source.relative_to(REMOTE_INBOX_ROOT)
    target = REMOTE_ARCHIVE_ROOT / rel_path
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists():
        suffix = datetime.now().strftime("_%H%M%S")
        target = target.with_name(f"{target.stem}{suffix}{target.suffix}")
    shutil.move(str(source), target)


def run_dropbox_pipeline_with_env() -> None:
    ensure_conversion_tooling_ready()
    ensure_directories()
    if not REMOTE_INBOX_ROOT.exists():
        log(f"Remote inbox folder {REMOTE_INBOX_ROOT} does not exist", "WARN")
        return
    report_rows: List[Dict[str, Any]] = []
    for file_path in sorted(REMOTE_INBOX_ROOT.rglob("*")):
        if not file_path.is_file():
            continue
        context = extract_employee_name_from_filename(file_path.name)
        result = process_file_on_disk(
            file_path,
            source="DROPBOX",
            sender_email=None,
            context_employee_name=context,
        )
        report_rows.append(result)
        archive_incoming_file(file_path)
    generate_report(report_rows)
    log(f"{STORAGE_PROVIDER.title()} pipeline run complete")


def run_pipeline_with_env_credentials() -> None:
    ensure_conversion_tooling_ready()
    ensure_directories()
    reset_log_file()
    source_mode = os.getenv("PIPELINE_SOURCE", "EMAIL").upper()
    if source_mode == "DROPBOX":
        run_dropbox_pipeline_with_env()
        return
    if not EMAIL_USER or not EMAIL_PASS:
        raise RuntimeError(
            "Missing email credentials. Set TS_EMAIL_USER and TS_EMAIL_PASS before running."
        )
    log(
        f"Running pipeline as {EMAIL_USER}; folder={IMAP_FOLDER}; days_back={DAYS_BACK}; storage={STORAGE_PROVIDER}"
    )
    process_timesheet_emails()


def export_run_log(rows: Iterable[Dict[str, Any]]) -> None:
    filtered = [row for row in rows if row.get("status") in {"PROCESSED", "INVALID"}]
    if not filtered:
        return
    ensure_directories()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"log_report_{timestamp}.xlsx"
    temp_path = TEMP_DIR / filename
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Log"
    worksheet.append(REPORT_HEADERS)
    for row in filtered:
        worksheet.append([row.get(column, "") for column in REPORT_HEADERS])
    workbook.save(temp_path)
    remote_folder = normalize_remote_path(REMOTE_LOG_ROOT)
    ensure_remote_folder(remote_folder)
    remote_path = normalize_remote_path(f"{REMOTE_LOG_ROOT}/{filename}")
    try:
        upload_file_to_remote(temp_path, remote_path)
    finally:
        try:
            temp_path.unlink(missing_ok=True)
        except OSError:
            pass


def generate_report(rows: Iterable[Dict[str, Any]]) -> None:
    rows = list(rows)
    if not rows:
        return
    export_run_log(rows)
    ensure_directories()
    write_header = not REPORT_FILE.exists()
    with REPORT_FILE.open("a", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=REPORT_HEADERS)
        if write_header:
            writer.writeheader()
        for row in rows:
            writer.writerow({key: row.get(key, "") for key in REPORT_HEADERS})
    _persist_employee_registry()


def process_dropbox_files() -> None:
    run_dropbox_pipeline_with_env()


if __name__ == "__main__":
    run_pipeline_with_env_credentials()
