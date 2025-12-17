"""Deployment readiness checks for LibreOffice/unoconv integration.

Run this script on the deployment host to verify that the external
conversion tooling required by the timesheet automation pipeline is
available and functioning. Each check prints a status line and the
script exits with a non-zero status if any check fails.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Callable, Dict, Iterable, List, Optional, Tuple


CheckFn = Callable[[], Tuple[bool, str]]


def _discover_libreoffice_program_dir() -> Optional[Path]:
    """Attempt to locate the LibreOffice program directory."""
    env_dir = os.environ.get("LIBREOFFICE_PROGRAM_DIR")
    if env_dir:
        program_dir = Path(env_dir)
        if program_dir.exists():
            return program_dir
    soffice_path = shutil.which("soffice")
    if soffice_path:
        return Path(soffice_path).resolve().parent
    candidates: Iterable[Path] = (
        Path(r"C:\Program Files\LibreOffice\program"),
        Path(r"C:\Program Files (x86)\LibreOffice\program"),
    )
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return None


def _locate_unoconv() -> Tuple[Optional[str], Optional[str]]:
    """Return either the unoconv CLI path or the script path."""
    direct = shutil.which("unoconv")
    if direct:
        return direct, None
    program_dir = _discover_libreoffice_program_dir()
    if program_dir:
        script_path = program_dir / "unoconv.py"
        if script_path.exists():
            return None, str(script_path)
    fallback = Path(__file__).resolve().parent / "unoconv.py"
    if fallback.exists():
        return None, str(fallback)
    return None, None


def _check_soffice_headless() -> Tuple[bool, str]:
    """Confirm that soffice is reachable and reports a version."""
    command = shutil.which("soffice")
    if not command:
        program_dir = _discover_libreoffice_program_dir()
        if program_dir:
            candidate = program_dir / "soffice.exe"
            if candidate.exists():
                command = str(candidate)
    if not command:
        return False, "soffice executable not found; add LibreOffice to PATH"
    result = subprocess.run(
        [command, "--headless", "--version"],
        capture_output=True,
        text=True,
        check=False,
    )
    if result.returncode != 0:
        detail = result.stderr.strip() or result.stdout.strip() or "unknown error"
        return False, f"soffice returned {result.returncode}: {detail}"
    detail = result.stdout.strip() or result.stderr.strip() or "version reported"
    return True, detail


def _check_unoconv_available() -> Tuple[bool, str]:
    """Verify that unoconv is callable and reports a version string."""
    direct, script = _locate_unoconv()
    if not direct and not script:
        return False, "unoconv not on PATH and unoconv.py not located"
    invocation: List[str]
    if direct:
        invocation = [direct, "--version"]
    else:
        invocation = [sys.executable, script or "", "--version"]
    result = subprocess.run(
        invocation,
        capture_output=True,
        text=True,
        check=False,
    )
    if result.returncode == 0:
        detail = result.stdout.strip() or result.stderr.strip() or "unoconv available"
        return True, detail
    detail = result.stderr.strip() or result.stdout.strip() or "unknown error"
    source = direct if direct else script
    return False, f"unoconv invocation {source} failed ({result.returncode}): {detail}"


def _smoke_test_conversion() -> Tuple[bool, str]:
    """Create a tiny spreadsheet and ensure we can convert it to PDF."""
    try:
        from openpyxl import Workbook
    except ImportError as exc:  # pragma: no cover - dependency should exist already
        return False, f"openpyxl missing: {exc}"
    try:
        from timesheet_automation import convert_xlsx_to_pdf
    except ImportError as exc:
        return False, f"timesheet_automation import failed: {exc}"
    with tempfile.TemporaryDirectory() as temp_dir:
        temp_path = Path(temp_dir)
        source = temp_path / "readiness_smoke.xlsx"
        target = temp_path / "readiness_smoke.pdf"
        workbook = Workbook()
        sheet = workbook.active
        sheet["A1"] = "Timesheet automation readiness"
        workbook.save(source)
        try:
            convert_xlsx_to_pdf(source, target)
        except Exception as exc:  # pragma: no cover - we want to surface the failure
            return False, f"conversion failed: {exc}"
        if not target.exists():
            return False, "conversion succeeded but PDF not found"
    return True, "xlsx to PDF conversion succeeded via unoconv"


CHECKS: Tuple[Tuple[str, CheckFn], ...] = (
    ("LibreOffice headless version", _check_soffice_headless),
    ("unoconv availability", _check_unoconv_available),
    ("Conversion smoke test", _smoke_test_conversion),
)


def discover_tooling_fingerprint() -> Dict[str, str]:
    """Return paths identifying the current LibreOffice/unoconv setup."""
    program_dir = _discover_libreoffice_program_dir()
    soffice = shutil.which("soffice")
    if not soffice and program_dir:
        candidate = program_dir / ("soffice.exe" if os.name == "nt" else "soffice")
        if candidate.exists():
            soffice = str(candidate)
    direct, script = _locate_unoconv()
    invocation: List[str]
    if direct:
        invocation = [direct]
    elif script:
        invocation = [sys.executable, script]
    else:
        invocation = []
    return {
        "program_dir": str(program_dir) if program_dir else "",
        "soffice_path": soffice or "",
        "unoconv_cli": direct or "",
        "unoconv_script": script or "",
        "unoconv_invocation": " ".join(invocation),
    }


def run_checks() -> Tuple[bool, List[Tuple[str, bool, str]]]:
    """Execute all readiness checks and return structured results."""
    results: List[Tuple[str, bool, str]] = []
    all_passed = True
    for name, check in CHECKS:
        try:
            passed, detail = check()
        except Exception as exc:  # pragma: no cover - diagnostics for unexpected errors
            passed = False
            detail = f"unexpected error: {exc}"
        results.append((name, passed, detail))
        if not passed:
            all_passed = False
    return all_passed, results


def main() -> None:
    all_passed, results = run_checks()
    for name, passed, detail in results:
        status = "OK" if passed else "FAIL"
        print(f"[{status}] {name}: {detail}")
    if not all_passed:
        sys.exit(1)


if __name__ == "__main__":
    main()
