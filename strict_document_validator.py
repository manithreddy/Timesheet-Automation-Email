"""
Strict Document Validator for Consulting Company

This script validates raw extracted text from documents (PDF/XLSX/DOC/DOCX/CSV) for two types:
- TIMESHEET
- STATUS_REPORT

It classifies the document, extracts and validates required fields, and produces a strict JSON verdict per the schema below.

Usage:
- Call validate_document(filename, full_text) with the filename and raw text.
- Returns a JSON dict matching the required schema.

"""
import re
import json
from datetime import datetime, date
from typing import Dict, Any, Callable, List, Optional

try:
    # Reuse the pipeline's classification utility to stay aligned with production logic.
    from timesheet_automation import classify_document as pipeline_classify_document
except Exception:
    pipeline_classify_document = None

NAME_STOP_WORDS = {
    "timesheet",
    "status",
    "report",
    "week",
    "ending",
    "for",
    "employee",
    "name",
    "sheet",
    "invalid",
    "valid",
    "submission",
    "copy",
}

def is_placeholder(val: str) -> bool:
    if not val:
        return True
    val = val.strip().lower()
    return (
        val in {"", "n/a", "na", "none"} or
        re.fullmatch(r"[#_\- ]+", val)
    )

def is_valid_date(val: str) -> bool:
    return bool(re.fullmatch(r"\d{1,2}/\d{1,2}/\d{2,4}", val.strip()))


def parse_mmddyyyy(val: str) -> Optional[date]:
    if not val:
        return None
    val = val.strip()
    if not is_valid_date(val):
        return None
    try:
        month_str, day_str, year_str = re.split(r"/", val)
        month = int(month_str)
        day = int(day_str)
        year = int(year_str)
        if year < 100:
            year += 2000 if year < 50 else 1900
        return date(year, month, day)
    except Exception:
        return None

def is_valid_hours(val: str) -> bool:
    try:
        hours = float(val)
        return hours > 0 and 8 <= hours <= 80
    except Exception:
        return False

def find_signature(text: str) -> bool:
    # Look for 'Signature:' or 'Employee Signature:' with non-placeholder value after
    pattern = r"(employee\s+signature|signature)\s*[:\-]?\s*(\S.+)"
    match = re.search(pattern, text, re.IGNORECASE)
    if match:
        value = match.group(2).strip().replace('_', '').replace('-', '').strip()
        return not is_placeholder(value)
    # Check next line after label
    lines = text.splitlines()
    for i, line in enumerate(lines):
        if re.search(r"employee\s+signature|signature", line, re.IGNORECASE):
            if i+1 < len(lines):
                next_val = lines[i+1].strip()
                if not is_placeholder(next_val):
                    return True
    return False


def extract_field(text: str, patterns) -> str:
    lines = text.splitlines()
    for line in lines:
        for pat in patterns:
            match = re.search(pat, line, re.IGNORECASE)
            if match:
                return match.group(1).strip()
    for pat in patterns:
        match = re.search(pat, text, re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return ""


def extract_label_next_value(
    text: str,
    label_patterns: List[str],
    validator: Optional[Callable[[str], bool]] = None,
    lookahead: int = 2,
) -> str:
    lines = text.splitlines()
    for idx, raw_line in enumerate(lines):
        line = raw_line.strip()
        for pat in label_patterns:
            match = re.search(pat, line, re.IGNORECASE)
            if not match:
                continue
            remainder = line[match.end():].strip(" :\t-\u2022")
            if remainder and (validator is None or validator(remainder)):
                return remainder
            for offset in range(1, lookahead + 1):
                if idx + offset >= len(lines):
                    break
                candidate = lines[idx + offset].strip()
                if not candidate:
                    continue
                candidate = candidate.strip(" :\t-\u2022")
                if not candidate:
                    continue
                if validator is None or validator(candidate):
                    return candidate
            break
    return ""


def _filtered_name_tokens(val: str) -> List[str]:
    tokens = re.findall(r"[A-Za-z']+", val or "")
    return [token for token in tokens if token.lower() not in NAME_STOP_WORDS]


def clean_employee_name(value: str) -> str:
    if not value:
        return ""
    cleaned = re.sub(r"for\s+week\s+ending[:\s-]*.*$", "", value, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" -:\t")
    return cleaned.strip()


def is_probable_employee_name(val: str) -> bool:
    if is_placeholder(val):
        return False
    tokens = _filtered_name_tokens(val)
    return len(tokens) >= 2


def _fallback_classify_document(filename: str, full_text: str) -> str:
    doc_type = "OTHER"
    filename_lower = (filename or "").lower()
    if (
        re.search(r"status\s*report", full_text, re.IGNORECASE)
        or "status report" in filename_lower
        or "statusreport" in filename_lower
    ):
        return "STATUS_REPORT"
    if (
        re.search(r"weekly\s*time\s*sheet", full_text, re.IGNORECASE)
        or re.search(r"total\s*billable\s*hours", full_text, re.IGNORECASE)
        or re.search(r"sat.*sun.*mon.*tue.*wed.*thu.*fri", full_text, re.IGNORECASE)
        or "timesheet" in filename_lower
    ):
        return "TIMESHEET"
    return doc_type

def validate_document(filename: str, full_text: str) -> Dict[str, Any]:
    if pipeline_classify_document:
        doc_type = pipeline_classify_document(filename, full_text)
    else:
        doc_type = _fallback_classify_document(filename, full_text)
    fields = {
        "employee_name": {"value": "", "is_present": False, "is_valid": False},
        "client_name": {"value": "", "is_present": False, "is_valid": False},
        "week_ending_date": {"value": "", "is_present": False, "is_valid": False},
        "total_billable_hours": {"value": "", "is_present": False, "is_valid": False},
        "total_hours_worked": {"value": "", "is_present": False, "is_valid": False},
        "signature_present": {"value": "false", "is_present": False, "is_valid": False}
    }
    reasons = []
    # 2. Extract and validate fields
    # Employee Name
    emp_patterns = [r"employee\s*name\s*[:\-]?\s*(\S.+)", r"employeename\s*[:\-]?\s*(\S.+)"]
    emp_val = extract_field(full_text, emp_patterns)
    if not emp_val:
        emp_val = extract_label_next_value(
            full_text,
            [r"employee\s*name"],
            validator=lambda v: not is_placeholder(v) and not re.search(r":\s*\d", v),
        )
    emp_val = clean_employee_name(emp_val)
    fields["employee_name"]["value"] = emp_val
    tokens = _filtered_name_tokens(emp_val)
    fields["employee_name"]["is_present"] = bool(tokens)
    fields["employee_name"]["is_valid"] = len(tokens) >= 2
    if not fields["employee_name"]["is_valid"]:
        reasons.append("Missing or invalid Employee Name (must include first and last name)")
    # Client Name
    client_patterns = [r"client\s*name\s*[:\-][ \t]*([^\r\n]+)", r"client\s*[:\-][ \t]*([^\r\n]+)"]
    client_val = extract_field(full_text, client_patterns)
    if not client_val:
        client_val = extract_label_next_value(
            full_text,
            [r"client\s*name", r"client"],
            validator=lambda v: not is_placeholder(v) and not re.search(r":\s*\d", v),
        )
    fields["client_name"]["value"] = client_val
    fields["client_name"]["is_present"] = bool(client_val)
    fields["client_name"]["is_valid"] = bool(client_val) and not is_placeholder(client_val)
    if not fields["client_name"]["is_valid"]:
        reasons.append("Missing or invalid Client Name")
    # Week Ending Date
    week_patterns = [r"week\s*ending\s*[:\-]?\s*(\d{1,2}/\d{1,2}/\d{2,4})", r"status\s*report\s*week\s*ending\s*[:\-]?\s*(\d{1,2}/\d{1,2}/\d{2,4})"]
    week_val = extract_field(full_text, week_patterns)
    if not week_val:
        week_val = extract_label_next_value(
            full_text,
            [r"for\s*week\s*ending", r"week\s*ending"],
            validator=is_valid_date,
        )
    fields["week_ending_date"]["value"] = week_val
    week_present = bool(week_val) and not is_placeholder(week_val)
    fields["week_ending_date"]["is_present"] = week_present
    week_parsed = None
    week_valid_format = week_present and is_valid_date(week_val)
    future_week = False
    if week_valid_format:
        week_parsed = parse_mmddyyyy(week_val)
        if week_parsed and week_parsed > datetime.utcnow().date():
            future_week = True
    fields["week_ending_date"]["is_valid"] = bool(week_parsed) and not future_week
    if not week_valid_format or not week_parsed:
        reasons.append("Missing or invalid Week Ending Date")
    elif future_week:
        reasons.append("Week Ending Date cannot be in the future")
    # Total Billable Hours (only for TIMESHEET)
    # Need to capture the LAST number on the line (total), not the first
    billable_val = ""
    billable_line_match = re.search(r"total\s+billable\s+hours(.+?)(?:\n|$)", full_text, re.IGNORECASE)
    if billable_line_match:
        # Extract all numbers from the line, use the last one (the total)
        numbers = re.findall(r"\d+\.\d+|\d+", billable_line_match.group(1))
        if numbers:
            billable_val = numbers[-1]  # Last number is the total
            try:
                last_val = float(billable_val)
            except ValueError:
                last_val = 0.0
            try:
                total_sum = sum(float(num) for num in numbers)
            except ValueError:
                total_sum = last_val
            if (last_val <= 0.0) and total_sum > 0.0:
                billable_val = str(int(total_sum) if total_sum.is_integer() else round(total_sum, 2))
    # Fallback to simpler patterns if line-based extraction didn't work
    if not billable_val:
        billable_patterns = [
            r"total\s+billable\s+hours\s*[:\-]?\s*(\d+\.?\d*)",
            r"total\s+billable\s+hours?\s*[:\-]?\s*(\d+\.?\d*)",
            r"billable\s+hours\s*[:\-]?\s*(\d+\.?\d*)"
        ]
        billable_val = extract_field(full_text, billable_patterns)
    if not billable_val:
        billable_val = extract_label_next_value(
            full_text,
            [r"total\s+billable\s+hours", r"billable\s+hours"],
            validator=lambda v: bool(re.fullmatch(r"\d+(?:\.\d+)?", v)),
        )
    fields["total_billable_hours"]["value"] = billable_val
    fields["total_billable_hours"]["is_present"] = bool(billable_val)
    fields["total_billable_hours"]["is_valid"] = is_valid_hours(billable_val)
    # Only check billable hours for TIMESHEET
    if doc_type == "TIMESHEET":
        if not fields["total_billable_hours"]["is_valid"]:
            reasons.append("Missing or invalid Total Billable Hours")
    
    # Total Hours Worked (only for STATUS_REPORT)
    worked_patterns = [
        r"total\s*hours\s*worked\s*[:\-]?\s*(\d+\.?\d*)",
        r"totalhoursworked\s*[:\-]?\s*(\d+\.?\d*)",
        r"total\s*hours\s*worked\s*[:\-]?\s*(\d+\.?\d*)",
        r"hours\s*worked\s*[:\-]?\s*(\d+\.?\d*)",
        r"total\s*hours?\s*[:\-]?\s*(\d+\.?\d*)",  # More flexible for status reports (but only if not already matched as billable)
        r"hours?\s*[:\-]?\s*(\d+\.?\d*)"  # Even more flexible
    ]
    worked_val = extract_field(full_text, worked_patterns)
    fields["total_hours_worked"]["value"] = worked_val
    fields["total_hours_worked"]["is_present"] = bool(worked_val)
    fields["total_hours_worked"]["is_valid"] = is_valid_hours(worked_val)
    # Only check hours worked for STATUS_REPORT
    if doc_type == "STATUS_REPORT":
        if not fields["total_hours_worked"]["is_valid"]:
            reasons.append("Missing or invalid Total Hours Worked")
    # Signature (only for TIMESHEET)
    sig_present = find_signature(full_text)
    fields["signature_present"]["value"] = "true" if sig_present else "false"
    fields["signature_present"]["is_present"] = sig_present
    fields["signature_present"]["is_valid"] = sig_present
    # Only check signature for TIMESHEET
    if doc_type == "TIMESHEET":
        if not sig_present:
            reasons.append("Missing or invalid Signature")
    
    # For irrelevant fields, clear them and remove from reasons
    if doc_type == "STATUS_REPORT":
        # STATUS_REPORT doesn't need billable hours or signature
        fields["total_billable_hours"]["is_present"] = False
        fields["total_billable_hours"]["is_valid"] = False
        fields["signature_present"]["is_present"] = False
        fields["signature_present"]["is_valid"] = False
        # Remove any billable hours or signature reasons that might have been added
        reasons = [r for r in reasons if "Total Billable Hours" not in r and "Signature" not in r]
    if doc_type == "TIMESHEET":
        # TIMESHEET doesn't need hours worked
        fields["total_hours_worked"]["is_present"] = False
        fields["total_hours_worked"]["is_valid"] = False
        # Remove any hours worked reasons that might have been added
        reasons = [r for r in reasons if "Total Hours Worked" not in r]
    if doc_type == "OTHER":
        for k in fields:
            fields[k]["is_present"] = False
            fields[k]["is_valid"] = False
        reasons.append("Document is not a timesheet or status report")
    # 3. Overall verdict
    if doc_type == "TIMESHEET":
        required = ["employee_name", "client_name", "week_ending_date", "total_billable_hours", "signature_present"]
        valid = all(fields[k]["is_valid"] for k in required)
        overall_status = "VALID" if valid else "INVALID"
    elif doc_type == "STATUS_REPORT":
        required = [
            "employee_name",
            "client_name",
            "week_ending_date",
            "total_hours_worked",
        ]
        valid = all(fields[k]["is_valid"] for k in required)
        overall_status = "VALID" if valid else "INVALID"
    else:
        overall_status = "INVALID"
    return {
        "filename": filename,
        "doc_type": doc_type,
        "fields": fields,
        "overall_status": overall_status,
        "reasons": reasons
    }

# Example usage:
if __name__ == "__main__":
    # Example document text
    filename = "JohnDoe_Timesheet_11-21-2025.pdf"
    full_text = """
    WEEKLY TIME SHEET
    Employee Name: John Doe
    Client Name: Acme Corp
    For Week Ending: 11/21/2025
    Total Billable Hours: 40
    Signature: John Doe
    """
    result = validate_document(filename, full_text)
    print(json.dumps(result, indent=2))
