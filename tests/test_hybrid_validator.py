import json
import pytest
from hybrid_document_validator import validate_with_llm_and_python

# --- Helpers: fake Python validator results --- #
def make_py_result(doc_type="TIMESHEET", status="VALID", reasons=None, fields=None):
    return {
        "filename": "test.pdf",
        "doc_type": doc_type,
        "overall_status": status,
        "reasons": reasons or [],
        "fields": fields or {
            "employee_name": {"value": "John Doe", "is_present": True, "is_valid": True},
            "client_name": {"value": "Acme", "is_present": True, "is_valid": True},
            "week_ending_date": {"value": "11/21/2025", "is_present": True, "is_valid": True},
            "total_billable_hours": {"value": "40", "is_present": True, "is_valid": True},
            "total_hours_worked": {"value": "", "is_present": False, "is_valid": False},
            "signature_present": {"value": "true", "is_present": True, "is_valid": True},
        }
    }

def patch_validate_document(monkeypatch, py_result):
    import strict_document_validator
    def fake_validate_document(filename, full_text):
        return py_result
    monkeypatch.setattr(strict_document_validator, "validate_document", fake_validate_document)

# --- LLM stubs --- #
def llm_valid_timesheet(prompt: str) -> str:
    return json.dumps({
        "filename": "test.pdf",
        "doc_type": "TIMESHEET",
        "fields": {
            "employee_name": {"value": "John Doe", "is_present": True, "is_valid": True},
            "client_name": {"value": "Acme", "is_present": True, "is_valid": True},
            "week_ending_date": {"value": "11/21/2025", "is_present": True, "is_valid": True},
            "total_billable_hours": {"value": "40", "is_present": True, "is_valid": True},
            "total_hours_worked": {"value": "", "is_present": False, "is_valid": False},
            "signature_present": {"value": "true", "is_present": True, "is_valid": True},
        },
        "overall_status": "VALID",
        "reasons": []
    })

def llm_valid_status_report(prompt: str) -> str:
    return json.dumps({
        "filename": "test.pdf",
        "doc_type": "STATUS_REPORT",
        "fields": {
            "employee_name": {"value": "John Doe", "is_present": True, "is_valid": True},
            "client_name": {"value": "Acme", "is_present": True, "is_valid": True},
            "week_ending_date": {"value": "11/21/2025", "is_present": True, "is_valid": True},
            "total_billable_hours": {"value": "", "is_present": False, "is_valid": False},
            "total_hours_worked": {"value": "40", "is_present": True, "is_valid": True},
            "signature_present": {"value": "false", "is_present": False, "is_valid": False},
        },
        "overall_status": "VALID",
        "reasons": []
    })

def llm_other_invalid(prompt: str) -> str:
    return json.dumps({
        "filename": "test.pdf",
        "doc_type": "OTHER",
        "fields": {},
        "overall_status": "INVALID",
        "reasons": ["Document is not a timesheet or status report"]
    })

def llm_parse_error(prompt: str) -> str:
    # This will trigger JSON decode exception in validate_with_llm_and_python
    return "NOT_JSON"

# --- Tests --- #
def test_both_valid_timesheet(monkeypatch):
    py_result = make_py_result(doc_type="TIMESHEET", status="VALID")
    patch_validate_document(monkeypatch, py_result)
    result = validate_with_llm_and_python("test.pdf", "dummy text", llm_valid_timesheet)
    assert result["status"] == "VALID"
    assert result["doc_type"] == "TIMESHEET"
    assert result["reasons"] == []

def test_python_other_llm_valid_timesheet(monkeypatch):
    py_result = make_py_result(doc_type="OTHER", status="INVALID", reasons=["Unknown format"])
    patch_validate_document(monkeypatch, py_result)
    result = validate_with_llm_and_python("test.pdf", "dummy text", llm_valid_timesheet)
    assert result["status"] == "VALID"
    assert result["doc_type"] == "TIMESHEET"

def test_both_other_skipped(monkeypatch):
    py_result = make_py_result(doc_type="OTHER", status="INVALID", reasons=["Not a TS/SR"])
    patch_validate_document(monkeypatch, py_result)
    result = validate_with_llm_and_python("test.pdf", "dummy text", llm_other_invalid)
    assert result["status"] == "SKIPPED"
    assert result["doc_type"] == "OTHER"
    assert "not a timesheet or status report" in result["reasons"][0].lower()

def test_llm_failure_treat_as_unknown_trust_python_valid(monkeypatch):
    py_result = make_py_result(doc_type="TIMESHEET", status="VALID")
    patch_validate_document(monkeypatch, py_result)
    result = validate_with_llm_and_python("test.pdf", "dummy text", llm_parse_error)
    assert result["status"] == "VALID"
    assert result["doc_type"] == "TIMESHEET"
    assert any("LLM JSON parse error" in r for r in result["reasons"]) or result["reasons"] == []

def test_llm_failure_treat_as_unknown_trust_python_invalid(monkeypatch):
    py_result = make_py_result(
        doc_type="TIMESHEET",
        status="INVALID",
        reasons=["Missing or invalid Signature"]
    )
    patch_validate_document(monkeypatch, py_result)
    result = validate_with_llm_and_python("test.pdf", "dummy text", llm_parse_error)
    assert result["status"] == "INVALID"
    assert "Missing or invalid Signature" in result["reasons"]

def test_status_report_path(monkeypatch):
    py_result = make_py_result(
        doc_type="STATUS_REPORT",
        status="VALID",
        fields={
            "employee_name": {"value": "John Doe", "is_present": True, "is_valid": True},
            "client_name": {"value": "Acme", "is_present": True, "is_valid": True},
            "week_ending_date": {"value": "11/21/2025", "is_present": True, "is_valid": True},
            "total_billable_hours": {"value": "", "is_present": False, "is_valid": False},
            "total_hours_worked": {"value": "40", "is_present": True, "is_valid": True},
            "signature_present": {"value": "false", "is_present": False, "is_valid": False},
        }
    )
    patch_validate_document(monkeypatch, py_result)
    result = validate_with_llm_and_python("test.pdf", "dummy text", llm_valid_status_report)
    assert result["status"] == "VALID"
    assert result["doc_type"] == "STATUS_REPORT"
    assert result["fields"]["total_hours_worked"]["is_valid"] is True

def test_employee_name_mismatch(monkeypatch):
    # Filename context: John Doe, Document: Jane Smith
    py_result = make_py_result(doc_type="TIMESHEET", status="VALID")
    patch_validate_document(monkeypatch, py_result)
    def llm_mismatch(prompt: str) -> str:
        return json.dumps({
            "filename": "test.pdf",
            "doc_type": "TIMESHEET",
            "fields": {
                "employee_name": {"value": "Jane Smith", "is_present": True, "is_valid": True},
                "client_name": {"value": "Acme", "is_present": True, "is_valid": True},
                "week_ending_date": {"value": "11/21/2025", "is_present": True, "is_valid": True},
                "total_billable_hours": {"value": "40", "is_present": True, "is_valid": True},
                "total_hours_worked": {"value": "", "is_present": False, "is_valid": False},
                "signature_present": {"value": "true", "is_present": True, "is_valid": True},
            },
            "overall_status": "VALID",
            "reasons": []
        })
    result = validate_with_llm_and_python("John_Doe_11-21-2025.pdf", "dummy text", llm_mismatch)
    assert result["status"] == "INVALID"
    assert any("name in document does not match" in r.lower() for r in result["reasons"])
