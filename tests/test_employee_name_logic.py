import unittest
from unittest.mock import patch

import strict_document_validator as sdv
import timesheet_automation
from timesheet_automation import employee_name_matches


class EmployeeNameLogicTests(unittest.TestCase):
    def test_employee_name_field_strips_week_ending(self) -> None:
        text = (
            "WEEKLY TIME SHEET\n"
            "Employee Name: Prashanth Perumalla For Week Ending: 12/5/2025\n"
            "Client Name: Example Client\n"
            "Total Billable Hours: 40\n"
            "Week Ending: 12/5/2025\n"
            "Signature: John Doe\n"
        )
        result = sdv.validate_document("Prashanth_Perumalla_Valid2.pdf", text)
        emp_field = result["fields"]["employee_name"]
        self.assertEqual(emp_field["value"], "Prashanth Perumalla")
        self.assertTrue(emp_field["is_valid"])

    def test_employee_name_match_allows_noise_tokens(self) -> None:
        expected = "Prashanth Perumalla"
        doc_value = "Prashanth Perumalla For Week Ending: 12/5/2025"
        self.assertTrue(employee_name_matches(expected, doc_value))
        doc_value_with_valid = "Prashanth Perumalla Valid"
        self.assertTrue(employee_name_matches(expected, doc_value_with_valid))

    def test_employee_name_mismatch_detects_wrong_person(self) -> None:
        self.assertFalse(employee_name_matches("John Doe", "Jane Smith"))
        self.assertFalse(employee_name_matches("Jane Smith", "John Doe"))

    def test_single_token_employee_name_is_valid(self) -> None:
        text = (
            "WEEKLY TIME SHEET\n"
            "Employee Name: Chiru\n"
            "Client Name: Example Client\n"
            "Total Billable Hours: 40\n"
            "Week Ending: 12/5/2025\n"
            "Signature: John Doe\n"
        )
        result = sdv.validate_document("Chiru.pdf", text)
        emp_field = result["fields"]["employee_name"]
        self.assertEqual(emp_field["value"], "Chiru")
        self.assertTrue(emp_field["is_valid"])

    def test_missing_client_name_flags_invalid_timesheet(self) -> None:
        text = (
            "WEEKLY TIME SHEET\n"
            "Employee Name: Test User\n"
            "Client Name:\n"
            "Total Billable Hours: 40\n"
            "Week Ending: 12/5/2025\n"
            "Signature: John Doe\n"
        )
        result = sdv.validate_document("Test_Timesheet.pdf", text)
        client_field = result["fields"]["client_name"]
        self.assertFalse(client_field["is_valid"])
        self.assertIn("Missing or invalid Client Name", result["reasons"])


class OutputPathStructureTests(unittest.TestCase):
    def test_timesheet_paths_include_month_folder(self) -> None:
        with patch.object(timesheet_automation, "REMOTE_TIMESHEET_ROOT", "/Timesheet_Status_report_auto"), \
             patch.object(timesheet_automation, "REMOTE_STATUS_ROOT", "/Timesheet_Status_report_auto"), \
             patch("timesheet_automation.ensure_remote_folder") as mocked_folder:
            path = timesheet_automation.resolve_output_path(
                "TIMESHEET",
                "Prashanth Perumalla",
                "12/05/2025",
            )
        mocked_folder.assert_called_once()
        expected = timesheet_automation.normalize_remote_path(
            "/Timesheet_Status_report_auto/Prashanth_Perumalla/Timesheets/2025/December/Prashanth_Perumalla_December_5_2025.pdf"
        )
        self.assertEqual(path, expected)

    def test_status_report_paths_include_month_folder(self) -> None:
        with patch.object(timesheet_automation, "REMOTE_TIMESHEET_ROOT", "/Timesheet_Status_report_auto"), \
             patch.object(timesheet_automation, "REMOTE_STATUS_ROOT", "/Timesheet_Status_report_auto"), \
             patch("timesheet_automation.ensure_remote_folder") as mocked_folder:
            path = timesheet_automation.resolve_output_path(
                "STATUS_REPORT",
                "Prashanth Perumalla",
                "12/05/2025",
            )
        mocked_folder.assert_called_once()
        expected = timesheet_automation.normalize_remote_path(
            "/Timesheet_Status_report_auto/Prashanth_Perumalla/Status Reports/2025/December/Prashanth_Perumalla_December_5_2025.pdf"
        )
        self.assertEqual(path, expected)


class ExportLogReportTests(unittest.TestCase):
    def test_export_run_log_uploads_expected_xlsx(self) -> None:
        rows = [
            {
                "timestamp": "2025-12-13 13:20:00",
                "filename": "Valid.pdf",
                "employee_name": "Test User",
                "file_type": "PDF",
                "status": "PROCESSED",
                "validation_message": "",
                "destination": "/remote/path",
                "reason_for_rejection": "",
                "doc_type": "TIMESHEET",
                "email_sender": "test@example.com",
            },
            {
                "timestamp": "2025-12-13 13:20:01",
                "filename": "Skipped.pdf",
                "employee_name": "Test User",
                "file_type": "PDF",
                "status": "SKIPPED",
                "validation_message": "",
                "destination": "",
                "reason_for_rejection": "",
                "doc_type": "TIMESHEET",
                "email_sender": "test@example.com",
            },
        ]
        with patch.object(timesheet_automation, "REMOTE_LOG_ROOT", "/logs"), \
             patch("timesheet_automation.upload_file_to_remote") as mocked_upload, \
             patch("timesheet_automation.ensure_remote_folder") as mocked_folder, \
             patch("timesheet_automation.datetime") as mocked_datetime:
            from datetime import datetime as real_datetime

            mocked_datetime.now.return_value = real_datetime(2025, 12, 13, 13, 30, 0)
            timesheet_automation.export_run_log(rows)
        mocked_folder.assert_called_once_with(timesheet_automation.normalize_remote_path("/logs"))
        args, _ = mocked_upload.call_args
        remote_target = timesheet_automation.normalize_remote_path(
            "/logs/log_report_20251213_133000.xlsx"
        )
        self.assertEqual(args[1], remote_target)


if __name__ == "__main__":
    unittest.main()
