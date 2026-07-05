import sys
import os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from guardrail import run_guardrail, build_corrected_workbook


def test_clean_file_has_no_issues(clean_xlsx):
    report = run_guardrail(clean_xlsx)
    assert report.total_issues == 0
    assert report.affected_columns == []
    assert report.total_rows == 2


def test_corrupted_file_flags_expected_issue_types(corrupted_xlsx):
    report = run_guardrail(corrupted_xlsx)
    assert report.total_issues > 0
    issue_types = {i.issue_type for i in report.issues}
    assert "stored_as_number" in issue_types
    assert "precision_drift_openpyxl" in issue_types
    assert "rule_violation" in issue_types
    assert "ICCID" in report.affected_columns
    assert "IMSI" in report.affected_columns


def test_clean_rows_are_not_flagged(corrupted_xlsx):
    report = run_guardrail(corrupted_xlsx)
    flagged_rows = {i.row for i in report.issues}
    # row 1 (Alice) is correctly formatted and must not appear
    assert 1 not in flagged_rows


def test_corrected_workbook_marks_unrecoverable_cells(corrupted_xlsx):
    wb, log = build_corrected_workbook(corrupted_xlsx)
    assert "Guardrail Log" in wb.sheetnames
    statuses = {entry.status for entry in log}
    assert "unrecoverable" in statuses
    assert any(e.status == "unrecoverable" and e.column_name == "ICCID" for e in log)


def test_corrected_workbook_fixes_safe_cells(clean_xlsx):
    # nothing to fix in an already-clean file
    wb, log = build_corrected_workbook(clean_xlsx)
    assert log == []


def test_column_rule_autodetection():
    from guardrail import guess_rule_for_column
    assert guess_rule_for_column("ICCID").name == "ICCID"
    assert guess_rule_for_column("imsi_number").name == "IMSI"
    assert guess_rule_for_column("CustomerName") is None
