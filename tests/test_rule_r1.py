from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import load_workbook

from app.excel.inspector import inspect_workbook
from app.excel.runner import check_pipeline_readiness, run_pipeline
from app.rules.base import RuleValidationError, TargetSheetExistsError
from app.rules.object_oss_note_combination import ObjectOssNoteCombinationRule
from tests.conftest import build_workbook_bytes


def test_requirement_1_end_to_end(tmp_path: Path, sample_atc_bytes: bytes) -> None:
    input_path = tmp_path / "input.xlsx"
    output_path = tmp_path / "input_updated.xlsx"
    input_path.write_bytes(sample_atc_bytes)
    original_bytes = input_path.read_bytes()

    report = run_pipeline(
        session_id="test-session",
        input_path=input_path,
        output_path=output_path,
        output_filename="input_updated.xlsx",
    )

    # Source file is never modified
    assert input_path.read_bytes() == original_bytes
    assert report.status == "success"
    assert report.sheets_before == ["Summary", "ATC", "Unique OSS Notes"]
    assert report.sheets_after == [
        "Summary",
        "ATC",
        "Unique OSS Notes",
        "Object OSS note combination",
        "Main Object list per type",
        "Numbers for PPT",
    ]

    r = report.rule_reports[0]
    assert r.action == "created"
    assert r.source_row_count == 11  # ignores trailing blank row
    assert r.filtered_row_count == 8  # excludes Out of Scope, "", None
    assert r.output_row_count == 5
    assert r.duplicates_removed == 3
    assert r.columns_output == [
        "SAP Note Number",
        "Object Name",
        "Object Type",
        "Functional Assessment",
        "Automated",
        "Occurrences",
    ]
    assert "Con" not in r.columns_output

    # Warning emitted for conflicting Automated value on (2050000, ZCL_ORDER_MGR)
    assert any("conflicting 'Automated'" in w for w in report.warnings)

    wb_in = load_workbook(input_path, data_only=False)
    wb = load_workbook(output_path, data_only=False)
    try:
        # Untouched sheets and formulas preserved identically
        assert wb["Summary"]["B2"].value == "=SUM(A2:A3)"
        assert wb["ATC"].max_row == wb_in["ATC"].max_row == 12  # 1 header + 11 data rows

        ws = wb["Object OSS note combination"]
        rows = list(ws.iter_rows(values_only=True))
        assert rows[0] == (
            "SAP Note Number",
            "Object Name",
            "Object Type",
            "Functional Assessment",
            "Automated",
            "Occurrences",
        )
        # Sorted ascending: 1, 12, 90012 (A_ALPHA_PROG), 90012 (Z_BILLING_RPT), 2050000
        assert rows[1:] == [
            (1, 234, "CLAS", "Technical", "Yes", 1),
            (12, 34, "CLAS", "Technical", "Yes", 1),
            (90012, "A_ALPHA_PROG", "PROG", "Technical", "Yes", 1),
            (90012, "Z_BILLING_RPT", "PROG", "Functional", "No", 2),
            (2050000, "ZCL_ORDER_MGR", "CLAS", "Technical", "Yes", 3),  # stable sort preserves first row's 'Automated'
        ]
    finally:
        wb_in.close()
        wb.close()


def test_missing_atc_sheet_raises_clear_error(tmp_path: Path) -> None:
    input_path = tmp_path / "no_atc.xlsx"
    input_path.write_bytes(build_workbook_bytes({"Sheet1": [["A", "B"], [1, 2]]}))

    sheets = inspect_workbook(input_path)
    readiness = check_pipeline_readiness(sheets)
    assert not readiness.ready
    assert any("ATC" in e for e in readiness.errors)

    with pytest.raises(RuleValidationError, match="ATC"):
        run_pipeline(
            session_id="s1",
            input_path=input_path,
            output_path=tmp_path / "out.xlsx",
            output_filename="out.xlsx",
        )


def test_missing_required_columns_raises_clear_error(tmp_path: Path) -> None:
    input_path = tmp_path / "missing_cols.xlsx"
    input_path.write_bytes(
        build_workbook_bytes(
            {"ATC": [["SAP Note Number", "Object Name"], ["123", "ZTEST"]]}
        )
    )
    with pytest.raises(RuleValidationError, match="Automated"):
        run_pipeline(
            session_id="s2",
            input_path=input_path,
            output_path=tmp_path / "out.xlsx",
            output_filename="out.xlsx",
            rules=[ObjectOssNoteCombinationRule()],
        )


def test_existing_target_sheet_conflict_and_replace(tmp_path: Path) -> None:
    input_path = tmp_path / "exists.xlsx"
    output_path = tmp_path / "out.xlsx"
    input_path.write_bytes(
        build_workbook_bytes(
            {
                "ATC": [
                    ["SAP Note Number", "Object Name", "Object Type", "Functional Assessment", "Automated"],
                    ["00100", " ZOBJ ", "CLAS", "Technical", "Yes"],
                ],
                "Object OSS note combination": [["OLD_HEADER"], ["OLD_VALUE"]],
            }
        )
    )

    with pytest.raises(TargetSheetExistsError):
        run_pipeline(
            session_id="s3",
            input_path=input_path,
            output_path=output_path,
            output_filename="out.xlsx",
            replace_existing=False,
            rules=[ObjectOssNoteCombinationRule()],
        )

    report = run_pipeline(
        session_id="s3",
        input_path=input_path,
        output_path=output_path,
        output_filename="out.xlsx",
        replace_existing=True,
        rules=[ObjectOssNoteCombinationRule()],
    )
    assert report.rule_reports[0].action == "replaced"
    assert report.total_output_rows == 1


def test_zero_matching_rows_creates_header_only_sheet_with_warning(tmp_path: Path) -> None:
    input_path = tmp_path / "zero_match.xlsx"
    output_path = tmp_path / "out.xlsx"
    input_path.write_bytes(
        build_workbook_bytes(
            {
                "ATC": [
                    ["SAP Note Number", "Object Name", "Object Type", "Functional Assessment", "Automated"],
                    ["100", "ZOBJ", "CLAS", "Not Applicable", "No"],
                ]
            }
        )
    )
    report = run_pipeline(
        session_id="s4",
        input_path=input_path,
        output_path=output_path,
        output_filename="out.xlsx",
        rules=[ObjectOssNoteCombinationRule()],
    )
    assert report.total_output_rows == 0
    assert any("Zero rows" in w for w in report.warnings)


def test_formula_like_text_is_stored_as_literal_string(tmp_path: Path) -> None:
    input_path = tmp_path / "formula_text.xlsx"
    output_path = tmp_path / "out.xlsx"
    input_path.write_bytes(
        build_workbook_bytes(
            {
                "ATC": [
                    ["SAP Note Number", "Object Name", "Object Type", "Functional Assessment", "Automated"],
                    ["100", "=CMD|' /C calc'!A0", "CLAS", "Technical", "No"],
                ]
            }
        )
    )
    run_pipeline(
        session_id="s5",
        input_path=input_path,
        output_path=output_path,
        output_filename="out.xlsx",
        rules=[ObjectOssNoteCombinationRule()],
    )
    wb = load_workbook(output_path)
    try:
        cell = wb["Object OSS note combination"]["B2"]
        assert cell.data_type == "s"
        assert cell.value == "=CMD|' /C calc'!A0"
    finally:
        wb.close()


def test_real_sap_atc_header_typo_and_unique_oss_notes_preserved(tmp_path: Path) -> None:
    """Matches the real SAP export: 'Object name', 'Functional Assesment' (single s), HCC/HPO, NA, #N/A."""
    headers = [
        "Priority", "Check Title", "Check Message", "Object name", "Object Type",
        "Exemption State", "Contact Person", "Package", "First Found On",
        "Object Responsible", "Last Changed by", "SAP Note Number", "Short Text",
        "Referenced Object Type", "Referenced Object Name", "Additional Info",
        "Simplification Item Category", "Change Category of Piecelist Items",
        "Description of Change Category", "Sub key", "Functional Assesment", "Automated",
    ]
    rows = [
        headers,
        [1, "Check", "Msg", "YCL_SKIP", "CLAS", "", "U1", "P1", "2026-12-10", "U1", "U1", None, "", "", "", "", "", "", "Not specified", "##", "HCC/HPO", "#N/A"],
        [1, "Check", "Msg", "ZABSAD", "TABL", "", "U1", "P1", "2026-12-10", "U1", "", 2602107, "Views", "TABL", "BSAD", "", "P", "T", "Technical", "2602107#BSAD#TABL", "NA", "NA"],
        [1, "Check", "Msg", "YYF_U_JV_AUTO", "PROG", "", "U1", "P1", "2026-12-10", "U1", "U1", 2610650, "AFLE", "DTEL", "WRBTR", "", "I", "T", "Technical", "2610650#WRBTR#DTEL", "Technical", "Semi-Automatic"],
        [1, "Check", "Msg", "YYF_U_JV_AUTO", "PROG", "", "U1", "P1", "2026-12-10", "U1", "U1", 2610650, "AFLE", "DTEL", "DMBTR", "", "I", "T", "Technical", "2610650#DMBTR#DTEL", "Technical", "Semi-Automatic"],
        [1, "Check", "Msg", "YYF_U_JV_AUTO", "PROG", "", "U1", "P1", "2026-12-10", "U1", "U1", 2610650, "AFLE", "DTEL", "DMBE2", "", "I", "T", "Technical", "2610650#DMBE2#DTEL", "Technical", "Semi-Automatic"],
        [1, "Check", "Msg", "ZF_ACCOUNTING_DOC_DELETE", "PROG", "", "U1", "P1", "2026-12-10", "U1", "U1", 1976487, "sFIN", "TABL", "BSIK", "", "I", "T", "Technical", "1976487#BSIK#TABL", "Functional", "NA"],
        [1, "Check", "Msg", "ZF_ACCOUNTING_DOC_DELETE", "PROG", "", "U1", "P1", "2026-12-10", "U1", "U1", 1976487, "sFIN", "TABL", "BSAK", "", "I", "T", "Technical", "1976487#BSAK#TABL", "Functional", "NA"],
    ]
    input_path = tmp_path / "real_atc.xlsx"
    output_path = tmp_path / "real_atc_updated.xlsx"
    input_path.write_bytes(
        build_workbook_bytes(
            {
                "ATC": rows,
                "Unique OSS Notes": [
                    ["OSS Note Number", "Description", "No of Issues", "Scope", "SST Action", "Issue Type"],
                    [2215424, "MATNR", 3, "Technical", "Semi-Automatic", "MATNR"],
                    [1976487, "sFIN", 2, "Functional", "NA", "Obsolete"],
                ],
            }
        )
    )

    sheets = inspect_workbook(input_path)
    readiness = check_pipeline_readiness(sheets)
    assert readiness.ready is True

    report = run_pipeline(
        session_id="real",
        input_path=input_path,
        output_path=output_path,
        output_filename="real_atc_updated.xlsx",
    )
    assert report.sheets_after == [
        "ATC",
        "Unique OSS Notes",
        "Object OSS note combination",
        "Main Object list per type",
        "Numbers for PPT",
    ]
    r = report.rule_reports[0]
    assert r.source_row_count == 7
    assert r.filtered_row_count == 5  # Skips HCC/HPO and NA
    assert r.output_row_count == 2
    assert r.duplicates_removed == 3

    wb = load_workbook(output_path)
    try:
        assert wb["Unique OSS Notes"]["B2"].value == "MATNR"
        out_rows = list(wb["Object OSS note combination"].iter_rows(values_only=True))
        assert out_rows[1:] == [
            (1976487, "ZF_ACCOUNTING_DOC_DELETE", "PROG", "Functional", "NA", 2),
            (2610650, "YYF_U_JV_AUTO", "PROG", "Technical", "Semi-Automatic", 3),
        ]
    finally:
        wb.close()
