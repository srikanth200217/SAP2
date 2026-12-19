from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import load_workbook

from app.excel.inspector import inspect_workbook
from app.excel.runner import check_pipeline_readiness, run_pipeline
from app.rules.base import RuleValidationError, TargetSheetExistsError
from app.rules.numbers_for_ppt import NumbersForPptRule, _pct_value
from tests.conftest import build_workbook_bytes


def _sample_r3_sheets() -> dict[str, list[list]]:
    # Note: 'Object name' lowercase n, 'Functional Assesment' single s (real SAP export)
    atc = [
        ["Priority", "Check", "Msg", "Object name", "Object Type", "Functional Assesment", "Automated"],
        # Overlapping object: Z_SHARED (PROG) appears in BOTH Technical and Functional
        [1, "C", "M", " Z_SHARED ", "PROG", "Technical", "Automatic"],
        [1, "C", "M", "Z_SHARED", "PROG", "technical", "Automatic"],  # duplicate Tech pair
        [1, "C", "M", "Z_SHARED", "PROG", "Functional", "NA"],  # also Func pair
        [1, "C", "M", "Z_TECH_ONLY", "CLAS", "Technical", "Semi-Automatic"],
        [1, "C", "M", "Z_FUNC_ONLY", "FUGR", "Functional", "NA"],
        # Same name, different Object Type -> distinct (Object Name, Object Type) pair
        [1, "C", "M", "Z_TECH_ONLY", "INTF", "Technical", "Manual"],
        # Excluded from unique S4H objects (HCC/HPO & NA)
        [1, "C", "M", "Z_HCC", "PROG", "HCC/HPO", "#N/A"],
        [1, "C", "M", "Z_NA", "TABL", "NA", "NA"],
    ]
    # Add 200 more dummy HCC/HPO rows so B2 = 208 and percentages < 1% trigger cleanly
    for i in range(200):
        atc.append([2, "C", "M", f"Z_HCC_{i}", "TABL", "HCC/HPO", "#N/A"])

    oss = [
        [
            "OSS Note Number",
            "Description",
            "No of Issues",
            "Scope",
            "SST Action",
            "Issue Type",
            "SST Rule No.",
            "Additional Comments",
        ],
        [1001, "NA scope", 5, "NA", "NA", "NA", "", ""],
        [1002, "Func issue", 20, "Functional", "NA", "Data Model Changes", "", ""],
        [1003, "MATNR", 50, "Technical", "Automatic", "MATNR", "R1", ""],
        [1003, "MATNR dup note", 40, "Technical", "Automatic + Manual", "MATNR", "R2", ""],
        [1004, "AFLE", 30, "Technical", "Semi-Automatic", "Amount Field Length Extension (AFLE)", "R3", ""],
        [1005, "Obsolete", 60, "Technical", "Semi-Automatic", "Obsolete", "R4", ""],
        [1006, "ObjList", 1, "Technical", "Manual", "Object List Number Field Length Extension", "R5", ""],
        [1007, "SFLE", 1, "Technical", "Automatic", "Segment field length extension (SFLE)", "R6", ""],
    ]
    # Sums: B6 = 5+20+50+40+30+60+1+1 = 207; B7 (NA) = 5; B8 (S4H Relevant) = 202
    # Distinct OSS Note Numbers = 7 (1001..1007)
    # B2 = 208, B3 = 208 - 207 = 1
    # B9 (Functional) = 20 -> 20/202*100 = 9.9 -> 10
    # B10 (MATNR) = 90 -> 45
    # B11 (AFLE) = 30 -> 15
    # B12 (Data Model Changes) = 20 -> 10
    # B13 (Obsolete) = 60 -> 30
    # B14 (ObjList) = 1 -> 0.495% -> "<1"
    # B15 (SFLE) = 1 -> 0.495% -> "<1"
    # B16 (Automatic + Automatic + Manual) = 50 + 40 + 1 = 91 -> 45
    # B17 (Semi-Automatic) = 30 + 60 = 90 -> 45
    # B18 (Manual) = 1 -> 0.495% -> "<1"
    # F14 = 91 + 90 + 1 = 182 -> 90
    return {"ATC": atc, "Unique OSS Notes": oss}


def test_pct_value_helper() -> None:
    assert _pct_value(0, 100) == 0
    assert _pct_value(10, 0) == 0
    assert _pct_value(1, 202) == "<1"
    assert _pct_value(12, 13319) == "<1"
    assert _pct_value(64, 13319) == "<1"
    assert _pct_value(2040, 13319) == 15
    assert _pct_value(11279, 13319) == 85


def test_requirement_3_formulas_labels_and_unique_objects(tmp_path: Path) -> None:
    input_path = tmp_path / "r3_input.xlsx"
    output_path = tmp_path / "r3_output.xlsx"
    input_path.write_bytes(build_workbook_bytes(_sample_r3_sheets()))

    report = run_pipeline(
        session_id="r3-test",
        input_path=input_path,
        output_path=output_path,
        output_filename="r3_output.xlsx",
        rules=[NumbersForPptRule()],
    )

    assert report.sheets_before == ["ATC", "Unique OSS Notes"]
    assert report.sheets_after == ["ATC", "Unique OSS Notes", "Numbers for PPT"]
    assert report.warnings == []

    # Verify computed preview values
    preview_map = {row["Metric"]: row for row in report.preview_rows}
    assert preview_map["Total number of Code Inspector Issues"]["Count"] == 208
    assert preview_map["Total HCC/HPO Issues"]["Count"] == 1
    assert preview_map["Total Number of OSS Notes Analysed"]["Count"] == 7
    assert preview_map["Total Occurrences Impacted for OSS Notes"]["Count"] == 207
    assert preview_map["Issues Not Relevant (NA under Scope)"]["Count"] == 5
    assert preview_map["S/4HANA CI Relevant Issues"]["Count"] == 202
    assert preview_map["Issues with Functional Impact"]["Count"] == 20
    assert preview_map["Issues with Functional Impact"]["Percentage"] == 10
    assert preview_map["Issues for Field Extension MATNR"]["Count"] == 90
    assert preview_map["Issues for Amount Field Length Extension"]["Count"] == 30
    assert preview_map["Issues with Data Model Changes"]["Count"] == 20
    assert preview_map["Issues with Obsolete SAP Components"]["Count"] == 60
    assert preview_map["Issues for Object List Number Field Extension"]["Count"] == 1
    assert preview_map["Issues for Object List Number Field Extension"]["Percentage"] == "<1"
    assert preview_map["Issues for Segment field length extension"]["Count"] == 1
    assert preview_map["Issues for Segment field length extension"]["Percentage"] == "<1"
    assert preview_map["Automated (Automatic + Automatic+Manual)"]["Count"] == 91
    assert preview_map["Semi-Automated"]["Count"] == 90
    assert preview_map["Manual Corrections"]["Count"] == 1
    assert preview_map["Manual Corrections"]["Percentage"] == "<1"
    assert preview_map["Total No of Unique Objs (S4H)"]["Count"] == 4
    assert preview_map["Functional Impact — No of Unique Objs"]["Count"] == 2
    assert preview_map["Technical Impact — Count"]["Count"] == 182
    assert preview_map["Technical Impact — No of Unique Objs"]["Count"] == 3

    # Verify actual Excel formulas and static unique object counts in workbook
    wb = load_workbook(output_path, data_only=False)
    try:
        assert wb.calculation.fullCalcOnLoad is True
        assert wb.calculation.calcMode == "auto"

        # Untouched source sheets preserved
        assert wb["ATC"].max_row == 209
        assert wb["Unique OSS Notes"].max_row == 9

        ws = wb["Numbers for PPT"]
        # Left Table headers
        assert (ws["B1"].value, ws["C1"].value, ws["D1"].value) == ("Count", "Percentage", "Formulae")
        # Left Table live formulas (dynamic column letters: ATC Object name = D, Unique OSS Notes: A=Note, C=Count, D=Scope, E=SST, F=IssueType)
        assert ws["B2"].value == "=COUNTA('ATC'!$D$2:$D$209)"
        assert ws["B3"].value == "=B2-B6"
        assert "SUMPRODUCT(" in ws["B5"].value and "COUNTIF(" in ws["B5"].value
        assert ws["B6"].value == "=SUM('Unique OSS Notes'!$C$2:$C$9)"
        assert ws["B7"].value == '=SUMIF(\'Unique OSS Notes\'!$D$2:$D$9,"NA",\'Unique OSS Notes\'!$C$2:$C$9)'
        assert ws["B8"].value == "=B6-B7"
        assert ws["B9"].value == '=SUMIF(\'Unique OSS Notes\'!$D$2:$D$9,"Functional",\'Unique OSS Notes\'!$C$2:$C$9)'
        assert '"<1"' in ws["C9"].value
        assert 'Amount Field Length Extension (AFLE)' in ws["B11"].value
        assert 'Segment field length extension (SFLE)' in ws["B15"].value
        assert 'SUMIF(\'Unique OSS Notes\'!$E$2:$E$9,"Automatic"' in ws["B16"].value
        assert 'SUMIF(\'Unique OSS Notes\'!$E$2:$E$9,"Automatic + Manual"' in ws["B16"].value
        assert 'SUMIF(\'Unique OSS Notes\'!$E$2:$E$9,"Semi-Automatic"' in ws["B17"].value
        assert 'SUMIF(\'Unique OSS Notes\'!$E$2:$E$9,"Manual"' in ws["B18"].value
        assert ws["B19"].value == '=SUMIF(\'Unique OSS Notes\'!$D$2:$D$9,"Functional",\'Unique OSS Notes\'!$C$2:$C$9)'

        # Right Table live formulas & static deduplicated object counts
        assert (ws["F1"].value, ws["G1"].value) == ("Count", "Formulae")
        assert ws["F6"].data_type == "f" and ws["F6"].value == "=B8"
        assert ws["F7"].value == 4  # Z_SHARED/PROG, Z_TECH_ONLY/CLAS, Z_FUNC_ONLY/FUGR, Z_TECH_ONLY/INTF
        assert ws["F9"].data_type == "f" and ws["F9"].value == "=B9"
        assert ws["F10"].data_type == "f" and ws["F10"].value == '=IF(F6=0,0,IF(F9=0,0,IF(F9/F6*100<1,"<1",ROUND(F9/F6*100,0))))'
        assert ws["F11"].value == 2  # Z_SHARED/PROG, Z_FUNC_ONLY/FUGR
        assert ws["F14"].data_type == "f" and ws["F14"].value == "=B16+B17+B18"
        assert ws["F15"].data_type == "f" and ws["F15"].value == '=IF(F6=0,0,IF(F14=0,0,IF(F14/F6*100<1,"<1",ROUND(F14/F6*100,0))))'
        assert ws["F16"].value == 3  # Z_SHARED/PROG, Z_TECH_ONLY/CLAS, Z_TECH_ONLY/INTF

        # Description columns (D, G) starting with '=' must stay literal text, NOT formulas
        for desc_ref in ("D3", "G6", "G9", "G10", "G14", "G15"):
            assert ws[desc_ref].data_type == "s", f"{desc_ref} should be literal string"

        # A6 should keep exact text with rich-text orange color on 'Occurrences' only
        assert ws["A6"].value == "Total Occurrences Impacted for OSS Notes"
    finally:
        wb.close()

    wb_rich = load_workbook(output_path, rich_text=True)
    try:
        rich_a6 = wb_rich["Numbers for PPT"]["A6"].value
        assert len(rich_a6) == 3
        assert rich_a6[0].text == "Total "
        assert rich_a6[1].text == "Occurrences"
        assert rich_a6[1].font.color.rgb.endswith("C55A11")
        assert rich_a6[2].text == " Impacted for OSS Notes"
    finally:
        wb_rich.close()

    # Verify cached formula values appear immediately in Protected View / data_only=True
    wb_vals = load_workbook(output_path, data_only=True)
    try:
        ws_v = wb_vals["Numbers for PPT"]
        assert ws_v["B2"].value == 208
        assert ws_v["B3"].value == 1
        assert ws_v["B5"].value == 7
        assert ws_v["B6"].value == 207
        assert ws_v["B7"].value == 5
        assert ws_v["B8"].value == 202
        assert ws_v["B9"].value == 20
        assert ws_v["C9"].value == 10
        assert ws_v["B10"].value == 90
        assert ws_v["B11"].value == 30
        assert ws_v["B12"].value == 20
        assert ws_v["B13"].value == 60
        assert ws_v["B14"].value == 1
        assert ws_v["C14"].value == "<1"
        assert ws_v["B15"].value == 1
        assert ws_v["C15"].value == "<1"
        assert ws_v["B16"].value == 91
        assert ws_v["B17"].value == 90
        assert ws_v["B18"].value == 1
        assert ws_v["C18"].value == "<1"
        assert ws_v["B19"].value == 20
        assert ws_v["F6"].value == 202
        assert ws_v["F7"].value == 4
        assert ws_v["F9"].value == 20
        assert ws_v["F10"].value == 10
        assert ws_v["F11"].value == 2
        assert ws_v["F14"].value == 182
        assert ws_v["F15"].value == 90
        assert ws_v["F16"].value == 3
    finally:
        wb_vals.close()


def test_requirement_3_missing_oss_sheet_error(tmp_path: Path) -> None:
    input_path = tmp_path / "no_oss.xlsx"
    input_path.write_bytes(
        build_workbook_bytes(
            {
                "ATC": [
                    ["SAP Note Number", "Object Name", "Object Type", "Functional Assessment", "Automated"],
                    [100, "ZOBJ", "CLAS", "Technical", "Yes"],
                ]
            }
        )
    )

    sheets = inspect_workbook(input_path)
    readiness = check_pipeline_readiness(sheets)
    assert not readiness.ready
    assert any("Unique OSS Notes" in e for e in readiness.errors)

    with pytest.raises(RuleValidationError, match="Unique OSS Notes"):
        run_pipeline(
            session_id="r3-missing",
            input_path=input_path,
            output_path=tmp_path / "out.xlsx",
            output_filename="out.xlsx",
            rules=[NumbersForPptRule()],
        )


def test_requirement_3_negative_hcc_warning(tmp_path: Path) -> None:
    input_path = tmp_path / "r3_neg.xlsx"
    output_path = tmp_path / "r3_neg_out.xlsx"
    input_path.write_bytes(
        build_workbook_bytes(
            {
                "ATC": [
                    ["Object Name", "Object Type", "Functional Assessment"],
                    ["ZOBJ", "CLAS", "Technical"],
                ],
                "Unique OSS Notes": [
                    ["OSS Note Number", "No of Issues", "Scope", "SST Action", "Issue Type"],
                    [100, 10, "Technical", "Automatic", "MATNR"],
                ],
            }
        )
    )
    report = run_pipeline(
        session_id="r3-neg",
        input_path=input_path,
        output_path=output_path,
        output_filename="out.xlsx",
        rules=[NumbersForPptRule()],
    )
    assert any("negative" in w.lower() for w in report.warnings)


def test_requirement_3_existing_target_sheet_conflict_and_replace(tmp_path: Path) -> None:
    sheets = _sample_r3_sheets()
    sheets["Numbers for PPT"] = [["OLD"]]
    input_path = tmp_path / "r3_exists.xlsx"
    output_path = tmp_path / "r3_exists_out.xlsx"
    input_path.write_bytes(build_workbook_bytes(sheets))

    with pytest.raises(TargetSheetExistsError):
        run_pipeline(
            session_id="r3-c",
            input_path=input_path,
            output_path=output_path,
            output_filename="out.xlsx",
            replace_existing=False,
            rules=[NumbersForPptRule()],
        )

    report = run_pipeline(
        session_id="r3-c",
        input_path=input_path,
        output_path=output_path,
        output_filename="out.xlsx",
        replace_existing=True,
        rules=[NumbersForPptRule()],
    )
    assert report.rule_reports[0].action == "replaced"
