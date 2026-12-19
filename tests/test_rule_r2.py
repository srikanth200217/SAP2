from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import load_workbook

from app.excel.runner import run_pipeline
from app.rules.base import TargetSheetExistsError
from app.rules.main_object_list_per_type import MainObjectListPerTypeRule
from tests.conftest import build_workbook_bytes


def test_requirement_2_all_object_type_groups_and_deduplication(tmp_path: Path) -> None:
    rows = [
        ["SAP Note Number", "Object name", "Object Type", "Functional Assesment", "Automated"],
        # PROG group: PROG, MODP, SUBP
        ["100", " Z_PROG_1 ", "PROG", "Technical", "Automatic"],
        ["101", "Z_PROG_1", "prog", " technical ", "Manual"],  # duplicate after norm -> NOT counted again
        ["102", "Z_PROG_1", "PROG", "Functional", "NA"],  # same object, Functional -> counted in Functional!
        ["103", "Z_MODP_1", "MODP", "Technical", "Automatic"],
        ["104", "Z_SUBP_1", "SUBP", "Functional", "NA"],
        ["105", "Z_SUBP_2", "SUBP", "Functional", "NA"],
        # FUGR group: FUGR, FUGS, FUGX
        ["200", "Z_FUGR_1", "FUGR", "Technical", "Automatic"],
        ["201", "Z_FUGR_1", "FUGR", "Technical", "Automatic"],  # duplicate
        ["202", "Z_FUGS_1", "FUGS", "Technical", "Semi-Automatic"],
        ["203", "Z_FUGX_1", "FUGX", "Functional", "NA"],
        ["204", "Z_FUGX_1", "FUGX", "functional", "NA"],  # duplicate
        # CLAS group: CLAS, INTF
        ["300", "Z_CLAS_1", "CLAS", "Technical", "Automatic"],
        ["301", "Z_CLAS_2", "CLAS", "Technical", "Automatic"],
        ["302", "Z_INTF_1", "INTF", "Technical", "Automatic"],
        ["303", "Z_INTF_2", "INTF", "Functional", "NA"],
        ["304", "Z_INTF_2", "INTF", "Functional", "NA"],  # duplicate
        # Excluded Assessment values
        ["400", "Z_SKIP_HCC", "PROG", "HCC/HPO", "#N/A"],
        ["401", "Z_SKIP_NA", "CLAS", "NA", "NA"],
        # Excluded Object Types (triggers unmapped warning)
        ["500", "Z_TABL_1", "TABL", "Technical", "Automatic+Manual"],
        ["501", "Z_VIEW_1", "VIEW", "Functional", "NA"],
    ]

    input_path = tmp_path / "r2_input.xlsx"
    output_path = tmp_path / "r2_output.xlsx"
    input_path.write_bytes(build_workbook_bytes({"ATC": rows}))

    report = run_pipeline(
        session_id="r2-test",
        input_path=input_path,
        output_path=output_path,
        output_filename="r2_output.xlsx",
        rules=[MainObjectListPerTypeRule()],
    )

    assert report.sheets_before == ["ATC"]
    assert report.sheets_after == ["ATC", "Main Object list per type"]

    r = report.rule_reports[0]
    assert r.action == "created"
    assert r.source_row_count == 20
    assert r.filtered_row_count == 18  # Excludes HCC/HPO and NA
    assert r.duplicates_removed == 4  # 1 PROG tech, 1 FUGR tech, 1 FUGX func, 1 INTF func
    assert r.output_row_count == 3
    assert any("outside PROG/FUGR/CLAS" in w for w in report.warnings)

    wb = load_workbook(output_path)
    try:
        ws = wb["Main Object list per type"]
        out_rows = list(ws.iter_rows(values_only=True))
        assert out_rows == [
            ("Object Type", "Technical Impact", "Functional Impact"),
            ("PROG", 2, 3),  # Tech: Z_PROG_1, Z_MODP_1 | Func: Z_PROG_1, Z_SUBP_1, Z_SUBP_2
            ("FUGR", 2, 1),  # Tech: Z_FUGR_1, Z_FUGS_1 | Func: Z_FUGX_1
            ("CLAS", 3, 1),  # Tech: Z_CLAS_1, Z_CLAS_2, Z_INTF_1 | Func: Z_INTF_2
        ]
    finally:
        wb.close()


def test_requirement_2_existing_sheet_conflict_and_replace(tmp_path: Path) -> None:
    input_path = tmp_path / "r2_conflict.xlsx"
    output_path = tmp_path / "r2_conflict_out.xlsx"
    input_path.write_bytes(
        build_workbook_bytes(
            {
                "ATC": [
                    ["Object Name", "Object Type", "Functional Assessment"],
                    ["Z_ONE", "PROG", "Technical"],
                ],
                "Main Object list per type": [["OLD"]],
            }
        )
    )

    with pytest.raises(TargetSheetExistsError):
        run_pipeline(
            session_id="r2-c",
            input_path=input_path,
            output_path=output_path,
            output_filename="out.xlsx",
            replace_existing=False,
            rules=[MainObjectListPerTypeRule()],
        )

    report = run_pipeline(
        session_id="r2-c",
        input_path=input_path,
        output_path=output_path,
        output_filename="out.xlsx",
        replace_existing=True,
        rules=[MainObjectListPerTypeRule()],
    )
    assert report.rule_reports[0].action == "replaced"


def test_requirement_2_zero_matches_returns_zero_counts(tmp_path: Path) -> None:
    input_path = tmp_path / "r2_zero.xlsx"
    output_path = tmp_path / "r2_zero_out.xlsx"
    input_path.write_bytes(
        build_workbook_bytes(
            {
                "ATC": [
                    ["Object Name", "Object Type", "Functional Assessment"],
                    ["Z_SKIP", "PROG", "HCC/HPO"],
                ]
            }
        )
    )
    report = run_pipeline(
        session_id="r2-z",
        input_path=input_path,
        output_path=output_path,
        output_filename="out.xlsx",
        rules=[MainObjectListPerTypeRule()],
    )
    assert any("Zero rows" in w for w in report.warnings)
    assert report.preview_rows == [
        {"Object Type": "PROG", "Technical Impact": 0, "Functional Impact": 0},
        {"Object Type": "FUGR", "Technical Impact": 0, "Functional Impact": 0},
        {"Object Type": "CLAS", "Technical Impact": 0, "Functional Impact": 0},
    ]
