from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook

from app.storage import SessionStore


def build_workbook_bytes(sheets: dict[str, list[list[Any]]], *, add_summary_formula: bool = False) -> bytes:
    """Create an in-memory .xlsx workbook from sheet -> list of rows."""
    wb = Workbook()
    first = True
    for name, rows in sheets.items():
        if first:
            ws = wb.active
            ws.title = name
            first = False
        else:
            ws = wb.create_sheet(title=name)
        for row in rows:
            ws.append(row)

    if add_summary_formula and "Summary" in wb.sheetnames:
        ws = wb["Summary"]
        ws["B2"] = "=SUM(A2:A3)"

    buf = BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


@pytest.fixture
def sample_atc_bytes() -> bytes:
    """Realistic SAP ATC workbook with leading zeros, spaces, duplicates, untouched sheet & formula."""
    return build_workbook_bytes(
        {
            "Summary": [
                ["Value", "Total"],
                [10, None],
                [25, None],
            ],
            "ATC": [
                [
                    "Priority",
                    "SAP Note Number",
                    "Object Name",
                    "Object Type",
                    "Functional Assessment",
                    "Automated",
                    "Message",
                ],
                # Duplicates after Fixed-Width cleanup (leading zeros + spaces + case differences)
                [1, "0002050000", "  ZCL_ORDER_MGR  ", "CLAS", " Technical ", "Yes", "Finding 1"],
                [1, "2050000", "ZCL_ORDER_MGR", "CLAS", "technical", "Yes", "Finding 2"],
                [2, " 002050000\u00a0", "ZCL_ORDER_MGR", "CLAS", "TECHNICAL", "No", "Conflict automated"],
                # Distinct row with numeric note smaller than 2050000 (tests numeric-aware sort)
                [2, "00090012", "Z_BILLING_RPT", "PROG", "Functional", "No", "Finding 3"],
                [2, "90012", "Z_BILLING_RPT", "PROG", "Functional", "No", "Finding 4"],
                # Same note, different Object Name (secondary sort A->Z)
                [1, "90012", "A_ALPHA_PROG", "PROG", "Technical", "Yes", "Finding 5"],
                # Filtered OUT rows
                [3, "111111", "Z_IGNORED", "PROG", "Out of Scope", "No", "Skip 1"],
                [3, "222222", "Z_BLANK_FA", "TABL", "", "No", "Skip 2"],
                [3, "333333", "Z_NONE_FA", "TABL", None, "No", "Skip 3"],
                # Collision test: ("12", "34") vs ("1", "234") MUST NOT collide
                [2, "12", "34", "CLAS", "Technical", "Yes", "Collision A"],
                [2, "1", "234", "CLAS", "Technical", "Yes", "Collision B"],
                # Completely blank trailing row should be ignored
                [None, None, None, None, None, None, None],
            ],
            "Unique OSS Notes": [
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
                [2215424, "MATNR Field Length", 2, "Technical", "Automatic", "MATNR", "R1", ""],
                [2610650, "AFLE", 2, "Technical", "Semi-Automatic", "Amount Field Length Extension (AFLE)", "R2", ""],
                [2215424, "MATNR Duplicate Note", 1, "Technical", "Automatic + Manual", "Data Model Changes", "R3", ""],
                [1976487, "sFIN Obsolete", 1, "Functional", "Manual", "Obsolete", "R4", ""],
                [2400001, "Obj List Ext", 1, "Technical", "Semi-Automatic", "Object List Number Field Length Extension", "R5", ""],
                [2400002, "Segment Ext", 1, "Technical", "Automatic", "Segment field length extension (SFLE)", "R6", ""],
                [2602107, "Out of scope NA", 1, "NA", "NA", "NA", "", ""],
            ],
        },
        add_summary_formula=True,
    )


@pytest.fixture
def tmp_store(tmp_path: Path) -> SessionStore:
    return SessionStore(root=tmp_path / "sessions")
