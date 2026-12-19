from __future__ import annotations

from io import BytesIO

from fastapi.testclient import TestClient
from openpyxl import load_workbook

from app import main
from tests.conftest import build_workbook_bytes

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def test_health_and_ui_index() -> None:
    client = TestClient(main.app)
    resp = client.get("/api/health")
    assert resp.status_code == 200
    assert resp.json() == {"status": "ok"}

    ui = client.get("/")
    assert ui.status_code == 200
    assert "SAP Excel Workbook Transformer" in ui.text


def test_full_api_lifecycle_upload_transform_download(sample_atc_bytes: bytes) -> None:
    client = TestClient(main.app)

    inspect_resp = client.post(
        "/api/workbooks/inspect",
        files={"file": ("ATC_Export.xlsx", sample_atc_bytes, XLSX_MIME)},
    )
    assert inspect_resp.status_code == 200
    inspect_data = inspect_resp.json()
    session_id = inspect_data["session_id"]
    assert inspect_data["readiness"]["ready"] is True
    assert len(inspect_data["sheets"]) == 3

    transform_resp = client.post(
        f"/api/workbooks/{session_id}/transform",
        json={"replace_existing": False},
    )
    assert transform_resp.status_code == 200
    report = transform_resp.json()
    assert report["output_filename"] == "ATC_Export_updated.xlsx"
    assert report["total_output_rows"] == 5
    assert len(report["previews"]) == 3
    assert [p["sheet_name"] for p in report["previews"]] == [
        "Object OSS note combination",
        "Main Object list per type",
        "Numbers for PPT",
    ]

    dl_resp = client.get(f"/api/workbooks/{session_id}/download")
    assert dl_resp.status_code == 200
    assert "ATC_Export_updated.xlsx" in dl_resp.headers["content-disposition"]

    wb = load_workbook(BytesIO(dl_resp.content))
    try:
        assert "Object OSS note combination" in wb.sheetnames
        assert "Main Object list per type" in wb.sheetnames
        assert "Numbers for PPT" in wb.sheetnames
        assert wb["Object OSS note combination"].max_column == 6
        assert wb["Main Object list per type"].max_column == 3
        assert wb["Numbers for PPT"]["F6"].value == "=B8"
        assert wb.calculation.fullCalcOnLoad is True
    finally:
        wb.close()


def test_api_rejects_invalid_and_legacy_files() -> None:
    client = TestClient(main.app)

    bad_ext = client.post(
        "/api/workbooks/inspect",
        files={"file": ("data.xls", b"legacy", "application/vnd.ms-excel")},
    )
    assert bad_ext.status_code == 400
    assert ".xls" in bad_ext.json()["detail"]

    corrupt = client.post(
        "/api/workbooks/inspect",
        files={"file": ("broken.xlsx", b"not-a-zip", XLSX_MIME)},
    )
    assert corrupt.status_code == 400
    assert "valid" in corrupt.json()["detail"].lower()

    empty = client.post(
        "/api/workbooks/inspect",
        files={"file": ("empty.xlsx", b"", XLSX_MIME)},
    )
    assert empty.status_code == 400


def test_api_returns_409_when_target_sheet_exists() -> None:
    client = TestClient(main.app)
    payload = build_workbook_bytes(
        {
            "ATC": [
                ["SAP Note Number", "Object Name", "Object Type", "Functional Assessment", "Automated"],
                ["100", "ZOBJ", "CLAS", "Technical", "Yes"],
            ],
            "Unique OSS Notes": [
                ["OSS Note Number", "No of Issues", "Scope", "SST Action", "Issue Type"],
                [100, 1, "Technical", "Automatic", "MATNR"],
            ],
            "Object OSS note combination": [["Existing"]],
        }
    )
    inspect_resp = client.post(
        "/api/workbooks/inspect",
        files={"file": ("conflict.xlsx", payload, XLSX_MIME)},
    )
    session_id = inspect_resp.json()["session_id"]

    conflict = client.post(
        f"/api/workbooks/{session_id}/transform",
        json={"replace_existing": False},
    )
    assert conflict.status_code == 409

    replaced = client.post(
        f"/api/workbooks/{session_id}/transform",
        json={"replace_existing": True},
    )
    assert replaced.status_code == 200
    assert replaced.json()["rule_reports"][0]["action"] == "replaced"


def test_api_unknown_session_returns_404() -> None:
    client = TestClient(main.app)
    resp = client.post("/api/workbooks/not-a-uuid/transform", json={})
    assert resp.status_code == 404
    dl = client.get("/api/workbooks/00000000-0000-0000-0000-000000000000/download")
    assert dl.status_code == 404
