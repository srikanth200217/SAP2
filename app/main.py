from __future__ import annotations

from pathlib import Path

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

from app.config import MAX_PREVIEW_ROWS, MAX_UPLOAD_BYTES, STATIC_DIR
from app.excel.inspector import WorkbookReadError, inspect_workbook
from app.excel.runner import check_pipeline_readiness, run_pipeline
from app.models import ExecutionReport, InspectResponse, TransformRequest
from app.rules.base import RuleValidationError, TargetSheetExistsError
from app.storage import SessionNotFoundError, SessionStore

XLSX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

app = FastAPI(
    title="SAP Excel Workbook Transformer",
    version="0.1.0",
    description="Local-first SAP ATC Excel transformation tool (Requirement 1).",
)

store = SessionStore()

if STATIC_DIR.is_dir():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


@app.get("/api/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.post("/api/workbooks/inspect", response_model=InspectResponse)
async def inspect_uploaded_workbook(file: UploadFile = File(...)) -> InspectResponse:
    filename = file.filename or ""
    if not filename.lower().endswith(".xlsx"):
        ext = Path(filename).suffix or "(none)"
        raise HTTPException(
            status_code=400,
            detail=(
                f"Unsupported file format '{ext}'. Please upload a modern Excel (.xlsx) workbook."
            ),
        )

    content = await file.read(MAX_UPLOAD_BYTES + 1)
    if len(content) == 0:
        raise HTTPException(status_code=400, detail="Uploaded file is empty.")
    if len(content) > MAX_UPLOAD_BYTES:
        mb_limit = MAX_UPLOAD_BYTES // (1024 * 1024)
        raise HTTPException(
            status_code=413,
            detail=f"File exceeds the maximum allowed size of {mb_limit} MB.",
        )

    session = store.create(filename, content)
    try:
        sheets = inspect_workbook(session.input_path)
    except WorkbookReadError as exc:
        store.delete(session.session_id)
        raise HTTPException(status_code=400, detail=str(exc)) from exc

    readiness = check_pipeline_readiness(sheets)

    return InspectResponse(
        session_id=session.session_id,
        filename=session.original_filename,
        file_size_bytes=session.file_size_bytes,
        sheets=sheets,
        readiness=readiness,
    )


@app.post("/api/workbooks/{session_id}/transform", response_model=ExecutionReport)
def transform_workbook(
    session_id: str,
    payload: TransformRequest | None = None,
) -> ExecutionReport:
    req = payload or TransformRequest()
    try:
        session = store.get(session_id)
    except SessionNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc

    try:
        return run_pipeline(
            session_id=session.session_id,
            input_path=session.input_path,
            output_path=session.output_path,
            output_filename=session.output_filename,
            replace_existing=req.replace_existing,
            max_preview_rows=MAX_PREVIEW_ROWS,
        )
    except TargetSheetExistsError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc
    except (RuleValidationError, WorkbookReadError) as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/workbooks/{session_id}/download")
def download_workbook(session_id: str) -> FileResponse:
    try:
        session = store.get(session_id)
    except SessionNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc

    if not session.output_path.is_file():
        raise HTTPException(
            status_code=404,
            detail="No transformed workbook is available yet. Run the transformation first.",
        )

    return FileResponse(
        path=session.output_path,
        media_type=XLSX_MEDIA_TYPE,
        filename=session.output_filename,
    )


@app.get("/")
def serve_index() -> FileResponse:
    index_path = STATIC_DIR / "index.html"
    if not index_path.is_file():
        raise HTTPException(status_code=404, detail="Web UI assets not found.")
    return FileResponse(index_path)
