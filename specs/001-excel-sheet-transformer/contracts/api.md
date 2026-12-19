# HTTP API Contract: SAP Excel Sheet Transformer

Base URL (local): `http://127.0.0.1:8000`

## `GET /api/health`
Health check.
- **200 OK**: `{ "status": "ok" }`

## `POST /api/workbooks/inspect`
Uploads an `.xlsx` workbook, validates format/size, saves it immutably in ephemeral storage, and returns sheet/column schemas plus Requirement 1 readiness checks.
- **Request**: `multipart/form-data` with field `file` (`.xlsx`, max 25 MB).
- **200 OK**:
```json
{
  "session_id": "550e8400-e29b-41d4-a716-446655440000",
  "filename": "ATC_Export.xlsx",
  "file_size_bytes": 48210,
  "sheets": [
    {
      "name": "ATC",
      "row_count": 250,
      "column_count": 8,
      "headers": ["SAP Note Number", "Object Name", "Object Type", "Functional Assessment", "Automated"],
      "sample_rows": [{ "SAP Note Number": "00012345", "Object Name": "ZCL_DEMO" }]
    }
  ],
  "readiness": {
    "rule_id": "R1_OBJECT_OSS_NOTE_COMBINATION",
    "ready": true,
    "has_source_sheet": true,
    "missing_columns": [],
    "duplicate_columns": [],
    "target_sheet_exists": false,
    "errors": [],
    "warnings": []
  }
}
```
- **Errors**:
  - `400 Bad Request`: Missing file, unsupported extension (`.xls`, `.csv`, etc.), corrupted/encrypted workbook.
  - `413 Payload Too Large`: Exceeds 25 MB limit.

## `POST /api/workbooks/{session_id}/transform`
Runs the registered rule pipeline (currently Requirement 1: `Object OSS note combination`) against the immutable uploaded workbook and saves a new output workbook `<stem>_updated.xlsx`.
- **Request**: JSON body `{ "replace_existing": false }` (optional; defaults to `false`).
- **200 OK**: `ExecutionReport` JSON (see `data-model.md`).
- **Errors**:
  - `400 Bad Request`: Invalid `session_id` or missing `ATC` / required columns.
  - `404 Not Found`: Unknown or expired `session_id`.
  - `409 Conflict`: Target sheet `Object OSS note combination` already exists and `replace_existing` is `false`.

## `GET /api/workbooks/{session_id}/download`
Streams the generated `<stem>_updated.xlsx` output file as an attachment.
- **200 OK**: Binary `.xlsx` with `Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet` and `Content-Disposition: attachment; filename="<stem>_updated.xlsx"`.
- **Errors**:
  - `404 Not Found`: Unknown `session_id` or transformation has not been executed yet.

## `GET /`
Serves the local web UI (`app/static/index.html`).
