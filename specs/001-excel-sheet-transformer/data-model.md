# Data Model: SAP Excel Sheet Transformer (Requirement 1)

## Entities

### `WorkbookSession`
Represents an uploaded immutable input workbook held ephemerally for inspection, transformation, and download.

| Field | Type | Constraints | Notes |
|---|---|---|---|
| `session_id` | `str` (UUID4) | Required, unique | Used in API paths; validated against UUID format |
| `original_filename` | `str` | Required, `.xlsx` extension | Sanitized basename only (no path separators) |
| `input_path` | `Path` | Required, read-only | Stored in app temp dir; never modified |
| `output_path` | `Path \| None` | Optional | Created on successful transformation run |
| `output_filename` | `str \| None` | Optional | `<stem>_updated.xlsx` |
| `file_size_bytes` | `int` | `1 <= size <= 26_214_400` (25 MB) | Checked before loading workbook |
| `sheets` | `list[SheetSchema]` | Non-empty | Order matches input workbook |

### `SheetSchema`
Metadata describing a single worksheet inside an uploaded workbook.

| Field | Type | Constraints | Notes |
|---|---|---|---|
| `name` | `str` | Required | Exact worksheet title |
| `row_count` | `int` | `>= 0` | Data rows excluding header row |
| `column_count` | `int` | `>= 0` | Detected columns from header row |
| `headers` | `list[str]` | Ordered | Trimmed header names from row 1 |
| `sample_rows` | `list[dict[str, Any]]` | Max 10 rows | Preview rows keyed by header name |

### `RuleDefinition` / `ObjectOssNoteRuleConfig`
Configuration for Requirement 1 (`Object OSS note combination` derived from `ATC`), isolated inside `app/rules/object_oss_note_combination.py`.

| Field | Type | Default | Constraints |
|---|---|---|---|
| `rule_id` | `str` | `"R1_OBJECT_OSS_NOTE_COMBINATION"` | Unique per rule |
| `source_sheet` | `str` | `"ATC"` | Must exist in input workbook |
| `target_sheet` | `str` | `"Object OSS note combination"` | Length `<= 31`, no `\ / ? * [ ] :` |
| `filter_column` | `str` | `"Functional Assessment"` | Matched case-insensitively (trimmed) |
| `filter_values` | `tuple[str, ...]` | `("technical", "functional")` | Case-insensitive, trimmed |
| `copied_columns` | `tuple[str, ...]` | `("SAP Note Number", "Object Name", "Object Type", "Functional Assessment", "Automated")` | Exact output order (cols 1–5) |
| `key_columns` | `tuple[str, ...]` | First 4 copied columns | Excludes `Automated` |
| `occurrences_column` | `str` | `"Occurrences"` | Column 6 (static integer count) |
| `sort_columns` | `tuple[str, ...]` | `("SAP Note Number", "Object Name")` | Ascending A→Z (numeric-aware for Note Number) |

### `RuleResult` / `ExecutionReport`
Structured outcome returned after running the transformation pipeline.

| Field | Type | Notes |
|---|---|---|
| `status` | `"success" \| "error"` | Overall pipeline result |
| `session_id` | `str` | Matching session ID |
| `output_filename` | `str` | `<stem>_updated.xlsx` |
| `sheets_before` | `list[str]` | Original sheet names |
| `sheets_after` | `list[str]` | Output sheet names |
| `rule_reports` | `list[RuleReport]` | Per-rule execution metrics |
| `warnings` | `list[str]` | Non-fatal anomalies (e.g., zero matched rows, conflicting `Automated` values) |
| `preview_headers` | `list[str]` | Final 6 headers for UI preview |
| `preview_rows` | `list[dict[str, Any]]` | Up to 100 rows from `Object OSS note combination` |
| `total_output_rows` | `int` | Total deduplicated rows written |

### `RuleReport`
Metrics for a single rule execution.

| Field | Type | Notes |
|---|---|---|
| `rule_id` | `str` | `"R1_OBJECT_OSS_NOTE_COMBINATION"` |
| `title` | `str` | `"Create Object OSS note combination sheet from ATC"` |
| `source_sheet` | `str` | `"ATC"` |
| `target_sheet` | `str` | `"Object OSS note combination"` |
| `action` | `"created" \| "replaced"` | Whether sheet was newly added or explicitly replaced |
| `source_row_count` | `int` | Non-empty data rows read from `ATC` |
| `filtered_row_count` | `int` | Rows matching `Technical` or `Functional` |
| `duplicates_removed` | `int` | `filtered_row_count - output_row_count` |
| `output_row_count` | `int` | Unique combination rows written |
| `columns_output` | `list[str]` | Exact 6 final headers |
| `warnings` | `list[str]` | Rule-specific warnings |

## Validation Rules
- File must have `.xlsx` extension and be a valid OpenXML zip workbook (not encrypted/legacy `.xls`/corrupted).
- File size must be `<= 25 MB` (configurable via `MAX_UPLOAD_BYTES`).
- `ATC` sheet must exist (exact trimmed match; fallback clear error listing available sheet names).
- All 5 required headers (`SAP Note Number`, `Object Name`, `Object Type`, `Functional Assessment`, `Automated`) must be present in row 1 of `ATC` (case-insensitive trimmed matching); duplicate required headers fail with an explicit error.
- Target sheet name `Object OSS note combination` already existing in input workbook fails with `409 Conflict` unless `replace_existing=true` is explicitly passed.
- Output workbook writes normalized strings starting with `=`, `+`, `-`, `@` explicitly as string cell type (`data_type = "s"`) to prevent formula injection.

## State Transitions
`EMPTY` → (upload valid `.xlsx`) → `INSPECTED` → (transform succeeds) → `TRANSFORMED` → (download) → `DOWNLOADED` (file remains available until session TTL cleanup or new upload).
