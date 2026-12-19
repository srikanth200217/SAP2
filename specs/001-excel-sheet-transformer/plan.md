# Implementation Plan: Excel Sheet Transformer (Requirement 1)

**Branch**: `001-excel-sheet-transformer` | **Date**: 2026-12-19 | **Spec**: [spec.md](./spec.md)

**Input**: Feature specification from `specs/001-excel-sheet-transformer/spec.md`

## Summary

Build a local-first web application that accepts a SAP ATC `.xlsx` workbook, inspects all sheets and columns without modifying the source file, executes **Requirement 1** (creates `Object OSS note combination` from `ATC`: filter `Functional Assessment` for `Technical`/`Functional`, copy 5 columns, normalize values via Excel Fixed-Width cleanup, sort ascending by `SAP Note Number` then `Object Name`, count unique `(SAP Note Number, Object Name, Object Type, Functional Assessment)` occurrences, deduplicate, write static integer `Occurrences`, omit temporary `Con` column), previews the results and execution metrics, and lets the user download `<name>_updated.xlsx`.

## Technical Context

**Language/Version**: Python 3.13 (managed via `uv`)
**Primary Dependencies**: `fastapi`, `uvicorn`, `openpyxl`, `python-multipart`, `pydantic`
**Storage**: Ephemeral local temp directory per upload session (UUID-scoped; zero database needed)
**Testing**: `pytest`, `httpx` (via FastAPI `TestClient`)
**Target Platform**: Local Windows/macOS/Linux browser (`http://127.0.0.1:8000`)
**Project Type**: Local web application with decoupled Python workbook transformation engine
**Performance Goals**: Inspect and transform workbooks up to 10 sheets / 10,000 rows in < 3 seconds (`SC-001`)
**Constraints**: Max 25 MB upload size; `.xlsx` primary format; preserve untouched sheets/formulas; local-only processing; no `eval()` or unsafe formula execution
**Scale/Scope**: Single-user local tool; Requirement 1 implemented now with clean rule registry ready for Requirements 2+

## Constitution Check

*GATE: Must pass before Phase 0 research. Re-check after Phase 1 design.*

- **I. Non-Destructive Workbook Integrity**: PASS — Uploads are stored read-only in session temp storage; transformations save to `<stem>_updated.xlsx`. Untouched sheets (including `ATC`) are preserved unmodified via `openpyxl`.
- **II. Deterministic & Repeatable Transformations**: PASS — Explicit column resolution by header name, deterministic numeric-aware sorting, collision-safe canonical tuple keying, static integer counts.
- **III. Automated Test Coverage First**: PASS — Full pytest suite covering normalization edge cases, rule pipeline, conflict/error handling, untouched sheet preservation, and FastAPI HTTP contract.
- **IV. Explicit Validation & Actionable Errors**: PASS — Strict validation of `.xlsx` format, size, `ATC` existence, required headers, duplicate headers, and existing target sheet (`409 Conflict`).
- **V. Simplicity & Local-First Design**: PASS — Single Python process (`FastAPI` + vanilla static UI), zero build tooling, zero database, rule engine decoupled in `app/excel/` and `app/rules/`.
- **Data Handling & Security Constraints**: PASS — Local-only temp files, 25 MB cap, UUID path sanitization, safe string cell assignment preventing formula injection.

## Project Structure

### Documentation (this feature)

```text
specs/001-excel-sheet-transformer/
├── plan.md
├── research.md
├── data-model.md
├── quickstart.md
├── contracts/
│   └── api.md
├── checklists/
│   └── requirements.md
└── tasks.md
```

### Source Code (repository root)

```text
d:\projects\SAP\
├── pyproject.toml
├── .gitignore
├── app/
│   ├── __init__.py
│   ├── main.py                              # FastAPI app, routes, static UI mount
│   ├── config.py                            # Max file size, temp dir, defaults
│   ├── models.py                            # Pydantic schemas (SheetSchema, Readiness, Report)
│   ├── storage.py                           # Ephemeral UUID session store (immutable input + output)
│   ├── excel/
│   │   ├── __init__.py
│   │   ├── normalizer.py                    # Fixed-width cleanup + safe string/sort keys
│   │   ├── inspector.py                     # Non-destructive workbook schema & sample reader
│   │   └── runner.py                        # Rule pipeline orchestrator & workbook writer
│   ├── rules/
│   │   ├── __init__.py
│   │   ├── base.py                          # Rule protocol/interface for future R2, R3...
│   │   └── object_oss_note_combination.py   # Requirement 1 (12-step SAP ATC logic)
│   └── static/
│       ├── index.html                       # Local web UI
│       ├── styles.css                       # Clean responsive styling
│       └── app.js                           # Upload, inspect, transform, preview, download
└── tests/
    ├── __init__.py
    ├── conftest.py                          # Synthetic SAP ATC workbook fixture builders
    ├── test_normalizer.py                   # Fixed-width & sort-key unit tests
    ├── test_rule_r1.py                      # Requirement 1 end-to-end workbook tests
    └── test_api.py                          # HTTP API contract & error handling tests
```

**Structure Decision**: Single lightweight Python project (`app/` + `tests/`). Decouples `app/excel/` and `app/rules/` from `app/main.py` so upcoming requirements (2nd, 3rd, ...) add one rule module and register it in `app/excel/runner.py` with zero UI churn.

## Post-Design Constitution Re-Check
All 5 Core Principles and Data Handling constraints remain PASS with zero violations or unjustified complexity.
