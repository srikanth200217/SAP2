---

description: "Actionable task list for SAP Excel Sheet Transformer (Requirement 1)"
---

# Tasks: Excel Sheet Transformer (Requirement 1)

**Input**: Design documents from `specs/001-excel-sheet-transformer/`

**Prerequisites**: [plan.md](./plan.md), [spec.md](./spec.md), [research.md](./research.md), [data-model.md](./data-model.md), [contracts/api.md](./contracts/api.md)

**Tests**: Included per Constitution Principle III (Automated Test Coverage First).

**Organization**: Tasks are grouped by user story in priority order to deliver an independently testable Requirement 1 MVP.

## Format: `[ID] [P?] [Story] Description`

- **[P]**: Can run in parallel (different files, no dependencies)
- **[Story]**: User story label (`[US1]`, `[US2]`, `[US4]`)
- All descriptions include exact repository-relative file paths.

## Phase 1: Setup (Shared Infrastructure)

**Purpose**: Project initialization and dependencies.

- [X] T001 Create project directory structure (`app/`, `app/excel/`, `app/rules/`, `app/static/`, `tests/`, `tests/fixtures/`)
- [X] T002 Create `pyproject.toml` with Python `>=3.13`, runtime deps (`fastapi`, `uvicorn`, `openpyxl`, `python-multipart`, `pydantic`), and dev deps (`pytest`, `httpx`)
- [X] T003 [P] Create `.gitignore` covering Python cache, `.venv/`, temp uploads, and generated `*_updated.xlsx` files
- [X] T004 Install dependencies via `uv sync --extra dev`

---

## Phase 2: Foundational (Blocking Prerequisites)

**Purpose**: Shared configuration, Pydantic schemas, ephemeral session storage, and rule protocol.

- [X] T005 [P] Create `app/config.py` with `MAX_UPLOAD_BYTES = 26_214_400`, session temp root, and preview row cap (`100`)
- [X] T006 [P] Create `app/models.py` defining `SheetSchema`, `RuleReadiness`, `InspectResponse`, `TransformRequest`, `RuleReport`, and `ExecutionReport`
- [X] T007 [P] Create `app/storage.py` implementing UUID-scoped ephemeral `SessionStore` keeping immutable `input.xlsx` and generated `<stem>_updated.xlsx` with path sanitization
- [X] T008 [P] Create `app/rules/base.py` defining `WorkbookRule` base protocol/interface (`rule_id`, `title`, `check_readiness`, `apply`) for Requirement 1 and future Requirements 2+
- [X] T009 [P] Create package init files (`app/__init__.py`, `app/excel/__init__.py`, `app/rules/__init__.py`, `tests/__init__.py`)
- [X] T010 Create synthetic fixture helpers in `tests/conftest.py` for building multi-sheet SAP ATC `.xlsx` workbooks in memory/temp paths

**Checkpoint**: Foundation ready — user story implementation can proceed.

---

## Phase 3: User Story 1 - Upload and Inspect an Existing Workbook (Priority: P1) 🎯 MVP

**Goal**: Read any uploaded `.xlsx` workbook non-destructively and return exact sheet names, headers, row counts, sample rows, and Requirement 1 readiness checks.

**Independent Test**: Upload a multi-sheet `.xlsx` fixture and confirm all sheet names, headers, row counts, and sample rows match while rejecting invalid/corrupted/oversized files.

### Implementation for User Story 1

- [X] T011 [US1] Implement `app/excel/inspector.py` to validate `.xlsx` format, read sheets/headers/row counts/sample rows (max 10 rows) using `openpyxl` in read-only mode, and compute empty/mixed-type safe previews
- [X] T012 [US1] Implement `app/rules/object_oss_note_combination.py` readiness check (`check_readiness`) verifying `ATC` exists, all 5 required headers exist (case-insensitive trimmed matching), no duplicate required headers, and detecting if `Object OSS note combination` already exists

---

## Phase 4: User Story 2 - Generate "Object OSS note combination" Sheet from ATC (Requirement 1, Priority: P1)

**Goal**: Execute all 12 steps of Requirement 1 accurately, deterministically, and non-destructively.

**Independent Test**: Transform a synthetic SAP ATC workbook fixture and verify `Object OSS note combination` contains exactly 6 columns, filtered (`Technical`/`Functional`), Fixed-Width normalized, sorted ascending (`SAP Note Number`, then `Object Name`), deduplicated on the 4-column key, static integer `Occurrences`, no `Con` column, and untouched `ATC` / extra sheets.

### Tests for User Story 2

- [X] T013 [P] [US2] Write unit tests for fixed-width normalization and natural sort keys in `tests/test_normalizer.py` (spaces, `\u00a0`, leading zeros, `"0000"`→`0`, `"12.50"`→`12.5`, `"2050000"` preserved, dates/bools/blanks)
- [X] T014 [P] [US2] Write Requirement 1 integration tests in `tests/test_rule_r1.py` covering filtering, normalization before keying, collision-safe counting, deduplication, conflicting `Automated` warning, `Occurrences` values, no `Con` column, untouched `ATC` + formulas on extra sheets, zero-match warning, missing sheet/columns errors, and existing target sheet conflict/replace

### Implementation for User Story 2

- [X] T015 [US2] Implement `app/excel/normalizer.py` (`normalize_fixed_width`, `canonical_key_part`, `sort_key_note_number`, `sort_key_text`, `safe_assign_cell`) ensuring zero formula injection on copied text values
- [X] T016 [US2] Complete `apply()` in `app/rules/object_oss_note_combination.py` implementing all 12 steps (create `Object OSS note combination`, filter `Functional Assessment` for `Technical`/`Functional`, copy 5 columns, Fixed-Width normalize, sort ascending, collision-safe count + deduplicate on first 4 columns, append static integer `Occurrences`, omit `Con`, auto-size display columns cleanly, emit `RuleReport` + warnings)
- [X] T017 [US2] Implement `app/excel/runner.py` registering `ObjectOssNoteCombinationRule`, opening source copy safely with `openpyxl` (preserving untouched sheets/formulas/styles), applying rules sequentially, saving `<stem>_updated.xlsx`, and building `ExecutionReport`

**Checkpoint**: Requirement 1 engine is complete and passes `pytest`.

---

## Phase 5: User Story 4 - Preview Changes and Export Updated Workbook (Priority: P2)

**Goal**: Expose the local web app API and responsive browser UI for uploading `.xlsx`, inspecting sheets & readiness, running Requirement 1 (including explicit replace toggle when target sheet exists), previewing results & warnings, and downloading `<stem>_updated.xlsx`.

**Independent Test**: Run `TestClient` API tests covering `/api/health`, `/api/workbooks/inspect`, `/api/workbooks/{id}/transform` (`200`, `400`, `404`, `409`), and `/api/workbooks/{id}/download`, then verify the live local web app in the browser.

### Tests for User Story 4

- [X] T018 [US4] Write API contract & error-handling tests in `tests/test_api.py` matching `contracts/api.md`

### Implementation for User Story 4

- [X] T019 [US4] Implement `app/main.py` with FastAPI routes (`GET /api/health`, `POST /api/workbooks/inspect`, `POST /api/workbooks/{session_id}/transform`, `GET /api/workbooks/{session_id}/download`, and `GET /` serving `app/static/`) plus clean exception mapping (`400`, `404`, `409`, `413`)
- [X] T020 [P] [US4] Create `app/static/index.html` with clean drag-and-drop upload zone, sheet inventory panel, Requirement 1 checklist/readiness panel, replace-existing toggle, execution report metrics, warnings panel, searchable preview table, and download button
- [X] T021 [P] [US4] Create `app/static/styles.css` with clean, modern, high-contrast local tool styling
- [X] T022 [P] [US4] Create `app/static/app.js` wiring upload → inspect → transform → preview → download flows with clear inline error handling

---

## Phase 6: Polish & Cross-Cutting Concerns

**Purpose**: Sample fixture generation, full verification, and documentation.

- [X] T023 Generate a realistic sample workbook fixture `tests/fixtures/sample_atc.xlsx` and document startup in `README.md`
- [X] T024 Run full `uv run pytest -v` test suite and verify server startup + end-to-end API smoke test against `tests/fixtures/sample_atc.xlsx`

---

## Phase 7: Requirement 2 - Generate "Main Object list per type" Sheet from ATC

- [X] T025 Add Requirement 1 header alias (`Functional Assesment` → `Functional Assessment`) in `app/rules/object_oss_note_combination.py` and `app/static/app.js` based on real SAP ATC workbook
- [X] T026 [US3] Implement `MainObjectListPerTypeRule` in `app/rules/main_object_list_per_type.py` (deduplicate `(Object Name, Object Type, Functional Assessment)`, group `PROG/MODP/SUBP`, `FUGR/FUGS/FUGX`, `CLAS/INTF`, output `Technical Impact` and `Functional Impact` counts)
- [X] T027 [US3] Wire Requirement 1 & Requirement 2 sequential pipeline + multi-sheet preview models in `app/models.py`, `app/excel/runner.py`, `app/static/index.html`, and `app/static/app.js`
- [X] T028 [US3] Add Requirement 2 & real-SAP-header regression tests in `tests/test_rule_r2.py`, `tests/test_rule_r1.py`, and `tests/test_api.py`, and pass full `uv run pytest -v`

---

## Phase 8: Requirement 3 - Generate "Numbers for PPT" Sheet from ATC & Unique OSS Notes

- [X] T029 Implement `NumbersForPptRule` in `app/rules/numbers_for_ppt.py` (Left Table `A1:D19` live Excel formulas, Right Table `E1:G16` formulas & deduplicated `(Object Name, Object Type)` counts, `"<1"` percentage rule, label alias resolution, `fullCalcOnLoad = True`)
- [X] T030 Wire `NumbersForPptRule` into `app/excel/runner.py` and update UI copy/metrics/preview numeric alignment in `app/static/index.html` and `app/static/app.js`
- [X] T031 Update fixtures (`tests/conftest.py`, `tests/fixtures/sample_atc.xlsx`), existing pipeline tests (`tests/test_rule_r1.py`, `tests/test_api.py`), add `tests/test_rule_r3.py`, update `README.md`, and pass full `uv run pytest -v`

## Dependencies & Execution Order

- **Phase 1 (Setup)** → **Phase 2 (Foundational)** → **Phases 3–4 (US1 + US2 Core Engine)** → **Phase 5 (US4 Web API & UI)** → **Phase 6 (Polish & Verification)**
- Parallelizable batches: `T005–T009`, `T013–T014`, `T020–T022`.

## Implementation Strategy

Deliver the complete, tested **Requirement 1** vertical slice (`upload → inspect → transform → preview → download`), keeping `app/rules/base.py` and `app/excel/runner.py` ready so Requirements 2, 3, etc. plug in seamlessly.
