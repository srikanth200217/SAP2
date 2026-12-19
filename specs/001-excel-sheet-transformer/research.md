# Research: SAP Excel Sheet Transformer (Requirement 1)

## Decision 1: Backend Runtime & Workbook Library
- **Decision**: Python 3.13 (managed via `uv`) + `openpyxl` for `.xlsx` read/write.
- **Rationale**:
  - `openpyxl` preserves untouched worksheets, cell styles, number formats, column dimensions, merged cells, and existing formulas without silently stripping them when saving a new copy.
  - Python 3.13 and `uv 0.13.6` are already installed in the local Windows environment.
  - Keeping Excel transformation logic in pure Python modules makes it directly testable with `pytest` and easy to extend with Requirements 2, 3, etc.
- **Alternatives considered**:
  - Node.js + SheetJS (`xlsx` community edition): strips cell styling/formatting on write unless using commercial Pro.
  - Node.js + `exceljs`: heavier ecosystem and less battle-tested with complex SAP `.xlsx` exports compared to `openpyxl`.
  - `pandas`: loses original workbook sheets, formulas, and styling when writing back via `to_excel` unless paired carefully with `openpyxl`; using `openpyxl` directly keeps the dependency footprint tiny and preserves untouched sheets faithfully.

## Decision 2: Local Web Delivery Stack
- **Decision**: `FastAPI` + `uvicorn` serving REST API endpoints and static frontend assets (`app/static/index.html`, `styles.css`, `app.js` using vanilla HTML/CSS/JS with zero frontend build step).
- **Rationale**:
  - Single process, single startup command, zero npm build toolchain needed.
  - Fast, responsive, local-first UI with drag-and-drop upload, schema inspector, execution report, paginated preview table of `Object OSS note combination`, conflict toggle for existing target sheet, and instant `.xlsx` download.
  - Matches Constitution Principle V (Simplicity & Local-First Design).
- **Alternatives considered**:
  - React/Vite SPA + FastAPI backend: unnecessary dual-process build complexity for a single-user local tool.
  - Streamlit: less control over crisp multi-step SAP preview layout and explicit HTTP API contracts for future automation.

## Decision 3: Ephemeral Local Session Storage
- **Decision**: Store uploaded source workbooks and generated output workbooks in an ephemeral per-session temp directory (`tempfile.TemporaryDirectory` / app-managed temp root with strict UUID IDs and TTL cleanup), never mutating the uploaded source file in place.
- **Rationale**:
  - Satisfies Constitution Principle I (Non-Destructive Workbook Integrity) and Data Handling constraints (local-only, no external transmission, size limit enforced at 25 MB).
  - Avoids database setup (YAGNI).
- **Alternatives considered**:
  - Keeping entire `.xlsx` bytes in RAM only: risks memory spikes with multiple uploads near the 25 MB limit.
  - SQLite BLOB storage: unnecessary persistence complexity for single-user ephemeral transformations.

## Decision 4: Fixed-Width Normalization Semantics (`FR-R1-06`)
- **Decision**: Implement `normalize_fixed_width(value)` equivalent to Excel's `Data → Text to Columns → Fixed Width`:
  - Trim leading/trailing whitespace (including `\u00a0` non-breaking space and tabs/newlines).
  - Convert numeric strings with leading zeros (e.g. `"0001234567"` → `1234567`, `"0000"` → `0`) and decimal strings with insignificant trailing zeros (e.g. `"12.50"` → `12.5`, `"100.00"` → `100`) to native `int`/`float`.
  - Preserve significant integer trailing zeros (e.g. `"2050000"` stays `2050000`).
  - Run normalization *before* sorting, key creation, deduplication, and occurrence counting.
- **Rationale**: Matches user clarification (`"fixed width means remove zeros,spaces before or after all values"`) without corrupting numeric SAP Note Numbers such as `2050000`.
- **Alternatives considered**:
  - Blind `value.strip("0 ")`: rejected because it would corrupt `"2050000"` into `"205"`.

## Decision 5: Collision-Safe Occurrence Counting (`FR-R1-08`..`FR-R1-12`)
- **Decision**: Use a structured 4-element tuple key of canonical normalized values `(sap_note_number, object_name, object_type, functional_assessment)` (case-insensitive for strings) to count occurrences across filtered rows, deduplicate on that key (preserving the first sorted row's `Automated` value and emitting a warning if conflicting `Automated` values exist), write static integer counts to `Occurrences`, and never emit the temporary `Con` helper column.
- **Rationale**: Equivalent result to manual `CONCATENATE` → Pivot Table → Remove Duplicates → `VLOOKUP` → Delete `Con`, without boundary collisions (`"AB"+"C"` vs `"A"+"BC"`) or broken `#REF!` formulas.
