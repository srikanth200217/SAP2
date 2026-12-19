# Feature Specification: Excel Sheet Transformer

**Feature Branch**: `001-excel-sheet-transformer`

**Created**: 2026-12-19

**Status**: Draft

**Input**: User description: "application input will bw an excel sheet where it modifies the excell sheet adds new pages and using the existing pages and columns it cretate new and modify the excell sheet and it will give the updated excel sheet" + Requirement 1 (`Object OSS note combination` derived from `ATC` sheet).

## User Scenarios & Testing *(mandatory)*

### User Story 1 - Upload and Inspect an Existing Workbook (Priority: P1)

A user provides an Excel workbook containing one or more sheets (pages) and columns. The application reads the workbook without altering the original file and displays a clear inventory of all existing sheets, their detected column headers, row counts, and a sample preview of rows so the user knows exactly what data is available to work with.

**Why this priority**: Every modification, derived column, and new sheet depends on accurately inspecting the existing sheets and columns first.

**Independent Test**: Can be fully tested by providing a multi-sheet sample workbook and confirming that every sheet name, column header, row count, and preview row matches the source file while the original file remains unchanged.

**Acceptance Scenarios**:

1. **Given** a valid multi-sheet Excel workbook (`.xlsx`), **When** the user supplies the workbook to the application, **Then** all sheet names, detected column headers, and row counts are displayed accurately.
2. **Given** a workbook with empty trailing rows, mixed data types (text, numbers, dates, blanks), or multiple sheets with different schemas, **When** inspected, **Then** the application detects actual column headers cleanly and accurately reports each sheet's schema without crashing.
3. **Given** an unsupported, corrupted, or empty file, **When** the user attempts to load it, **Then** the application rejects the file with a clear, human-readable error message explaining what went wrong.

---

### User Story 2 - Generate "Object OSS note combination" Sheet from ATC (Requirement 1, Priority: P1)

A user uploads a SAP ATC workbook containing an `ATC` sheet. The application executes Requirement 1 automatically: it creates a new sheet named `Object OSS note combination`, filters rows from `ATC` where `Functional Assessment` is either `Technical` or `Functional`, copies the 5 required columns, normalizes all values (Excel Text-to-Columns "Fixed Width" equivalent: trim leading/trailing spaces and strip leading zeros / insignificant decimal trailing zeros while preserving significant integer zeros like `2050000`), sorts ascending by `SAP Note Number` then `Object Name`, counts occurrences of each unique `(SAP Note Number, Object Name, Object Type, Functional Assessment)` combination, removes duplicate entries, writes the final static integer count into an `Occurrences` column, and omits the temporary concatenation helper column—leaving all existing sheets (including `ATC`) untouched.

**Why this priority**: This is the user's first concrete business transformation requirement and delivers immediate end-to-end value on real SAP ATC workbooks.

**Independent Test**: Can be fully tested by uploading a sample workbook containing an `ATC` sheet with mixed `Functional Assessment` values, leading/trailing spaces, leading zeros (e.g., `"000123456"`), and duplicate rows, running the transformation, and verifying that `Object OSS note combination` contains exact filtered, normalized, sorted, deduplicated rows with accurate `Occurrences` counts, no helper `Con` column, and an unchanged `ATC` sheet.

**Acceptance Scenarios**:

1. **Given** an uploaded workbook containing an `ATC` sheet with columns `SAP Note Number`, `Object Name`, `Object Type`, `Functional Assessment`, and `Automated`, **When** Requirement 1 runs, **Then** a new sheet named `Object OSS note combination` is created containing only rows matching the `Functional Assessment` filter.
2. **Given** filtered rows containing duplicates of `(SAP Note Number, Object Name, Object Type, Functional Assessment)`, **When** Requirement 1 finishes, **Then** the rows are sorted ascending by `SAP Note Number` then `Object Name`, duplicate keys are removed, the `Occurrences` column holds the exact count of matching filtered rows from `ATC`, and the temporary `Con` column is not present in the final output.
3. **Given** an uploaded workbook missing the `ATC` sheet or any of the 5 required columns, **When** validated, **Then** execution stops with a clear error naming the missing sheet or exact missing column header(s).
4. **Given** an uploaded workbook that already contains a sheet named `Object OSS note combination`, **When** validated, **Then** the application warns/handles the collision explicitly according to the configured overwrite policy rather than silently corrupting existing data.
5. **Given** cells containing leading/trailing whitespace or leading zeros (e.g., `"  0002050000  "`, `"  ZCL_TEST  "`), **When** normalization runs (Excel Text-to-Columns "Fixed Width" equivalent), **Then** spaces are trimmed and leading zeros (plus insignificant fractional trailing zeros like `12.50` → `12.5`) are removed (`"2050000"`, `"ZCL_TEST"`), without corrupting significant integer zeros.

---

### User Story 3 - Future Workbook Rules & Sheet Modifications (Priority: P2)

As additional business requirements are provided (2nd requirement onward), the application applies each rule in a documented, deterministic sequence against the workbook's existing and newly created sheets—without altering the web upload/preview/download workflow.

**Why this priority**: The user explicitly labeled `Object OSS note combination` as the **1st requirement**, indicating subsequent rules will extend the same SAP ATC workbook pipeline.

**Independent Test**: Can be tested as each new requirement is added by verifying existing Requirement 1 fixtures continue to pass alongside tests for the new rule.

**Acceptance Scenarios**:

1. **Given** a multi-rule pipeline, **When** rules execute sequentially, **Then** each rule runs in defined order and reports its own before/after metrics and warnings.
2. **Given** untouched source sheets, **When** all configured rules complete, **Then** untouched sheets remain preserved intact in the output workbook.

---

### User Story 4 - Preview Changes and Export Updated Workbook (Priority: P4)

Before finalizing, the user reviews a summary of all planned/applied changes (modified sheets, added columns, newly created sheets, warnings) and downloads/receives the updated Excel workbook as a new file without overwriting the input workbook.

**Why this priority**: Users must verify transformations before relying on the updated Excel file in downstream workflows.

**Independent Test**: Can be fully tested by executing transformations on a sample workbook, reviewing the diff/change summary, downloading the updated `.xlsx` file, and confirming it opens cleanly in spreadsheet software with all changes present and original file untouched.

**Acceptance Scenarios**:

1. **Given** one or more configured transformations, **When** the user runs the transformation, **Then** the application displays a summary of every modified sheet, added/updated column, newly created sheet, row count delta, and any row-level warnings.
2. **Given** a completed transformation run, **When** the user exports/downloads the updated workbook, **Then** a valid `.xlsx` file is delivered with a distinct output filename (preserving the original input file intact).
3. **Given** a user reloads a saved transformation configuration onto a newer version of the same workbook structure, **When** run, **Then** the same transformations are applied repeatably and deterministically.

---

### Edge Cases

- What happens when a workbook has **no header row** or headers starting below row 1 (e.g., title banner rows)? Users can specify the header row index (default row 1).
- What happens when **sheet names** contain invalid Excel characters (`\ / ? * [ ] :`), exceed 31 characters, or collide with existing sheets? Validation catches and reports them before generation.
- What happens when **duplicate column headers** exist within a sheet? The application disambiguates or warns explicitly before rules reference those columns.
- What happens when a derived calculation encounters **blank cells, text in a numeric column, or division by zero**? The application applies a defined safe fallback (e.g., blank/error marker) and records a row-level warning instead of crashing.
- What happens when **existing Excel formulas** exist in unmodified columns/sheets? Unmodified formulas are preserved rather than silently stripped.
- What happens when the uploaded file is **password-protected, `.xls` legacy format, or exceeds the maximum file size**? The application returns a clear, actionable error message.
- What happens when duplicate `(SAP Note Number, Object Name, Object Type, Functional Assessment)` rows have **different `Automated` values**? Keep the first value encountered after sorting and emit a warning in the Execution Report so the user can review it.
- What happens when **zero rows** match the `Functional Assessment` filter? Create `Object OSS note combination` with the 6 header columns, zero data rows, and emit a warning.
- What happens when `Object OSS note combination` **already exists** in the uploaded workbook? Block silent overwrite and present a clear error (or require explicit replace confirmation).

## Requirements *(mandatory)*

### Functional Requirements

- **FR-001**: System MUST accept an Excel workbook (`.xlsx`) as input without modifying or overwriting the source file.
- **FR-002**: System MUST inspect and display all existing sheets (pages), detected column headers, row counts, and a sample data preview for each sheet.
- **FR-003**: System MUST allow defining transformation rules to **modify existing sheets**—including adding derived columns, updating/transforming existing columns, renaming/reordering columns, and filtering rows—using values from existing columns.
- **FR-004**: System MUST allow defining transformation rules to **create new sheets (pages)** derived from one or more existing sheets and columns (column selection, row filtering, cross-sheet lookup/join by key column, and grouped summary/aggregation).
- **FR-005**: System MUST execute a fixed, template-specific set of business transformation rules tailored to the user-provided Excel template (exact sheets, columns, formulas, and output pages to be supplied with the template before planning).
- **FR-006**: System MUST expose its primary user experience as a local web application where the user uploads an `.xlsx` workbook in the browser, reviews detected sheets/columns and planned changes, runs the transformation, and downloads the updated `.xlsx` workbook.
- **FR-007**: System MUST write computed `Occurrences` values in `Object OSS note combination` as **static integer counts** (no leftover temporary helper column or broken `VLOOKUP` references).
- **FR-008**: System MUST preserve all sheets, columns, rows, and existing formatting/formulas that are not targeted by an active transformation rule.
- **FR-009**: System MUST validate all transformation rules (sheet existence, column existence, Excel sheet-name constraints, duplicate names, circular references, expression syntax) before generating the output workbook.
- **FR-010**: System MUST produce a structured summary of changes (sheets added, sheets modified, columns added/modified, row counts before/after, and any warnings/skipped rows) after applying transformations.
- **FR-011**: System MUST generate and deliver the updated workbook as a new `.xlsx` file that opens cleanly in standard spreadsheet software (Excel, LibreOffice Calc).
- **FR-012**: System MUST isolate the template's transformation rules in a structured, testable configuration/module so rules can be updated cleanly without rewriting the web interface.
- **FR-013**: System MUST restrict expression/formula evaluation to safe spreadsheet operations and MUST NOT execute arbitrary system commands or untrusted code.

#### Requirement 1 Rules: `Object OSS note combination` Sheet (from `ATC`)

- **FR-R1-01**: System MUST create a new worksheet named exactly `Object OSS note combination` (27 chars, valid Excel sheet name).
- **FR-R1-02**: System MUST read source records from the existing worksheet named `ATC` without modifying `ATC`.
- **FR-R1-03**: System MUST validate that `ATC` contains the required columns: `SAP Note Number`, `Object Name`, `Object Type`, `Functional Assessment` (also accepting the real SAP export spelling `Functional Assesment`), and `Automated` (case-insensitive trimmed header matching with exact error reporting for missing columns).
- **FR-R1-04**: System MUST filter rows from `ATC` where the `Functional Assessment` column matches either `"Technical"` or `"Functional"` (case-insensitive, ignoring leading/trailing whitespace).
- **FR-R1-05**: System MUST copy the 5 columns in order—`SAP Note Number`, `Object Name`, `Object Type`, `Functional Assessment`, `Automated`—from filtered `ATC` rows into `Object OSS note combination`.
- **FR-R1-06**: System MUST normalize every copied cell value across all 5 columns (matching Excel's Text-to-Columns **Fixed Width** cleanup): trim leading/trailing whitespace from all values, strip leading zeros from numeric/padded codes (e.g., `"00012345"` → `"12345"`, `"0000"` → `"0"`), and strip insignificant trailing decimal zeros (e.g., `"12.50"` → `"12.5"`), while preserving significant integer zeros (e.g., `"2050000"` stays `"2050000"`). This normalization MUST run *before* sorting, concatenation key building, deduplication, and occurrence counting so `"000123"` and `" 123 "` are treated as the same value. *(Column display widths are also cleanly auto-sized for readability.)*
- **FR-R1-07**: System MUST sort copied rows ascending (A to Z) by `SAP Note Number` (primary) and then `Object Name` (secondary).
- **FR-R1-08**: System MUST compute the combination key equivalent to `CONCATENATE(SAP Note Number, Object Name, Object Type, Functional Assessment)` (using collision-safe internal separation when aggregating counts so values like `"AB"+"C"` never collide with `"A"+"BC"`).
- **FR-R1-09**: System MUST count total occurrences of each combination key across the filtered `ATC` rows (equivalent to the manual Pivot Table count + `VLOOKUP(Con, PivotTable, 2, 0)` workflow).
- **FR-R1-10**: System MUST deduplicate rows in `Object OSS note combination` based on the combination key `(SAP Note Number, Object Name, Object Type, Functional Assessment)` (keeping the first row's `Automated` value in sorted order, or flagging if duplicate keys have conflicting `Automated` values—see Edge Cases).
- **FR-R1-11**: System MUST append a column named `Occurrences` containing each unique row's count written as a static integer value.
- **FR-R1-12**: System MUST NOT include the temporary `Con` concatenation helper column in the final output `Object OSS note combination` sheet (matching Step 12: delete concatenate column). The final sheet MUST contain exactly 6 columns: `SAP Note Number`, `Object Name`, `Object Type`, `Functional Assessment`, `Automated`, `Occurrences`.

#### Requirement 2 Rules: `Main Object list per type` Sheet (from `ATC`)

- **FR-R2-01**: System MUST create a new worksheet named exactly `Main Object list per type` (25 chars, valid Excel sheet name).
- **FR-R2-02**: System MUST read from `ATC` without modifying `ATC` or any untouched sheet (supporting the real SAP header alias `Functional Assesment` → `Functional Assessment` and case-insensitive `Object name`).
- **FR-R2-03**: System MUST filter `ATC` rows where `Functional Assessment` matches `Technical` or `Functional` (case-insensitive, trimmed), extract `(Object Name, Object Type, Functional Assessment)`, apply Fixed-Width normalization, and deduplicate on that 3-column combination (equivalent to copying to a temporary duplicate sheet and removing duplicates; temporary sheet is omitted from final output).
- **FR-R2-04**: System MUST output 3 columns in exact order: `Object Type`, `Technical Impact`, `Functional Impact`.
- **FR-R2-05**: System MUST output 3 summary rows in exact order:
  1. `PROG` — counting deduplicated entries whose `Object Type` is in `{PROG, MODP, SUBP}`
  2. `FUGR` — counting deduplicated entries whose `Object Type` is in `{FUGR, FUGS, FUGX}`
  3. `CLAS` — counting deduplicated entries whose `Object Type` is in `{CLAS, INTF}`
- **FR-R2-06**: For each row, `Technical Impact` MUST count deduplicated entries with `Functional Assessment = Technical`, and `Functional Impact` MUST count deduplicated entries with `Functional Assessment = Functional`, written as static integers.
- **FR-R2-07**: System MUST surface a non-fatal warning in the Execution Report if filtered `ATC` contains other `Object Type` values not mapped to `PROG`/`FUGR`/`CLAS` groups (e.g., `TABL`, `VIEW`, `DTEL`, `DOMA`, `SHLP`), since those are intentionally excluded from the 3-row summary.
- **FR-R2-08**: System MUST block silent overwrite (`409 Conflict`) if `Main Object list per type` already exists unless the user explicitly confirms replacement.

#### Requirement 3 Rules: `Numbers for PPT` Sheet (from `ATC` and `Unique OSS Notes`)

- **FR-R3-01**: System MUST create a new worksheet named exactly `Numbers for PPT` (15 chars, valid Excel sheet name).
- **FR-R3-02**: System MUST read from both `ATC` (using header alias `Functional Assesment` → `Functional Assessment` and case-insensitive `Object name`) and `Unique OSS Notes` (`OSS Note Number`, `No of Issues`, `Scope`, `SST Action`, `Issue Type`), preserving both source sheets untouched.
- **FR-R3-03**: System MUST populate the Left Table (`A1:D19`) with headers `Count`, `Percentage`, `Formulae` and live Excel formulas referencing `ATC` and `Unique OSS Notes` (`COUNTA`, `SUMPRODUCT`/`COUNTIF` distinct count, `SUMIF`, subtraction, and `<1` percentage rounding).
- **FR-R3-04**: System MUST match actual `Unique OSS Notes` category values (`Amount Field Length Extension (AFLE)`, `Segment field length extension (SFLE)`, `Automatic`, `Automatic + Manual`, `Semi-Automatic`, `Manual`, `Object List Number Field Length Extension`, `MATNR`, `Data Model Changes`, `Obsolete`, `Functional`, `NA`) case-insensitively and trimmed.
- **FR-R3-05**: System MUST format percentage cells using whole-number rounding, displaying `"<1"` whenever `0 < pct < 1`, `0` when count or denominator is zero.
- **FR-R3-06**: System MUST populate the Right Table (`E1:G16`) with `Total Issues (S4H)` (`=B8`), `Functional Impact Issues` (`Count = B9`, `Percentage`, `No of Unique Objs`), `Technical Impact Issues` (`Count = B16+B17+B18`, `Percentage`, `No of Unique Objs`), and exact deduplicated `(Object Name, Object Type)` counts from `ATC` (`F7`: `Technical` or `Functional`, `F11`: `Functional`, `F16`: `Technical`).
- **FR-R3-07**: System MUST compute matching numeric preview values in Python for the browser UI while writing live Excel formulas (and enabling `fullCalcOnLoad = True`) in the exported `.xlsx` workbook.
- **FR-R3-08**: System MUST block silent overwrite (`409 Conflict`) if `Numbers for PPT` already exists unless the user explicitly confirms replacement.

### Key Entities *(include if feature involves data)*

- **SourceWorkbook**: The immutable input Excel file, containing metadata (filename, file size, sheet list) and one or more Sheets.
- **SheetSchema**: Structure of a single worksheet/page—sheet name, header row index, ordered column definitions (name, inferred type, position), row count, and sample rows.
- **TransformationRecipe**: A named, reusable, ordered list of transformation rules that can be validated, executed, saved, and reloaded.
- **TransformationRule**: A single declarative operation—either modifying an existing sheet (add derived column, update column, rename/reorder column, filter rows) or creating a new sheet (select/filter from source sheet, join/lookup across two sheets, group/aggregate summary).
- **ExecutionReport**: Summary produced after applying a recipe—status, per-sheet before/after row and column counts, list of added/modified sheets, and row-level warnings or validation errors.
- **OutputWorkbook**: The newly generated `.xlsx` file containing untouched original sheets, modified sheets, and newly created sheets.

## Success Criteria *(mandatory)*

### Measurable Outcomes

- **SC-001**: Users can load a multi-sheet workbook (up to 10 sheets, 10,000 rows total), inspect its schema, and see sheet/column previews in under 3 seconds.
- **SC-002**: Users can define a transformation (modify an existing sheet using existing columns + create a new derived/summary sheet) and download the updated `.xlsx` workbook in under 3 minutes on first attempt.
- **SC-003**: 100% of untouched sheets and columns in test fixture workbooks match their source values after transformation (zero unintended data loss or corruption).
- **SC-004**: 100% of invalid rule configurations (missing sheet, missing column, invalid/duplicate sheet name, division-by-zero edge cases) produce clear, actionable feedback naming the exact offending rule, sheet, or column—with zero unhandled crashes.
- **SC-005**: Re-running a saved transformation recipe on the same input workbook twice produces logically identical output sheets, columns, and cell values 100% of the time.

## Assumptions

- Primary supported file format for v1 is modern Excel `.xlsx` (macro-enabled `.xlsm` and legacy `.xls` are out of scope unless requested later).
- Single-user local web application is sufficient for v1; user authentication, role-based access control, and cloud storage are out of scope.
- Maximum workbook size default for v1 is 25 MB / 100,000 rows across sheets (configurable if larger files are needed).
- Step 5 ("Fixed Width") matches Excel's `Data → Text to Columns → Fixed Width` normalization: trims leading/trailing spaces on all values, removes leading zeros (keeping `"0"` if a value is all zeros), and drops insignificant decimal trailing zeros while preserving significant trailing zeros on integer codes (such as SAP Note Number `2050000`). Normalization runs before sorting/deduplication so equivalent values collapse cleanly.
- `Functional Assessment` matching is case-insensitive with trimmed whitespace (`"technical"`, `"Technical"`, `"FUNCTIONAL"`, etc. match).
- `SAP Note Number` sorting uses natural/numeric-aware ascending order when values are numeric, falling back to case-insensitive lexicographical ascending order for alphanumeric strings.
- Additional requirements (2nd requirement onward) can be layered onto the same rule pipeline once specified.
