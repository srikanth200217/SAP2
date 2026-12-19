# Quickstart & Validation Guide: SAP Excel Sheet Transformer (Requirement 1)

## Prerequisites
- Python 3.13 (already available via `uv`)
- `uv` (`0.13.6+`)

## Setup & Test
From `d:\projects\SAP`:
```powershell
uv sync --extra dev
uv run pytest -v
```
Expected: All unit, integration, and API tests pass—covering:
- Fixed-width normalization (`"  ZCL_TEST  "` → `"ZCL_TEST"`, `"0001234567"` → `1234567`, `"0000"` → `0`, `"12.50"` → `12.5`, `"2050000"` preserved as `2050000`)
- Filtering `Functional Assessment` for `"Technical"` and `"Functional"` (case-insensitive, trimmed)
- Sorting ascending by `SAP Note Number` (numeric-aware) then `Object Name` (A→Z)
- Collision-safe occurrence counting + deduplication + static integer `Occurrences` column + no `Con` column
- Conflict handling when `Object OSS note combination` already exists (`409` unless `replace_existing=true`)
- Non-destructive preservation of `ATC` and untouched sheets/formulas
- Actionable errors for missing `ATC` sheet, missing columns, duplicate headers, invalid/non-`.xlsx` files, and empty matches

## Run Local Web App
```powershell
uv run uvicorn app.main:app --host 127.0.0.1 --port 8000
```
Open `http://127.0.0.1:8000` in a browser:
1. Upload a sample `.xlsx` containing an `ATC` sheet with `SAP Note Number`, `Object Name`, `Object Type`, `Functional Assessment`, and `Automated` (plus any extra sheets).
2. Verify all sheets, detected headers, row counts, and readiness status appear.
3. Click **Run Requirement 1 Transformation**.
4. Review the execution report (source rows, filtered rows, duplicates removed, output rows, warnings) and the preview table for `Object OSS note combination`.
5. Click **Download Updated Workbook** and open the downloaded `<name>_updated.xlsx` in Excel/LibreOffice to confirm:
   - `Object OSS note combination` exists with exactly the 6 columns (`SAP Note Number`, `Object Name`, `Object Type`, `Functional Assessment`, `Automated`, `Occurrences`).
   - No temporary `Con` column exists.
   - `ATC` and all other original sheets remain completely untouched.

## Sample Fixture Generator
A helper script or pytest fixture creates a realistic synthetic SAP ATC workbook (`tests/fixtures/sample_atc.xlsx`) for immediate manual testing.
