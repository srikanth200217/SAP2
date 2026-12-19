# SAP Excel Workbook Transformer

Local-first web application built with **GitHub Spec Kit (SDD)** for deterministic SAP ATC Excel workbook transformations.

## Current Scope: Requirements 1, 2 & 3

### Requirement 1 — `Object OSS note combination`
Creates the **`Object OSS note combination`** sheet from the existing **`ATC`** sheet without modifying original sheets:

1. Filters `Functional Assessment` (also accepting real SAP export spelling `Functional Assesment`) for `Technical` or `Functional` (case-insensitive, trimmed).
2. Copies `SAP Note Number`, `Object Name`, `Object Type`, `Functional Assessment`, `Automated`.
3. Applies Excel Text-to-Columns **Fixed Width** normalization (trims leading/trailing spaces including NBSP, strips leading zeros on numeric values and insignificant decimal trailing zeros while preserving significant integer trailing zeros such as `2050000`).
4. Sorts ascending by `SAP Note Number` (numeric-aware) then `Object Name` (A→Z).
5. Counts unique `(SAP Note Number, Object Name, Object Type, Functional Assessment)` occurrences using collision-safe keying (equivalent to `CONCATENATE` → Pivot Table → Remove Duplicates → `VLOOKUP` → delete `Con`).
6. Outputs 6 final columns (`SAP Note Number`, `Object Name`, `Object Type`, `Functional Assessment`, `Automated`, `Occurrences` as static integers) with no leftover `Con` helper column.

### Requirement 2 — `Main Object list per type`
Creates the **`Main Object list per type`** summary sheet from the existing **`ATC`** sheet:

1. Filters `Functional Assessment` / `Functional Assesment` for `Technical` or `Functional`, extracts `(Object Name, Object Type, Functional Assessment)`, normalizes values, and removes duplicates (no leftover temporary sheet).
2. Outputs 3 columns: `Object Type`, `Technical Impact`, `Functional Impact`.
3. Outputs 3 rows counting deduplicated entries per group:
   - `PROG` → `{PROG, MODP, SUBP}`
   - `FUGR` → `{FUGR, FUGS, FUGX}`
   - `CLAS` → `{CLAS, INTF}`

### Requirement 3 — `Numbers for PPT`
Creates the **`Numbers for PPT`** summary sheet from **`ATC`** and **`Unique OSS Notes`** with live Excel formulas (`fullCalcOnLoad = True`):

1. Left table (`A1:D19`): dynamic `COUNTA`, `SUMPRODUCT`/`COUNTIF` (distinct OSS notes), `SUM`, and `SUMIF` formulas referencing actual labels in `Unique OSS Notes` (handling real export labels such as `Amount Field Length Extension (AFLE)`, `Segment field length extension (SFLE)`, `Automatic` + `Automatic + Manual`, `Semi-Automatic`, and `Manual`).
2. Percentage rule: outputs `"<1"` when `0 < percentage < 1`, `0` when zero, and rounded integer percentage otherwise.
3. Right table (`E1:G16`): links `F6 = B8`, `F9 = B9`, `F14 = B16+B17+B18`, percentage formulas against `F6`, and static deduplicated `(Object Name, Object Type)` counts from `ATC` for S/4HANA Total (`F7`), Functional (`F11`), and Technical (`F16`).

## Deploy Static Browser-Only App (Mobile-Friendly, Free)
The `docs/` folder contains a **100% client-side** version (zero backend, files never leave the device) verified cell-for-cell against the Python engine:

- **GitHub Pages**: Push this repo to GitHub (`main` branch). In **Settings → Pages → Build and deployment**, select **GitHub Actions** (uses `.github/workflows/pages.yml` automatically).
- **Firebase Hosting**:
  ```powershell
  npm install -g firebase-tools
  firebase login
  firebase init hosting   # choose existing project, public dir: docs, overwrite index.html: No
  firebase deploy --only hosting
  ```
  `firebase.json` is already preconfigured to serve `docs/`.

## Run Locally (Python Backend)
```powershell
uv sync --extra dev
uv run uvicorn app.main:app --host 127.0.0.1 --port 8000
```
Open `http://127.0.0.1:8000` in your browser.

## Run Tests
```powershell
uv run pytest -v
```

## Sample Fixture
A synthetic SAP ATC workbook is available at `tests/fixtures/sample_atc.xlsx` for quick manual testing.

## Project Layout (SDD-ready for Requirement 4+)
- `app/rules/base.py` — rule interface (`WorkbookRule`)
- `app/rules/object_oss_note_combination.py` — Requirement 1 implementation
- `app/rules/main_object_list_per_type.py` — Requirement 2 implementation
- `app/rules/numbers_for_ppt.py` — Requirement 3 implementation
- `app/excel/normalizer.py` — Fixed-Width cleanup, natural sort keys, safe cell writing
- `app/excel/inspector.py` — non-destructive workbook schema inspection
- `app/excel/runner.py` — rule pipeline registry & writer
- `app/main.py` + `app/static/` — local FastAPI server & browser UI
- `specs/001-excel-sheet-transformer/` — Spec Kit constitution-aligned spec, plan, contracts, tasks
