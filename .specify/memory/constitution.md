<!--
Sync Impact Report
- Version change: template → 1.0.0 (initial ratification)
- Modified principles:
  - [PRINCIPLE_1_NAME] → I. Non-Destructive Workbook Integrity
  - [PRINCIPLE_2_NAME] → II. Deterministic & Repeatable Transformations
  - [PRINCIPLE_3_NAME] → III. Automated Test Coverage First
  - [PRINCIPLE_4_NAME] → IV. Explicit Validation & Actionable Errors
  - [PRINCIPLE_5_NAME] → V. Simplicity & Local-First Design
- Added sections:
  - Data Handling & Security Constraints
  - Development Workflow & Quality Gates
- Removed sections: None
- Follow-up TODOs: None
-->

# SAP Excel Workbook Transformer Constitution

## Core Principles

### I. Non-Destructive Workbook Integrity
Every transformation MUST treat the uploaded input workbook as immutable and write all
changes to a new output workbook. Existing sheets, columns, rows, cell data types, and
formatting that are not targeted by an active transformation rule MUST be preserved
without silent loss or truncation.
Rationale: Users trust the output Excel file for downstream business workflows; accidental
corruption of source data or untouched sheets breaks that trust.

### II. Deterministic & Repeatable Transformations
Given the same input workbook and the same transformation rules, the application MUST
produce logically identical output sheets, columns, and cell values every time. Sheet
and column references MUST resolve explicitly by name or documented index rules, never
by fragile implicit ordering.
Rationale: Business spreadsheet processing must be auditable and reproducible across runs.

### III. Automated Test Coverage First
Core workbook parsing, rule evaluation, sheet creation, column derivation, and export
logic MUST be covered by automated unit and integration tests using synthetic sample
workbooks. New transformation behaviors and bug fixes MUST include corresponding tests
verifying both modified and preserved sheets/cells before a feature is marked complete.
Rationale: Spreadsheet edge cases (empty rows, mixed types, missing columns, duplicate
names) regress easily without fixture-based tests.

### IV. Explicit Validation & Actionable Errors
All inputs—uploaded file format, sheet names, column headers, formulas/expressions, and
rule definitions—MUST be validated before modifying a workbook. Invalid or missing
references MUST fail gracefully with clear, user-readable messages identifying the exact
sheet, column, or rule involved, never silently dropping data or crashing unrecoverably.
Rationale: Users working with real-world Excel files need fast diagnosis when a column
header changes or a sheet is missing.

### V. Simplicity & Local-First Design
Start with the smallest architecture that delivers reliable workbook inspection,
transformation, preview, and download. Avoid speculative infrastructure (multi-tenant
auth, cloud queues, distributed databases) unless explicitly required by a future spec.
Core transformation logic MUST remain cleanly decoupled from the user interface so it
can be tested and reused directly.
Rationale: Keeping the core engine simple and UI-agnostic keeps maintenance low and makes
future automation or batch modes straightforward.

## Data Handling & Security Constraints

- Uploaded and generated workbooks MUST be handled locally or in ephemeral temporary
  storage with no unintended external transmission of spreadsheet contents.
- File uploads MUST enforce format verification (`.xlsx` primary format) and configurable
  size limits to avoid exhausting memory on malformed or oversized files.
- Formulas written or echoed into output workbooks MUST NOT execute arbitrary OS commands
  or server-side code; expression evaluation MUST be sandboxed or restricted to safe
  spreadsheet operations.

## Development Workflow & Quality Gates

- Every feature MUST progress through the Spec Kit lifecycle:
  `specify` → (`clarify` if needed) → `plan` → `tasks` → `implement` → `converge`.
- Specifications MUST stay technology-agnostic and define independently testable user
  stories and measurable success criteria before planning begins.
- All automated tests and build checks MUST pass before declaring an implementation task
  complete.
- Changes that alter workbook transformation semantics MUST document impact on existing
  transformation rules and sample fixtures.

## Governance

- This constitution supersedes ad-hoc practices across all specs, plans, and code in this
  repository.
- Amendments require updating `.specify/memory/constitution.md`, recording the version bump
  rationale in the Sync Impact Report, and verifying active specs/plans remain aligned.
- Semantic versioning applies:
  - MAJOR: Backward-incompatible removal or redefinition of a core principle.
  - MINOR: New principle or governance section added, or materially expanded rules.
  - PATCH: Clarifications, wording improvements, or non-semantic refinements.
- Every plan and implementation review MUST verify compliance with Core Principles I–V.

**Version**: 1.0.0 | **Ratified**: 2026-12-19 | **Last Amended**: 2026-12-19
