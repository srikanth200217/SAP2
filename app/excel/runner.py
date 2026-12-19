from __future__ import annotations

import zipfile
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from app.config import MAX_PREVIEW_ROWS
from app.excel.cached_values import inject_formula_cached_values
from app.excel.inspector import WorkbookReadError
from app.models import ExecutionReport, RuleReadiness, SheetPreview, SheetSchema
from app.rules.base import WorkbookRule
from app.rules.main_object_list_per_type import MainObjectListPerTypeRule
from app.rules.numbers_for_ppt import NumbersForPptRule
from app.rules.object_oss_note_combination import ObjectOssNoteCombinationRule


def get_registered_rules() -> list[WorkbookRule]:
    """Ordered pipeline of transformation rules."""
    return [
        ObjectOssNoteCombinationRule(),
        MainObjectListPerTypeRule(),
        NumbersForPptRule(),
    ]


def check_pipeline_readiness(sheets: list[SheetSchema]) -> RuleReadiness:
    rules = get_registered_rules()
    results = [rule.check_readiness(sheets) for rule in rules]

    missing_cols: list[str] = []
    duplicate_cols: list[str] = []
    errors: list[str] = []
    warnings: list[str] = []
    existing_targets: list[str] = []

    for res in results:
        for col in res.missing_columns:
            if col not in missing_cols:
                missing_cols.append(col)
        for col in res.duplicate_columns:
            if col not in duplicate_cols:
                duplicate_cols.append(col)
        for err in res.errors:
            if err not in errors:
                errors.append(err)
        for warn in res.warnings:
            if warn not in warnings:
                warnings.append(warn)
        if res.target_sheet_exists:
            # Extract sheet name cleanly from rule config if present
            cfg = getattr(res, "target_sheet", None)
            if not cfg:
                for rule in rules:
                    if rule.rule_id == res.rule_id:
                        cfg = getattr(getattr(rule, "config", None), "target_sheet", rule.rule_id)
                        break
            if cfg and cfg not in existing_targets:
                existing_targets.append(cfg)

    return RuleReadiness(
        rule_id="PIPELINE_R1_R2_R3",
        title=(
            f"Run {len(rules)} rules: "
            "'Object OSS note combination', 'Main Object list per type' & 'Numbers for PPT'"
        ),
        ready=all(r.ready for r in results),
        has_source_sheet=all(r.has_source_sheet for r in results),
        missing_columns=missing_cols,
        duplicate_columns=duplicate_cols,
        target_sheet_exists=len(existing_targets) > 0,
        existing_target_sheets=existing_targets,
        errors=errors,
        warnings=warnings,
    )


def run_pipeline(
    *,
    session_id: str,
    input_path: Path,
    output_path: Path,
    output_filename: str,
    replace_existing: bool = False,
    max_preview_rows: int = MAX_PREVIEW_ROWS,
    rules: list[WorkbookRule] | None = None,
) -> ExecutionReport:
    """Open an immutable input workbook copy, run registered rules, and write output_path."""
    active_rules = rules if rules is not None else get_registered_rules()

    try:
        # data_only=False preserves existing Excel formulas in untouched sheets.
        wb = load_workbook(filename=input_path, data_only=False)
    except (InvalidFileException, zipfile.BadZipFile, KeyError, ValueError, OSError) as exc:
        raise WorkbookReadError(
            "Unable to open workbook for transformation. Ensure it is a valid, unencrypted .xlsx file."
        ) from exc

    try:
        sheets_before = list(wb.sheetnames)
        rule_reports = []
        all_warnings: list[str] = []
        previews: list[SheetPreview] = []
        cached_by_sheet: dict[str, dict[str, int | float | str]] = {}

        for rule in active_rules:
            result = rule.apply(
                wb,
                replace_existing=replace_existing,
                max_preview_rows=max_preview_rows,
            )
            rule_reports.append(result.report)
            all_warnings.extend(result.warnings)
            if result.cached_formula_values:
                cached_by_sheet[result.report.target_sheet] = result.cached_formula_values
            previews.append(
                SheetPreview(
                    rule_id=result.report.rule_id,
                    sheet_name=result.report.target_sheet,
                    headers=result.preview_headers,
                    rows=result.preview_rows,
                    total_rows=result.report.output_row_count,
                )
            )

        sheets_after = list(wb.sheetnames)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(output_path)
    finally:
        wb.close()

    if cached_by_sheet:
        inject_formula_cached_values(output_path, cached_by_sheet)

    primary = previews[0] if previews else None
    return ExecutionReport(
        status="success",
        session_id=session_id,
        output_filename=output_filename,
        sheets_before=sheets_before,
        sheets_after=sheets_after,
        rule_reports=rule_reports,
        warnings=all_warnings,
        preview_headers=primary.headers if primary else [],
        preview_rows=primary.rows if primary else [],
        total_output_rows=primary.total_rows if primary else 0,
        previews=previews,
    )
