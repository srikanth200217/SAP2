from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from app.excel.normalizer import (
    canonical_key_part,
    normalize_fixed_width,
    normalize_header,
    safe_assign_cell,
)
from app.models import RuleReadiness, RuleReport, SheetSchema
from app.rules.base import (
    RuleExecutionResult,
    RuleValidationError,
    TargetSheetExistsError,
)
from app.rules.object_oss_note_combination import (
    _find_sheet_name,
    _is_empty_row,
    _resolve_required_columns,
)


@dataclass(frozen=True)
class ObjectTypeGroup:
    label: str
    member_types: frozenset[str]


@dataclass(frozen=True)
class MainObjectListRuleConfig:
    rule_id: str = "R2_MAIN_OBJECT_LIST_PER_TYPE"
    title: str = "Create 'Main Object list per type' sheet from 'ATC'"
    source_sheet: str = "ATC"
    target_sheet: str = "Main Object list per type"
    filter_column: str = "Functional Assessment"
    filter_values: tuple[str, ...] = ("technical", "functional")
    required_columns: tuple[str, ...] = (
        "Object Name",
        "Object Type",
        "Functional Assessment",
    )
    output_headers: tuple[str, ...] = (
        "Object Type",
        "Technical Impact",
        "Functional Impact",
    )
    groups: tuple[ObjectTypeGroup, ...] = (
        ObjectTypeGroup(label="PROG", member_types=frozenset({"PROG", "MODP", "SUBP"})),
        ObjectTypeGroup(label="FUGR", member_types=frozenset({"FUGR", "FUGS", "FUGX"})),
        ObjectTypeGroup(label="CLAS", member_types=frozenset({"CLAS", "INTF"})),
    )
    column_aliases: dict[str, tuple[str, ...]] = field(
        default_factory=lambda: {
            "Functional Assessment": ("Functional Assessment", "Functional Assesment"),
        }
    )


_HEADER_FILL = PatternFill(fill_type="solid", start_color="1F4E78", end_color="1F4E78")
_HEADER_FONT = Font(bold=True, color="FFFFFF")
_HEADER_ALIGN = Alignment(horizontal="left", vertical="center")
_NUM_ALIGN = Alignment(horizontal="right", vertical="center")


class MainObjectListPerTypeRule:
    """Implements Requirement 2 (Main Object list per type summary from deduplicated ATC objects)."""

    def __init__(self, config: MainObjectListRuleConfig | None = None) -> None:
        self.config = config or MainObjectListRuleConfig()
        self.rule_id = self.config.rule_id
        self.title = self.config.title

    def check_readiness(self, sheets: list[SheetSchema]) -> RuleReadiness:
        cfg = self.config
        sheet_names = [s.name for s in sheets]
        source_name = _find_sheet_name(sheet_names, cfg.source_sheet)
        target_exists = _find_sheet_name(sheet_names, cfg.target_sheet) is not None

        errors: list[str] = []
        warnings: list[str] = []

        if source_name is None:
            available = ", ".join(f"'{n}'" for n in sheet_names) or "(none)"
            errors.append(
                f"Required source sheet '{cfg.source_sheet}' was not found. "
                f"Available sheets: {available}."
            )
            return RuleReadiness(
                rule_id=self.rule_id,
                title=self.title,
                ready=False,
                has_source_sheet=False,
                target_sheet_exists=target_exists,
                errors=errors,
                warnings=warnings,
            )

        source_schema = next(s for s in sheets if s.name == source_name)
        _, missing_cols, duplicate_cols = _resolve_required_columns(
            source_schema.headers, cfg.required_columns, cfg.column_aliases
        )

        if missing_cols:
            errors.append(
                f"Sheet '{source_name}' is missing required column(s): "
                + ", ".join(f"'{c}'" for c in missing_cols)
                + "."
            )
        if duplicate_cols:
            errors.append(
                f"Sheet '{source_name}' has duplicate required column header(s): "
                + ", ".join(f"'{c}'" for c in duplicate_cols)
                + ". Rename or remove duplicates before running."
            )
        if target_exists:
            warnings.append(
                f"Sheet '{cfg.target_sheet}' already exists in this workbook. "
                "Enable 'Replace existing sheet(s)' before running to overwrite it explicitly."
            )

        return RuleReadiness(
            rule_id=self.rule_id,
            title=self.title,
            ready=len(errors) == 0,
            has_source_sheet=True,
            missing_columns=missing_cols,
            duplicate_columns=duplicate_cols,
            target_sheet_exists=target_exists,
            errors=errors,
            warnings=warnings,
        )

    def _compute_summary(
        self, source_ws: Worksheet
    ) -> tuple[list[list[Any]], int, int, int, list[str]]:
        cfg = self.config
        row_iter = source_ws.iter_rows(values_only=True)

        header_row: tuple[Any, ...] | None = None
        for candidate in row_iter:
            if not _is_empty_row(candidate):
                header_row = candidate
                break

        if header_row is None:
            raise RuleValidationError(
                f"Sheet '{source_ws.title}' is empty and contains no column headers."
            )

        headers = [normalize_header(c) for c in header_row]
        col_map, missing, duplicates = _resolve_required_columns(
            headers, cfg.required_columns, cfg.column_aliases
        )
        if missing:
            raise RuleValidationError(
                f"Sheet '{source_ws.title}' is missing required column(s): "
                + ", ".join(f"'{c}'" for c in missing)
                + "."
            )
        if duplicates:
            raise RuleValidationError(
                f"Sheet '{source_ws.title}' has duplicate required column header(s): "
                + ", ".join(f"'{c}'" for c in duplicates)
                + "."
            )

        allowed_filters = {v.casefold() for v in cfg.filter_values}
        obj_name_idx = col_map["Object Name"]
        obj_type_idx = col_map["Object Type"]
        fa_idx = col_map[cfg.filter_column]

        source_row_count = 0
        filtered_row_count = 0
        deduped_entries: dict[tuple[str, str, str], tuple[str, str]] = {}

        # Step 3 & 4: Filter Technical/Functional -> extract (Object Name, Object Type, Functional Assessment) -> dedupe
        for raw_row in row_iter:
            if _is_empty_row(raw_row):
                continue
            source_row_count += 1

            raw_fa = raw_row[fa_idx] if fa_idx < len(raw_row) else None
            norm_fa = normalize_fixed_width(raw_fa)
            fa_key = "" if norm_fa is None else str(norm_fa).strip().casefold()
            if fa_key not in allowed_filters:
                continue

            filtered_row_count += 1
            raw_name = raw_row[obj_name_idx] if obj_name_idx < len(raw_row) else None
            raw_type = raw_row[obj_type_idx] if obj_type_idx < len(raw_row) else None

            norm_name = normalize_fixed_width(raw_name)
            norm_type = normalize_fixed_width(raw_type)

            type_upper = "" if norm_type is None else str(norm_type).strip().upper()
            dedupe_key = (
                canonical_key_part(norm_name),
                canonical_key_part(norm_type),
                fa_key,
            )
            if dedupe_key not in deduped_entries:
                deduped_entries[dedupe_key] = (type_upper, fa_key)

        # Steps 5-10: Count per Object Type group and Technical vs Functional Impact
        mapped_types: set[str] = set()
        for group in cfg.groups:
            mapped_types.update(group.member_types)

        unmapped_types: set[str] = set()
        unmapped_count = 0
        output_rows: list[list[Any]] = []

        for group in cfg.groups:
            tech_count = 0
            func_count = 0
            for obj_type_upper, fa_key in deduped_entries.values():
                if obj_type_upper in group.member_types:
                    if fa_key == "technical":
                        tech_count += 1
                    elif fa_key == "functional":
                        func_count += 1
            output_rows.append([group.label, tech_count, func_count])

        for obj_type_upper, _ in deduped_entries.values():
            if obj_type_upper not in mapped_types:
                unmapped_types.add(obj_type_upper or "(blank)")
                unmapped_count += 1

        warnings: list[str] = []
        if filtered_row_count == 0:
            warnings.append(
                f"Zero rows in '{source_ws.title}' matched '{cfg.filter_column}' "
                "values 'Technical' or 'Functional'. Counts are all 0."
            )
        if unmapped_count > 0:
            sample = ", ".join(sorted(unmapped_types)[:8])
            extra = f" (+{len(unmapped_types) - 8} more)" if len(unmapped_types) > 8 else ""
            warnings.append(
                f"{unmapped_count} deduplicated object entry/entries have Object Type(s) outside "
                f"PROG/FUGR/CLAS groups and were excluded from the summary: {sample}{extra}."
            )

        duplicates_removed = filtered_row_count - len(deduped_entries)
        return output_rows, source_row_count, filtered_row_count, duplicates_removed, warnings

    def _write_sheet(
        self,
        workbook: Workbook,
        output_rows: list[list[Any]],
        *,
        replace_existing: bool,
    ) -> str:
        cfg = self.config
        existing_name = _find_sheet_name(workbook.sheetnames, cfg.target_sheet)
        action = "created"

        if existing_name is not None:
            if not replace_existing:
                raise TargetSheetExistsError(
                    f"Sheet '{existing_name}' already exists in the workbook. "
                    "Confirm replacement to overwrite it."
                )
            insert_idx = workbook.sheetnames.index(existing_name)
            del workbook[existing_name]
            ws = workbook.create_sheet(title=cfg.target_sheet, index=insert_idx)
            action = "replaced"
        else:
            ws = workbook.create_sheet(title=cfg.target_sheet)

        headers = list(cfg.output_headers)
        col_widths = [max(len(h) + 5, 18) for h in headers]

        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.fill = _HEADER_FILL
            cell.font = _HEADER_FONT
            cell.alignment = _NUM_ALIGN if col_idx > 1 else _HEADER_ALIGN

        for row_idx, row_values in enumerate(output_rows, start=2):
            for col_idx, val in enumerate(row_values, start=1):
                cell = ws.cell(row=row_idx, column=col_idx)
                safe_assign_cell(cell, val)
                if col_idx > 1:
                    cell.alignment = _NUM_ALIGN

        for col_idx, width in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(output_rows) + 1}"
        ws.row_dimensions[1].height = 22
        return action

    def apply(
        self,
        workbook: Workbook,
        *,
        replace_existing: bool = False,
        max_preview_rows: int = 100,
    ) -> RuleExecutionResult:
        cfg = self.config
        source_name = _find_sheet_name(workbook.sheetnames, cfg.source_sheet)
        if source_name is None:
            available = ", ".join(f"'{n}'" for n in workbook.sheetnames) or "(none)"
            raise RuleValidationError(
                f"Required source sheet '{cfg.source_sheet}' was not found. "
                f"Available sheets: {available}."
            )

        existing_target = _find_sheet_name(workbook.sheetnames, cfg.target_sheet)
        if existing_target is not None and not replace_existing:
            raise TargetSheetExistsError(
                f"Sheet '{existing_target}' already exists in the workbook. "
                "Confirm replacement to overwrite it."
            )

        output_rows, source_count, filtered_count, duplicates_removed, warnings = (
            self._compute_summary(workbook[source_name])
        )
        action = self._write_sheet(workbook, output_rows, replace_existing=replace_existing)

        headers = list(cfg.output_headers)
        preview_rows = [
            {headers[i]: row[i] for i in range(len(headers))}
            for row in output_rows[:max_preview_rows]
        ]

        report = RuleReport(
            rule_id=self.rule_id,
            title=self.title,
            source_sheet=source_name,
            target_sheet=cfg.target_sheet,
            action=action,  # type: ignore[arg-type]
            source_row_count=source_count,
            filtered_row_count=filtered_count,
            duplicates_removed=duplicates_removed,
            output_row_count=len(output_rows),
            columns_output=headers,
            warnings=warnings,
        )

        return RuleExecutionResult(
            report=report,
            preview_headers=headers,
            preview_rows=preview_rows,
            warnings=warnings,
        )
