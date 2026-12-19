from __future__ import annotations

from collections import Counter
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
    serialize_preview_value,
    sort_key_note_number,
    sort_key_text,
)
from app.models import RuleReadiness, RuleReport, SheetSchema
from app.rules.base import (
    RuleExecutionResult,
    RuleValidationError,
    TargetSheetExistsError,
)


@dataclass(frozen=True)
class ObjectOssNoteRuleConfig:
    rule_id: str = "R1_OBJECT_OSS_NOTE_COMBINATION"
    title: str = "Create 'Object OSS note combination' sheet from 'ATC'"
    source_sheet: str = "ATC"
    target_sheet: str = "Object OSS note combination"
    filter_column: str = "Functional Assessment"
    filter_values: tuple[str, ...] = ("technical", "functional")
    copied_columns: tuple[str, ...] = (
        "SAP Note Number",
        "Object Name",
        "Object Type",
        "Functional Assessment",
        "Automated",
    )
    key_column_count: int = 4  # First 4 columns: SAP Note Number, Object Name, Object Type, Functional Assessment
    occurrences_column: str = "Occurrences"
    column_aliases: dict[str, tuple[str, ...]] = field(
        default_factory=lambda: {
            "Functional Assessment": ("Functional Assessment", "Functional Assesment"),
        }
    )

    @property
    def output_headers(self) -> list[str]:
        return [*self.copied_columns, self.occurrences_column]


_HEADER_FILL = PatternFill(fill_type="solid", start_color="1F4E78", end_color="1F4E78")
_HEADER_FONT = Font(bold=True, color="FFFFFF")
_HEADER_ALIGN = Alignment(horizontal="left", vertical="center")


def _find_sheet_name(sheet_names: list[str], target: str) -> str | None:
    target_cf = normalize_header(target).casefold()
    for name in sheet_names:
        if normalize_header(name).casefold() == target_cf:
            return name
    return None


def _is_empty_row(row: tuple[Any, ...]) -> bool:
    return all(cell is None or (isinstance(cell, str) and cell.strip() == "") for cell in row)


def _resolve_required_columns(
    headers: list[str],
    required_columns: tuple[str, ...],
    column_aliases: dict[str, tuple[str, ...]] | None = None,
) -> tuple[dict[str, int], list[str], list[str]]:
    """Map required column names to 0-based indices using case-insensitive trimmed matching and aliases."""
    aliases = column_aliases or {}
    positions: dict[str, list[int]] = {}
    for idx, raw_name in enumerate(headers):
        norm = normalize_header(raw_name).casefold()
        if not norm:
            continue
        positions.setdefault(norm, []).append(idx)

    col_map: dict[str, int] = {}
    missing: list[str] = []
    duplicates: list[str] = []

    for req in required_columns:
        candidates = aliases.get(req, (req,))
        matches: list[int] = []
        for cand in candidates:
            matches.extend(positions.get(cand.casefold(), []))
        if len(matches) == 0:
            missing.append(req)
        elif len(matches) > 1:
            duplicates.append(req)
        else:
            col_map[req] = matches[0]

    return col_map, missing, duplicates


class ObjectOssNoteCombinationRule:
    """Implements Requirement 1 (12-step SAP ATC -> Object OSS note combination workflow)."""

    def __init__(self, config: ObjectOssNoteRuleConfig | None = None) -> None:
        self.config = config or ObjectOssNoteRuleConfig()
        self.rule_id = self.config.rule_id
        self.title = self.config.title

    def check_readiness(self, sheets: list[SheetSchema]) -> RuleReadiness:
        cfg = self.config
        sheet_names = [s.name for s in sheets]
        source_name = _find_sheet_name(sheet_names, cfg.source_sheet)
        target_exists = _find_sheet_name(sheet_names, cfg.target_sheet) is not None

        errors: list[str] = []
        warnings: list[str] = []
        missing_cols: list[str] = []
        duplicate_cols: list[str] = []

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
            source_schema.headers, cfg.copied_columns, cfg.column_aliases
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
                "Enable 'Replace existing sheet' before running to overwrite it explicitly."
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

    def _read_and_transform(
        self, source_ws: Worksheet
    ) -> tuple[list[list[Any]], int, int, list[str]]:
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
            headers, cfg.copied_columns, cfg.column_aliases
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
        filter_idx = col_map[cfg.filter_column]
        ordered_indices = [col_map[name] for name in cfg.copied_columns]

        source_row_count = 0
        filtered_rows: list[list[Any]] = []

        # Steps 3, 4, 5: Filter -> Copy 5 columns -> Fixed-width normalize
        for raw_row in row_iter:
            if _is_empty_row(raw_row):
                continue
            source_row_count += 1

            raw_filter_val = raw_row[filter_idx] if filter_idx < len(raw_row) else None
            norm_filter_val = normalize_fixed_width(raw_filter_val)
            filter_key = "" if norm_filter_val is None else str(norm_filter_val).strip().casefold()
            if filter_key not in allowed_filters:
                continue

            copied = [
                normalize_fixed_width(raw_row[idx] if idx < len(raw_row) else None)
                for idx in ordered_indices
            ]
            # Canonicalize matched Functional Assessment casing cleanly ('Technical' / 'Functional')
            fa_pos = cfg.copied_columns.index(cfg.filter_column)
            copied[fa_pos] = filter_key.title()
            filtered_rows.append(copied)

        # Step 6: Stable sort ascending by SAP Note Number, then Object Name
        filtered_rows.sort(
            key=lambda r: (
                sort_key_note_number(r[0]),
                sort_key_text(r[1]),
            )
        )

        # Steps 7-12: Collision-safe key counting (equiv. Con + Pivot Table + VLOOKUP) -> deduplicate -> drop Con
        key_counts: Counter[tuple[str, ...]] = Counter()
        for row in filtered_rows:
            key = tuple(canonical_key_part(row[i]) for i in range(cfg.key_column_count))
            key_counts[key] += 1

        deduped_rows: list[list[Any]] = []
        seen_automated: dict[tuple[str, ...], str] = {}
        conflict_keys: list[str] = []

        for row in filtered_rows:
            key = tuple(canonical_key_part(row[i]) for i in range(cfg.key_column_count))
            auto_key = canonical_key_part(row[4])
            if key in seen_automated:
                if seen_automated[key] != auto_key:
                    label = f"({row[0]}, {row[1]})"
                    if label not in conflict_keys:
                        conflict_keys.append(label)
                continue
            seen_automated[key] = auto_key
            occurrences = int(key_counts[key])
            deduped_rows.append([*row, occurrences])

        warnings: list[str] = []
        if source_row_count > 0 and len(filtered_rows) == 0:
            warnings.append(
                f"Zero rows in '{source_ws.title}' matched '{cfg.filter_column}' "
                "values 'Technical' or 'Functional'. Created sheet with headers only."
            )
        elif source_row_count == 0:
            warnings.append(
                f"Sheet '{source_ws.title}' has headers but zero data rows. "
                "Created sheet with headers only."
            )

        if conflict_keys:
            preview = ", ".join(conflict_keys[:5])
            extra = f" (+{len(conflict_keys) - 5} more)" if len(conflict_keys) > 5 else ""
            warnings.append(
                f"{len(conflict_keys)} duplicate combination key(s) had conflicting 'Automated' values; "
                f"kept the first sorted value: {preview}{extra}."
            )

        return deduped_rows, source_row_count, len(filtered_rows), warnings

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

        headers = cfg.output_headers
        col_widths = [max(len(h) + 4, 14) for h in headers]

        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.fill = _HEADER_FILL
            cell.font = _HEADER_FONT
            cell.alignment = _HEADER_ALIGN

        for row_idx, row_values in enumerate(output_rows, start=2):
            for col_idx, val in enumerate(row_values, start=1):
                cell = ws.cell(row=row_idx, column=col_idx)
                safe_assign_cell(cell, val)
                if val is not None:
                    text_len = len(str(val))
                    col_widths[col_idx - 1] = max(col_widths[col_idx - 1], min(text_len + 3, 60))

        for col_idx, width in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        ws.freeze_panes = "A2"
        last_col = get_column_letter(len(headers))
        last_row = max(len(output_rows) + 1, 1)
        ws.auto_filter.ref = f"A1:{last_col}{last_row}"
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

        # Validate target sheet collision before doing work
        existing_target = _find_sheet_name(workbook.sheetnames, cfg.target_sheet)
        if existing_target is not None and not replace_existing:
            raise TargetSheetExistsError(
                f"Sheet '{existing_target}' already exists in the workbook. "
                "Confirm replacement to overwrite it."
            )

        source_ws = workbook[source_name]
        output_rows, source_count, filtered_count, warnings = self._read_and_transform(source_ws)
        action = self._write_sheet(workbook, output_rows, replace_existing=replace_existing)

        headers = cfg.output_headers
        preview_rows = [
            {
                headers[col_idx]: serialize_preview_value(row[col_idx])
                for col_idx in range(len(headers))
            }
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
            duplicates_removed=filtered_count - len(output_rows),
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
