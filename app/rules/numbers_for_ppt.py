from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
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
class NumbersForPptRuleConfig:
    rule_id: str = "R3_NUMBERS_FOR_PPT"
    title: str = "Create 'Numbers for PPT' sheet from 'ATC' & 'Unique OSS Notes'"
    atc_sheet: str = "ATC"
    oss_sheet: str = "Unique OSS Notes"
    target_sheet: str = "Numbers for PPT"
    atc_required_columns: tuple[str, ...] = (
        "Object Name",
        "Object Type",
        "Functional Assessment",
    )
    oss_required_columns: tuple[str, ...] = (
        "OSS Note Number",
        "No of Issues",
        "Scope",
        "SST Action",
        "Issue Type",
    )
    atc_column_aliases: dict[str, tuple[str, ...]] = field(
        default_factory=lambda: {
            "Functional Assessment": ("Functional Assessment", "Functional Assesment"),
        }
    )


_HEADER_FILL = PatternFill(fill_type="solid", start_color="B8CCE4", end_color="B8CCE4")
_SECTION_FILL = PatternFill(fill_type="solid", start_color="EDF2F7", end_color="EDF2F7")
_HEADER_FONT = Font(bold=True, color="1F4E78")
_BOLD_FONT = Font(bold=True)
_ITALIC_FONT = Font(italic=True, color="334155")
_INLINE_BOLD_BLACK = InlineFont(b=True, color="FF000000")
_INLINE_BOLD_ORANGE = InlineFont(b=True, color="FFC55A11")
_LEFT = Alignment(horizontal="left", vertical="center")
_RIGHT = Alignment(horizontal="right", vertical="center")
_THIN_GRAY = Side(style="thin", color="CBD5E1")
_BORDER_BOTTOM = Border(bottom=_THIN_GRAY)

# Canonical Issue Type & SST Action matching (case-insensitive, supports real sheet labels & shorthand aliases)
_AFLE_ALIASES = ("Amount Field Length Extension (AFLE)", "Amount Length Field Extension")
_SFLE_ALIASES = ("Segment field length extension (SFLE)", "Segment field length extension")
_AUTO_ALIASES = ("Automatic", "Automatic + Manual", "Automatic+Manual", "Automated", "Automated+Manual")
_SEMI_ALIASES = ("Semi-Automatic", "Semi Automated")
_MANUAL_ALIASES = ("Manual",)
_OBJ_LIST_ALIASES = ("Object List Number Field Length Extension", "Object List Number Field Extension")


def _pct_formula(num_ref: str, den_ref: str) -> str:
    return (
        f'=IF({den_ref}=0,0,IF({num_ref}=0,0,'
        f'IF({num_ref}/{den_ref}*100<1,"<1",ROUND({num_ref}/{den_ref}*100,0))))'
    )


def _pct_value(num: int | float, den: int | float) -> int | str:
    if den == 0 or num == 0:
        return 0
    pct = (num / den) * 100
    if pct < 1:
        return "<1"
    return int(round(pct))


def _escape_excel_str(value: str) -> str:
    return value.replace('"', '""')


def _sumif_for_terms(
    crit_col_letter: str,
    sum_col_letter: str,
    last_row: int,
    sheet_name: str,
    terms: list[str],
) -> str:
    sheet_ref = f"'{sheet_name}'"
    crit_range = f"{sheet_ref}!${crit_col_letter}$2:${crit_col_letter}${last_row}"
    sum_range = f"{sheet_ref}!${sum_col_letter}$2:${sum_col_letter}${last_row}"
    if not terms:
        return "0"
    parts = [f'SUMIF({crit_range},"{_escape_excel_str(t)}",{sum_range})' for t in terms]
    return "=" + "+".join(parts)


def _active_terms(present_values: dict[str, str], aliases: tuple[str, ...]) -> list[str]:
    """Return actual matched strings in Unique OSS Notes (or first canonical alias if none present)."""
    matched: list[str] = []
    seen_cf: set[str] = set()
    for alias in aliases:
        cf = alias.casefold()
        if cf in present_values and cf not in seen_cf:
            matched.append(present_values[cf])
            seen_cf.add(cf)
    return matched if matched else [aliases[0]]


def _to_number(value: Any) -> float:
    norm = normalize_fixed_width(value)
    if norm is None or isinstance(norm, bool):
        return 0.0
    if isinstance(norm, (int, float)):
        return float(norm)
    return 0.0


def _clean_int_or_float(val: float) -> int | float:
    if float(val).is_integer():
        return int(val)
    return round(val, 2)


class NumbersForPptRule:
    """Implements Requirement 3 ('Numbers for PPT' summary with live Excel formulas)."""

    def __init__(self, config: NumbersForPptRuleConfig | None = None) -> None:
        self.config = config or NumbersForPptRuleConfig()
        self.rule_id = self.config.rule_id
        self.title = self.config.title

    def check_readiness(self, sheets: list[SheetSchema]) -> RuleReadiness:
        cfg = self.config
        sheet_names = [s.name for s in sheets]
        atc_name = _find_sheet_name(sheet_names, cfg.atc_sheet)
        oss_name = _find_sheet_name(sheet_names, cfg.oss_sheet)
        target_exists = _find_sheet_name(sheet_names, cfg.target_sheet) is not None

        errors: list[str] = []
        warnings: list[str] = []
        missing_cols: list[str] = []
        duplicate_cols: list[str] = []

        if atc_name is None:
            available = ", ".join(f"'{n}'" for n in sheet_names) or "(none)"
            errors.append(
                f"Required source sheet '{cfg.atc_sheet}' was not found. "
                f"Available sheets: {available}."
            )
        else:
            atc_schema = next(s for s in sheets if s.name == atc_name)
            _, m, d = _resolve_required_columns(
                atc_schema.headers, cfg.atc_required_columns, cfg.atc_column_aliases
            )
            missing_cols.extend(m)
            duplicate_cols.extend(d)
            if m:
                errors.append(
                    f"Sheet '{atc_name}' is missing required column(s): "
                    + ", ".join(f"'{c}'" for c in m)
                    + "."
                )
            if d:
                errors.append(
                    f"Sheet '{atc_name}' has duplicate required column header(s): "
                    + ", ".join(f"'{c}'" for c in d)
                    + "."
                )

        if oss_name is None:
            available = ", ".join(f"'{n}'" for n in sheet_names) or "(none)"
            errors.append(
                f"Required source sheet '{cfg.oss_sheet}' was not found for 'Numbers for PPT'. "
                f"Available sheets: {available}."
            )
        else:
            oss_schema = next(s for s in sheets if s.name == oss_name)
            _, m, d = _resolve_required_columns(oss_schema.headers, cfg.oss_required_columns)
            for col in m:
                if col not in missing_cols:
                    missing_cols.append(col)
            for col in d:
                if col not in duplicate_cols:
                    duplicate_cols.append(col)
            if m:
                errors.append(
                    f"Sheet '{oss_name}' is missing required column(s): "
                    + ", ".join(f"'{c}'" for c in m)
                    + "."
                )
            if d:
                errors.append(
                    f"Sheet '{oss_name}' has duplicate required column header(s): "
                    + ", ".join(f"'{c}'" for c in d)
                    + "."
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
            has_source_sheet=(atc_name is not None and oss_name is not None),
            missing_columns=missing_cols,
            duplicate_columns=duplicate_cols,
            target_sheet_exists=target_exists,
            errors=errors,
            warnings=warnings,
        )

    def _read_header_and_rows(
        self, ws: Worksheet, required_cols: tuple[str, ...], aliases: dict[str, tuple[str, ...]] | None = None
    ) -> tuple[dict[str, int], list[tuple[Any, ...]], int]:
        row_iter = enumerate(ws.iter_rows(values_only=True), start=1)
        header_row: tuple[Any, ...] | None = None
        for _, candidate in row_iter:
            if not _is_empty_row(candidate):
                header_row = candidate
                break

        if header_row is None:
            raise RuleValidationError(f"Sheet '{ws.title}' is empty and contains no column headers.")

        headers = [normalize_header(c) for c in header_row]
        col_map, missing, duplicates = _resolve_required_columns(headers, required_cols, aliases)
        if missing:
            raise RuleValidationError(
                f"Sheet '{ws.title}' is missing required column(s): "
                + ", ".join(f"'{c}'" for c in missing)
                + "."
            )
        if duplicates:
            raise RuleValidationError(
                f"Sheet '{ws.title}' has duplicate required column header(s): "
                + ", ".join(f"'{c}'" for c in duplicates)
                + "."
            )

        data_rows: list[tuple[Any, ...]] = []
        last_excel_row = 1
        for excel_row_num, row in row_iter:
            if _is_empty_row(row):
                continue
            data_rows.append(row)
            last_excel_row = excel_row_num

        return col_map, data_rows, max(last_excel_row, 2)

    def apply(
        self,
        workbook: Workbook,
        *,
        replace_existing: bool = False,
        max_preview_rows: int = 100,
    ) -> RuleExecutionResult:
        cfg = self.config
        atc_name = _find_sheet_name(workbook.sheetnames, cfg.atc_sheet)
        oss_name = _find_sheet_name(workbook.sheetnames, cfg.oss_sheet)

        if atc_name is None or oss_name is None:
            missing_sheets = []
            if atc_name is None:
                missing_sheets.append(f"'{cfg.atc_sheet}'")
            if oss_name is None:
                missing_sheets.append(f"'{cfg.oss_sheet}'")
            raise RuleValidationError(
                f"Required source sheet(s) not found for '{cfg.target_sheet}': "
                + ", ".join(missing_sheets)
                + "."
            )

        existing_target = _find_sheet_name(workbook.sheetnames, cfg.target_sheet)
        if existing_target is not None and not replace_existing:
            raise TargetSheetExistsError(
                f"Sheet '{existing_target}' already exists in the workbook. "
                "Confirm replacement to overwrite it."
            )

        atc_map, atc_rows, atc_last_row = self._read_header_and_rows(
            workbook[atc_name], cfg.atc_required_columns, cfg.atc_column_aliases
        )
        oss_map, oss_rows, oss_last_row = self._read_header_and_rows(
            workbook[oss_name], cfg.oss_required_columns
        )

        # Compute exact Unique Object counts from ATC: dedupe (Object Name, Object Type)
        obj_name_idx = atc_map["Object Name"]
        obj_type_idx = atc_map["Object Type"]
        fa_idx = atc_map["Functional Assessment"]

        unique_s4h: set[tuple[str, str]] = set()
        unique_func: set[tuple[str, str]] = set()
        unique_tech: set[tuple[str, str]] = set()
        atc_issue_count = 0

        for row in atc_rows:
            raw_obj_name = row[obj_name_idx] if obj_name_idx < len(row) else None
            if normalize_fixed_width(raw_obj_name) is not None:
                atc_issue_count += 1
            raw_obj_type = row[obj_type_idx] if obj_type_idx < len(row) else None
            raw_fa = row[fa_idx] if fa_idx < len(row) else None
            norm_fa = normalize_fixed_width(raw_fa)
            fa_key = "" if norm_fa is None else str(norm_fa).strip().casefold()
            if fa_key not in ("technical", "functional"):
                continue

            pair = (
                canonical_key_part(normalize_fixed_width(raw_obj_name)),
                canonical_key_part(normalize_fixed_width(raw_obj_type)),
            )
            unique_s4h.add(pair)
            if fa_key == "functional":
                unique_func.add(pair)
            elif fa_key == "technical":
                unique_tech.add(pair)

        # Inspect Unique OSS Notes for Python preview values & actual category label spellings
        note_idx = oss_map["OSS Note Number"]
        issues_idx = oss_map["No of Issues"]
        scope_idx = oss_map["Scope"]
        sst_idx = oss_map["SST Action"]
        itype_idx = oss_map["Issue Type"]

        unique_notes: set[str] = set()
        total_oss_issues = 0.0
        scope_sums: dict[str, float] = {}
        sst_sums: dict[str, float] = {}
        itype_sums: dict[str, float] = {}
        sst_labels: dict[str, str] = {}
        itype_labels: dict[str, str] = {}

        for row in oss_rows:
            raw_note = row[note_idx] if note_idx < len(row) else None
            norm_note = normalize_fixed_width(raw_note)
            if norm_note is not None:
                unique_notes.add(canonical_key_part(norm_note))

            cnt = _to_number(row[issues_idx] if issues_idx < len(row) else None)
            total_oss_issues += cnt

            scope_val = normalize_fixed_width(row[scope_idx] if scope_idx < len(row) else None)
            scope_cf = "" if scope_val is None else str(scope_val).strip().casefold()
            scope_sums[scope_cf] = scope_sums.get(scope_cf, 0.0) + cnt

            sst_val = normalize_fixed_width(row[sst_idx] if sst_idx < len(row) else None)
            if sst_val is not None:
                sst_str = str(sst_val).strip()
                sst_cf = sst_str.casefold()
                sst_labels.setdefault(sst_cf, sst_str)
                sst_sums[sst_cf] = sst_sums.get(sst_cf, 0.0) + cnt

            itype_val = normalize_fixed_width(row[itype_idx] if itype_idx < len(row) else None)
            if itype_val is not None:
                itype_str = str(itype_val).strip()
                itype_cf = itype_str.casefold()
                itype_labels.setdefault(itype_cf, itype_str)
                itype_sums[itype_cf] = itype_sums.get(itype_cf, 0.0) + cnt

        def sum_aliases(bucket: dict[str, float], aliases: tuple[str, ...]) -> float:
            seen_cf: set[str] = set()
            total = 0.0
            for a in aliases:
                cf = a.casefold()
                if cf not in seen_cf:
                    total += bucket.get(cf, 0.0)
                    seen_cf.add(cf)
            return total

        # Preview values matching the live Excel formulas
        b2 = atc_issue_count
        b6 = total_oss_issues
        b3 = b2 - b6
        b5 = len(unique_notes)
        b7 = scope_sums.get("na", 0.0)
        b8 = b6 - b7
        b9 = scope_sums.get("functional", 0.0)
        b10 = itype_sums.get("matnr", 0.0)
        b11 = sum_aliases(itype_sums, _AFLE_ALIASES)
        b12 = itype_sums.get("data model changes", 0.0)
        b13 = itype_sums.get("obsolete", 0.0)
        b14 = sum_aliases(itype_sums, _OBJ_LIST_ALIASES)
        b15 = sum_aliases(itype_sums, _SFLE_ALIASES)
        b16 = sum_aliases(sst_sums, _AUTO_ALIASES)
        b17 = sum_aliases(sst_sums, _SEMI_ALIASES)
        b18 = sum_aliases(sst_sums, _MANUAL_ALIASES)
        b19 = b9
        f14 = b16 + b17 + b18

        # Column letters for live Excel formulas
        atc_obj_col = get_column_letter(obj_name_idx + 1)
        oss_note_col = get_column_letter(note_idx + 1)
        oss_cnt_col = get_column_letter(issues_idx + 1)
        oss_scope_col = get_column_letter(scope_idx + 1)
        oss_sst_col = get_column_letter(sst_idx + 1)
        oss_itype_col = get_column_letter(itype_idx + 1)

        afle_terms = _active_terms(itype_labels, _AFLE_ALIASES)
        sfle_terms = _active_terms(itype_labels, _SFLE_ALIASES)
        objlist_terms = _active_terms(itype_labels, _OBJ_LIST_ALIASES)
        auto_terms = _active_terms(sst_labels, _AUTO_ALIASES)
        semi_terms = _active_terms(sst_labels, _SEMI_ALIASES)
        manual_terms = _active_terms(sst_labels, _MANUAL_ALIASES)

        # Create or replace sheet
        action = "created"
        if existing_target is not None:
            insert_idx = workbook.sheetnames.index(existing_target)
            del workbook[existing_target]
            ws = workbook.create_sheet(title=cfg.target_sheet, index=insert_idx)
            action = "replaced"
        else:
            ws = workbook.create_sheet(title=cfg.target_sheet)

        # Header row (A1:G1)
        header_cells = {
            1: ("", _LEFT),
            2: ("Count", _RIGHT),
            3: ("Percentage", _RIGHT),
            4: ("Formulae", _LEFT),
            5: ("", _LEFT),
            6: ("Count", _RIGHT),
            7: ("Formulae", _LEFT),
        }
        for col_idx, (text, align) in header_cells.items():
            cell = ws.cell(row=1, column=col_idx, value=text)
            cell.fill = _HEADER_FILL
            cell.font = _HEADER_FONT
            cell.alignment = align
        ws.row_dimensions[1].height = 22

        oss_ref = f"'{oss_name}'"
        oss_note_range = f"{oss_ref}!${oss_note_col}$2:${oss_note_col}${oss_last_row}"

        left_rows: list[tuple[int, str, str, str | None, str, bool]] = [
            (2, "Total number of Code Inspector Issues", f"=COUNTA('{atc_name}'!${atc_obj_col}$2:${atc_obj_col}${atc_last_row})", None, "Total count of occurrences in ATC", False),
            (3, "Total HCC/HPO Issues", "=B2-B6", None, "= Total number of Code Inspector Issues - Total Occurrences Impacted for OSS Notes", False),
            (5, "Total Number of OSS Notes Analysed", f'=SUMPRODUCT(({oss_note_range}<>"")/COUNTIF({oss_note_range},{oss_note_range}&""))', None, f"Count of unique OSS Note Numbers in {oss_name}", False),
            (6, "Total Occurrences Impacted for OSS Notes", f"=SUM({oss_ref}!${oss_cnt_col}$2:${oss_cnt_col}${oss_last_row})", None, "B2-B3", False),
            (7, "Issues Not Relevant (NA under Scope)", _sumif_for_terms(oss_scope_col, oss_cnt_col, oss_last_row, oss_name, ["NA"]), None, f'where Scope = "NA" in {oss_name} Tab', False),
            (8, "S/4HANA CI Relevant Issues", "=B6-B7", None, "B6-B7", True),
            (9, "Issues with Functional Impact", _sumif_for_terms(oss_scope_col, oss_cnt_col, oss_last_row, oss_name, ["Functional"]), _pct_formula("B9", "B8"), f'where Scope = "Functional" in {oss_name} Tab', False),
            (10, "Issues for Field Extension MATNR", _sumif_for_terms(oss_itype_col, oss_cnt_col, oss_last_row, oss_name, ["MATNR"]), _pct_formula("B10", "B8"), f'where Issue Type = "MATNR" in {oss_name} Tab', False),
            (11, "Issues for Amount Field Length Extension", _sumif_for_terms(oss_itype_col, oss_cnt_col, oss_last_row, oss_name, afle_terms), _pct_formula("B11", "B8"), f'where Issue Type = "{afle_terms[0]}" in {oss_name} Tab', False),
            (12, "Issues with Data Model Changes", _sumif_for_terms(oss_itype_col, oss_cnt_col, oss_last_row, oss_name, ["Data Model Changes"]), _pct_formula("B12", "B8"), f'where Issue Type = "Data Model Changes" in {oss_name} Tab', False),
            (13, "Issues with Obsolete SAP Components", _sumif_for_terms(oss_itype_col, oss_cnt_col, oss_last_row, oss_name, ["Obsolete"]), _pct_formula("B13", "B8"), f'where Issue Type = "Obsolete" in {oss_name} Tab', False),
            (14, "Issues for Object List Number Field Extension", _sumif_for_terms(oss_itype_col, oss_cnt_col, oss_last_row, oss_name, objlist_terms), _pct_formula("B14", "B8"), f'where Issue Type = "{objlist_terms[0]}" in {oss_name} Tab', False),
            (15, "Issues for Segment field length extension", _sumif_for_terms(oss_itype_col, oss_cnt_col, oss_last_row, oss_name, sfle_terms), _pct_formula("B15", "B8"), f'where Issue Type = "{sfle_terms[0]}" in {oss_name} Tab', False),
            (16, "Automated (Incl Automatic, and Automatic+Manual cases)", _sumif_for_terms(oss_sst_col, oss_cnt_col, oss_last_row, oss_name, auto_terms), _pct_formula("B16", "B8"), f'where SST Action = "{" / ".join(auto_terms)}" in {oss_name} Tab', False),
            (17, "Semi-Automated (MATNR + AFLE + Object List Number related)", _sumif_for_terms(oss_sst_col, oss_cnt_col, oss_last_row, oss_name, semi_terms), _pct_formula("B17", "B8"), f'where SST Action = "{semi_terms[0]}" in {oss_name} Tab', False),
            (18, "Manual Corrections", _sumif_for_terms(oss_sst_col, oss_cnt_col, oss_last_row, oss_name, manual_terms), _pct_formula("B18", "B8"), f'where SST Action = "{manual_terms[0]}" in {oss_name} Tab', False),
            (19, "Functional", _sumif_for_terms(oss_scope_col, oss_cnt_col, oss_last_row, oss_name, ["Functional"]), _pct_formula("B19", "B8"), f'where Scope = "Functional" in {oss_name} Tab', False),
        ]

        for row_num, label, count_formula, pct_formula, note, is_bold in left_rows:
            if row_num == 6:
                a_cell = ws.cell(
                    row=row_num,
                    column=1,
                    value=CellRichText(
                        TextBlock(_INLINE_BOLD_BLACK, "Total "),
                        TextBlock(_INLINE_BOLD_ORANGE, "Occurrences"),
                        TextBlock(_INLINE_BOLD_BLACK, " Impacted for OSS Notes"),
                    ),
                )
            else:
                a_cell = ws.cell(row=row_num, column=1, value=label)
                a_cell.font = _BOLD_FONT
            a_cell.alignment = _LEFT

            b_cell = ws.cell(row=row_num, column=2, value=count_formula)
            b_cell.alignment = _RIGHT
            if is_bold:
                b_cell.font = _BOLD_FONT
                b_cell.border = _BORDER_BOTTOM

            if pct_formula is not None:
                c_cell = ws.cell(row=row_num, column=3, value=pct_formula)
                c_cell.alignment = _RIGHT

            d_cell = ws.cell(row=row_num, column=4)
            safe_assign_cell(d_cell, note)
            d_cell.font = _ITALIC_FONT
            d_cell.alignment = _LEFT

        # Right Table (E6:G16)
        right_rows: list[tuple[int, str, Any, str, bool]] = [
            (6, "Total Issues (S4H)", "=B8", "= S4H relevant issues", True),
            (7, "Total No of Unique Objs (S4H)", len(unique_s4h), "Unique (Object Name, Object Type) in ATC for Technical/Functional", False),
            (8, "Functional Impact Issues", None, "", True),
            (9, "Count", "=B9", "= Functional issues count total", False),
            (10, "Percentage", _pct_formula("F9", "F6"), "=F9/F6*100", False),
            (11, "No of Unique Objs", len(unique_func), "Unique (Object Name, Object Type) in ATC for Functional", False),
            (13, "Technical Impact Issues", None, "", True),
            (14, "Count", "=B16+B17+B18", "=Automatic + Semi-Automatic + Manual issues count", False),
            (15, "Percentage", _pct_formula("F14", "F6"), "=F14/F6*100", False),
            (16, "No of Unique Objs", len(unique_tech), "Unique (Object Name, Object Type) in ATC for Technical", False),
        ]

        for row_num, label, val, note, is_header_or_bold in right_rows:
            e_cell = ws.cell(row=row_num, column=5, value=label)
            e_cell.font = _BOLD_FONT
            e_cell.alignment = _LEFT
            if val is None:
                e_cell.fill = _SECTION_FILL
                ws.cell(row=row_num, column=6).fill = _SECTION_FILL
                ws.cell(row=row_num, column=7).fill = _SECTION_FILL
            else:
                f_cell = ws.cell(row=row_num, column=6, value=val)
                f_cell.alignment = _RIGHT
                if is_header_or_bold:
                    f_cell.font = _BOLD_FONT
            g_cell = ws.cell(row=row_num, column=7)
            safe_assign_cell(g_cell, note)
            g_cell.font = _ITALIC_FONT
            g_cell.alignment = _LEFT

        # Column widths & freeze panes
        col_widths = {1: 58, 2: 12, 3: 13, 4: 74, 5: 32, 6: 12, 7: 56}
        for col_idx, width in col_widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.freeze_panes = "A2"

        # Recalculate all Excel formulas automatically when opened
        workbook.calculation.calcMode = "auto"
        workbook.calculation.fullCalcOnLoad = True

        # Build clean browser preview table (computed values so UI shows real numbers immediately)
        preview_headers = ["Metric", "Count", "Percentage", "Section"]
        preview_rows: list[dict[str, Any]] = [
            {"Metric": "Total number of Code Inspector Issues", "Count": b2, "Percentage": "", "Section": "Summary"},
            {"Metric": "Total HCC/HPO Issues", "Count": _clean_int_or_float(b3), "Percentage": "", "Section": "Summary"},
            {"Metric": "Total Number of OSS Notes Analysed", "Count": b5, "Percentage": "", "Section": "Summary"},
            {"Metric": "Total Occurrences Impacted for OSS Notes", "Count": _clean_int_or_float(b6), "Percentage": "", "Section": "Summary"},
            {"Metric": "Issues Not Relevant (NA under Scope)", "Count": _clean_int_or_float(b7), "Percentage": "", "Section": "Summary"},
            {"Metric": "S/4HANA CI Relevant Issues", "Count": _clean_int_or_float(b8), "Percentage": "", "Section": "Summary"},
            {"Metric": "Issues with Functional Impact", "Count": _clean_int_or_float(b9), "Percentage": _pct_value(b9, b8), "Section": "Breakdown"},
            {"Metric": "Issues for Field Extension MATNR", "Count": _clean_int_or_float(b10), "Percentage": _pct_value(b10, b8), "Section": "Breakdown"},
            {"Metric": "Issues for Amount Field Length Extension", "Count": _clean_int_or_float(b11), "Percentage": _pct_value(b11, b8), "Section": "Breakdown"},
            {"Metric": "Issues with Data Model Changes", "Count": _clean_int_or_float(b12), "Percentage": _pct_value(b12, b8), "Section": "Breakdown"},
            {"Metric": "Issues with Obsolete SAP Components", "Count": _clean_int_or_float(b13), "Percentage": _pct_value(b13, b8), "Section": "Breakdown"},
            {"Metric": "Issues for Object List Number Field Extension", "Count": _clean_int_or_float(b14), "Percentage": _pct_value(b14, b8), "Section": "Breakdown"},
            {"Metric": "Issues for Segment field length extension", "Count": _clean_int_or_float(b15), "Percentage": _pct_value(b15, b8), "Section": "Breakdown"},
            {"Metric": "Automated (Automatic + Automatic+Manual)", "Count": _clean_int_or_float(b16), "Percentage": _pct_value(b16, b8), "Section": "SST Action"},
            {"Metric": "Semi-Automated", "Count": _clean_int_or_float(b17), "Percentage": _pct_value(b17, b8), "Section": "SST Action"},
            {"Metric": "Manual Corrections", "Count": _clean_int_or_float(b18), "Percentage": _pct_value(b18, b8), "Section": "SST Action"},
            {"Metric": "Functional", "Count": _clean_int_or_float(b19), "Percentage": _pct_value(b19, b8), "Section": "SST Action"},
            {"Metric": "Total Issues (S4H)", "Count": _clean_int_or_float(b8), "Percentage": "", "Section": "Unique Objects"},
            {"Metric": "Total No of Unique Objs (S4H)", "Count": len(unique_s4h), "Percentage": "", "Section": "Unique Objects"},
            {"Metric": "Functional Impact — Count", "Count": _clean_int_or_float(b9), "Percentage": _pct_value(b9, b8), "Section": "Unique Objects"},
            {"Metric": "Functional Impact — No of Unique Objs", "Count": len(unique_func), "Percentage": "", "Section": "Unique Objects"},
            {"Metric": "Technical Impact — Count", "Count": _clean_int_or_float(f14), "Percentage": _pct_value(f14, b8), "Section": "Unique Objects"},
            {"Metric": "Technical Impact — No of Unique Objs", "Count": len(unique_tech), "Percentage": "", "Section": "Unique Objects"},
        ]

        warnings: list[str] = []
        if b3 < 0:
            warnings.append(
                f"Total HCC/HPO Issues (B2 - B6) is negative ({_clean_int_or_float(b3)}): "
                f"ATC has {b2} rows while Unique OSS Notes sums to {_clean_int_or_float(b6)}."
            )

        report = RuleReport(
            rule_id=self.rule_id,
            title=self.title,
            source_sheet=f"{atc_name}, {oss_name}",
            target_sheet=cfg.target_sheet,
            action=action,  # type: ignore[arg-type]
            source_row_count=len(atc_rows) + len(oss_rows),
            filtered_row_count=len(oss_rows),
            duplicates_removed=0,
            output_row_count=len(preview_rows),
            columns_output=preview_headers,
            warnings=warnings,
        )

        cached_formula_values: dict[str, int | float | str] = {
            "B2": b2,
            "B3": _clean_int_or_float(b3),
            "B5": b5,
            "B6": _clean_int_or_float(b6),
            "B7": _clean_int_or_float(b7),
            "B8": _clean_int_or_float(b8),
            "B9": _clean_int_or_float(b9),
            "C9": _pct_value(b9, b8),
            "B10": _clean_int_or_float(b10),
            "C10": _pct_value(b10, b8),
            "B11": _clean_int_or_float(b11),
            "C11": _pct_value(b11, b8),
            "B12": _clean_int_or_float(b12),
            "C12": _pct_value(b12, b8),
            "B13": _clean_int_or_float(b13),
            "C13": _pct_value(b13, b8),
            "B14": _clean_int_or_float(b14),
            "C14": _pct_value(b14, b8),
            "B15": _clean_int_or_float(b15),
            "C15": _pct_value(b15, b8),
            "B16": _clean_int_or_float(b16),
            "C16": _pct_value(b16, b8),
            "B17": _clean_int_or_float(b17),
            "C17": _pct_value(b17, b8),
            "B18": _clean_int_or_float(b18),
            "C18": _pct_value(b18, b8),
            "B19": _clean_int_or_float(b19),
            "C19": _pct_value(b19, b8),
            "F6": _clean_int_or_float(b8),
            "F9": _clean_int_or_float(b9),
            "F10": _pct_value(b9, b8),
            "F14": _clean_int_or_float(f14),
            "F15": _pct_value(f14, b8),
        }

        return RuleExecutionResult(
            report=report,
            preview_headers=preview_headers,
            preview_rows=preview_rows[:max_preview_rows],
            warnings=warnings,
            cached_formula_values=cached_formula_values,
        )
