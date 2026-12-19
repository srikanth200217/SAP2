from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from app.config import MAX_SAMPLE_ROWS
from app.excel.normalizer import normalize_header, serialize_preview_value
from app.models import SheetSchema


class WorkbookReadError(Exception):
    """Raised when an uploaded file cannot be opened as a valid .xlsx workbook."""


def _is_row_empty(row: tuple[Any, ...]) -> bool:
    return all(cell is None or (isinstance(cell, str) and cell.strip() == "") for cell in row)


def _unique_display_headers(raw_headers: list[str]) -> list[str]:
    """Ensure preview dict keys stay unique even if a sheet contains duplicate column names."""
    seen: dict[str, int] = {}
    unique: list[str] = []
    for idx, name in enumerate(raw_headers, start=1):
        base = name if name else f"Column_{idx}"
        count = seen.get(base, 0) + 1
        seen[base] = count
        unique.append(base if count == 1 else f"{base} ({count})")
    return unique


def inspect_workbook(path: Path, max_sample_rows: int = MAX_SAMPLE_ROWS) -> list[SheetSchema]:
    """Non-destructively inspect sheets, headers, row counts, and sample rows of an .xlsx file."""
    if not path.is_file():
        raise WorkbookReadError("Uploaded workbook file could not be read.")

    try:
        wb = load_workbook(filename=path, read_only=True, data_only=True)
    except (InvalidFileException, zipfile.BadZipFile, KeyError, ValueError, OSError) as exc:
        raise WorkbookReadError(
            "File is not a valid, unencrypted Excel (.xlsx) workbook. "
            "Legacy .xls, password-protected, or corrupted files are not supported."
        ) from exc

    try:
        sheets: list[SheetSchema] = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            row_iter = ws.iter_rows(values_only=True)
            header_row: tuple[Any, ...] | None = None
            for candidate in row_iter:
                if not _is_row_empty(candidate):
                    header_row = candidate
                    break

            if header_row is None:
                sheets.append(
                    SheetSchema(
                        name=sheet_name,
                        row_count=0,
                        column_count=0,
                        headers=[],
                        sample_rows=[],
                    )
                )
                continue

            raw_headers = [normalize_header(c) for c in header_row]
            while raw_headers and raw_headers[-1] == "":
                raw_headers.pop()

            preview_keys = _unique_display_headers(raw_headers)
            col_count = len(raw_headers)
            row_count = 0
            sample_rows: list[dict[str, Any]] = []

            for row in row_iter:
                if _is_row_empty(row):
                    continue
                row_count += 1
                if len(sample_rows) < max_sample_rows:
                    record: dict[str, Any] = {}
                    for col_idx, key in enumerate(preview_keys):
                        val = row[col_idx] if col_idx < len(row) else None
                        record[key] = serialize_preview_value(val)
                    sample_rows.append(record)

            sheets.append(
                SheetSchema(
                    name=sheet_name,
                    row_count=row_count,
                    column_count=col_count,
                    headers=raw_headers,
                    sample_rows=sample_rows,
                )
            )
        return sheets
    finally:
        wb.close()
