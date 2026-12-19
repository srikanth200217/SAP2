from __future__ import annotations

import datetime as dt
import math
import re
from typing import Any

from openpyxl.cell.cell import Cell

_NUMERIC_RE = re.compile(r"^([+-]?)(\d+)(?:\.(\d+))?$")
_FORMULA_PREFIXES = ("=", "+", "-", "@")
_MAX_SAFE_EXCEL_INT_DIGITS = 15


def normalize_header(value: Any) -> str:
    """Trim whitespace (including non-breaking spaces) from a column header value."""
    if value is None:
        return ""
    return str(value).replace("\u00a0", " ").strip()


def normalize_fixed_width(value: Any) -> Any:
    """Normalize a cell value equivalent to Excel Data -> Text to Columns -> Fixed Width.

    - Trims leading/trailing whitespace (including NBSP).
    - Strips leading zeros on numeric strings (e.g. '00012345' -> 12345, '0000' -> 0).
    - Strips insignificant trailing zeros after a decimal point (e.g. '12.50' -> 12.5, '100.00' -> 100).
    - Preserves significant integer trailing zeros (e.g. '2050000' stays 2050000).
    - Preserves booleans, dates, datetimes, and None values.
    """
    if value is None or isinstance(value, (bool, dt.datetime, dt.date, dt.time)):
        return value

    if isinstance(value, int):
        return value

    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return value
        if value.is_integer():
            return int(value)
        return value

    text = str(value).replace("\u00a0", " ").strip()
    if text == "":
        return None

    match = _NUMERIC_RE.fullmatch(text)
    if match:
        sign, int_part, frac_part = match.groups()
        stripped_int = int_part.lstrip("0") or "0"
        if frac_part is not None:
            stripped_frac = frac_part.rstrip("0")
        else:
            stripped_frac = ""

        # Normalize "-0" to "0"
        if stripped_int == "0" and stripped_frac == "":
            return 0

        effective_sign = "-" if sign == "-" else ""
        if stripped_frac == "":
            if len(stripped_int) <= _MAX_SAFE_EXCEL_INT_DIGITS:
                return int(f"{effective_sign}{stripped_int}")
            return f"{effective_sign}{stripped_int}"

        numeric_str = f"{effective_sign}{stripped_int}.{stripped_frac}"
        if len(stripped_int) + len(stripped_frac) <= _MAX_SAFE_EXCEL_INT_DIGITS:
            return float(numeric_str)
        return numeric_str

    return text


def canonical_key_part(value: Any) -> str:
    """Convert a normalized value into a deterministic, case-insensitive key component."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (dt.datetime, dt.date, dt.time)):
        return value.isoformat()
    return str(value).strip().casefold()


def sort_key_note_number(value: Any) -> tuple[int, float, str]:
    """Natural ascending sort key placing numbers in numeric order before text and blanks."""
    if value is None or value == "":
        return (2, 0.0, "")
    if isinstance(value, bool):
        return (1, 0.0, str(value).casefold())
    if isinstance(value, (int, float)):
        return (0, float(value), "")
    text = str(value).strip()
    match = _NUMERIC_RE.fullmatch(text)
    if match:
        sign, int_part, frac_part = match.groups()
        try:
            num = float(f"{'-' if sign == '-' else ''}{int_part}.{frac_part or '0'}")
            return (0, num, text.casefold())
        except ValueError:
            pass
    return (1, 0.0, text.casefold())


def sort_key_text(value: Any) -> tuple[int, str]:
    """Case-insensitive ascending sort key placing blanks last."""
    if value is None or value == "":
        return (1, "")
    return (0, str(value).strip().casefold())


def serialize_preview_value(value: Any) -> Any:
    """Convert openpyxl cell values into clean JSON-serializable preview values."""
    if isinstance(value, (dt.datetime, dt.date, dt.time)):
        return value.isoformat()
    return value


def safe_assign_cell(cell: Cell, value: Any) -> None:
    """Write value to an Excel cell while preventing accidental formula injection for text."""
    cell.value = value
    if isinstance(value, str) and value.startswith(_FORMULA_PREFIXES):
        cell.data_type = "s"
