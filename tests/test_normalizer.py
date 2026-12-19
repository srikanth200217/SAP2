from __future__ import annotations

import datetime as dt

import pytest

from app.excel.normalizer import (
    canonical_key_part,
    normalize_fixed_width,
    sort_key_note_number,
    sort_key_text,
)


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        (None, None),
        ("", None),
        ("   \u00a0\t  ", None),
        ("  ZCL_TEST  ", "ZCL_TEST"),
        ("0001234567", 1234567),
        ("  0002050000\u00a0", 2050000),  # Preserves significant integer trailing zeros
        ("2050000", 2050000),
        ("0000", 0),
        ("0", 0),
        ("0012.50", 12.5),
        ("100.00", 100),
        ("-00042.50", -42.5),
        ("-000", 0),
        (12.0, 12),
        (12.75, 12.75),
        (2050000, 2050000),
        (True, True),
        (False, False),
        (dt.date(2026, 12, 19), dt.date(2026, 12, 19)),
        ("000ABC", "000ABC"),  # Non-numeric padded text kept intact (Excel Text-to-Columns parity)
        ("00012345678901234567", "12345678901234567"),  # >15 digits stays string to avoid float loss
    ],
)
def test_normalize_fixed_width(raw: object, expected: object) -> None:
    assert normalize_fixed_width(raw) == expected


def test_sort_key_note_number_orders_numerically_then_text_then_blank() -> None:
    values = [None, "NOTE-B", 2050000, 90012, "NOTE-A", 1, ""]
    sorted_vals = sorted(values, key=sort_key_note_number)
    assert sorted_vals == [1, 90012, 2050000, "NOTE-A", "NOTE-B", None, ""]


def test_sort_key_text_case_insensitive_blanks_last() -> None:
    values = [None, "z_prog", "A_prog", "", "b_prog"]
    sorted_vals = sorted(values, key=sort_key_text)
    assert sorted_vals == ["A_prog", "b_prog", "z_prog", None, ""]


def test_canonical_key_part_collision_safety_tuple() -> None:
    key_a = tuple(canonical_key_part(x) for x in (12, 34, "CLAS", "Technical"))
    key_b = tuple(canonical_key_part(x) for x in (1, 234, "CLAS", "Technical"))
    assert key_a != key_b
