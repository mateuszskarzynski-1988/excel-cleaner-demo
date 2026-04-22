"""Shared helpers used by multiple transformers.

- Spanish month names (full and abbreviated) → month number
- Date extraction from filenames like "Rabbit_ene_2026.xlsx" or "El_Duero_ene_26.xlsx"
- Currency/number cleanup
- Scientific notation fix for long numeric codes (EAN, etc.)
"""
from __future__ import annotations

import re
from datetime import date
from typing import Optional


# Spanish months — both full and abbreviated (common variants)
SPANISH_MONTHS = {
    "enero": 1, "ene": 1,
    "febrero": 2, "feb": 2,
    "marzo": 3, "mar": 3,
    "abril": 4, "abr": 4,
    "mayo": 5, "may": 5,
    "junio": 6, "jun": 6,
    "julio": 7, "jul": 7,
    "agosto": 8, "ago": 8,
    "septiembre": 9, "setiembre": 9, "sep": 9, "sept": 9,
    "octubre": 10, "oct": 10,
    "noviembre": 11, "nov": 11,
    "diciembre": 12, "dic": 12,
}


def spanish_month_to_num(text: str) -> Optional[int]:
    """Convert a Spanish month name (full or abbreviated) to number 1-12."""
    if not text:
        return None
    key = text.strip().lower().rstrip(".")
    return SPANISH_MONTHS.get(key)


def extract_date_from_filename(filename: str) -> Optional[date]:
    """Extract a date from filenames like:
    - Rabbit_ene_2026.xlsx → 2026-01-01
    - El_Duero_ene_26.xlsx → 2026-01-01 (2-digit year gets "20" prefix)
    - Something_022025.xlsx → 2025-02-01 (MMYYYY pattern)
    - Something_2025-03-15.csv → 2025-03-15 (ISO date)
    - report_jul_ago_sept_2025.xlsx → 2025-07-01 (first month of a quarter)

    Returns date of the FIRST DAY of the inferred month. Returns None if nothing found.
    """
    stem = filename.rsplit(".", 1)[0] if "." in filename else filename

    # ISO date first: YYYY-MM-DD
    m = re.search(r"(20\d{2})-(\d{2})-(\d{2})", stem)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            pass

    # Try: Spanish month + 4-digit year (e.g. ene_2026)
    for month_name, month_num in SPANISH_MONTHS.items():
        pattern = rf"(?i)(?:^|[_\-\s]){re.escape(month_name)}(?:[_\-\s])(20\d{{2}})"
        m = re.search(pattern, stem)
        if m:
            return date(int(m.group(1)), month_num, 1)

    # Spanish month + 2-digit year (e.g. ene_26)
    for month_name, month_num in SPANISH_MONTHS.items():
        pattern = rf"(?i)(?:^|[_\-\s]){re.escape(month_name)}(?:[_\-\s])(\d{{2}})(?![\d])"
        m = re.search(pattern, stem)
        if m:
            year = 2000 + int(m.group(1))
            return date(year, month_num, 1)

    # MMYYYY pattern (6 consecutive digits)
    m = re.search(r"(?<!\d)(\d{2})(20\d{2})(?!\d)", stem)
    if m:
        month = int(m.group(1))
        year = int(m.group(2))
        if 1 <= month <= 12:
            return date(year, month, 1)

    return None


def clean_currency_string(value) -> Optional[float]:
    """Convert strings like '$1,527,637 ' to 1527637.0. Return None if empty/failed."""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip()
    if not s:
        return None
    # Remove currency symbols, thousand separators, whitespace
    cleaned = re.sub(r"[\$€£zł\s,]", "", s)
    # Replace comma-as-decimal with dot (rare but happens)
    if cleaned.count(",") == 1 and cleaned.count(".") == 0:
        cleaned = cleaned.replace(",", ".")
    try:
        return float(cleaned)
    except ValueError:
        return None


def fix_scientific_notation(value) -> str:
    """Convert values like 7.50132E+12 back to a full-precision string.

    Useful for long numeric codes (EAN barcodes, SAP IDs) that lose precision
    when read as floats. If the value is already a string, return as-is.
    """
    if value is None:
        return ""
    if isinstance(value, str):
        # Try to detect and fix scientific notation in string form
        if re.fullmatch(r"-?\d+\.?\d*[eE][+\-]?\d+", value.strip()):
            try:
                return f"{int(float(value)):d}"
            except (ValueError, OverflowError):
                return value
        return value
    if isinstance(value, float):
        # If it's a whole number and large, format as integer string
        if value.is_integer():
            return f"{int(value):d}"
        return str(value)
    return str(value)


def is_broken_formula(value) -> bool:
    """Check if a cell value is a broken Excel formula leftover."""
    if not isinstance(value, str):
        return False
    return value.strip() in {"#REF!", "#DIV/0!", "#N/A", "#NAME?", "#VALUE!", "#NULL!", "#NUM!"}
