"""Transformer for FBuenavides / FBenavides daily sales CSV files.

Typical file: FBuenavides_2025-11-17.csv

Characteristics:
- CSV with UTF-8 BOM
- Header row 1 has column names in Spanish
- Row 2 is a TOTALS row (only "Venta" and "Unidades" columns filled) — to be removed
- Row 3+ is actual data (one transaction per row)
- Thousands of empty trailing rows

Issues to fix:
1. Drop row 2 (totals)
2. Drop all empty trailing rows
3. Fix "Cod. Barras" scientific notation (7.50132E+12 → full EAN)
4. Clean "Venta Benavides" currency format ($1,527,637 → 1527637)
5. Strip whitespace from string columns
6. Optionally combine Año/Mes/Día into a single Date column

The template is stable — column order and names don't change month-to-month.
"""
from __future__ import annotations

import csv
import io
import re
from datetime import date

import pandas as pd

from cleaning.transformers.base import FileTransformer, TransformerResult
from cleaning.transformers.helpers import (
    clean_currency_string,
    fix_scientific_notation,
    spanish_month_to_num,
)


# ---- Configuration -------------------------------------------------------

CONFIG = {
    # Filename pattern for auto-detection. Case-insensitive.
    # Matches: FBuenavides_2025-11-17.csv, FBenavides_2024-03-15.csv, Buenavides 2026-01-05.csv
    "filename_regex": r"(?i)^F?B[uei]?[ea]navides[_\-\s].*\.csv$",

    # Columns that should be cleaned as currency (remove $, commas, spaces)
    "currency_columns": ["Venta Benavides"],

    # Columns that should be treated as integer codes (fix scientific notation)
    "code_columns": ["Cod. Barras", "Cod. Producto", "Cod. Farmacia"],

    # Columns making up the date (Año/Mes/Día) — will be combined into "Date"
    "date_parts": {"year": "Año", "month": "Mes", "day": "Día"},

    # Name for the unified date column (added; originals kept too)
    "date_column_name": "Date",
}


# English month abbreviations (file uses Spanish-abbreviated "Nov" but "Nov" = November in both)
ENGLISH_MONTHS = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "sept": 9, "oct": 10, "nov": 11, "dec": 12,
}


def _parse_month(value) -> int | None:
    """Parse a month value that could be a number, Spanish name, or English name."""
    if value is None:
        return None
    # Try as int first
    try:
        n = int(value)
        if 1 <= n <= 12:
            return n
    except (ValueError, TypeError):
        pass
    # Try as Spanish name
    s = str(value).strip().lower().rstrip(".")
    spanish = spanish_month_to_num(s)
    if spanish:
        return spanish
    # Try as English abbreviation
    return ENGLISH_MONTHS.get(s)


class BenavidesTransformer(FileTransformer):
    name = "benavides_daily_sales"
    display_name = "Benavides / Buenavides Daily Sales"
    description = (
        "Daily sales CSV from Benavides pharmacies. Removes totals row and "
        "trailing empties, fixes EAN codes from scientific notation, parses currency, "
        "combines Año/Mes/Día into a single Date column."
    )

    def matches(self, filename: str) -> bool:
        return bool(re.match(CONFIG["filename_regex"], filename))

    def transform(self, file_bytes: bytes, filename: str) -> TransformerResult:
        log: list[str] = []
        warnings: list[str] = []

        # Decode CSV with BOM handling
        text = file_bytes.decode("utf-8-sig", errors="replace")
        if text.startswith("\ufeff"):
            text = text[1:]

        # Read CSV
        reader = csv.reader(io.StringIO(text))
        rows = list(reader)
        log.append(f"Read {len(rows)} raw rows from CSV")

        if not rows:
            raise ValueError("CSV file is empty")

        header = rows[0]
        body = rows[1:]

        # Filter out completely empty rows AND the "totals row"
        # (totals row = has values only in currency/amount columns, not in identifier columns)
        id_col_names = [CONFIG["date_parts"]["year"], CONFIG["date_parts"]["month"],
                        CONFIG["date_parts"]["day"], "Tipo Venta"]
        id_col_idx = [i for i, h in enumerate(header) if h.strip() in id_col_names]

        kept_rows = []
        skipped_empty = 0
        skipped_totals = 0
        for r in body:
            # Normalise row length
            if len(r) < len(header):
                r = r + [""] * (len(header) - len(r))
            # Completely empty?
            if not any(v.strip() for v in r):
                skipped_empty += 1
                continue
            # Missing identifier columns? → probably a totals row
            has_id = any(r[i].strip() for i in id_col_idx if i < len(r))
            if not has_id:
                skipped_totals += 1
                continue
            kept_rows.append(r)

        if skipped_empty:
            log.append(f"Removed {skipped_empty} empty trailing rows")
        if skipped_totals:
            log.append(f"Removed {skipped_totals} summary/totals rows")

        if not kept_rows:
            warnings.append("No data rows remained after cleanup. File may be empty or malformed.")
            df = pd.DataFrame(columns=header)
            return TransformerResult(df=df, log=log, warnings=warnings, sheet_name="Sales")

        df = pd.DataFrame(kept_rows, columns=header)
        log.append(f"Kept {len(df)} data rows")

        # Strip whitespace from string cells
        for col in df.columns:
            if df[col].dtype == object:
                df[col] = df[col].astype(str).str.strip()

        # Fix scientific notation in code columns
        for col in CONFIG["code_columns"]:
            if col in df.columns:
                df[col] = df[col].apply(fix_scientific_notation)
                log.append(f"Fixed scientific notation in column '{col}'")

        # Clean currency columns
        for col in CONFIG["currency_columns"]:
            if col in df.columns:
                df[col] = df[col].apply(clean_currency_string)
                log.append(f"Parsed currency values in column '{col}'")

        # Clean Unidades (usually a plain number but may have thousand separators)
        if "Unidades Benavides" in df.columns:
            df["Unidades Benavides"] = df["Unidades Benavides"].apply(clean_currency_string)

        # Build unified Date column from Año/Mes/Día
        y_col = CONFIG["date_parts"]["year"]
        m_col = CONFIG["date_parts"]["month"]
        d_col = CONFIG["date_parts"]["day"]
        date_col = CONFIG["date_column_name"]

        if all(c in df.columns for c in [y_col, m_col, d_col]):
            parsed_dates = []
            date_parse_fails = 0
            for _, row in df.iterrows():
                try:
                    year = int(str(row[y_col]).strip())
                    month = _parse_month(row[m_col])
                    day = int(str(row[d_col]).strip())
                    if month is None:
                        raise ValueError(f"Unknown month: {row[m_col]!r}")
                    parsed_dates.append(date(year, month, day).isoformat())
                except (ValueError, TypeError) as e:
                    parsed_dates.append(None)
                    date_parse_fails += 1

            df[date_col] = parsed_dates
            log.append(f"Added '{date_col}' column combining {y_col}/{m_col}/{d_col}")
            if date_parse_fails:
                warnings.append(f"Could not parse date for {date_parse_fails} row(s)")

        return TransformerResult(
            df=df,
            log=log,
            warnings=warnings,
            sheet_name="Sales",
        )
