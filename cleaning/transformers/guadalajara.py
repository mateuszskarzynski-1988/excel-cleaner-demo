"""Transformer for FGuadalajara quarterly report files.

Typical file: FGuadalajara_03-Datos_Bayer_OTC_JulAgoSept.xlsx
Sheet name:   'Datos Tablero 3Q 2025'

Structure:
    Row 1:    Header: | (A empty) | Status | Grupo | Categoria | Proveedor | Marca |
              Barra | SAP | Código | Descripción |
              Unidades Julio Septiembre 2024 | Unidades Julio Septiembre 2025 |
              Jul | Ago | Sep |  (← percentages for 2025, cols M/N/O)
              Jul | Ago | Sep   (← cols P/Q/R — IGNORED per user decision)
    Row 2+:   Data. For each product: total for the quarter in column L,
              and % split across Jul/Ago/Sep in columns M/N/O.

Quarter info lives in the SHEET NAME: 'Datos Tablero 3Q 2025'
    - '3Q' → months Jul, Aug, Sep
    - '2025' → year

Transformations:
1. Pick sheet whose name matches the quarter pattern.
2. Extract year + quarter from sheet name.
3. Drop empty column A (separator).
4. UNPIVOT: for each product row, emit 3 rows — one per month of the quarter.
   Monthly units = total (col L) × monthly% (col M/N/O).
5. Add Date column: first day of each month.
6. Drop rows where the product has no data (no total, no description).

Output columns: Status | Grupo | Categoria | Proveedor | Marca | Barra | SAP |
                Código | Descripción | Date | Units
"""
from __future__ import annotations

import io
import re
from datetime import date
from typing import Optional

import openpyxl
import pandas as pd

from cleaning.transformers.base import FileTransformer, TransformerResult
from cleaning.transformers.helpers import fix_scientific_notation


# ---- Configuration -------------------------------------------------------

CONFIG = {
    "filename_regex": r"(?i)^F?[_\-\s]?Guadalajara[_\-\s].*\.(xlsx|xlsm)$",

    # Pattern to recognise a quarter-data sheet: e.g. "Datos Tablero 3Q 2025"
    # Groups: quarter number (1-4), year (4 digits)
    "sheet_name_pattern": r"(?i)(?P<quarter>[1-4])\s*Q\s+(?P<year>20\d{2})",

    # Header row index (1-based) in the target sheet
    "header_row_index": 1,

    # ID columns (carried through to the output unpivot)
    "id_columns": ["Status", "Grupo", "Categoria", "Proveedor", "Marca",
                   "Barra", "SAP", "Código", "Descripción"],

    # Column with the QUARTER TOTAL (to be split by monthly %)
    "total_column_candidates": [
        # Match any header like "Unidades ... <year>" — we prefer current year.
        r"(?i)^Unidades\s+.*\s+(20\d{2})$",
    ],

    # Columns treated as integer codes (fix scientific notation)
    "code_columns": ["Barra", "SAP", "Código"],

    # Output column names
    "output_columns": {
        "date": "Date",
        "units": "Units",
    },

    # Quarter → months mapping
    "quarter_months": {
        1: [1, 2, 3],
        2: [4, 5, 6],
        3: [7, 8, 9],
        4: [10, 11, 12],
    },

    # Spanish/English month abbreviations expected in the % column headers (Jul/Ago/Sep etc.)
    "month_abbrev_to_num": {
        "ene": 1, "jan": 1, "feb": 2, "mar": 3, "abr": 4, "apr": 4,
        "may": 5, "jun": 6, "jul": 7, "ago": 8, "aug": 8,
        "sep": 9, "sept": 9, "oct": 10, "nov": 11, "dic": 12, "dec": 12,
    },
}


def _pick_target_sheet(wb) -> tuple[openpyxl.worksheet.worksheet.Worksheet, int, int]:
    """Pick a sheet whose name matches the quarter pattern.
    Returns (sheet, quarter_num, year). Raises if no match.
    """
    pattern = re.compile(CONFIG["sheet_name_pattern"])
    for name in wb.sheetnames:
        m = pattern.search(name)
        if m:
            return wb[name], int(m.group("quarter")), int(m.group("year"))
    raise ValueError(
        f"No sheet matching quarter pattern '<N>Q <YYYY>' found. Sheets: {wb.sheetnames}"
    )


def _find_total_column(headers: list) -> Optional[int]:
    """Find the column index of 'Unidades ... <year>' (the current-year total)."""
    patterns = [re.compile(p) for p in CONFIG["total_column_candidates"]]
    # Prefer the LAST matching column (likely current year, after prior year)
    matches = []
    for i, h in enumerate(headers):
        if h is None:
            continue
        s = str(h).strip()
        for p in patterns:
            if p.match(s):
                matches.append(i)
                break
    return matches[-1] if matches else None


def _find_percentage_columns(
    headers: list, total_col_idx: int, quarter_months: list[int]
) -> list[tuple[int, int]]:
    """Find the % columns (Jul/Ago/Sep) that come AFTER the total column.

    Returns a list of (col_idx, month_num) pairs, in order of appearance.
    We take the FIRST occurrence per month (to avoid the duplicate Jul/Ago/Sep
    block that the user marked as 'ignored').
    """
    abbrevs = CONFIG["month_abbrev_to_num"]
    found: dict[int, int] = {}  # month_num → col_idx (first occurrence wins)

    for i in range(total_col_idx + 1, len(headers)):
        h = headers[i]
        if h is None:
            continue
        key = str(h).strip().lower().rstrip(".")
        month_num = abbrevs.get(key)
        if month_num is None:
            continue
        if month_num not in quarter_months:
            continue
        if month_num not in found:
            found[month_num] = i

    # Return in quarter-month order
    return [(found[m], m) for m in quarter_months if m in found]


class GuadalajaraTransformer(FileTransformer):
    name = "guadalajara_quarterly"
    display_name = "Guadalajara Quarterly Report"
    description = (
        "Quarterly product report with total units and a monthly percentage split. "
        "Unpivots into one row per (product, month) with monthly units = total × %. "
        "Extracts year and quarter from the sheet name."
    )

    def matches(self, filename: str) -> bool:
        return bool(re.match(CONFIG["filename_regex"], filename))

    def transform(self, file_bytes: bytes, filename: str) -> TransformerResult:
        log: list[str] = []
        warnings: list[str] = []

        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        ws, quarter, year = _pick_target_sheet(wb)
        log.append(f"Target sheet: '{ws.title}' → Q{quarter} {year}")

        months = CONFIG["quarter_months"][quarter]
        log.append(f"Q{quarter} → months {months}")

        grid = [list(row) for row in ws.iter_rows(values_only=True)]
        if not grid:
            raise ValueError("Sheet is empty")

        header_idx = CONFIG["header_row_index"] - 1
        if len(grid) <= header_idx:
            raise ValueError(f"Sheet has fewer rows than expected header at row {header_idx+1}")

        headers = grid[header_idx]

        # --- Locate total column ---
        total_col_idx = _find_total_column(headers)
        if total_col_idx is None:
            raise ValueError(
                "Could not find total-units column "
                "(expected header like 'Unidades Julio Septiembre 2025')"
            )
        log.append(f"Total column: col {total_col_idx+1} ('{headers[total_col_idx]}')")

        # --- Locate percentage columns for the 3 months of the quarter ---
        pct_cols = _find_percentage_columns(headers, total_col_idx, months)
        if len(pct_cols) != len(months):
            found_months = [m for _, m in pct_cols]
            missing = [m for m in months if m not in found_months]
            raise ValueError(
                f"Expected % columns for months {months} after total column, "
                f"but found only {found_months}. Missing: {missing}"
            )
        pct_desc = ", ".join(f"col {i+1}→month {m}" for i, m in pct_cols)
        log.append(f"Percentage columns: {pct_desc}")

        # --- Identify ID columns ---
        id_col_map: dict[str, int] = {}
        for i, h in enumerate(headers):
            if h is None:
                continue
            s = str(h).strip()
            if s in CONFIG["id_columns"]:
                id_col_map[s] = i
        log.append(f"Identified {len(id_col_map)} ID column(s): {list(id_col_map.keys())}")

        # --- Process data rows ---
        data_start = header_idx + 1
        unpivoted = []
        skipped_empty = 0

        for r_idx in range(data_start, len(grid)):
            row = grid[r_idx]
            # Check if this row has a total value
            if total_col_idx >= len(row):
                skipped_empty += 1
                continue
            total = row[total_col_idx]
            if total is None or (isinstance(total, str) and total.strip() == ""):
                skipped_empty += 1
                continue
            try:
                total_val = float(total)
            except (ValueError, TypeError):
                skipped_empty += 1
                continue

            # Build ID values for this row
            id_values = {}
            for col_name, col_idx in id_col_map.items():
                v = row[col_idx] if col_idx < len(row) else None
                # Fix scientific notation for code columns
                if col_name in CONFIG["code_columns"]:
                    id_values[col_name] = fix_scientific_notation(v)
                else:
                    id_values[col_name] = v

            # For each quarter-month, emit one row
            for col_idx, month_num in pct_cols:
                pct = row[col_idx] if col_idx < len(row) else None
                if pct is None:
                    pct_val = 0.0
                else:
                    try:
                        pct_val = float(pct)
                    except (ValueError, TypeError):
                        pct_val = 0.0

                units = round(total_val * pct_val, 2) if pct_val else 0
                # Whole units: round to int if the total is whole-numbered
                if total_val == int(total_val):
                    units = round(units)

                row_out = dict(id_values)
                row_out[CONFIG["output_columns"]["date"]] = date(year, month_num, 1).isoformat()
                row_out[CONFIG["output_columns"]["units"]] = units
                unpivoted.append(row_out)

        log.append(f"Unpivoted {len(unpivoted) // 3 if unpivoted else 0} product row(s) "
                   f"into {len(unpivoted)} monthly row(s)")
        if skipped_empty:
            log.append(f"Skipped {skipped_empty} empty/invalid row(s)")

        if not unpivoted:
            df_empty = pd.DataFrame(
                columns=list(CONFIG["id_columns"]) +
                        [CONFIG["output_columns"]["date"], CONFIG["output_columns"]["units"]]
            )
            return TransformerResult(
                df=df_empty,
                log=log,
                warnings=warnings + ["No data rows remained after unpivot"],
                sheet_name=ws.title,
            )

        df = pd.DataFrame(unpivoted)

        # Enforce column order
        ordered_cols = [c for c in CONFIG["id_columns"] if c in df.columns] + [
            CONFIG["output_columns"]["date"],
            CONFIG["output_columns"]["units"],
        ]
        df = df[ordered_cols]

        # Sanity: warn if per-product percentages don't sum close to 1.0
        # (on a per-product basis). We do this AFTER unpivoting, by grouping.
        # Skip warning if products have only zeros.
        if len(df) > 0 and "Descripción" in df.columns:
            groups = df.groupby("Descripción")["Units"].sum()
            # Compare to the original totals (we don't have them here, so just warn about all-zero)
            zero_products = (groups == 0).sum()
            if zero_products > 0:
                warnings.append(f"{zero_products} product(s) resulted in all-zero monthly units "
                                f"(percentages were 0 or missing)")

        return TransformerResult(
            df=df,
            log=log,
            warnings=warnings,
            sheet_name=f"Q{quarter}_{year}",
        )
