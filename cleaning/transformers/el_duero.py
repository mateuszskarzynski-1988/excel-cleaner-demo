"""Transformer for El Duero monthly sales files.

Typical file: El_Duero_ene_26.xlsx

Structure:
    Sheet 'Enero' (or another Spanish month) contains the actual data. Other sheets
    (Hoja1, Hoja5) are analyst scratch space — we ignore them.

    Within the target sheet:
    Row 1:    empty
    Row 2:    SUBTOTAL formulas — totals across the data range (to drop)
    Row 3:    Header: | CLIENTE | EAN | Marca | Descripcion | ... | PUF |
              Column A is empty (separator).
              Columns beyond the 12th are "scratch notes" from the analyst.
    Row 4+:   Data rows.
    Some cells have broken formulas (#REF!, #DIV/0!) — these should be cleaned to None.

Transformations:
1. Pick the sheet whose name is a Spanish month (Enero, Febrero, ...) or the first
   sheet if no Spanish-named sheet is found.
2. Read with data_only=True so formulas resolve to their cached values.
3. Skip rows 1-2, take row 3 as header.
4. Keep only the main table columns (those that have a non-empty header in row 3 and
   fall within the first expected column block).
5. Skip column A (empty separator).
6. Replace broken formula markers (#REF!, #DIV/0!, etc.) with None.
7. Drop fully-empty rows and "scratch" rows outside the main data block.
8. Add a Date column from sheet name + filename year.

Output: the same columns as the source, plus a Date column.
"""
from __future__ import annotations

import io
import re
from datetime import date
from typing import Optional

import openpyxl
import pandas as pd

from cleaning.transformers.base import FileTransformer, TransformerResult
from cleaning.transformers.helpers import (
    SPANISH_MONTHS,
    extract_date_from_filename,
    is_broken_formula,
    spanish_month_to_num,
)


# ---- Configuration -------------------------------------------------------

CONFIG = {
    "filename_regex": r"(?i)^El[_\-\s]?Duero[_\-\s].*\.(xlsx|xlsm)$",
    "header_row_index": 3,  # 1-based
    "skip_column_a": True,  # column A is empty separator
    "date_column_name": "Date",

    # How many columns from the header row to consider as "main table".
    # Counted from the first non-empty header. We take consecutive headers
    # until we hit a stretch of empty ones (= scratch notes begin).
    "max_empty_header_gap": 1,
}


def _pick_target_sheet(wb) -> tuple[openpyxl.worksheet.worksheet.Worksheet, Optional[int]]:
    """Pick the sheet that looks like the data sheet.

    Strategy: find a sheet whose name is a Spanish month. Return (sheet, month_num).
    Fallback: first sheet.
    """
    for name in wb.sheetnames:
        month_num = spanish_month_to_num(name)
        if month_num is not None:
            return wb[name], month_num
    # Fallback: first sheet, no month info
    return wb[wb.sheetnames[0]], None


def _identify_main_table_columns(headers: list, skip_first: bool) -> list[int]:
    """Given a header row, return 0-based indices of columns belonging to the main table.

    Main table = contiguous block starting from the first non-empty header,
    allowing a small gap of empty headers before stopping.
    """
    # Find first non-empty header index
    start = 0 if not skip_first else 1
    first_non_empty = None
    for i in range(start, len(headers)):
        h = headers[i]
        if h is not None and str(h).strip():
            first_non_empty = i
            break
    if first_non_empty is None:
        return []

    # Walk forward, tracking empties; stop at max_empty_header_gap+1 consecutive empties
    kept = []
    empty_streak = 0
    i = first_non_empty
    while i < len(headers):
        h = headers[i]
        if h is not None and str(h).strip():
            kept.append(i)
            empty_streak = 0
        else:
            empty_streak += 1
            if empty_streak > CONFIG["max_empty_header_gap"]:
                break
            # keep position, but don't add to kept (we add only non-empty headers)
        i += 1
    return kept


class ElDueroTransformer(FileTransformer):
    name = "el_duero_monthly"
    display_name = "El Duero Monthly Sales"
    description = (
        "Monthly sales report with SUBTOTAL formulas and scratch notes from the analyst. "
        "Picks the sheet matching a Spanish month, evaluates formulas to values, "
        "cleans #REF!/#DIV/0! leftovers, drops scratch columns, adds Date from sheet name."
    )

    def matches(self, filename: str) -> bool:
        return bool(re.match(CONFIG["filename_regex"], filename))

    def transform(self, file_bytes: bytes, filename: str) -> TransformerResult:
        log: list[str] = []
        warnings: list[str] = []

        # data_only=True resolves formulas to cached values (Excel last-saved values)
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)

        ws, month_from_sheet = _pick_target_sheet(wb)
        log.append(f"Target sheet: '{ws.title}'"
                   f"{f' (month {month_from_sheet})' if month_from_sheet else ''}")

        if month_from_sheet is None:
            warnings.append(
                f"No Spanish-month-named sheet found. Using '{ws.title}' as fallback. "
                "Date column will be derived from filename only."
            )

        grid = [list(row) for row in ws.iter_rows(values_only=True)]
        if not grid:
            raise ValueError(f"Sheet '{ws.title}' is empty")

        # --- Header row ---
        header_idx = CONFIG["header_row_index"] - 1
        if len(grid) <= header_idx:
            raise ValueError(f"Sheet has fewer rows than expected header row {CONFIG['header_row_index']}")

        all_headers = grid[header_idx]
        main_col_indices = _identify_main_table_columns(
            all_headers,
            skip_first=CONFIG["skip_column_a"],
        )
        if not main_col_indices:
            raise ValueError("Could not identify any main table columns in header row")

        headers = [str(all_headers[i]).strip() for i in main_col_indices]
        log.append(f"Main table has {len(headers)} columns: {', '.join(headers[:6])}"
                   f"{'...' if len(headers) > 6 else ''}")

        # Warn about dropped "scratch" columns
        total_header_cols = sum(
            1 for h in all_headers if h is not None and str(h).strip()
        )
        scratch_cols = total_header_cols - len(headers)
        if scratch_cols > 0:
            log.append(f"Dropped {scratch_cols} scratch column(s) outside main table")

        # --- Data rows ---
        # We skip rows 1-2 (empty + SUBTOTAL row) and read from row 4+
        data_start = header_idx + 1
        data_rows = []
        broken_cells_cleared = 0
        empty_rows_dropped = 0
        scratch_rows_dropped = 0

        for r_idx in range(data_start, len(grid)):
            row = grid[r_idx]
            # Extract only main table columns
            main_values = [row[i] if i < len(row) else None for i in main_col_indices]

            # Clean broken formula markers
            cleaned = []
            for v in main_values:
                if is_broken_formula(v):
                    cleaned.append(None)
                    broken_cells_cleared += 1
                else:
                    cleaned.append(v)

            # Skip if completely empty in main columns
            if not any(v is not None and (not isinstance(v, str) or v.strip() != "") for v in cleaned):
                # But maybe there's scratch data in other columns? Still drop row.
                non_main_filled = any(
                    row[i] is not None and (not isinstance(row[i], str) or row[i].strip() != "")
                    for i in range(len(row)) if i not in main_col_indices
                )
                if non_main_filled:
                    scratch_rows_dropped += 1
                else:
                    empty_rows_dropped += 1
                continue

            data_rows.append(cleaned)

        log.append(f"Collected {len(data_rows)} data row(s)")
        if broken_cells_cleared:
            log.append(f"Cleared {broken_cells_cleared} broken formula cell(s) (#REF!/#DIV/0! etc.)")
        if empty_rows_dropped:
            log.append(f"Dropped {empty_rows_dropped} empty row(s)")
        if scratch_rows_dropped:
            log.append(f"Dropped {scratch_rows_dropped} row(s) containing only scratch-column data")

        if not data_rows:
            df_empty = pd.DataFrame(columns=headers + [CONFIG["date_column_name"]])
            return TransformerResult(
                df=df_empty,
                log=log,
                warnings=warnings + ["No data rows remained after cleanup"],
                sheet_name=ws.title,
            )

        df = pd.DataFrame(data_rows, columns=headers)

        # --- Add Date column ---
        # Priority: sheet name (Spanish month) + year from filename
        #           or fallback to extract_date_from_filename
        date_str: Optional[str] = None
        date_from_filename = extract_date_from_filename(filename)

        if month_from_sheet and date_from_filename:
            # Combine: month from sheet, year from filename
            d = date(date_from_filename.year, month_from_sheet, 1)
            date_str = d.isoformat()
            log.append(f"Date: {date_str} (month from sheet '{ws.title}', year from filename)")
        elif date_from_filename:
            date_str = date_from_filename.isoformat()
            log.append(f"Date: {date_str} (from filename)")
        elif month_from_sheet:
            warnings.append(
                f"Have month from sheet ({month_from_sheet}) but cannot determine year. "
                "Date column will be empty."
            )
        else:
            warnings.append("Cannot determine date from filename or sheet name. Date column will be empty.")

        df[CONFIG["date_column_name"]] = date_str

        return TransformerResult(
            df=df,
            log=log,
            warnings=warnings,
            sheet_name=ws.title,
        )
