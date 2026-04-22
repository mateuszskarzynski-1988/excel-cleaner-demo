"""Transformer for Rabbit monthly inventory files.

Typical file: Rabbit_ene_2026.xlsx

Structure:
    Row 1:  "SELL OUT"                       (merged across all cols — title)
    Row 2:  "ENERO"                          (merged — month in Spanish)
    Row 3:  Header: Proveedor | ID Interno Artículo | Artículo | <CITY_1> | <CITY_2> | ... | Total general
    Row 4+: Data, one row per product. Column A (Proveedor) is filled only in first row (fill-down pattern).
    Last row: "Total general" row with column totals — to be removed.
    Last col: "Total general" column with row totals — to be removed before transpose.

Transformations:
1. Drop rows 1-2 (titles)
2. Drop "Total general" row (bottom)
3. Drop "Total general" column (rightmost)
4. Fill-down "Proveedor" column (blank cells copy previous non-blank value)
5. Clean city column headers: "AGUASCALIENTES : AGUASCALIENTES VENTA" → "AGUASCALIENTES"
6. UNPIVOT (transpose) cities into rows:
     From: one row per product, many city columns
     To: one row per (product, city) combination, with a single "Units" column
7. Add Date column derived from filename (Rabbit_ene_2026 → 2026-01-01)
   Validate against sheet row 2 (ENERO) — if mismatch, emit warning.

Output columns: Proveedor | ID_Interno_Articulo | Articulo | City | Units | Date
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
    extract_date_from_filename,
    spanish_month_to_num,
)


# ---- Configuration -------------------------------------------------------

CONFIG = {
    # Filename match: Rabbit_*.xlsx (any separator: _, -, or space)
    "filename_regex": r"(?i)^Rabbit[_\-\s].*\.(xlsx|xlsm)$",

    # Expected row 1 marker (title of the report). If missing we still proceed, just log.
    "title_row_marker": "SELL OUT",

    # Row 2 holds the month in Spanish (ENERO, FEBRERO, ...). We validate this against
    # the filename-derived month.
    "month_row_index": 2,  # 1-based

    # Row 3 is the actual header row (1-based)
    "header_row_index": 3,

    # First 3 columns are ID columns (Proveedor, ID Interno Artículo, Artículo).
    # Columns from index 4 onwards (1-based) are cities + final "Total general".
    "id_columns": ["Proveedor", "ID Interno Artículo", "Artículo"],

    # Column header regex for city columns. We strip the suffix.
    "city_header_pattern": r"^(?P<city>.+?)\s*:\s*\1\s*VENTA$",

    # Markers for rows/columns to drop (case-insensitive substring match)
    "totals_marker": "total general",

    # Column with supplier name is filled only in first row; fill-down the rest
    "fill_down_column": "Proveedor",

    # Output column names.
    # Note: in the SOURCE file, column "Proveedor" holds the manufacturer
    # (e.g. "BAYER DE MEXICO") and city names are in column headers.
    # In the OUTPUT, we flip this so that "Proveedor" = city (= sales source),
    # matching the MDM convention. Manufacturer goes into its own column.
    "output_columns": {
        "proveedor": "Proveedor",          # city (source of sale) — was "City" in an earlier version
        "manufacturer": "Manufacturer",    # the source "Proveedor" value (e.g. BAYER DE MEXICO)
        "id_interno": "ID_Interno_Articulo",
        "articulo": "Articulo",
        "units": "Units",
        "date": "Date",
    },
}


class RabbitTransformer(FileTransformer):
    name = "rabbit_monthly_inventory"
    display_name = "Rabbit Monthly Inventory"
    description = (
        "Monthly sell-out report by city. Transposes cities from columns to rows, "
        "fills down the supplier column, drops totals, and adds a Date column "
        "derived from the filename."
    )

    def matches(self, filename: str) -> bool:
        return bool(re.match(CONFIG["filename_regex"], filename))

    def transform(self, file_bytes: bytes, filename: str) -> TransformerResult:
        log: list[str] = []
        warnings: list[str] = []

        # Load workbook
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        if not wb.sheetnames:
            raise ValueError("Workbook has no sheets")

        ws = wb[wb.sheetnames[0]]
        log.append(f"Reading sheet '{ws.title}'")

        grid = [list(row) for row in ws.iter_rows(values_only=True)]
        if not grid:
            raise ValueError("Sheet is empty")

        # --- Validate title row (soft check) ---
        title_row_idx = 0  # 0-based
        if grid and grid[title_row_idx]:
            first_cell = grid[title_row_idx][0]
            if first_cell and CONFIG["title_row_marker"].lower() not in str(first_cell).lower():
                warnings.append(
                    f"Row 1 did not contain '{CONFIG['title_row_marker']}' marker "
                    f"(found: {first_cell!r}). Proceeding anyway."
                )

        # --- Extract month from row 2 (for cross-validation) ---
        month_row_idx = CONFIG["month_row_index"] - 1
        month_from_sheet: Optional[int] = None
        if len(grid) > month_row_idx and grid[month_row_idx]:
            month_cell = grid[month_row_idx][0]
            if month_cell:
                month_from_sheet = spanish_month_to_num(str(month_cell))
                if month_from_sheet:
                    log.append(f"Month from sheet row 2: {month_cell} → month {month_from_sheet}")
                else:
                    warnings.append(f"Could not parse month from row 2: {month_cell!r}")

        # --- Extract date from filename ---
        date_from_filename = extract_date_from_filename(filename)
        if date_from_filename:
            log.append(f"Date from filename: {date_from_filename.isoformat()}")
        else:
            warnings.append(
                "Could not extract date from filename. Output 'Date' column will be empty."
            )

        # Cross-validate month from sheet vs filename
        if month_from_sheet and date_from_filename:
            if month_from_sheet != date_from_filename.month:
                warnings.append(
                    f"Month mismatch: sheet says month {month_from_sheet}, "
                    f"filename says month {date_from_filename.month}. "
                    f"Using filename date."
                )

        # --- Locate header row ---
        header_idx = CONFIG["header_row_index"] - 1
        if len(grid) <= header_idx:
            raise ValueError(f"Sheet has fewer rows than expected header at row {header_idx+1}")

        headers = grid[header_idx]
        log.append(f"Header row ({CONFIG['header_row_index']}): {len([h for h in headers if h])} non-empty columns")

        # --- Locate totals column (rightmost column with "Total general") ---
        totals_col_idx = None
        for i, h in enumerate(headers):
            if h and CONFIG["totals_marker"] in str(h).strip().lower():
                totals_col_idx = i
                break

        if totals_col_idx is None:
            warnings.append("No 'Total general' column found — cannot drop totals column")
        else:
            log.append(f"Found totals column at position {totals_col_idx+1} — will drop")

        # --- Data rows: after header, until totals row ---
        data_start = header_idx + 1
        data_rows = []
        dropped_totals_row = False
        for r_idx in range(data_start, len(grid)):
            row = grid[r_idx]
            first_cell = row[0] if row else None
            if first_cell and CONFIG["totals_marker"] in str(first_cell).strip().lower():
                dropped_totals_row = True
                log.append(f"Dropped totals row at position {r_idx+1}")
                break
            # Skip rows that are completely empty
            if not any(v is not None and str(v).strip() != "" for v in row):
                continue
            data_rows.append(row)

        if not dropped_totals_row:
            warnings.append("No 'Total general' row found — proceeding without drop")

        log.append(f"Collected {len(data_rows)} data rows")

        if not data_rows:
            df_empty = pd.DataFrame(columns=list(CONFIG["output_columns"].values()))
            return TransformerResult(
                df=df_empty,
                log=log,
                warnings=warnings + ["No data rows after cleanup"],
                sheet_name="Inventory",
            )

        # --- Drop totals column from headers + data ---
        if totals_col_idx is not None:
            headers = [h for i, h in enumerate(headers) if i != totals_col_idx]
            data_rows = [
                [v for i, v in enumerate(row) if i != totals_col_idx]
                for row in data_rows
            ]

        # --- Identify ID columns vs city columns ---
        # First 3 columns (per CONFIG) are ID columns; rest are cities
        n_id_cols = len(CONFIG["id_columns"])
        id_headers = headers[:n_id_cols]
        city_headers_raw = headers[n_id_cols:]

        # Clean city headers (strip ": X VENTA" suffix)
        city_pattern = re.compile(CONFIG["city_header_pattern"])
        city_headers_clean = []
        for h in city_headers_raw:
            if h is None:
                city_headers_clean.append("")
                continue
            m = city_pattern.match(str(h).strip())
            if m:
                city_headers_clean.append(m.group("city").strip())
            else:
                # Fallback: use original header as-is
                city_headers_clean.append(str(h).strip())
        log.append(f"Identified {len(city_headers_clean)} city columns: "
                   f"{', '.join(city_headers_clean[:3])}"
                   f"{'...' if len(city_headers_clean) > 3 else ''}")

        # --- Fill-down Proveedor column ---
        fill_col_idx = None
        for i, h in enumerate(id_headers):
            if h and str(h).strip() == CONFIG["fill_down_column"]:
                fill_col_idx = i
                break

        if fill_col_idx is not None:
            last_value = None
            filled_count = 0
            for row in data_rows:
                if fill_col_idx < len(row):
                    v = row[fill_col_idx]
                    if v is not None and str(v).strip() != "":
                        last_value = v
                    else:
                        row[fill_col_idx] = last_value
                        if last_value is not None:
                            filled_count += 1
            if filled_count:
                log.append(f"Filled down '{CONFIG['fill_down_column']}' column: {filled_count} cells")

        # --- UNPIVOT: transpose cities from columns to rows ---
        out = CONFIG["output_columns"]
        unpivoted_rows = []
        for row in data_rows:
            # ID values from the source file
            manufacturer_val = row[0] if len(row) > 0 else None  # source "Proveedor" column
            id_interno = row[1] if len(row) > 1 else None
            articulo = row[2] if len(row) > 2 else None

            # For each city, emit one row.
            # Note the column flip: source "Proveedor" (manufacturer) goes to
            # output "Manufacturer", and city goes to output "Proveedor".
            for city_idx, city_name in enumerate(city_headers_clean):
                value_col = n_id_cols + city_idx
                if value_col >= len(row):
                    continue
                units = row[value_col]
                unpivoted_rows.append({
                    out["proveedor"]: city_name,             # city in output "Proveedor"
                    out["manufacturer"]: manufacturer_val,   # source "Proveedor" in "Manufacturer"
                    out["id_interno"]: id_interno,
                    out["articulo"]: articulo,
                    out["units"]: units,
                    out["date"]: date_from_filename.isoformat() if date_from_filename else None,
                })

        df = pd.DataFrame(unpivoted_rows)
        log.append(f"Unpivoted to {len(df)} rows × {len(df.columns)} columns")

        # --- Final output ---
        # Ensure column order matches CONFIG
        ordered_cols = [out["proveedor"], out["manufacturer"], out["id_interno"],
                        out["articulo"], out["units"], out["date"]]
        df = df[ordered_cols]

        return TransformerResult(
            df=df,
            log=log,
            warnings=warnings,
            sheet_name="Inventory",
        )
