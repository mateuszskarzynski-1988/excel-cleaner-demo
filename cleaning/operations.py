"""Wykonanie operacji czyszczenia na podstawie decyzji użytkownika."""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Optional
import pandas as pd

from cleaning.analyzer import SheetAnalysis
from cleaning.merged_cells import apply_merges_to_grid
from templates.model import MergeRules, SheetConfig


@dataclass
class CleaningDecision:
    """Decyzje użytkownika dla danego arkusza (lub automatyczne z szablonu)."""
    remove_top_rows: int = 0
    remove_bottom_rows: int = 0
    remove_columns: list[int] = field(default_factory=list)  # 0-based
    header_row_idx: Optional[int] = None  # 1-based w oryginalnej siatce
    merge_rules: MergeRules = field(default_factory=MergeRules)
    sheet_name: str = ""


@dataclass
class CleaningResult:
    """Wynik czyszczenia arkusza."""
    sheet_name: str
    df: pd.DataFrame
    log: list[str]


def clean_sheet(
    analysis: SheetAnalysis,
    decision: CleaningDecision,
) -> CleaningResult:
    """Zastosuj decyzje czyszczenia do arkusza, zwróć DataFrame i log."""
    log: list[str] = [f"=== Sheet: {analysis.sheet_name} ==="]

    # 1) Rozwiń merges
    new_grid, rows_from_merges, merge_log = apply_merges_to_grid(
        analysis.raw_grid, analysis.merges, decision.merge_rules
    )
    log.extend(merge_log)

    # 2) Wyznacz wiersze do usunięcia
    rows_to_remove = set(range(decision.remove_top_rows))
    if decision.remove_bottom_rows > 0:
        start = len(new_grid) - decision.remove_bottom_rows
        rows_to_remove.update(range(max(0, start), len(new_grid)))
    rows_to_remove.update(rows_from_merges)

    if rows_to_remove:
        log.append(f"Removing {len(rows_to_remove)} row(s) (titles/footer/merges)")

    # 3) Zbuduj siatkę BEZ usuniętych wierszy
    kept_grid = [r for i, r in enumerate(new_grid) if i not in rows_to_remove]

    # 4) Usuń kolumny separatory
    if decision.remove_columns:
        cols_set = set(decision.remove_columns)
        kept_grid = [
            [v for c, v in enumerate(r) if c not in cols_set]
            for r in kept_grid
        ]
        log.append(f"Removing {len(decision.remove_columns)} empty column(s)")

    if not kept_grid:
        log.append("⚠️ No data left after cleaning")
        return CleaningResult(
            sheet_name=analysis.sheet_name,
            df=pd.DataFrame(),
            log=log,
        )

    # 5) Pierwszy wiersz po czyszczeniu = nagłówek
    headers = kept_grid[0]
    data_rows = kept_grid[1:]

    # Znormalizuj nagłówki
    norm_headers = []
    for i, h in enumerate(headers):
        if h is None or (isinstance(h, str) and h.strip() == ""):
            norm_headers.append(f"Column_{i+1}")
        else:
            norm_headers.append(str(h).strip())

    df = pd.DataFrame(data_rows, columns=norm_headers)

    # 6) Usuń wiersze które są kompletnie puste
    before = len(df)
    df = df.dropna(how="all").reset_index(drop=True)
    removed_empty = before - len(df)
    if removed_empty > 0:
        log.append(f"Removing {removed_empty} empty rows from data area")

    log.append(f"✅ Result: {len(df)} rows × {len(df.columns)} columns")

    return CleaningResult(
        sheet_name=analysis.sheet_name,
        df=df,
        log=log,
    )


def decision_from_analysis(analysis: SheetAnalysis, merge_rules: MergeRules) -> CleaningDecision:
    """Zbuduj domyślną decyzję z analizy (wszystkie wykryte operacje zaznaczone)."""
    return CleaningDecision(
        sheet_name=analysis.sheet_name,
        remove_top_rows=analysis.skip_rows_top,
        remove_bottom_rows=analysis.skip_rows_bottom,
        remove_columns=list(analysis.skip_columns),
        header_row_idx=analysis.header_row_idx,
        merge_rules=merge_rules,
    )


def decision_from_template(sheet_cfg: SheetConfig, merge_rules: MergeRules) -> CleaningDecision:
    """Zbuduj decyzję na podstawie zapisanego szablonu."""
    return CleaningDecision(
        sheet_name=sheet_cfg.name,
        remove_top_rows=sheet_cfg.skip_rows_top,
        remove_bottom_rows=sheet_cfg.skip_rows_bottom,
        remove_columns=list(sheet_cfg.skip_columns),
        header_row_idx=sheet_cfg.header_row + 1 if sheet_cfg.header_row >= 0 else None,
        merge_rules=merge_rules,
    )
