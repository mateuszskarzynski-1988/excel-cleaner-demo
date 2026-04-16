"""Obsługa scalonych komórek w zależności od strefy i reguły."""
from __future__ import annotations

from typing import Any
from cleaning.analyzer import MergeInfo
from templates.model import MergeRules


def apply_merges_to_grid(
    grid: list[list[Any]],
    merges: list[MergeInfo],
    rules: MergeRules,
) -> tuple[list[list[Any]], set[int], list[str]]:
    """Rozwiń scalenia w siatce zgodnie z regułami.

    Zwraca:
      - nową siatkę (nie modyfikuje oryginalnej)
      - set[int] indeksów wierszy do usunięcia (0-based, w starej numeracji)
        (dla strefy 'title' + reguły remove_row)
      - log operacji (stringi)
    """
    new_grid = [list(r) for r in grid]
    rows_to_remove: set[int] = set()
    log: list[str] = []

    for m in merges:
        rule = {
            "title": rules.title_zone,
            "header": rules.header_zone,
            "data": rules.data_zone,
        }.get(m.zone, "keep_value")

        # konwertuj 1-based openpyxl na 0-based indeksy siatki
        r0, r1 = m.min_row - 1, m.max_row - 1
        c0, c1 = m.min_col - 1, m.max_col - 1
        value = m.value

        if rule == "remove_row":
            for r in range(r0, r1 + 1):
                rows_to_remove.add(r)
            log.append(
                f"Merge in {m.zone} zone (rows {r0+1}-{r1+1}) — removing rows"
            )
        elif rule == "unmerge_copy":
            for r in range(r0, r1 + 1):
                for c in range(c0, c1 + 1):
                    if r < len(new_grid) and c < len(new_grid[r]):
                        new_grid[r][c] = value
            log.append(
                f"Merge in {m.zone} zone — copying value to all cells"
            )
        elif rule == "unmerge_filldown":
            for r in range(r0, r1 + 1):
                for c in range(c0, c1 + 1):
                    if r < len(new_grid) and c < len(new_grid[r]):
                        new_grid[r][c] = value
            log.append(
                f"Merge in {m.zone} zone — filling down with value '{value}'"
            )
        elif rule == "keep_value":
            log.append(
                f"Merge in {m.zone} zone — keeping value only in top-left cell"
            )

    return new_grid, rows_to_remove, log
