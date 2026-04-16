"""Porównanie wykrytej struktury pliku z zapisanym szablonem.

KLUCZOWA ZASADA: żeby sprawdzić czy plik pasuje do szablonu, NIE porównujemy
analyzy z szablonem (bo analyzer może się mylić dla brudnego pliku).
Zamiast tego: STOSUJEMY reguły szablonu do pliku i sprawdzamy czy wyniki
(nagłówki) pasują do oczekiwanych. Jeśli tak — struktura OK. Jeśli nie —
pokazujemy co się różni.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from difflib import SequenceMatcher
import re

from cleaning.analyzer import SheetAnalysis, FileAnalysis, _norm_empty
from templates.model import SheetConfig, Template


@dataclass
class SheetDiff:
    sheet_name: str
    added_columns: list[str] = field(default_factory=list)
    removed_columns: list[str] = field(default_factory=list)
    possible_renames: list[tuple[str, str]] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    @property
    def has_changes(self) -> bool:
        return bool(
            self.added_columns
            or self.removed_columns
            or self.possible_renames
        )


@dataclass
class FileDiff:
    file_name: str
    template_name: str
    sheets: list[SheetDiff]
    missing_sheets: list[str] = field(default_factory=list)
    extra_sheets: list[str] = field(default_factory=list)

    @property
    def has_changes(self) -> bool:
        return (
            bool(self.missing_sheets)
            or any(s.has_changes for s in self.sheets)
        )


def _similarity(a: str, b: str) -> float:
    return SequenceMatcher(None, a.lower().strip(), b.lower().strip()).ratio()


def _detect_renames(
    removed: list[str], added: list[str], threshold: float = 0.75
) -> tuple[list[tuple[str, str]], list[str], list[str]]:
    renames: list[tuple[str, str]] = []
    still_removed = list(removed)
    still_added = list(added)
    for old in list(still_removed):
        best = None
        best_score = 0.0
        for new in still_added:
            score = _similarity(old, new)
            if score > best_score:
                best_score = score
                best = new
        if best and best_score >= threshold:
            renames.append((old, best))
            still_removed.remove(old)
            still_added.remove(best)
    return renames, still_removed, still_added


def _extract_headers_using_template(
    analysis: SheetAnalysis, sheet_cfg: SheetConfig
) -> list[str]:
    """Zastosuj reguły szablonu do raw_grid i wyciągnij wiersz nagłówków.

    To jest kluczowa funkcja naprawy buga: zamiast używać
    `analysis.header_values` (który pochodzi z heurystyki analyzera),
    stosujemy dokładnie takie same operacje jak robi szablon przy czyszczeniu,
    i czytamy nagłówki z wyniku.
    """
    grid = analysis.raw_grid
    if not grid:
        return []

    # 1. Pomiń wiersze od góry zgodnie z szablonem
    skip_top = sheet_cfg.skip_rows_top
    working = grid[skip_top:]
    if not working:
        return []

    # 2. Pierwszy wiersz po pominięciu górnych = nagłówek
    header_row = working[0]

    # 3. Pomiń kolumny zgodnie z szablonem
    skip_cols = set(sheet_cfg.skip_columns)
    filtered = [v for c, v in enumerate(header_row) if c not in skip_cols]

    # 4. Znormalizuj: stripping, pustki → ""
    result = []
    for v in filtered:
        if _norm_empty(v):
            result.append("")
        else:
            result.append(str(v).strip())
    return result


def diff_sheet(analysis: SheetAnalysis, sheet_cfg: SheetConfig) -> SheetDiff:
    """Porównaj arkusz z konfiguracją szablonu.

    Stosujemy szablon do pliku i porównujemy WYNIKOWE nagłówki
    z expected_columns z szablonu.
    """
    diff = SheetDiff(sheet_name=analysis.sheet_name)

    # Zastosuj szablon i wyciągnij aktualne nagłówki
    current_headers = _extract_headers_using_template(analysis, sheet_cfg)

    # Przefiltruj puste i placeholderowe ("Column_N" dla pustych)
    current_real = [h for h in current_headers if h]
    expected_real = [
        h.strip() for h in sheet_cfg.expected_columns
        if h and h.strip() and not h.startswith("Column_")
    ]

    expected_set = set(expected_real)
    current_set = set(current_real)

    removed = [c for c in expected_real if c not in current_set]
    added = [c for c in current_real if c not in expected_set]

    renames, still_removed, still_added = _detect_renames(removed, added)
    diff.possible_renames = renames
    diff.removed_columns = still_removed
    diff.added_columns = still_added

    # Sanity check
    if len(current_real) == 0:
        diff.notes.append(
            "⚠️ After applying the template, the header row is empty. "
            "The file structure may have changed — e.g. the number of rows "
            "to skip at the top."
        )
    elif len(current_real) == 1 and len(expected_real) > 1:
        diff.notes.append(
            f"⚠️ After applying the template, only 1 header was detected "
            f"('{current_real[0]}'), but the template expects {len(expected_real)}. "
            f"The number of rows at the top likely changed."
        )

    return diff


def diff_file(file_analysis: FileAnalysis, template: Template) -> FileDiff:
    """Porównaj cały plik z szablonem."""
    sheet_diffs: list[SheetDiff] = []
    missing_sheets: list[str] = []
    extra_sheets: list[str] = []

    file_sheet_by_name = {s.sheet_name: s for s in file_analysis.sheets}
    tmpl_sheet_by_name = {s.name: s for s in template.sheets}

    for tmpl_name, sheet_cfg in tmpl_sheet_by_name.items():
        if tmpl_name in file_sheet_by_name:
            sheet_diffs.append(diff_sheet(file_sheet_by_name[tmpl_name], sheet_cfg))
        else:
            matched = None
            if sheet_cfg.name_regex:
                try:
                    pattern = re.compile(sheet_cfg.name_regex)
                    for fname, fsheet in file_sheet_by_name.items():
                        if pattern.fullmatch(fname):
                            matched = fsheet
                            break
                except re.error:
                    pass
            if matched:
                sheet_diffs.append(diff_sheet(matched, sheet_cfg))
            else:
                missing_sheets.append(tmpl_name)

    tmpl_names_set = set(tmpl_sheet_by_name.keys())
    for fname in file_sheet_by_name:
        if fname not in tmpl_names_set:
            matched_by_regex = False
            for sheet_cfg in tmpl_sheet_by_name.values():
                if sheet_cfg.name_regex:
                    try:
                        if re.fullmatch(sheet_cfg.name_regex, fname):
                            matched_by_regex = True
                            break
                    except re.error:
                        pass
            if not matched_by_regex:
                extra_sheets.append(fname)

    return FileDiff(
        file_name=file_analysis.filename,
        template_name=template.name,
        sheets=sheet_diffs,
        missing_sheets=missing_sheets,
        extra_sheets=extra_sheets,
    )
