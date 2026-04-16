"""Analiza struktury 'brudnego' pliku Excel.

Zwraca rekomendacje: gdzie jest nagłówek, które wiersze/kolumny to śmieć,
gdzie są scalone komórki i w jakiej strefie się znajdują.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Optional
import openpyxl
from openpyxl.worksheet.worksheet import Worksheet


# Typowe "placeholdery" traktowane jako pusto poza główną tabelą
EMPTY_PLACEHOLDERS = {"", "-", "—", "–", "n/a", "na", "null", ".", "none", "#n/a"}


@dataclass
class MergeInfo:
    """Informacja o pojedynczym scaleniu komórek."""
    min_row: int       # 1-based (openpyxl)
    max_row: int
    min_col: int
    max_col: int
    value: object       # wartość w lewym-górnym rogu
    zone: str = ""     # title | header | data (uzupełniane po detekcji headera)


@dataclass
class SheetAnalysis:
    """Wynik analizy pojedynczego arkusza."""
    sheet_name: str
    n_rows: int
    n_cols: int
    header_row_idx: Optional[int]         # 1-based, None gdy nie wykryto
    skip_rows_top: int                    # ile wierszy od góry pominąć (przed nagłówkiem)
    skip_rows_bottom: int                 # ile wierszy od dołu (stopka/sumy)
    skip_columns: list[int]               # 0-based indeksy kolumn (od 0-based numeracji WYCZYSZCZONEJ tabeli)
    header_values: list[str]              # wykryte nagłówki (jako stringi)
    merges: list[MergeInfo]               # lista scaleń z przypisaną strefą
    raw_grid: list[list[object]]          # surowe dane (do preview, 1:1 z arkuszem)
    issues: list[str] = field(default_factory=list)  # opis problemów wykrytych

    def is_clean(self) -> bool:
        """Plik jest już 'czysty' gdy nie ma nic do usunięcia."""
        return (
            self.skip_rows_top == 0
            and self.skip_rows_bottom == 0
            and not self.skip_columns
            and not self.merges
            and self.header_row_idx == 1
        )


@dataclass
class FileAnalysis:
    """Wynik analizy całego pliku (wszystkie arkusze)."""
    filename: str
    sheets: list[SheetAnalysis]


def _norm_empty(val) -> bool:
    """Czy komórka jest 'pusta' w sensie wizualnym (None, spacje, placeholder)."""
    if val is None:
        return True
    if isinstance(val, str):
        s = val.strip().lower()
        if s == "" or s in EMPTY_PLACEHOLDERS:
            return True
    return False


def _row_fill_ratio(row: list, n_cols: int) -> float:
    """Jaka część wiersza ma realną wartość."""
    if n_cols == 0:
        return 0.0
    filled = sum(1 for v in row if not _norm_empty(v))
    return filled / n_cols


def _is_text_heavy(row: list) -> bool:
    """Wiersz wygląda na nagłówek: dużo tekstu, mało liczb."""
    non_empty = [v for v in row if not _norm_empty(v)]
    if len(non_empty) < 2:
        return False
    text_count = sum(1 for v in non_empty if isinstance(v, str))
    return text_count / len(non_empty) >= 0.6


def _looks_like_footer(row: list) -> bool:
    """Heurystyka dla stopki: 'Suma', 'Total', 'Razem' itd."""
    keywords = {"suma", "razem", "total", "subtotal", "grand total", "łącznie", "lacznie"}
    for v in row:
        if isinstance(v, str) and v.strip().lower() in keywords:
            return True
    return False


def _count_non_empty(row: list) -> int:
    return sum(1 for v in row if not _norm_empty(v))


def _detect_header_row(grid: list[list], n_cols: int) -> Optional[int]:
    """Znajdź indeks (0-based) wiersza, który wygląda jak nagłówek.

    Heurystyka wieloetapowa:
    1. Pomiń wiersze typu "tytuł" — mają tylko 1 niepustą komórkę (typowy merge).
    2. Szukaj wiersza który jest text-heavy I ma ≥2 niepuste wartości I ma
       kolejny wiersz z realnymi danymi.
    3. Spośród kandydatów preferuj ten, którego liczba niepustych komórek
       pasuje do "szerokości" tabeli (czyli następny wiersz ma podobną liczbę
       niepustych komórek).
    """
    # Krok 1: znajdź "szerokość tabeli" - ile kolumn faktycznie zawiera dane
    # (patrząc od dołu, bo stopka może mieszać, ale dane są najliczniejsze)
    non_empty_counts = [_count_non_empty(r) for r in grid]
    if not non_empty_counts or max(non_empty_counts) == 0:
        return None
    # Typowa szerokość tabeli = mediana z wierszy mających > 1 komórkę
    multi_val_rows = [c for c in non_empty_counts if c >= 2]
    if not multi_val_rows:
        # Skrajny przypadek: wszystko to 1-komórkowe "tytuły". Zwróć ostatni.
        for i in reversed(range(len(grid))):
            if non_empty_counts[i] > 0:
                return i
        return None
    # Typowa liczba kolumn w tabeli = najczęstsza wartość
    from collections import Counter
    typical_width = Counter(multi_val_rows).most_common(1)[0][0]

    # Krok 2: szukaj kandydata — pierwszy wiersz, który ma liczbę niepustych ≈ typical_width
    # I jest text-heavy I ma dane w następnym wierszu
    best_candidate = None
    for i, row in enumerate(grid):
        nonempty = non_empty_counts[i]
        # Pomiń "solo" — merge z tytułem/podtytułem
        if nonempty < 2:
            continue
        # Szerokość pasuje (z tolerancją 1)
        if abs(nonempty - typical_width) > 1:
            continue
        if not _is_text_heavy(row):
            continue
        # Następny wiersz musi mieć dane o podobnej szerokości
        if i + 1 < len(grid):
            next_nonempty = non_empty_counts[i + 1]
            if next_nonempty >= max(2, typical_width - 1):
                return i
        else:
            # ostatni wiersz — i tak nie ma danych po nim
            best_candidate = i

    if best_candidate is not None:
        return best_candidate

    # Fallback: pierwszy wiersz o szerokości >= 2
    for i, row in enumerate(grid):
        if _count_non_empty(row) >= 2:
            return i
    # Ultra-fallback: pierwszy niepusty
    for i, row in enumerate(grid):
        if _row_fill_ratio(row, n_cols) > 0:
            return i
    return None


def _detect_empty_columns(grid: list[list], header_idx: Optional[int]) -> list[int]:
    """Kolumny, które są całkowicie puste (lub tylko placeholdery) w obszarze danych."""
    if not grid:
        return []
    data_start = (header_idx + 1) if header_idx is not None else 0
    data = grid[data_start:]
    if not data:
        # brak danych — sprawdź względem całości
        data = grid
    n_cols = max((len(r) for r in grid), default=0)
    empty = []
    for c in range(n_cols):
        all_empty = True
        for r in data:
            if c < len(r) and not _norm_empty(r[c]):
                all_empty = False
                break
        # sprawdź też czy nagłówek w tej kolumnie jest pusty
        if header_idx is not None and header_idx < len(grid):
            hval = grid[header_idx][c] if c < len(grid[header_idx]) else None
            if not _norm_empty(hval):
                all_empty = False
        if all_empty:
            empty.append(c)
    return empty


def _detect_footer_rows(grid: list[list], header_idx: Optional[int]) -> int:
    """Ile wierszy od dołu wygląda na stopkę/sumy."""
    if not grid:
        return 0
    data_start = (header_idx + 1) if header_idx is not None else 0
    count = 0
    for row in reversed(grid[data_start:]):
        if _looks_like_footer(row):
            count += 1
        else:
            # sprawdź czy wiersz jest zupełnie pusty — też stopka
            n_cols = max((len(r) for r in grid), default=0)
            if _row_fill_ratio(row, n_cols) == 0:
                count += 1
            else:
                break
    return count


def _classify_merge_zone(merge: MergeInfo, header_row_1based: Optional[int]) -> str:
    """Klasyfikuj strefę scalenia względem wykrytego nagłówka."""
    if header_row_1based is None:
        return "title"  # nie wiemy gdzie jest header — traktuj jak tytuł
    if merge.max_row < header_row_1based:
        return "title"
    if merge.min_row <= header_row_1based <= merge.max_row:
        return "header"
    return "data"


def analyze_sheet(ws: Worksheet) -> SheetAnalysis:
    """Przeanalizuj pojedynczy arkusz openpyxl."""
    # Pobierz scalenia PRZED odczytem wartości
    merges_raw = list(ws.merged_cells.ranges)

    # Pobierz surową siatkę (values_only=True po unmerge dałoby None dla wszystkich poza top-left)
    # Zamiast tego: czytamy surowe wartości TAK JAK SĄ (z merges), żeby mieć pełny obraz
    grid: list[list] = []
    for row in ws.iter_rows(values_only=True):
        grid.append(list(row))

    n_rows = len(grid)
    n_cols = max((len(r) for r in grid), default=0)

    # Wyrównaj wiersze do tej samej liczby kolumn
    for r in grid:
        if len(r) < n_cols:
            r.extend([None] * (n_cols - len(r)))

    # Pomiń puste wiersze od góry - ale pamiętaj o nich
    skip_top = 0
    for row in grid:
        if _row_fill_ratio(row, n_cols) == 0:
            skip_top += 1
        else:
            break

    # Po skipie szukaj headera
    working_grid = grid[skip_top:]
    header_in_working = _detect_header_row(working_grid, n_cols)

    if header_in_working is not None:
        # każdy wiersz z tekstem PRZED headerem to też "do usunięcia" (tytuły, merge)
        skip_top += header_in_working
        header_row_1based = skip_top + 1  # w oryginalnej numeracji
        header_values = [
            (str(v).strip() if not _norm_empty(v) else "")
            for v in grid[skip_top]
        ]
    else:
        header_row_1based = None
        header_values = []

    # Stopka
    skip_bottom = _detect_footer_rows(grid, skip_top if header_in_working is not None else None)

    # Puste kolumny separatory
    empty_cols = _detect_empty_columns(
        grid, skip_top if header_in_working is not None else None
    )

    # Merges + klasyfikacja
    merges = []
    for mr in merges_raw:
        # mr to CellRange
        mi = MergeInfo(
            min_row=mr.min_row,
            max_row=mr.max_row,
            min_col=mr.min_col,
            max_col=mr.max_col,
            value=ws.cell(row=mr.min_row, column=mr.min_col).value,
        )
        mi.zone = _classify_merge_zone(mi, header_row_1based)
        merges.append(mi)

    issues = []
    if skip_top > 0:
        issues.append(f"{skip_top} row(s) at the top will be removed (titles / empty / merges)")
    if skip_bottom > 0:
        issues.append(f"{skip_bottom} row(s) at the bottom will be removed (footer / totals)")
    if empty_cols:
        issues.append(f"{len(empty_cols)} empty separator column(s) will be removed")
    if merges:
        by_zone = {"title": 0, "header": 0, "data": 0}
        for m in merges:
            by_zone[m.zone] += 1
        parts = [f"{v} in {k}" for k, v in by_zone.items() if v]
        issues.append(f"Merged cells: {', '.join(parts)}")
    if header_row_1based is None:
        issues.append("Could not confidently detect the header row — please review manually")

    return SheetAnalysis(
        sheet_name=ws.title,
        n_rows=n_rows,
        n_cols=n_cols,
        header_row_idx=header_row_1based,
        skip_rows_top=skip_top,
        skip_rows_bottom=skip_bottom,
        skip_columns=empty_cols,
        header_values=header_values,
        merges=merges,
        raw_grid=grid,
        issues=issues,
    )


def analyze_file(file_bytes: bytes, filename: str) -> FileAnalysis:
    """Przeanalizuj wszystkie arkusze pliku Excel."""
    import io
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=False)
    sheets = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        sheets.append(analyze_sheet(ws))
    return FileAnalysis(filename=filename, sheets=sheets)
