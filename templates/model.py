"""Modele danych dla szablonów czyszczenia."""
from __future__ import annotations

from dataclasses import dataclass, field, asdict
from datetime import datetime
from typing import Optional
import json


@dataclass
class SheetConfig:
    """Konfiguracja czyszczenia pojedynczego arkusza."""
    name: str                              # oczekiwana nazwa arkusza
    name_regex: Optional[str] = None       # alternatywny regex dla nazwy (gdy nazwa się zmienia)
    header_row: int = 0                    # indeks wiersza z nagłówkami (0-based, już PO usunięciu junk rows)
    skip_rows_top: int = 0                 # ile wierszy pominąć od góry (tytuły, puste, merge)
    skip_rows_bottom: int = 0              # ile wierszy pominąć od dołu (stopka/sumy)
    skip_columns: list[int] = field(default_factory=list)  # indeksy kolumn do pominięcia (separatory)
    expected_columns: list[str] = field(default_factory=list)  # oczekiwane nazwy kolumn

    def to_dict(self) -> dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, d: dict) -> "SheetConfig":
        return cls(**d)


@dataclass
class MergeRules:
    """Reguły obsługi scalonych komórek per strefa."""
    title_zone: str = "remove_row"        # remove_row | keep_value
    header_zone: str = "unmerge_copy"     # unmerge_copy | keep_value
    data_zone: str = "unmerge_filldown"   # unmerge_filldown | keep_value

    def to_dict(self) -> dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, d: dict) -> "MergeRules":
        return cls(**d)


@dataclass
class Template:
    """Szablon czyszczenia pliku."""
    name: str                                        # human-readable, np. "Raport Sales"
    filename_regex: str                              # regex dopasowujący nazwę pliku
    sheets: list[SheetConfig]                        # konfiguracja per arkusz
    owner: str                                       # user identifier
    created_at: str                                  # ISO timestamp
    updated_at: str                                  # ISO timestamp
    version: int = 1                                 # wersja szablonu (zwiększa się przy zmianach struktury)
    merge_rules: MergeRules = field(default_factory=MergeRules)

    def to_json(self) -> str:
        d = asdict(self)
        return json.dumps(d, ensure_ascii=False, indent=2)

    @classmethod
    def from_json(cls, s: str) -> "Template":
        d = json.loads(s)
        sheets = [SheetConfig.from_dict(x) for x in d.pop("sheets", [])]
        merge_rules = MergeRules.from_dict(d.pop("merge_rules", {}))
        return cls(sheets=sheets, merge_rules=merge_rules, **d)

    @staticmethod
    def now_iso() -> str:
        return datetime.utcnow().isoformat(timespec="seconds") + "Z"
