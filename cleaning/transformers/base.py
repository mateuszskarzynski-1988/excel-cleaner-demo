"""Interface for file-specific transformers.

A Transformer is a self-contained piece of logic for cleaning one specific
type of file (e.g. Rabbit monthly inventory, Guadalajara quarterly report).

Unlike the generic structural cleanup (in `cleaning/operations.py`), transformers
encode file-specific business logic — they know the exact shape of their input
and produce a predictable output ready for MDM ingestion.

Design principles:
- Each transformer is identified by a stable `name` and a `matches(filename)` method.
- Parameters that might change over time (sheet name, column names, etc.) live
  in a CONFIG dict at the top of each transformer module — easy to tweak.
- Transformer returns a DataFrame + a log of what it did (for the report).
"""
from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from typing import Optional

import pandas as pd


@dataclass
class TransformerResult:
    """What a transformer produces."""
    df: pd.DataFrame           # cleaned, MDM-ready data
    log: list[str] = field(default_factory=list)  # operations performed
    sheet_name: str = "Sheet1"  # name for output sheet (single-sheet output)
    warnings: list[str] = field(default_factory=list)  # non-fatal issues


class FileTransformer(ABC):
    """Abstract base for file-specific transformers.

    Subclasses implement:
    - `name`: short identifier (e.g. "rabbit_monthly")
    - `display_name`: user-facing label (e.g. "Rabbit Monthly Inventory")
    - `description`: 1-2 sentence explanation
    - `matches(filename)`: return True if this transformer handles the file
    - `transform(file_bytes, filename)`: do the work, return TransformerResult
    """

    name: str = ""
    display_name: str = ""
    description: str = ""

    @abstractmethod
    def matches(self, filename: str) -> bool:
        """Return True if this transformer should handle `filename`."""
        ...

    @abstractmethod
    def transform(self, file_bytes: bytes, filename: str) -> TransformerResult:
        """Apply the transformer to the file. Return result or raise on failure."""
        ...
