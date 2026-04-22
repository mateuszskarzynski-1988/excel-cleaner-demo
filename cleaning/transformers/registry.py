"""Registry of all available transformers.

Adding a new transformer:
1. Create a new module in `cleaning/transformers/` (e.g. `my_new_file.py`)
2. Define a class inheriting from FileTransformer
3. Import it here and add an instance to TRANSFORMERS
"""
from __future__ import annotations

from typing import Optional

from cleaning.transformers.base import FileTransformer
from cleaning.transformers.benavides import BenavidesTransformer
from cleaning.transformers.rabbit import RabbitTransformer
from cleaning.transformers.el_duero import ElDueroTransformer
from cleaning.transformers.guadalajara import GuadalajaraTransformer


# Order matters: first match wins. Place more specific patterns before generic ones.
TRANSFORMERS: list[FileTransformer] = [
    BenavidesTransformer(),
    RabbitTransformer(),
    ElDueroTransformer(),
    GuadalajaraTransformer(),
]


def detect_transformer(filename: str) -> Optional[FileTransformer]:
    """Return the transformer that matches this filename, or None for basic cleanup."""
    for t in TRANSFORMERS:
        if t.matches(filename):
            return t
    return None


def get_transformer_by_name(name: str) -> Optional[FileTransformer]:
    """Look up a transformer by its stable `name`."""
    for t in TRANSFORMERS:
        if t.name == name:
            return t
    return None


def list_transformers() -> list[FileTransformer]:
    """Return all registered transformers (for UI dropdowns)."""
    return list(TRANSFORMERS)
