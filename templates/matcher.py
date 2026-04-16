"""Dopasowanie nazwy pliku do zapisanych szablonów."""
from __future__ import annotations

import re
from typing import Optional

from templates.model import Template


def match_template(filename: str, templates: list[Template]) -> Optional[Template]:
    """Zwróć pierwszy szablon, którego regex pasuje do nazwy pliku."""
    for t in templates:
        try:
            if re.fullmatch(t.filename_regex, filename):
                return t
        except re.error:
            continue
    return None
