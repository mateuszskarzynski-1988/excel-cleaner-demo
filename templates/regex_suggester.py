"""Sugerowanie regex-a dla nazwy pliku + ludzki opis."""
from __future__ import annotations

import re
from dataclasses import dataclass


@dataclass
class RegexSuggestion:
    pattern: str                    # np. r"xSales_\d{4}\.xlsx"
    human_description: str          # np. "xSales_[4 cyfry].xlsx"
    explanation: list[str]          # bullety z wyjaśnieniem
    matching_examples: list[str]    # przykłady pasujące
    non_matching_examples: list[str]  # przykłady NIE pasujące


# Token może być tekstem, liczbą, alfanumerykiem lub separatorem
# Rozpoznajemy "grupy" ciągłe: \d+, [A-Za-z]+, separator (. _ -), itd.

_TOKEN_RE = re.compile(r"(\d+|[A-Za-zĄĆĘŁŃÓŚŹŻąćęłńóśźż]+|[^A-Za-z0-9ĄĆĘŁŃÓŚŹŻąćęłńóśźż]+)")


def _tokenize(name: str) -> list[tuple[str, str]]:
    """Podziel nazwę na tokeny z klasyfikacją.

    Zwraca listę (kind, text) gdzie kind ∈ {'digits', 'letters', 'sep'}.
    """
    tokens: list[tuple[str, str]] = []
    for m in _TOKEN_RE.finditer(name):
        text = m.group(0)
        if text.isdigit():
            kind = "digits"
        elif text.isalpha():
            kind = "letters"
        else:
            kind = "sep"
        tokens.append((kind, text))
    return tokens


def suggest_regex(filename: str) -> RegexSuggestion:
    """Zaproponuj regex dla nazwy pliku.

    Strategia:
    - Litery i separatory traktujemy jako literalny tekst.
    - Sekwencje cyfr → \\d{N} (dokładnie taka sama długość).
    - Rozszerzenie traktowane literalnie.
    """
    # Oddziel rozszerzenie
    if "." in filename:
        base, ext = filename.rsplit(".", 1)
        ext_literal = re.escape("." + ext)
    else:
        base, ext = filename, ""
        ext_literal = ""

    tokens = _tokenize(base)

    pattern_parts: list[str] = []
    human_parts: list[str] = []
    explanation: list[str] = []

    for kind, text in tokens:
        if kind == "digits":
            pattern_parts.append(rf"\d{{{len(text)}}}")
            human_parts.append(f"[{len(text)} digits]")
            explanation.append(
                f"'{text}' → `\\d{{{len(text)}}}`: exactly {len(text)} digits "
                f"(assuming this is a period marker, e.g. MMYY)"
            )
        else:
            pattern_parts.append(re.escape(text))
            human_parts.append(text)

    pattern = "".join(pattern_parts) + ext_literal
    human_description = "".join(human_parts) + ("." + ext if ext else "")

    # Przykłady pasujące: zbuduj kilka odmian
    matching = _generate_matching_examples(tokens, ext, n=3)
    non_matching = _generate_non_matching_examples(filename)

    return RegexSuggestion(
        pattern=pattern,
        human_description=human_description,
        explanation=explanation,
        matching_examples=matching,
        non_matching_examples=non_matching,
    )


def _generate_matching_examples(tokens: list[tuple[str, str]], ext: str, n: int = 3) -> list[str]:
    """Wygeneruj przykłady pasujące do sugerowanego wzorca."""
    import random
    rng = random.Random(42)
    examples = set()
    for _ in range(n * 3):
        parts = []
        for kind, text in tokens:
            if kind == "digits":
                # generuj losowe cyfry o tej samej długości
                parts.append("".join(str(rng.randint(0, 9)) for _ in range(len(text))))
            else:
                parts.append(text)
        ex = "".join(parts) + ("." + ext if ext else "")
        examples.add(ex)
        if len(examples) >= n:
            break
    return list(examples)[:n]


def _generate_non_matching_examples(filename: str) -> list[str]:
    """Wygeneruj przykłady, które NIE pasują (dla ilustracji)."""
    if "." in filename:
        base, ext = filename.rsplit(".", 1)
    else:
        base, ext = filename, ""

    examples = []
    # Example with word instead of digits
    examples.append(re.sub(r"\d+", "march", base, count=1) + ("." + ext if ext else ""))
    # Przykład z dodatkowym tekstem
    examples.append(base + "_backup" + ("." + ext if ext else ""))
    # Przykład z innym prefiksem
    if base and base[0].isalpha():
        examples.append(base[1:] + ("." + ext if ext else ""))
    return examples[:3]


def test_regex(pattern: str, filename: str) -> bool:
    """Sprawdź, czy nazwa pliku pasuje do regex-a (fullmatch)."""
    try:
        return bool(re.fullmatch(pattern, filename))
    except re.error:
        return False
