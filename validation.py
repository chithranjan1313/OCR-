"""
validation.py — Shared value validation and cleaning rules.

Used by both the field-extraction layer and the CLI engine so a value is
accepted or rejected consistently wherever it is produced.
"""
from __future__ import annotations

import re
from datetime import date, datetime

_DATE_FORMATS = ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y", "%d-%m-%y",
                 "%d %b %Y", "%d %B %Y")

_PLACE_BLACKLIST = re.compile(
    r"\b(?:INDIAN|REPUBLIC|PASSPORT|NATIONALITY|SEX|GENDER|TYPE|CODE|"
    r"MALE|FEMALE|ADDRESS|SIGNATURE|OBSERVATION)\b",
    re.I,
)


def parse_date(value: str | None) -> date | None:
    """Parse the date formats that appear in Indian student documents."""
    if not value:
        return None
    cleaned = str(value).strip()
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(cleaned, fmt).date()
        except ValueError:
            continue
    return None


def date_kind(field_name: str) -> str | None:
    """Return the plausibility rule to apply, or None for non-date fields."""
    lowered = (field_name or "").lower()
    if "date" not in lowered:
        return None
    if lowered == "date of birth":
        return "birth"
    if "expiry" in lowered:
        return "expiry"
    if "issue" in lowered:
        return "issue"
    return None


def plausible_date(value: str, kind: str, reference: date | None = None) -> bool:
    """Reject dates that cannot belong to the field (prevents fabrication)."""
    parsed = parse_date(value)
    if parsed is None:
        return False
    today = date.today()
    if kind == "birth":
        age = today.year - parsed.year - (
            (today.month, today.day) < (parsed.month, parsed.day)
        )
        return 5 <= age <= 100
    if kind == "expiry":
        if parsed.year < today.year - 1 or parsed.year > today.year + 30:
            return False
        if reference and parsed <= reference:
            return False
        return True
    if kind == "issue":
        return 1950 <= parsed.year and parsed <= today
    return True


def looks_like_place(value: str) -> bool:
    """Reject label/boilerplate fragments that are not place names."""
    if not value or len(value) < 3:
        return False
    if _PLACE_BLACKLIST.search(value):
        return False
    if re.search(r"[\uFFFD\u00B0]", value):
        return False
    # Trailing OCR debris such as "iB" or "a" after a place name.
    if re.search(r"\s[A-Za-z]{1,2}$", value):
        return False
    return bool(re.fullmatch(r"[A-Za-z][A-Za-z .,&'()/\-]{2,80}", value))


def clean_address(value: str) -> str | None:
    """Drop OCR debris fragments that get appended to address blocks."""
    parts = [part.strip(" ,;") for part in re.split(r",\s*|\n", value) if part.strip(" ,;")]
    kept: list[str] = []
    for part in parts:
        letters = re.findall(r"[A-Za-z]", part)
        if len(letters) < 3:
            continue
        if part.islower() and len(part.split()) <= 2 and len(part) <= 8:
            continue
        kept.append(part)
    if not kept:
        return None
    return re.sub(r"\s+", " ", ", ".join(kept))


def clean_field_value(field_name: str, value: str | None) -> str | None:
    """Trim OCR noise that is never part of the intended value."""
    if value is None:
        return None
    cleaned = str(value).strip().strip(" |:-\t•")
    cleaned = re.sub(r"[\uFFFD]+$", "", cleaned).strip()

    lowered = (field_name or "").lower()
    if "email" in lowered:
        match = re.search(r"[\w.+-]+@[\w-]+\.[\w.-]{2,}", cleaned)
        return match.group(0) if match else None
    if "phone" in lowered or "mobile" in lowered:
        digits = re.sub(r"\D", "", cleaned)
        if len(digits) < 7:
            return None
        return digits[-10:] if len(digits) >= 10 else digits

    kind = date_kind(field_name)
    if kind or "year" in (field_name or "").lower():
        match = re.search(r"\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4})\b", cleaned)
        if match:
            return match.group(1)
    if "address" in (field_name or "").lower():
        return clean_address(cleaned)
    if field_name in {"City of Birth", "Passport Issue Place",
                      "Passport Issue Country", "Country of Birth"}:
        return cleaned if looks_like_place(cleaned) else None
    return cleaned or None
