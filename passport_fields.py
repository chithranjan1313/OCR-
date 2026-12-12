"""
passport_fields.py — Country-aware passport field extraction.

International passports do not share one field set or one label language. The
MRZ covers the identity fields (name, number, nationality, dates, sex), while
place of birth, issuing authority, address and parents' details are printed as
labels in the issuing country's language, often alongside English.

This module extracts those labelled values using a multilingual label registry
and normalises country codes through :mod:`country_data`. It never guesses: a
field is ``None`` unless the MRZ or an explicit label provides it. Where a
value is derived from another printed value (for example a document type name
from the MRZ document code), ``notes`` records that derivation.
"""
from __future__ import annotations

import re
from typing import Iterable

import country_data
from validation import looks_like_place

# ---------------------------------------------------------------------------
# Label registry — English plus the languages that appear on passports that
# are commonly submitted to Indian institutions. Matching is case-insensitive
# and tolerant of OCR punctuation.
# ---------------------------------------------------------------------------
LABELS: dict[str, tuple[str, ...]] = {
    "surname": (
        "surname", "family name", "last name", "nom", "nom de famille",
        "apellidos", "apellido", "cognome", "nachname", "familienname",
        "achternaam", "soyad", "soyadi",
    ),
    "given_names": (
        "given names", "given name", "given name(s)", "first name",
        "forename", "forenames", "prénom", "prénoms", "nombres", "nombre",
        "nomi", "nome", "vorname", "vornamen", "voornaam", "voornamen",
    ),
    "full_name": (
        "full name", "name of holder", "holder's name", "holder name",
        "nombre completo", "nom complet", "vollständiger name", "volledige naam",
    ),
    "date_of_birth": (
        "date of birth", "birth date", "dob", "date de naissance",
        "fecha de nacimiento", "data di nascita", "geburtsdatum",
        "geboortedatum", "doğum tarihi",
    ),
    "place_of_birth": (
        "place of birth", "birth place", "lieu de naissance",
        "lugar de nacimiento", "luogo di nascita", "geburtsort",
        "geboorteplaats", "doğum yeri",
    ),
    "country_of_birth": (
        "country of birth", "pays de naissance", "pais de nacimiento",
        "país de nacimiento", "staat der geburt",
    ),
    "nationality": (
        "nationality", "nationalité", "nacionalidad", "nazionalità",
        "staatsangehörigkeit", "nationaliteit", "uyruk",
    ),
    "sex": (
        "sex", "gender", "sexe", "sexo", "sesso", "geschlecht", "geslacht",
        "cinsiyet",
    ),
    "passport_number": (
        "passport no", "passport number", "passport nr", "passport no.",
        "passeport no", "passeport n°", "pasaporte no", "pasaporte n°",
        "passaporto no", "reisepass nr", "reisepassnummer", "paspoort nr",
        "document number", "document no",
    ),
    "issue_date": (
        "date of issue", "issue date", "issued on", "date de délivrance",
        "date de delivrance", "fecha de expedición", "fecha de expedicion",
        "data di rilascio", "ausstellungsdatum", "datum van afgifte",
        "verildiği tarih",
    ),
    "expiry_date": (
        "date of expiry", "expiry date", "date of expiration",
        "expiration date", "valid until", "date d'expiration",
        "date dexpiration", "fecha de caducidad", "fecha de expiración",
        "data di scadenza", "gültig bis", "gueltig bis", "geldig tot",
        "son geçerlilik",
    ),
    "issue_place": (
        "place of issue", "lieu de délivrance", "lugar de expedición",
        "luogo di rilascio", "ausstellungsort", "plaats van afgifte",
    ),
    "issuing_authority": (
        "issuing authority", "authority", "issued by", "autorité",
        "autoridad", "autorità", "behörde", "autoriteit",
        "passport issuing authority",
    ),
    "address": (
        "address", "permanent address", "residential address", "adresse",
        "dirección", "direccion", "indirizzo", "anschrift", "adres",
    ),
    "father_name": (
        "father's name", "father name", "name of father", "father",
        "legal guardian", "père", "pere", "padre", "vater",
    ),
    "mother_name": (
        "mother's name", "mother name", "name of mother", "mother",
        "mère", "mere", "madre", "mutter",
    ),
    "spouse_name": (
        "spouse's name", "spouse name", "name of spouse", "spouse",
        "husband", "wife", "époux", "epoux", "épouse", "epouse",
        "cónyuge", "conyuge", "coniuge", "ehegatte", "echtgenoot",
    ),
    "personal_number": (
        "personal no", "personal number", "personal id", "numéro personnel",
        "numero personnel", "número personal", "numero personale",
        "persönliche nummer", "persoonlijk nummer",
    ),
}

# Schema field name -> canonical passport key.
SCHEMA_FIELD_MAP: dict[str, str] = {
    "Passport Number": "passport_number",
    "Full Name": "full_name",
    "Surname / Family Name": "surname",
    "First Name / Given Name": "given_names",
    "Date of Birth": "date_of_birth",
    "Gender": "sex",
    "Nationality": "nationality",
    "Country of Birth": "country_of_birth",
    "City of Birth": "place_of_birth",
    "Passport Issue Date": "issue_date",
    "Passport Expiry Date": "expiry_date",
    "Passport Issue Country": "issuing_country",
    "Passport Issue Place": "issue_place",
    "Passport Address": "address",
    "Father's Name": "father_name",
    "Mother's Name": "mother_name",
    "Spouse Name": "spouse_name",
}

_DATE_PATTERNS = (
    re.compile(r"\b(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})\b"),
    re.compile(r"\b(\d{4})[/.\-](\d{1,2})[/.\-](\d{1,2})\b"),
    re.compile(r"\b(\d{1,2})\s+([A-Za-z]{3,9})\.?\s+(\d{4})\b"),
)

_MONTHS = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "sept": 9, "oct": 10, "nov": 11,
    "dec": 12, "january": 1, "february": 2, "march": 3, "april": 4,
    "june": 6, "july": 7, "august": 8, "september": 9, "october": 10,
    "november": 11, "december": 12,
}

_SEX_VALUES = {
    "m": "Male", "male": "Male", "masculin": "Male", "masculino": "Male",
    "mann": "Male", "man": "Male", "hombre": "Male", "uomo": "Male",
    "f": "Female", "female": "Female", "féminin": "Female",
    "feminin": "Female", "femenino": "Female", "frau": "Female",
    "femme": "Female", "mujer": "Female", "donna": "Female",
    "x": None, "": None,
}

# Values that are structure rather than data.
_LABEL_VALUE_BLOCKLIST = re.compile(
    r"^(?:name|surname|given|date|place|country|nationality|sex|gender|"
    r"passport|passeport|pasaporte|address|adresse|authority|autoridad|"
    r"signature|holder|type|code|no\.?|number|num[eé]ro|see page|"
    r"observations?|remarks?)\b",
    re.I,
)


def _lines(text: str) -> list[str]:
    return [re.sub(r"\s+", " ", line).strip()
            for line in (text or "").splitlines() if line.strip()]


def _normalize_date(value: str | None) -> str | None:
    """Return DD/MM/YYYY for any recognisable date in *value*."""
    if not value:
        return None
    for index, pattern in enumerate(_DATE_PATTERNS):
        match = pattern.search(value)
        if not match:
            continue
        parts = match.groups()
        try:
            if index == 1:  # ISO YYYY-MM-DD
                year, month, day = int(parts[0]), int(parts[1]), int(parts[2])
            elif index == 2:  # DD MON YYYY
                day = int(parts[0])
                month = _MONTHS.get(str(parts[1]).lower().rstrip("."))
                year = int(parts[2])
                if not month:
                    continue
            else:
                day, month, year = int(parts[0]), int(parts[1]), int(parts[2])
                if year < 100:
                    year += 2000 if year < 50 else 1900
            if not (1 <= day <= 31 and 1 <= month <= 12):
                continue
            return f"{day:02d}/{month:02d}/{year:04d}"
        except (TypeError, ValueError):
            continue
    return None


def _label_pattern(key: str) -> re.Pattern:
    alternatives = sorted(LABELS[key], key=len, reverse=True)
    return re.compile(
        r"(?:^|[\s/|])(" + "|".join(re.escape(a) for a in alternatives) +
        r")(?![A-Za-z])\s*(?:\([^)]*\))?\s*([:\-]?)\s*(.*)$",
        re.I,
    )


_LABEL_PATTERNS = {key: _label_pattern(key) for key in LABELS}

# Any label, used to peel repeated bilingual labels such as
# "Sex / Sexe : M" or "Date of birth / Date de naissance 15.03.1988".
_ANY_LABEL_PREFIX = re.compile(
    r"^(?:" + "|".join(sorted(
        (re.escape(alias) for aliases in LABELS.values() for alias in aliases),
        key=len, reverse=True,
    )) + r")\s*(?:\([^)]*\))?\s*[:\-.]?\s*",
    re.I,
)


def _strip_noise(value: str) -> str:
    cleaned = re.sub(r"\s+", " ", value or "").strip(" .:-;|")
    cleaned = re.sub(r"^[^A-Za-z0-9\u00C0-\u024F]+", "", cleaned)
    return cleaned.strip(" .:-;|")


def _strip_leading_labels(value: str) -> str:
    """Peel repeated labels from a value captured without a colon separator."""
    cleaned = value
    for _ in range(3):
        cleaned = re.sub(r"^[\s/|:.,\-]+", "", cleaned)
        match = _ANY_LABEL_PREFIX.match(cleaned)
        if not match:
            break
        cleaned = cleaned[match.end():]
    return cleaned.strip(" .:-;|")


def _contains_label(line: str) -> bool:
    """True when *line* starts with (or embeds) any known label."""
    return any(pattern.search(line) for pattern in _LABEL_PATTERNS.values())


def _value_after_label(lines: list[str], key: str, *,
                       allow_next_line: bool = True) -> str | None:
    """Return the printed value that follows a label for *key*.

    Bilingual passports print several labels on one line (``Surname / Name:
    MUELLER``); the text after the last separator is the value, so labels in
    languages missing from the registry still resolve correctly.
    """
    pattern = _LABEL_PATTERNS[key]
    for index, line in enumerate(lines):
        match = pattern.search(line)
        if not match:
            continue
        separator = match.group(2) or ""
        raw_value = match.group(3) or ""
        if separator or ":" in raw_value:
            # Everything after the final colon is the value; labels in a
            # language missing from the registry were already skipped by it.
            value = _strip_noise(raw_value.rsplit(":", 1)[-1])
        else:
            value = _strip_leading_labels(_strip_noise(raw_value))
        if value and len(value) >= 1 and not _LABEL_VALUE_BLOCKLIST.match(value):
            return value
        if not allow_next_line:
            continue
        for candidate in lines[index + 1:index + 3]:
            # A following label means this label simply had no value printed.
            if _contains_label(candidate):
                break
            candidate = _strip_noise(candidate)
            if len(candidate) >= 2:
                return candidate
    return None


def _looks_like_any_label(value: str) -> bool:
    probe = value.lower()
    for alternatives in LABELS.values():
        for alternative in alternatives:
            if probe.startswith(alternative):
                return True
    return False


def _clean_name(value: str | None) -> str | None:
    """Accept a printed personal name; reject numbers and label fragments."""
    if not value:
        return None
    cleaned = re.sub(r"[^A-Za-z\u00C0-\u024F .'\u2019-]", " ", value)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .'-")
    if len(cleaned) < 2 or not re.search(r"[A-Za-z]{2}", cleaned):
        return None
    if _looks_like_any_label(cleaned):
        return None
    if len(re.findall(r"[A-Za-z]", cleaned)) < len(cleaned) * 0.6:
        return None
    return cleaned


def _clean_place(value: str | None) -> str | None:
    if not value:
        return None
    cleaned = re.sub(r"\s+", " ", value).strip(" .,:-")
    if not looks_like_place(cleaned):
        return None
    return cleaned


def _clean_number(value: str | None) -> str | None:
    if not value:
        return None
    cleaned = re.sub(r"[^A-Z0-9<]", "", value.upper()).strip("<>")
    if len(cleaned) < 5 or not re.search(r"\d", cleaned):
        return None
    if re.fullmatch(r"\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4}", value.strip()):
        return None
    return cleaned


def _clean_sex(value: str | None) -> str | None:
    if not value:
        return None
    token = re.sub(r"[^A-Za-z]", "", value).lower()
    if not token:
        return None
    if token in _SEX_VALUES:
        return _SEX_VALUES[token]
    for word, mapped in _SEX_VALUES.items():
        if token.startswith(word) and mapped:
            return mapped
    return None


def _clean_address(lines: list[str]) -> str | None:
    """Join the printed address block into one value."""
    pattern = _LABEL_PATTERNS["address"]
    for index, line in enumerate(lines):
        match = pattern.search(line)
        if not match:
            continue
        parts: list[str] = []
        separator = match.group(2) or ""
        raw_inline = match.group(3) or ""
        inline = (_strip_noise(raw_inline.rsplit(":", 1)[-1])
                  if separator or ":" in raw_inline
                  else _strip_leading_labels(_strip_noise(raw_inline)))
        if inline and not _looks_like_any_label(inline):
            parts.append(inline)
        for candidate in lines[index + 1:index + 6]:
            candidate = _strip_noise(candidate)
            if not candidate:
                break
            if _looks_like_any_label(candidate):
                break
            if re.search(r"[A-Za-z]{3}", candidate):
                parts.append(candidate)
            else:
                break
        if parts:
            return re.sub(r"\s+", " ", ", ".join(parts)).strip(" ,")
    return None


_AUTHORITY_BLOCKLIST = re.compile(
    r"\b(?:signature|date|page|scanner|address|holder)\b", re.I
)


def _clean_authority(value: str | None) -> str | None:
    """Issuing authorities legitimately contain words like PASSPORT OFFICE."""
    if not value:
        return None
    cleaned = re.sub(r"\s+", " ", value).strip(" .,:;-")
    if len(cleaned) < 4 or not re.search(r"[A-Za-z]{3}", cleaned):
        return None
    if _AUTHORITY_BLOCKLIST.search(cleaned):
        return None
    return cleaned


def _normalize_nationality(value: str | None) -> str | None:
    """Turn a printed nationality into a demonym when it is a country code."""
    if not value:
        return None
    cleaned = re.sub(r"\s+", " ", value).strip(" .,:;-")
    if not cleaned:
        return None
    compact = re.sub(r"[^A-Za-z]", "", cleaned)
    if len(compact) == 3 and compact.upper() == compact:
        country = country_data.lookup(compact)
        if country:
            return country.demonym
    country = country_data.country_for_name(cleaned)
    if country and country.name.lower() == cleaned.lower():
        return country.demonym
    return cleaned


def extract_label_fields(text: str) -> dict[str, str | None]:
    """Extract passport values printed as labels (no MRZ required)."""
    lines = _lines(text)
    values: dict[str, str | None] = {}

    for key in ("surname", "given_names", "full_name", "father_name",
                "mother_name", "spouse_name"):
        values[key] = _clean_name(_value_after_label(lines, key))

    for key in ("date_of_birth", "issue_date", "expiry_date"):
        values[key] = _normalize_date(_value_after_label(lines, key))

    values["nationality"] = _normalize_nationality(
        _value_after_label(lines, "nationality"))
    values["sex"] = _clean_sex(_value_after_label(lines, "sex"))
    values["place_of_birth"] = _clean_place(
        _value_after_label(lines, "place_of_birth"))
    values["country_of_birth"] = _clean_place(
        _value_after_label(lines, "country_of_birth"))
    values["issue_place"] = _clean_place(
        _value_after_label(lines, "issue_place"))
    values["issuing_authority"] = _clean_authority(
        _value_after_label(lines, "issuing_authority"))
    values["passport_number"] = _clean_number(
        _value_after_label(lines, "passport_number"))
    values["personal_number"] = _clean_number(
        _value_after_label(lines, "personal_number"))
    values["address"] = _clean_address(lines)

    if not values.get("full_name"):
        surname, given = values.get("surname"), values.get("given_names")
        if surname and given:
            values["full_name"] = f"{given} {surname}"
        elif surname or given:
            values["full_name"] = surname or given
    return values


def extract_passport_fields(text: str, mrz: dict | None) -> dict:
    """Merge MRZ and label values into one country-aware passport record.

    Returns ``{"values": {...}, "sources": {...}, "notes": {...}}``. MRZ values
    win for the fields the MRZ encodes; labels fill everything else.
    """
    labels = extract_label_fields(text)
    values: dict[str, str | None] = dict(labels)
    sources: dict[str, str] = {key: "label" for key, value in labels.items()
                              if value}
    notes: dict[str, str] = {}

    mrz = mrz or {}
    mrz_sources = {
        "passport_number": "passport_number",
        "surname": "surname",
        "given_names": "given_names",
        "full_name": "full_name",
        "date_of_birth": "date_of_birth",
        "sex": "sex",
        "expiry_date": "expiry_date",
        "nationality": "nationality",
    }
    for target, source in mrz_sources.items():
        if mrz.get(source):
            values[target] = mrz[source]
            sources[target] = "mrz"

    if mrz.get("issuing_country"):
        values["issuing_country"] = mrz["issuing_country"]
        sources["issuing_country"] = "mrz"
    if mrz.get("issuing_country_code"):
        values["issuing_country_code"] = mrz["issuing_country_code"]
        sources["issuing_country_code"] = "mrz"
    if mrz.get("nationality_code"):
        values["nationality_code"] = mrz["nationality_code"]
        sources["nationality_code"] = "mrz"
    if mrz.get("document_type"):
        values["document_type"] = mrz["document_type"]
        sources["document_type"] = "mrz"
        notes["document_type"] = (
            f"Derived from MRZ document code '{mrz.get('document_code')}'."
        )
    if mrz.get("format"):
        values["mrz_format"] = mrz["format"]
        sources["mrz_format"] = "mrz"
    if mrz.get("personal_number") and not values.get("personal_number"):
        values["personal_number"] = mrz["personal_number"]
        sources["personal_number"] = "mrz"
    if mrz.get("optional_data") and not values.get("personal_number"):
        # Some layouts store a secondary identifier here. It is reported as
        # optional MRZ data, never silently promoted to a named field.
        values["mrz_optional_data"] = mrz["optional_data"]
        sources["mrz_optional_data"] = "mrz"

    # Country-aware validation of the passport number (never a rejection:
    # an unknown format or a mismatch is recorded as a note for review).
    country_code = values.get("issuing_country_code") or values.get("nationality_code")
    format_ok = country_data.validate_passport_number(
        country_code, values.get("passport_number"))
    if format_ok is False:
        notes["passport_number"] = (
            f"Passport number does not match the known "
            f"{country_data.country_name(country_code) or country_code} format; "
            "verify against the document."
        )

    # Nationality may only have been read as a 3-letter code on the label.
    values["nationality"] = _normalize_nationality(values.get("nationality"))

    return {"values": values, "sources": sources, "notes": notes}


def values_only(parsed: dict) -> dict[str, str]:
    """Convenience: the non-empty values from :func:`extract_passport_fields`."""
    return {key: value for key, value in (parsed.get("values") or {}).items()
            if value}


def extended_field_candidates(parsed: dict) -> Iterable[tuple[str, str, str, str, str]]:
    """Yield ``(display_name, value, group, source, note)`` for extra fields."""
    values = parsed.get("values") or {}
    sources = parsed.get("sources") or {}
    notes = parsed.get("notes") or {}
    mapping = (
        ("Place of Birth", "place_of_birth", "Passport (extended)"),
        ("Country of Birth", "country_of_birth", "Passport (extended)"),
        ("Issuing Authority", "issuing_authority", "Passport (extended)"),
        ("Place of Issue", "issue_place", "Passport (extended)"),
        ("Passport Type", "document_type", "Passport (extended)"),
        ("Personal Number", "personal_number", "Passport (extended)"),
        ("Issuing Country Code", "issuing_country_code", "Passport (extended)"),
        ("Nationality Code", "nationality_code", "Passport (extended)"),
        ("MRZ Format", "mrz_format", "Passport (extended)"),
        ("MRZ Optional Data", "mrz_optional_data", "Passport (extended)"),
        ("Passport Address", "address", "Passport (extended)"),
        ("Father's Full Name", "father_name", "Passport (extended)"),
        ("Mother's Full Name", "mother_name", "Passport (extended)"),
        ("Spouse Full Name", "spouse_name", "Passport (extended)"),
    )
    for display_name, key, group in mapping:
        value = values.get(key)
        if value:
            source = sources.get(key, "ocr")
            yield (display_name, str(value), group,
                   "mrz" if source == "mrz" else "ocr", notes.get(key, ""))
