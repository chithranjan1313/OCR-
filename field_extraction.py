"""
field_extraction.py — Field extraction with confidence, provenance and
validation on top of :mod:`excel_driven_ocr`.

Design goals
------------
* Never invent a value: a field is only populated when the OCR text (or the
  passport MRZ) actually contains it.
* Every value records where it came from (document, page, evidence line),
  how confident we are, and whether it was extracted or manually entered.
* Information outside the Excel master schema is preserved as
  "additional fields" instead of being discarded.
* Cross-document and cross-field checks flag inconsistencies for review.
"""
from __future__ import annotations

import csv
import io
import logging
import re
from dataclasses import asdict, dataclass
from datetime import date, datetime
from typing import Any, Iterable

from config import (
    ADDITIONAL_MIN_LINE_CONFIDENCE,
    MAX_TABLE_SEMESTERS,
    MAX_TABLE_SUBJECTS,
    REVIEW_CONFIDENCE,
)
from document_classifier import classify_document_with_scores
from excel_driven_ocr import (
    choose_fields,
    compare_passport_name,
    extract_field,
    validate_value,
)
import passport_fields
import subject_extraction
from marksheet_extractor import extract_consolidated_marksheet
from mrz_parser import find_mrz_lines, parse_mrz
from ocr_engine import OcrDocument
from validation import (
    clean_field_value as _clean_value,
    date_kind as _date_kind,
    parse_date,
    plausible_date as _plausible_date,
)

logger = logging.getLogger("openbharatocr.field_extraction")

# Confidence below this threshold marks a value for manual verification
# (REVIEW_CONFIDENCE is imported from config so it can be tuned via .env).
# Fuzzy similarity required for two names to be considered consistent is
# configured centrally as config.NAME_EQUIVALENCE.

STATUS_EXTRACTED = "extracted"
STATUS_REVIEW = "needs_review"
STATUS_MISSING = "missing"

# Fields the passport/MRZ owns: another document's OCR must not replace them.
_IDENTITY_FIELDS = {
    "Full Name", "First Name / Given Name", "Surname / Family Name",
    "Date of Birth", "Gender", "Nationality", "Passport Number",
}

# Document types whose value comes from semester/subject tables.
_SUBJECT_DOC_TYPES = {
    "consolidated_marksheet", "semester_marksheet", "degree_transcript",
    "12th", "10th",
}


# ---------------------------------------------------------------------------
# Extra (non-schema) fields. These are always reported as "additional fields"
# because the Excel master schema does not define them.
# ---------------------------------------------------------------------------
EXTENDED_PASSPORT_FIELDS: dict[str, dict[str, str]] = {
    "Passport Address": {"data_type": "text", "group": "Passport (extended)"},
    "Father's Full Name": {
        "data_type": "text", "group": "Passport (extended)",
        "extract_as": "Father's Name",
    },
    "Mother's Full Name": {
        "data_type": "text", "group": "Passport (extended)",
        "extract_as": "Mother's Name",
    },
    "Spouse Full Name": {
        "data_type": "text", "group": "Passport (extended)",
        "extract_as": "Spouse Name",
    },
}

# Labels that are structure, not data, and must never become additional fields.
_GENERIC_LABEL_BLOCKLIST = re.compile(
    r"^(?:"
    r"page|scanner|scanned|camscanner|note|notes|signature|photo|"
    r"this|the|and|in|to|of|for|with|a|an|"
    r"subject|sub|code|sl|s\.?no|sr\.?no|total|theory|practical|marks|"
    r"date of birth|date of issue|date of expiry|place of issue|"
    r"name|given name|surname|nationality|sex|gender|address|"
    r"father|mother|spouse|guardian|"
    r"semester|sgpa|cgpa|grade|result|credits?|maximum|minimum|"
    r"instruction|instructions|declaration|certificate|certified|"
    r"controller|registrar|principal|head|director|examination|"
    r"board|university|college|school|institute|"
    r"bachelor|master|degree|course|programme|program|branch|specialization|"
    r"roll no|regn\.? no|registration|enrolment|enrollment|"
    r"do not|if any|terms|conditions"
    r")\b",
    re.I,
)

_EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]{2,}")
_PHONE_RE = re.compile(r"(?<!\d)(?:\+?91[\s-]?)?([6-9]\d{9})(?!\d)")
_URL_RE = re.compile(r"(?:https?://|www\.)[^\s,;]+", re.I)


# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------
@dataclass
class ExtractedField:
    """One extracted value together with its provenance and confidence."""

    field_name: str
    value: str | None
    status: str
    confidence: int
    data_type: str = "text"
    source_doc: str = ""
    page: int | None = None
    evidence: str | None = None
    method: str = "ocr"          # ocr | mrz | derived | manual
    in_schema: bool = True
    group: str = ""
    original_ocr_value: str | None = None
    note: str | None = None
    manually_edited: bool = False

    def __post_init__(self) -> None:
        if self.original_ocr_value is None:
            self.original_ocr_value = self.value

    def to_dict(self) -> dict:
        return asdict(self)

    @property
    def is_uncertain(self) -> bool:
        return self.status == STATUS_REVIEW or (
            self.status == STATUS_EXTRACTED and self.confidence < REVIEW_CONFIDENCE
        )


# ---------------------------------------------------------------------------
# Evidence lookup
# ---------------------------------------------------------------------------
def _normalize_for_match(value: str) -> str:
    return re.sub(r"[^a-z0-9@.]", "", (value or "").lower())


def find_evidence(doc: OcrDocument, value: str | None) -> tuple[int | None, str | None, float]:
    """Locate the page and line that support *value*.

    Returns ``(page_number, line_text, line_confidence)``; confidence falls
    back to the page mean when the exact line cannot be isolated.
    """
    if not value:
        return None, None, 0.0
    needle = _normalize_for_match(value)
    if len(needle) < 3:
        return None, None, 0.0

    # Dates are printed with different separators (12.05.2021, 12/05/2021,
    # 12-05-2021); compare the digits so provenance is still found.
    date_digits = ""
    if re.fullmatch(r"\d{2}[/.\-]\d{2}[/.\-]\d{4}", str(value).strip()):
        date_digits = re.sub(r"\D", "", str(value))

    best: tuple[int | None, str | None, float] = (None, None, 0.0)
    for page in doc.pages:
        for line in page.lines:
            haystack = _normalize_for_match(line.text)
            if not haystack:
                continue
            if needle in haystack:
                return page.page_number, line.text.strip(), line.confidence or page.confidence
            if date_digits and date_digits in re.sub(r"\D", "", line.text):
                return page.page_number, line.text.strip(), line.confidence or page.confidence
            # Partial evidence: first 12 normalised chars is usually enough.
            if len(needle) >= 8 and needle[:12] in haystack:
                if best[1] is None:
                    best = (page.page_number, line.text.strip(),
                            line.confidence or page.confidence)
        if best[1] is None and needle[:10] in _normalize_for_match(page.text):
            best = (page.page_number, None, page.confidence)
    return best


# ---------------------------------------------------------------------------
# Validation helpers
# ---------------------------------------------------------------------------
def _looks_like_name(value: str) -> bool:
    if not value or len(value) < 2:
        return False
    if re.search(r"\d", value):
        return False
    letters = [c for c in value if c.isalpha()]
    return len(letters) >= 2 and len(letters) / max(1, len(value)) >= 0.6


def _mrz_page(doc: OcrDocument) -> int | None:
    """Return the page that contains the machine-readable zone (any format)."""
    for page in doc.pages:
        if find_mrz_lines(page.text):
            return page.page_number
    return None


# ---------------------------------------------------------------------------
# Confidence
# ---------------------------------------------------------------------------
def compute_confidence(
    value: str | None,
    *,
    evidence_confidence: float,
    doc_confidence: float,
    method: str = "ocr",
    format_ok: bool = True,
    field_name: str = "",
) -> int:
    """Blend OCR confidence with structural checks into a 0-99 score."""
    if not value:
        return 0
    if method == "mrz":
        return 95
    if method == "manual":
        return 99

    base = evidence_confidence if evidence_confidence else doc_confidence * 0.75
    if base <= 0:
        base = 45.0

    score = float(base)
    if not format_ok:
        score -= 30

    value_str = str(value).strip()
    if len(value_str) <= 2:
        score -= 20
    if len(value_str) > 120:
        score -= 10
    if field_name and re.search(r"name", field_name, re.I) and not _looks_like_name(value_str):
        score -= 20
    if re.search(r"[�\uFFFD]", value_str):
        score -= 10
    if method == "derived":
        score -= 5

    return max(0, min(99, int(round(score))))


def _status_for(value: str | None, confidence: int, format_status: str) -> str:
    if not value or not str(value).strip():
        return STATUS_MISSING
    if format_status == STATUS_REVIEW:
        return STATUS_REVIEW
    if confidence < REVIEW_CONFIDENCE:
        return STATUS_REVIEW
    return STATUS_EXTRACTED


# ---------------------------------------------------------------------------
# Standard (schema) fields
# ---------------------------------------------------------------------------


def _mrz_fields_for(doc: OcrDocument) -> dict[str, Any] | None:
    return parse_mrz(doc.text)


def extract_standard_fields(
    doc: OcrDocument,
    doc_type: str,
    schema: list[dict],
    *,
    schema_available: bool = True,
) -> tuple[list[ExtractedField], dict | None]:
    """Extract every schema field applicable to *doc_type*.

    Returns the field list and the parsed MRZ (passport only, may be ``None``).
    """
    results: list[ExtractedField] = []
    mrz = _mrz_fields_for(doc) if doc_type == "passport" else None
    mrz_values: dict[str, str] = {}
    mrz_checks: dict[str, bool] = {}
    mrz_label_conflict: dict[str, str] = {}
    if mrz:
        mrz_checks = mrz.get("checks") or {}
        if mrz.get("surname"):
            mrz_values["Surname / Family Name"] = mrz["surname"]
        if mrz.get("given_names"):
            mrz_values["First Name / Given Name"] = mrz["given_names"]
        if mrz.get("full_name"):
            mrz_values["Full Name"] = mrz["full_name"]
        if mrz.get("date_of_birth"):
            mrz_values["Date of Birth"] = mrz["date_of_birth"]
        if mrz.get("sex"):
            mrz_values["Gender"] = mrz["sex"]
        if mrz.get("passport_number"):
            mrz_values["Passport Number"] = mrz["passport_number"]
        if mrz.get("expiry_date"):
            mrz_values["Passport Expiry Date"] = mrz["expiry_date"]
        if mrz.get("nationality"):
            mrz_values["Nationality"] = mrz["nationality"]

    try:
        selected = choose_fields(schema, doc_type) if schema_available else []
    except Exception as exc:  # unknown document type / malformed schema
        logger.warning("Field selection failed for %s: %s", doc_type, exc)
        selected = []

    if not selected:
        selected = [{"field_name": name, "data_type": "text"}
                    for name in DEFAULT_FIELDS_BY_TYPE.get(doc_type, [])]

    # Resumes rarely match the schema's "Primary Source" values, so ensure the
    # identity fields are always evaluated for them.
    if doc_type == "cv_experience":
        present = {field["field_name"] for field in selected}
        data_types = {"Primary Email": "email", "Primary Phone": "phone"}
        for extra in ("Full Name", "Primary Email", "Primary Phone"):
            if extra not in present:
                selected.append({"field_name": extra,
                                 "data_type": data_types.get(extra, "text")})

    cv_values = cv_field_overrides(doc) if doc_type == "cv_experience" else {}

    seen: set[str] = set()
    for schema_field in selected:
        name = schema_field["field_name"]
        if name in seen:
            continue
        seen.add(name)
        data_type = schema_field.get("data_type") or "text"

        try:
            raw_value = extract_field(doc.text, name)
        except Exception as exc:  # one bad field must not break the document
            logger.warning("Extraction failed for %s: %s", name, exc)
            raw_value = None
        if not raw_value and name in cv_values:
            raw_value = cv_values[name]

        value = _clean_value(name, raw_value)
        method = "ocr"

        # MRZ is authoritative for the identity fields it encodes.
        mrz_value = mrz_values.get(name)
        if mrz_value:
            if not value:
                value, method = mrz_value, "mrz"
            else:
                existing = _normalize_for_match(value)
                incoming = _normalize_for_match(mrz_value)
                if existing == incoming:
                    value, method = mrz_value, "mrz"
                else:
                    mrz_label_conflict[name] = value
                    # Keep the MRZ value only when it is check-digit verified.
                    if mrz_checks.get(name.replace(" / Family Name", "")
                                     .replace(" / Given Name", "").lower()):
                        value, method = mrz_value, "mrz"
                    elif name in {"Date of Birth", "Passport Expiry Date", "Gender"}:
                        value, method = mrz_value, "mrz"
                    elif name in {"Full Name", "Surname / Family Name",
                                  "First Name / Given Name"}:
                        # Prefer the longer spelling: MRZ pads often truncate.
                        if len(incoming) > len(existing):
                            value, method = mrz_value, "mrz"

        # Plausibility gates for dates stop garbled OCR from inventing values.
        kind = _date_kind(name)
        if value and kind:
            reference = None
            if kind == "expiry":
                reference = parse_date(
                    mrz_values.get("Date of Birth") or ""
                )
                issue = extract_field(doc.text, "Passport Issue Date")
                if issue:
                    reference = parse_date(issue) or reference
            if not _plausible_date(value, kind, reference):
                logger.info("Rejected implausible %s date for %s", kind, name)
                value = None

        format_ok = True
        if value:
            format_status = validate_value(value, data_type)
            format_ok = format_status != STATUS_REVIEW
        else:
            format_status = STATUS_MISSING
        if not value:
            format_status = STATUS_MISSING

        page, evidence, line_conf = find_evidence(doc, value)
        if page is None and value:
            # Composite values (full names, multi-line addresses) are often
            # split across OCR lines; fall back to their strongest component.
            for token in re.split(r"[\s,]+", value):
                if len(token) < 4:
                    continue
                page, evidence, line_conf = find_evidence(doc, token)
                if page:
                    break
        if page is None and method == "mrz":
            page = _mrz_page(doc)
        confidence = compute_confidence(
            value,
            evidence_confidence=95.0 if method == "mrz" else line_conf,
            doc_confidence=doc.mean_confidence,
            method=method,
            format_ok=format_ok,
            field_name=name,
        )
        status = _status_for(value, confidence, format_status)

        note = None
        if name in mrz_label_conflict:
            note = (f"Printed label OCR read '{mrz_label_conflict[name]}'; "
                    f"MRZ value '{mrz_values.get(name)}' used.")
        if value and method == "mrz" and mrz_checks:
            if any(mrz_checks.get(key) for key in ("date_of_birth", "expiry_date")):
                note = (note + " " if note else "") + "MRZ check digit verified."

        results.append(ExtractedField(
            field_name=name,
            value=value,
            status=status,
            confidence=confidence,
            data_type=str(data_type),
            source_doc=doc.source_name,
            page=page,
            evidence=evidence,
            method=method,
            in_schema=True,
            group=str(schema_field.get("category") or ""),
            note=note,
        ))

    # Country-specific validation notes (e.g. a passport number whose format
    # does not match the issuing country) are surfaced on the standard field.
    if doc_type == "passport" and results:
        parsed = passport_fields.extract_passport_fields(doc.text, mrz)
        notes = parsed.get("notes") or {}
        for item in results:
            key = passport_fields.SCHEMA_FIELD_MAP.get(item.field_name)
            note = notes.get(key) if key else None
            if note:
                item.note = f"{item.note} {note}".strip() if item.note else note
            # Country of birth is only inferred from the issuing state when
            # the document prints a place of birth but no country; say so
            # instead of presenting an inference as a printed value.
            if (item.field_name == "Country of Birth" and item.value
                    and not (parsed.get("values") or {}).get("country_of_birth")):
                derived = ("Derived from the document's issuing country; no "
                           "explicit country-of-birth label was read.")
                item.note = f"{item.note} {derived}".strip() if item.note else derived

    return results, mrz


_RESUME_HEADERS = re.compile(
    r"^(?:curriculum vitae|resume|r[eé]sum[eé]|profile|professional summary|"
    r"personal details|contact|objective)\b",
    re.I,
)


def cv_field_overrides(doc: OcrDocument) -> dict[str, str]:
    """Derive resume header fields from layout, not just labels.

    Resumes rarely use ``Label: value`` pairs for the name and role, so the
    name is taken from the first plausible name line and the role/employer
    from the first experience entry.
    """
    lines = [line.text.strip() for page in doc.pages for line in page.lines
             if line.text.strip()]
    values: dict[str, str] = {}

    match = _EMAIL_RE.search(doc.text)
    if match:
        values["Primary Email"] = match.group(0)
    match = _PHONE_RE.search(doc.text)
    if match:
        values["Primary Phone"] = match.group(1)

    for line in lines[:12]:
        if _RESUME_HEADERS.match(line):
            continue
        if re.fullmatch(r"[A-Z][A-Za-z.'-]*(?: [A-Z][A-Za-z.'-]*){1,3}", line):
            values["Full Name"] = line
            break

    for line in lines:
        labelled = re.match(
            r"(?:current (?:job title|position|designation)|designation|"
            r"job title|role)\s*[:\-\u2013]\s*(.+)", line, re.I)
        if labelled:
            values["Current Job Title"] = labelled.group(1).strip()
            break

    # "Software Engineer, Acme Technologies, Bengaluru 2020 - 2022"
    for line in lines:
        parts = [part.strip() for part in line.split(",")]
        if len(parts) >= 2 and re.search(r"\b(?:19|20)\d{2}\b", line):
            title, employer = parts[0], parts[1]
            if (2 <= len(title.split()) <= 6
                    and 1 <= len(employer.split()) <= 5
                    and not re.search(r"\b(?:university|college|school|board)\b",
                                      employer, re.I)):
                values.setdefault("Current Job Title", title)
                values.setdefault("Employer Name", employer)
                break

    return values


DEFAULT_FIELDS_BY_TYPE: dict[str, list[str]] = {
    "passport": [
        "Full Name", "First Name / Given Name", "Surname / Family Name",
        "Date of Birth", "Gender", "Nationality", "Country of Birth",
        "City of Birth", "Passport Number", "Passport Issue Date",
        "Passport Expiry Date", "Passport Issue Country", "Passport Issue Place",
    ],
    "degree_transcript": [
        "Bachelor's University", "Bachelor's Degree", "Bachelor's Specialization",
        "Bachelor's CGPA", "Bachelor's Completion Date", "Grading Scale",
        "Total Credits",
    ],
    "consolidated_marksheet": ["Semester / Year", "Semester GPA"],
    "semester_marksheet": ["Semester / Year", "Semester GPA"],
    "cv_experience": ["Full Name", "Primary Phone", "Primary Email",
                      "Current Job Title", "Employer Name"],
}


# ---------------------------------------------------------------------------
# Additional (non-schema) fields
# ---------------------------------------------------------------------------
_KV_LINE = re.compile(
    r"^\s*([A-Z][A-Za-z][A-Za-z0-9 /'.()&#-]{2,38}?)\s*[:\u2013\u2014-]\s*"
    r"([A-Za-z0-9][^\n]{1,140})$"
)


def _is_useful_key(key: str) -> bool:
    cleaned = key.strip(" .:-")
    if len(cleaned) < 3:
        return False
    if _GENERIC_LABEL_BLOCKLIST.match(cleaned):
        return False
    if not re.search(r"[A-Za-z]{3}", cleaned):
        return False
    if not re.search(r"[aeiouAEIOU]", cleaned):
        return False
    # Reject OCR debris such as "Riptide) Se Jo": dangling punctuation and
    # one/two-letter tokens are never part of a real field label.
    if re.search(r"[)\](}]", cleaned):
        return False
    if any(len(token) <= 2 for token in cleaned.split()):
        return False
    return True


# Canonical names used to de-duplicate additional fields that describe the
# same information under different labels.
# Keys are stored in normalised form (lowercase, no spaces), because
# ``_normalize_for_match`` strips separators before comparing.
_ADDITIONAL_ALIASES = {
    "email": "emailaddress",
    "emailid": "emailaddress",
    "mail": "emailaddress",
    "phone": "phonenumber",
    "mobile": "phonenumber",
    "mobileno": "phonenumber",
    "contactno": "phonenumber",
    "contactnumber": "phonenumber",
    "linkedin": "linkedinprofile",
    "linkedinurl": "linkedinprofile",
    "github": "githubprofile",
    "githuburl": "githubprofile",
    "website": "websiteprofile",
    "portfolio": "websiteprofile",
    "authority": "issuingauthority",
    "issuingauthority": "issuingauthority",
    "issuingoffice": "issuingauthority",
    "personalno": "personalnumber",
    "personalnumber": "personalnumber",
    "personalidentitynumber": "personalnumber",
}


def _additional_key(name: str) -> str:
    normalized = _normalize_for_match(name)
    return _ADDITIONAL_ALIASES.get(normalized, normalized)


_ADDITIONAL_DISPLAY = {
    "emailaddress": "Email Address",
    "phonenumber": "Phone Number",
    "linkedinprofile": "LinkedIn Profile",
    "githubprofile": "GitHub Profile",
    "websiteprofile": "Website / Profile",
    "issuingauthority": "Issuing Authority",
    "personalnumber": "Personal Number",
}


def _add_additional(
    results: list[ExtractedField],
    seen: set[str],
    *,
    name: str,
    value: str | None,
    doc: OcrDocument,
    in_schema: bool,
    group: str,
    data_type: str = "text",
    method: str = "ocr",
    page: int | None = None,
    evidence: str | None = None,
    line_confidence: float | None = None,
    note: str | None = None,
) -> None:
    if not value:
        return
    cleaned = _clean_value(name, value)
    if not cleaned:
        return
    key = _additional_key(name)
    if not key or key in seen:
        return
    line_conf = line_confidence or 0.0
    if page is None:
        page, evidence, line_conf = find_evidence(doc, cleaned)
    else:
        evidence = evidence or None
    if page is None:
        # Composite values (addresses, "subject (4 credits)") rarely appear on
        # one OCR line; fall back to the longest component for provenance.
        for token in sorted(re.split(r"[\s,;/()]+", cleaned), key=len, reverse=True):
            if len(token) < 4:
                continue
            page, evidence, line_conf = find_evidence(doc, token)
            if page:
                break
    if page is None and method == "mrz":
        page = _mrz_page(doc)
    # Never surface additional fields lifted from unreadable OCR lines: the
    # risk of presenting noise as data outweighs the extra coverage.
    if method == "ocr" and line_conf and line_conf < ADDITIONAL_MIN_LINE_CONFIDENCE:
        logger.info("Skipped low-confidence additional field %s", name)
        return
    seen.add(key)
    display_name = _ADDITIONAL_DISPLAY.get(key, name)
    format_status = validate_value(cleaned, data_type)
    confidence = compute_confidence(
        cleaned,
        evidence_confidence=95.0 if method == "mrz" else line_conf,
        doc_confidence=doc.mean_confidence,
        method=method,
        format_ok=format_status != STATUS_REVIEW,
        field_name=name,
    )
    results.append(ExtractedField(
        field_name=display_name,
        value=cleaned,
        status=_status_for(cleaned, confidence, format_status),
        confidence=confidence,
        data_type=data_type,
        source_doc=doc.source_name,
        page=page,
        evidence=evidence,
        method=method,
        in_schema=in_schema,
        group=group,
        note=note,
    ))


def extract_additional_fields(
    doc: OcrDocument,
    doc_type: str,
    standard_fields: list[ExtractedField],
    *,
    mrz: dict | None = None,
) -> list[ExtractedField]:
    """Collect everything useful that the Excel schema does not define."""
    results: list[ExtractedField] = []
    seen: set[str] = set()
    captured_values = {
        _normalize_for_match(f.value or "") for f in standard_fields if f.value
    }
    schema_names = {_normalize_for_match(f.field_name) for f in standard_fields}

    # --- Passport: address / parents / spouse (not in the Excel schema) ---
    if doc_type == "passport":
        for display_name, config in EXTENDED_PASSPORT_FIELDS.items():
            extract_as = config.get("extract_as", display_name)
            try:
                value = extract_field(doc.text, extract_as)
            except Exception:
                value = None
            if value:
                value = re.sub(r"\s+", " ", value).strip(" ,;")
            _add_additional(
                results, seen,
                name=display_name, value=value, doc=doc,
                in_schema=False, group=config["group"],
                data_type=config["data_type"],
            )
        file_no = re.search(r"File\s*(?:No\.?|Number)\s*[:\-]?\s*([A-Z0-9]{6,})",
                            doc.text, re.I)
        if file_no:
            _add_additional(results, seen, name="Passport File Number",
                            value=file_no.group(1), doc=doc, in_schema=False,
                            group="Passport (extended)")

        # Country-aware extras: place of birth, issuing authority, passport
        # type, personal number, MRZ format and the like. Fields the Excel
        # schema already defines (or values already captured by a standard
        # field) are skipped, so the two sections never duplicate each other.
        parsed = passport_fields.extract_passport_fields(doc.text, mrz)
        for display, extra_value, group, source, note in \
                passport_fields.extended_field_candidates(parsed):
            if _normalize_for_match(display) in schema_names:
                continue
            if _normalize_for_match(extra_value) in captured_values:
                continue
            _add_additional(
                results, seen, name=display, value=extra_value, doc=doc,
                in_schema=False, group=group,
                method="mrz" if source == "mrz" else "ocr",
                note=note or None,
            )

    # --- Generic labelled key/value pairs (resumes, transcripts, SOPs) ---
    for page in doc.pages:
        for line in page.lines:
            match = _KV_LINE.match(line.text)
            if not match:
                continue
            key = match.group(1).strip(" .:-")
            # A line often carries several "Label: value" segments; keep the
            # first one so values do not bleed into each other.
            value = match.group(2).split("|")[0].strip()
            if not _is_useful_key(key):
                continue
            if len(value) < 3 or value.lower() in {"if", "and", "na", "nil", "yes", "no"}:
                continue
            if _normalize_for_match(key) in schema_names:
                continue
            if _normalize_for_match(value) in captured_values:
                continue
            if len(value) < 2 or value.isupper() and len(value) < 4:
                continue
            # A value that is itself a label ("Mother", "Date of Issue") is a
            # parsing artefact, not additional information.
            if _GENERIC_LABEL_BLOCKLIST.match(value.strip(" .,:;")):
                continue
            _add_additional(results, seen, name=key.title(), value=value,
                            doc=doc, in_schema=False, group="Other details")

    # --- Contact details and links (common on resumes / applications) ---
    for email in dict.fromkeys(_EMAIL_RE.findall(doc.text)):
        if _normalize_for_match(email) not in captured_values:
            _add_additional(results, seen, name="Email Address", value=email,
                            doc=doc, in_schema=False, group="Contact",
                            data_type="email")
        break  # one primary email is enough; alternates stay in the OCR text
    for phone in dict.fromkeys(_PHONE_RE.findall(doc.text)):
        if _normalize_for_match(phone) not in captured_values:
            _add_additional(results, seen, name="Phone Number", value=phone,
                            doc=doc, in_schema=False, group="Contact",
                            data_type="phone")
    for url in list(dict.fromkeys(_URL_RE.findall(doc.text)))[:3]:
        label = "LinkedIn Profile" if "linkedin" in url.lower() else "Website / Profile"
        _add_additional(results, seen, name=label, value=url.rstrip(".,);"),
                        doc=doc, in_schema=False, group="Contact")

    # --- Academic extras: semester performance and subject table ---
    if doc_type in _SUBJECT_DOC_TYPES:
        marksheet = extract_consolidated_marksheet(doc.text)
        semesters = marksheet.get("semesters") or []
        for semester in semesters[:MAX_TABLE_SEMESTERS]:
            label = str(semester.get("semester") or "?").strip()
            sgpa = str(semester.get("sgpa") or "NA")
            if sgpa and sgpa != "NA":
                _add_additional(
                    results, seen, name=f"Semester {label} SGPA", value=sgpa,
                    doc=doc, in_schema=False, group="Academic details",
                    data_type="number",
                )
        # Every subject row is a separate additional field, keeping semester
        # grouping, marks, credits, grade and result without truncating the
        # subject name. The parser is header-driven; see subject_extraction.
        records = subject_extraction.extract_subjects(
            doc.text, pages=doc.pages, doc_type=doc_type
        )
        subject_count = 0
        per_semester: dict[str, int] = {}
        for record in records:
            if subject_count >= MAX_TABLE_SUBJECTS:
                logger.info("Subject cap (%d) reached; remaining rows kept in "
                            "the subject table export", MAX_TABLE_SUBJECTS)
                break
            semester_key = record.semester or ""
            per_semester[semester_key] = per_semester.get(semester_key, 0) + 1
            display = subject_extraction.subject_field_name(
                record, per_semester[semester_key]
            )
            _add_additional(
                results, seen, name=display,
                value=subject_extraction.subject_field_value(record),
                doc=doc, in_schema=False,
                group=(f"Semester {record.semester}" if record.semester
                       else "Subject details"),
                page=record.page, evidence=record.raw_line,
                line_confidence=record.confidence,
            )
            subject_count += 1
        if not semesters:
            # Documents without semester headers still expose any SGPA lines.
            for index, match in enumerate(re.finditer(
                    r"\bSGPA\b\s*[:=\-]?\s*(\d{1,3}(?:\.\d{1,2})?)",
                    doc.text, re.I), 1):
                _add_additional(results, seen, name=f"SGPA (record {index})",
                                value=match.group(1), doc=doc, in_schema=False,
                                group="Academic details", data_type="number")
        for label in ("Registration No", "Roll No", "Enrolment No",
                      "Enrollment No", "Student ID", "Registration Number"):
            # Stay on the label's own line and require a digit: without both
            # guards, "Roll No.\nMother's Name" yields "Mother" as an ID.
            match = re.search(
                rf"{label}[ \t]*[:.\-]?[ \t]*(?=[A-Za-z0-9/]*\d)([A-Za-z0-9/]{{4,20}})",
                doc.text, re.I)
            if match:
                _add_additional(results, seen, name=label,
                                value=match.group(1), doc=doc, in_schema=False,
                                group="Academic details")
                break

    # --- Resume extras: skills, certifications, projects ---
    if doc_type == "cv_experience":
        skills = re.search(r"(?:TECHNICAL\s+)?SKILLS?\s*[:\-]\s*(.+)", doc.text, re.I)
        if skills:
            _add_additional(results, seen, name="Skills", value=skills.group(1),
                            doc=doc, in_schema=False, group="Professional profile")
        for label in ("LinkedIn", "GitHub", "Portfolio"):
            match = re.search(rf"{label}\s*[:\-]?\s*(\S+)", doc.text, re.I)
            if match:
                _add_additional(results, seen, name=label, value=match.group(1),
                                doc=doc, in_schema=False, group="Contact")

    return results


# ---------------------------------------------------------------------------
# Consistency checks
# ---------------------------------------------------------------------------
def _values_equivalent(field_name: str, a: str, b: str) -> bool:
    """True when two values for the same field are consistent."""
    if not a or not b:
        return False
    left, right = a.strip(), b.strip()
    if left.lower() == right.lower():
        return True
    if re.sub(r"\s+", "", left.lower()) == re.sub(r"\s+", "", right.lower()):
        return True
    # Dates compare after parsing (handles 01/02/2020 vs 1-2-2020).
    date_a, date_b = parse_date(left), parse_date(right)
    if date_a and date_b:
        return date_a == date_b
    if re.search(r"name", field_name, re.I):
        return compare_passport_name(left, right)["status"] in ("MATCH", "PARTIAL_MATCH")
    return left.lower() in right.lower() or right.lower() in left.lower()


def find_cross_document_discrepancies(
    per_document: dict[str, list[ExtractedField]],
) -> list[dict]:
    """Flag schema fields whose values differ between documents."""
    grouped: dict[str, list[ExtractedField]] = {}
    for fields in per_document.values():
        for item in fields:
            if item.value and item.in_schema:
                grouped.setdefault(item.field_name, []).append(item)

    discrepancies: list[dict] = []
    for field_name, items in grouped.items():
        baseline = items[0]
        for other in items[1:]:
            if other.source_doc == baseline.source_doc:
                # Same document: compare only if values differ meaningfully.
                if _values_equivalent(field_name, baseline.value or "", other.value or ""):
                    continue
            if _values_equivalent(field_name, baseline.value or "", other.value or ""):
                continue
            discrepancies.append({
                "field_name": field_name,
                "values": [
                    {"value": baseline.value, "source_doc": baseline.source_doc,
                     "page": baseline.page, "confidence": baseline.confidence},
                    {"value": other.value, "source_doc": other.source_doc,
                     "page": other.page, "confidence": other.confidence},
                ],
                "severity": "high" if field_name in {
                    "Date of Birth", "Passport Number", "Full Name",
                    "Surname / Family Name", "First Name / Given Name",
                } else "medium",
                "message": (
                    f"{field_name} differs across documents: "
                    f"'{baseline.value}' ({baseline.source_doc}) vs "
                    f"'{other.value}' ({other.source_doc}). Manual verification required."
                ),
            })
    return discrepancies


def validate_document_fields(fields: Iterable[ExtractedField]) -> list[dict]:
    """Field-level and cross-field validation messages."""
    issues: list[dict] = []
    by_name = {f.field_name: f for f in fields if f.value}

    for item in fields:
        if not item.value:
            continue
        if item.status == STATUS_REVIEW and item.method != "mrz":
            issues.append({
                "level": "warning",
                "field": item.field_name,
                "message": (f"Low confidence ({item.confidence}%) — verify against "
                            f"the source document."),
                "source_doc": item.source_doc,
            })

    today = date.today()
    for item in fields:
        if not item.value or "date" not in item.field_name.lower():
            continue
        if item.field_name in {"Date of Birth", "Passport Expiry Date",
                               "Passport Issue Date"}:
            continue
        parsed = parse_date(item.value)
        if parsed and parsed > today:
            issues.append({
                "level": "warning",
                "field": item.field_name,
                "message": "Document date is in the future; verify the source.",
                "source_doc": item.source_doc,
            })

    dob = parse_date(by_name.get("Date of Birth").value) if by_name.get("Date of Birth") else None
    issue = parse_date(by_name.get("Passport Issue Date").value) \
        if by_name.get("Passport Issue Date") else None
    expiry = parse_date(by_name.get("Passport Expiry Date").value) \
        if by_name.get("Passport Expiry Date") else None

    if issue and expiry and issue >= expiry:
        issues.append({
            "level": "error",
            "field": "Passport Issue Date",
            "message": "Passport issue date is not before the expiry date.",
            "source_doc": by_name["Passport Issue Date"].source_doc,
        })
    if dob and issue and dob >= issue:
        issues.append({
            "level": "error",
            "field": "Date of Birth",
            "message": "Date of birth is not before the passport issue date.",
            "source_doc": by_name["Date of Birth"].source_doc,
        })
    if dob and expiry:
        age_at_expiry = expiry.year - dob.year
        if not 5 <= age_at_expiry <= 100:
            issues.append({
                "level": "warning",
                "field": "Passport Expiry Date",
                "message": "Expiry date implies an implausible holder age; verify.",
                "source_doc": by_name["Passport Expiry Date"].source_doc,
            })
    return issues


# ---------------------------------------------------------------------------
# Consolidation
# ---------------------------------------------------------------------------
def consolidate(
    documents: list[dict],
    *,
    comparison_name: str = "",
    manual_edits: dict[str, str] | None = None,
    manual_entries: list[dict] | None = None,
) -> dict:
    """Merge per-document results into one student record.

    ``documents`` entries must contain ``file_name``, ``doc_type``,
    ``fields`` (list[ExtractedField]) and ``additional_fields``.

    ``manual_entries`` are explicit user-entered values, each bound to one
    document (``{"document", "field_name", "value", "in_schema"}``). They are
    distinct from ``manual_edits`` (inline corrections of an OCR value): an
    entry may add a field the OCR never found, including a custom field name.
    """
    edits = manual_edits or {}
    entries = manual_entries or []
    document_meta = {d.get("file_name"): d for d in documents}
    standard_by_name: dict[str, dict] = {}
    standard_order: list[str] = []
    additional: list[dict] = []
    discrepancies: list[dict] = []
    validation: list[dict] = []
    per_doc_for_diff: dict[str, list[ExtractedField]] = {}

    for document in documents:
        file_name = document.get("file_name", "")
        fields: list[ExtractedField] = document.get("fields") or []
        per_doc_for_diff[file_name] = fields
        validation.extend({**issue, "source_doc": issue.get("source_doc", file_name)}
                          for issue in validate_document_fields(fields))

        for item in fields:
            value = item.value
            status = item.status
            confidence = item.confidence
            method = item.method
            edit_key = f"{file_name}::{item.field_name}"
            edited = edits.get(edit_key)
            if edited is not None and str(edited).strip():
                status, confidence, method = "MANUAL", 99, "manual"
                value = str(edited).strip()

            entry = {
                "field_name": item.field_name,
                "value": value,
                "status": status,
                "confidence": confidence,
                "data_type": item.data_type,
                "in_schema": item.in_schema,
                "group": item.group,
                "method": method,
                "manually_edited": method == "manual",
                "original_ocr_value": item.original_ocr_value,
                "source_doc": item.source_doc,
                "page": item.page,
                "evidence": item.evidence,
                "note": item.note,
            }
            if value:
                if item.field_name not in standard_by_name:
                    standard_by_name[item.field_name] = {
                        "field_name": item.field_name,
                        "value": value,
                        "status": status,
                        "confidence": confidence,
                        "data_type": item.data_type,
                        "group": item.group,
                        "manually_edited": entry["manually_edited"],
                        "sources": [{
                            "source_doc": item.source_doc,
                            "page": item.page,
                            "value": item.value,
                            "confidence": item.confidence,
                            "method": item.method,
                        }],
                    }
                    standard_order.append(item.field_name)
                else:
                    existing = standard_by_name[item.field_name]
                    existing["sources"].append({
                        "source_doc": item.source_doc,
                        "page": item.page,
                        "value": item.value,
                        "confidence": item.confidence,
                        "method": item.method,
                    })
                    replace = confidence > existing["confidence"] \
                        and not existing["manually_edited"]
                    # Identity fields come from the passport/MRZ; a resume or
                    # marksheet OCR value must not overwrite them just because
                    # it scored a higher confidence.
                    if replace and item.field_name in _IDENTITY_FIELDS:
                        existing_is_passport = any(
                            (document_meta.get(src.get("source_doc")) or {}).get("doc_type")
                            == "passport"
                            for src in existing["sources"]
                        )
                        new_is_passport = (
                            (document_meta.get(item.source_doc) or {}).get("doc_type")
                            == "passport"
                        )
                        if existing_is_passport and not new_is_passport:
                            replace = False
                    if replace:
                        existing.update({
                            "value": value,
                            "status": status,
                            "confidence": confidence,
                            "manually_edited": entry["manually_edited"],
                        })
            elif item.field_name not in standard_by_name:
                standard_by_name[item.field_name] = {
                    "field_name": item.field_name,
                    "value": None,
                    "status": STATUS_MISSING,
                    "confidence": 0,
                    "data_type": item.data_type,
                    "group": item.group,
                    "manually_edited": False,
                    "sources": [],
                }
                standard_order.append(item.field_name)

        for item in document.get("additional_fields") or []:
            edit_key = f"{file_name}::additional::{item.field_name}"
            value = edits.get(edit_key, item.value)
            manually_edited = edit_key in edits and bool(str(edits[edit_key]).strip())
            additional.append({
                "field_name": item.field_name,
                "value": str(value).strip() if value else value,
                "status": "MANUAL" if manually_edited else item.status,
                "confidence": 99 if manually_edited else item.confidence,
                "group": item.group,
                "source_doc": item.source_doc,
                "page": item.page,
                "evidence": item.evidence,
                "in_schema": False,
                "manually_edited": manually_edited,
                "original_ocr_value": item.original_ocr_value,
            })

    # Explicit manual entries: bound to one document, marked MANUAL and kept
    # separate from OCR provenance. They may fill a missing schema field or
    # add a custom-named field outside the schema.
    applied_entries: list[dict] = []
    for entry in entries:
        file_name = str(entry.get("document") or "").strip()
        field_name = str(entry.get("field_name") or "").strip()
        raw_value = entry.get("value")
        if not field_name or raw_value is None or not str(raw_value).strip():
            continue
        value = str(raw_value).strip()
        in_schema = bool(entry.get("in_schema", True))
        source = file_name or "Manual entry"
        group = str(entry.get("group") or "Manual entry")
        meta = document_meta.get(file_name) or {}
        applied_entries.append({
            "document": file_name,
            "doc_type": meta.get("doc_type"),
            "field_name": field_name,
            "value": value,
            "in_schema": in_schema,
            "group": group,
        })

        if in_schema:
            if field_name in standard_by_name:
                existing = standard_by_name[field_name]
                existing.update({
                    "value": value,
                    "status": "MANUAL",
                    "confidence": 99,
                    "manually_edited": True,
                })
                if not any(s.get("method") == "manual"
                           and s.get("source_doc") == source
                           for s in existing["sources"]):
                    existing["sources"].append({
                        "source_doc": source,
                        "page": None,
                        "value": value,
                        "confidence": 99,
                        "method": "manual",
                    })
            else:
                standard_by_name[field_name] = {
                    "field_name": field_name,
                    "value": value,
                    "status": "MANUAL",
                    "confidence": 99,
                    "data_type": str(entry.get("data_type") or "text"),
                    "group": group,
                    "manually_edited": True,
                    "sources": [{
                        "source_doc": source,
                        "page": None,
                        "value": value,
                        "confidence": 99,
                        "method": "manual",
                    }],
                }
                standard_order.append(field_name)
        else:
            existing_extra = next(
                (item for item in additional
                 if item["field_name"].strip().lower() == field_name.lower()
                 and item.get("source_doc") == source),
                None,
            )
            payload = {
                "field_name": field_name,
                "value": value,
                "status": "MANUAL",
                "confidence": 99,
                "group": group,
                "source_doc": source,
                "page": None,
                "evidence": "Entered manually",
                "in_schema": False,
                "manually_edited": True,
                "original_ocr_value": None,
            }
            if existing_extra is not None:
                existing_extra.update(payload)
            else:
                additional.append(payload)

    discrepancies = find_cross_document_discrepancies(per_doc_for_diff)

    # Passport name-match status is cross-document by nature: compare against
    # the name read from the passport, never a resume/marksheet override.
    passport_name = None
    if comparison_name:
        full_name = standard_by_name.get("Full Name") or {}
        passport_sources = [
            src for src in full_name.get("sources", [])
            if (document_meta.get(src.get("source_doc")) or {}).get("doc_type")
            == "passport" and src.get("value")
        ]
        if full_name.get("manually_edited") or not passport_sources:
            passport_name = full_name.get("value")
        else:
            passport_name = passport_sources[0].get("value")
    name_match = compare_passport_name(passport_name or "", comparison_name) \
        if comparison_name else None

    standard_fields = [standard_by_name[name] for name in standard_order]
    for item in standard_fields:
        item["status"] = (item["status"] if item["value"] else STATUS_MISSING)
        if item["value"] is None:
            item["confidence"] = 0

    total_standard = len(standard_fields)
    extracted = sum(1 for f in standard_fields if f["value"])
    review = sum(1 for f in standard_fields
                 if f["value"] and (f["status"] == STATUS_REVIEW
                                    or f["confidence"] < REVIEW_CONFIDENCE))
    manual = sum(1 for f in standard_fields if f["manually_edited"]) + \
        sum(1 for f in additional if f["manually_edited"])

    subject_records: list[dict] = []
    for document in documents:
        for subject in document.get("subjects") or []:
            entry = dict(subject) if isinstance(subject, dict) else {}
            if not entry:
                continue
            entry.setdefault("source_doc", document.get("file_name"))
            subject_records.append(entry)

    return {
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "documents_processed": len(documents),
        "comparison_name": comparison_name or None,
        "passport_name_match": name_match,
        "standard_fields": standard_fields,
        "additional_fields": additional,
        "subjects": subject_records,
        "manual_entries": applied_entries,
        "discrepancies": discrepancies,
        "validation_issues": validation,
        "summary": {
            "standard_fields_total": total_standard,
            "standard_fields_extracted": extracted,
            "standard_fields_missing": total_standard - extracted,
            "standard_fields_needs_review": review,
            "additional_fields_count": len(additional),
            "subjects_extracted": len(subject_records),
            "manually_edited": manual,
            "documents_with_errors": sum(1 for d in documents if d.get("error")),
        },
        "documents": [
            {
                "file_name": d.get("file_name"),
                "doc_type": d.get("doc_type"),
                "page_count": d.get("page_count"),
                "mean_confidence": d.get("mean_confidence"),
                "cached": d.get("cached", False),
                "elapsed_s": d.get("elapsed_s"),
                "error": d.get("error"),
            }
            for d in documents
        ],
    }


# ---------------------------------------------------------------------------
# Exports
# ---------------------------------------------------------------------------
_SENSITIVE_FIELDS = {
    "Passport Number", "Date of Birth", "Passport Expiry Date",
    "Passport Issue Date", "Current Address", "Permanent Address",
    "Passport Address", "Father's Full Name", "Mother's Full Name",
    "Spouse Full Name", "Father's Name", "Mother's Name", "Spouse Name",
    "Phone Number", "Primary Phone", "Email Address", "Primary Email",
    "Personal Number", "MRZ Optional Data",
}


def is_sensitive(field_name: str) -> bool:
    return field_name in _SENSITIVE_FIELDS


def redact(field_name: str, value: Any) -> Any:
    if value and is_sensitive(field_name):
        return "***REDACTED***"
    return value


def build_csv_rows(record: dict, *, redact_sensitive: bool = True) -> list[dict]:
    """Flatten a consolidated record to CSV rows (one row per field)."""
    rows: list[dict] = []
    for item in record.get("standard_fields", []):
        value = item.get("value") or "NA"
        rows.append({
            "section": "standard",
            "field_name": item["field_name"],
            "value": redact(item["field_name"], value) if redact_sensitive else value,
            "status": item.get("status", "missing"),
            "confidence": item.get("confidence", 0),
            "source_doc": item.get("source_doc") or ", ".join(
                s["source_doc"] for s in item.get("sources", []) if s.get("source_doc")),
            "page": ", ".join(str(s["page"]) for s in item.get("sources", [])
                              if s.get("page")),
            "manually_edited": item.get("manually_edited", False),
        })
    for item in record.get("additional_fields", []):
        value = item.get("value") or "NA"
        rows.append({
            "section": "additional",
            "field_name": item["field_name"],
            "value": redact(item["field_name"], value) if redact_sensitive else value,
            "status": item.get("status", "extracted"),
            "confidence": item.get("confidence", 0),
            "source_doc": item.get("source_doc", ""),
            "page": item.get("page") or "",
            "manually_edited": item.get("manually_edited", False),
        })
    return rows


def rows_to_csv(rows: list[dict]) -> str:
    buffer = io.StringIO()
    if not rows:
        return ""
    writer = csv.DictWriter(buffer, fieldnames=list(rows[0].keys()))
    writer.writeheader()
    writer.writerows(rows)
    return buffer.getvalue()


def analyze_document(
    doc: OcrDocument,
    schema: list[dict],
    *,
    schema_available: bool = True,
    forced_type: str | None = None,
) -> dict:
    """Full analysis of one OCR'd document: classification + fields."""
    classification = classify_document_with_scores(doc.text)
    doc_type = forced_type or classification["classified_as"]

    # Unknown documents still get a transcript / marksheet heuristic check.
    if not doc_type:
        doc_type = _heuristic_doc_type(doc.text)

    fields: list[ExtractedField] = []
    additional: list[ExtractedField] = []
    subjects: list[dict] = []
    mrz = None
    if doc_type:
        fields, mrz = extract_standard_fields(
            doc, doc_type, schema, schema_available=schema_available
        )
        additional = extract_additional_fields(doc, doc_type, fields, mrz=mrz)
        if doc_type in _SUBJECT_DOC_TYPES:
            subjects = [record.to_dict() for record in
                        subject_extraction.extract_subjects(
                            doc.text, pages=doc.pages, doc_type=doc_type)]

    return {
        "file_name": doc.source_name,
        "doc_type": doc_type or "unclassified",
        "classification": classification,
        "page_count": doc.page_count,
        "mean_confidence": doc.mean_confidence,
        "low_confidence_pages": doc.low_confidence_pages,
        "cached": doc.cached,
        "mrz": mrz,
        "fields": fields,
        "additional_fields": additional,
        "subjects": subjects,
        "ocr_pages": [
            {
                "page": page.page_number,
                "method": page.method,
                "confidence": page.confidence,
                "rotation": page.rotation,
                "text": page.text,
            }
            for page in doc.pages
        ],
        "error": None,
    }


_DOC_TYPE_HINTS = {
    "consolidated_marksheet": (r"\bconsolidated\b", r"\bsemester\b"),
    "degree_transcript": (r"\btranscript\b", r"\bdegree\b"),
    "passport": (r"P<IND", r"\bpassport\b"),
    "12th": (r"\bsenior school certificate\b", r"\bclass\s*(?:xii|12)\b"),
    "10th": (r"\bsecondary school\b", r"\bmatriculation\b"),
    "cv_experience": (r"\bcurriculum vitae\b", r"\bwork experience\b"),
}


def _heuristic_doc_type(text: str) -> str | None:
    """Fallback classification for weak-signature documents."""
    for doc_type, patterns in _DOC_TYPE_HINTS.items():
        hits = sum(1 for pattern in patterns if re.search(pattern, text, re.I))
        if hits >= 2:
            return doc_type
    return None
