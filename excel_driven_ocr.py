import argparse
import json
import logging
import re
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pytesseract

# Use the new pymupdf API; fall back to the legacy fitz import if needed.
try:
    import pymupdf as fitz  # preferred: no deprecation warning
except ImportError:
    try:
        import fitz  # legacy name still works but shows a warning
    except ImportError:
        fitz = None

# ── Load all settings from .env via config module ──────────────────────────
from config import (
    NAME_MATCH_THRESHOLD,
    NAME_PARTIAL_THRESHOLD,
    TESSERACT_EXE,
    MASTER_EXCEL,
    OUTPUT_DIR,
)

import passport_fields
from mrz_parser import mrz_to_fields, parse_mrz
from validation import clean_field_value, date_kind, parse_date, plausible_date

logger = logging.getLogger("openbharatocr.excel_ocr")

if Path(TESSERACT_EXE).exists():
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_EXE

DEFAULT_EXCEL = str(MASTER_EXCEL)

DOCUMENTS = {
    "passport": {"sources": {"Passport"}, "categories": {"Personal Information", "Passport"}},
    "10th": {"sources": {"10th marksheet", "10th certificate"}, "categories": {"School Education"}},
    "12th": {"sources": {"12th marksheet", "12th certificate"}, "categories": {"School Education"}},
    "degree_transcript": {"sources": {"Transcript", "Degree certificate"}, "categories": {"Higher Education"}},
    "semester_marksheet": {"sources": {"Semester marksheet"}, "categories": {"Academic Performance"}},
    "consolidated_marksheet": {"sources": {"Consolidated marksheet", "Consolidated mark sheet"}, "categories": {"Academic Performance", "Higher Education"}},
    "english_test": {"sources": {"Test score report"}, "categories": {"English Proficiency"}},
    "standardized_test": {"sources": {"Score report"}, "categories": {"Standardized Tests"}},
    "cv_experience": {"sources": {"CV", "Experience letters", "Experience letter"}, "categories": {"Personal Information", "Professional Profile"}},
    "sop": {"sources": {"SOP"}, "categories": {"Application Documents"}},
    "lor": {"sources": {"LOR"}, "categories": {"Application Documents"}},
}

ALIASES = {
    "Full Name": ["full name", "name of candidate", "name"],
    "First Name / Given Name": ["given name", "given narne", "first name"],
    "Middle Name": ["middle name"],
    "Surname / Family Name": ["surname", "surnarne", "family name"],
    "Date of Birth": ["date of birth", "birth date", "dob"],
    "Gender": ["gender", "sex"],
    "Nationality": ["nationality"],
    "Country of Birth": ["country of birth"],
    "City of Birth": ["place of birth", "city of birth"],
    "Passport Number": ["passport no", "passport number", "passport iio"],
    "Passport Issue Date": ["date of issue", "date of lvsue", "date of vsue", "issue date"],
    "Passport Expiry Date": ["date of expiry", "expiry date", "expiration date"],
    "Passport Issue Country": ["country code", "issuing country"],
    "Passport Issue Place": ["place of issue", "issuing authority"],
    # Extended passport fields
    "Passport Address": ["address", "permanent address", "residential address"],
    "Father's Name": ["father's name", "father name", "name of father", "legal guardian"],
    "Mother's Name": ["mother's name", "mother name", "name of mother"],
    "Spouse Name": ["spouse's name", "spouse name", "name of spouse", "husband", "wife"],
    "Passport Name Match Status": ["passport name match", "name match status"],
    "Primary Phone": ["phone", "mobile", "telephone"],
    "Primary Email": ["email", "e-mail"],
    "Current Address": ["current address", "present address"],
    "Permanent Address": ["permanent address"],
    "10th Board": ["board", "board of secondary education"],
    "10th School Name": ["school name", "name of school"],
    "10th Passing Year": ["year of passing", "passing year"],
    "10th Percentage / CGPA": ["percentage", "cgpa", "grade point average"],
    "12th Board": ["board", "board of higher secondary education"],
    "12th School / College": ["school name", "college name", "name of institution"],
    "12th Passing Year": ["year of passing", "passing year"],
    "12th Stream": ["stream", "subject stream"],
    "12th Percentage / CGPA": ["percentage", "cgpa", "grade point average"],
    "Bachelor\'s University": ["university", "awarding university"],
    "Bachelor\'s College": ["college", "institution"],
    "Bachelor\'s Degree": ["degree", "qualification"],
    "Bachelor\'s Specialization": ["specialization", "specialisation", "major"],
    "Bachelor\'s Start Date": ["start date", "date of admission"],
    "Bachelor\'s Completion Date": ["date of completion", "completion date"],
    "Bachelor\'s Duration": ["duration of course", "course duration"],
    "Bachelor\'s CGPA": ["cgpa", "cumulative grade point average"],
    "Bachelor\'s Percentage": ["percentage", "converted percentage"],
    "Grading Scale": ["grading scale", "maximum cgpa", "maximum grade point"],
    "Total Credits": ["total credits", "credits earned"],
    "Backlogs / Arrears": ["backlogs", "arrears"],
    "Semester / Year": ["semester", "academic year"],
    "Semester GPA": ["semester gpa", "sgpa", "semester grade point average"],
    "Test Type": ["test type", "test name", "ielts", "toefl", "pte", "duolingo"],
    "Test Date": ["test date", "date of test", "test taken"],
    "Overall Score": ["overall score", "overall band score", "total score"],
    "Reading Score": ["reading", "reading score"],
    "Listening Score": ["listening", "listening score"],
    "Speaking Score": ["speaking", "speaking score"],
    "Writing Score": ["writing", "writing score"],
    "Test Report / Candidate Number": ["test report form number", "candidate number", "report number"],
    "Total Score": ["total score", "overall score"],
    "Current Job Title": ["current job title", "current position"],
    "Employer Name": ["employer", "company name", "organization"],
    "Job Title": ["job title", "designation", "position held"],
    "Employment Start Date": ["date of joining", "start date", "from"],
    "Employment End Date": ["last working day", "end date", "to"],
    "Recommender Name": ["recommender name", "recommended by"],
    "Recommender Designation": ["recommender designation", "designation"],
    "Recommender Institution": ["institution", "organization"],
    "Relationship with Student": ["relationship with student", "relationship"],
}


def load_schema(excel_path):
    workbook = openpyxl.load_workbook(excel_path, data_only=True)
    sheet = workbook.active
    headers = [str(cell).strip() if cell is not None else "" for cell in
               next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))]
    required = [
        "Source / Expected Document", "Category", "Field Name",
        "Data Type", "Validation Rule", "Primary Source",
    ]
    missing_headers = [h for h in required if h not in headers]
    if missing_headers:
        raise ValueError(f"Excel is missing required columns: {missing_headers}")
    indexes = {name: headers.index(name) for name in required}
    schema = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        field_name = row[indexes["Field Name"]]
        if not field_name:
            continue
        schema.append({
            "source_expected_document": row[indexes["Source / Expected Document"]],
            "category": row[indexes["Category"]],
            "field_name": str(field_name).strip(),
            "data_type": row[indexes["Data Type"]],
            "validation_rule": row[indexes["Validation Rule"]],
            "primary_source": row[indexes["Primary Source"]],
        })
    return schema


def _ocr_quality_score(text):
    """Rank OCR candidates by readable text, not simply the longest output."""
    if not text or not text.strip():
        return -1.0
    chars = [c for c in text if not c.isspace()]
    if not chars:
        return -1.0
    alpha_num_ratio = sum(c.isalnum() for c in chars) / len(chars)
    words = re.findall(r"[A-Za-z]{3,}", text)
    useful_words = {
        "statement", "certificate", "certify", "school", "secondary",
        "education", "board", "examination", "marks", "marksheet",
        "roll", "number", "name", "date", "birth", "passed", "passing",
        "year", "result", "subject", "total", "grade", "percentage",
        "central", "delhi", "cbse", "icse", "student", "class", "this",
        "has", "achieved", "academic", "performance", "certificate",
    }
    useful_hits = sum(word.lower() in useful_words for word in words)
    long_word_ratio = sum(len(word) >= 4 for word in words) / max(1, len(words))
    return alpha_num_ratio * 4 + long_word_ratio * 2 + min(useful_hits, 15) * 0.25


def get_ocr_text(image_path, doc_stem=None, doc_type=None):
    """OCR a single image via :mod:`ocr_engine` (upscale, deskew, denoise, OSD).

    Kept as a thin wrapper so the existing CLI, batch scripts and tests keep
    working unchanged.
    """
    from ocr_engine import extract_document

    stem = doc_stem or Path(image_path).stem
    hint = "table" if doc_type in {"consolidated_marksheet", "semester_marksheet",
                                  "degree_transcript"} else "auto"
    doc = extract_document(
        image_path,
        source_name=f"{stem}{Path(image_path).suffix}",
        doc_type_hint=hint,
    )
    logger.info("OCR text characters: %d (confidence %.1f)",
                len(doc.text), doc.mean_confidence)
    return doc.text


def get_pdf_text(pdf_path, doc_stem=None, doc_type=None):
    """Extract text from a PDF: embedded text when clean, OCR otherwise.

    Delegates to :func:`ocr_engine.extract_document`, which returns per-page
    provenance and confidence. The combined text keeps the historical
    ``===== PDF PAGE n (...) =====`` separators.
    """
    if fitz is None:
        raise RuntimeError("PDF support requires PyMuPDF: pip install pymupdf")
    from ocr_engine import extract_document

    stem = doc_stem or Path(pdf_path).stem
    hint = "table" if doc_type in {"consolidated_marksheet", "semester_marksheet",
                                  "degree_transcript"} else "auto"
    doc = extract_document(
        pdf_path,
        source_name=f"{stem}.pdf",
        doc_type_hint=hint,
    )
    logger.info("PDF text extracted: %d pages, confidence %.1f",
                doc.page_count, doc.mean_confidence)
    return doc.text


def choose_fields(schema, document_type):
    config = DOCUMENTS[document_type]
    selected = []
    for field in schema:
        source = str(field["primary_source"] or "").strip()
        category = str(field["category"] or "").strip()
        if source in config["sources"] and category in config["categories"]:
            selected.append(field)
    return selected


def _next_nonempty_line(lines, idx):
    """Return the next non-empty line after idx, or None."""
    for i in range(idx + 1, min(idx + 4, len(lines))):
        if lines[i].strip():
            return lines[i].strip()
    return None


def _multiline_label_value(lines, aliases):
    """Label appears alone on a line; value follows on the next non-empty line."""
    for idx, line in enumerate(lines):
        line_lower = line.lower()
        for alias in aliases:
            # Allow garbled OCR prefix characters before the English label.
            if re.search(r"(^|[\s/\d4])+" + re.escape(alias) + r"\s*$", line_lower):
                val = _next_nonempty_line(lines, idx)
                if val:
                    return val
    return None


def _inline_label_value(lines, aliases):
    """Match label: value or label  value on the same line."""
    for line in lines:
        for alias in aliases:
            pattern = re.compile(
                r"(?<!\w)" + re.escape(alias) + r"\s*(?:[:\-]\s*|\s{2,})(.+?)\s*$", re.I)
            match = pattern.search(line)
            if match:
                value = match.group(1).strip(" :-\t|")
                if value and not re.fullmatch(
                        r"(?:name|board|school|year|percentage|cgpa)", value, re.I):
                    return value
    return None


# ---------------------------------------------------------------------------
# MRZ-aware wrapper
# ---------------------------------------------------------------------------
_MRZ_CACHE: dict[int, dict[str, str]] = {}
_MRZ_AUTHORITATIVE = {
    "Date of Birth", "Gender", "Passport Number", "Passport Expiry Date",
    "Nationality",
    "Passport Issue Country",
}
_NAME_FIELDS = {"Full Name", "Surname / Family Name", "First Name / Given Name"}


def _mrz_fields(text: str) -> dict[str, str]:
    """Return MRZ-derived schema values for *text* (cached per call batch)."""
    key = hash(text)
    if key not in _MRZ_CACHE:
        parsed = parse_mrz(text)
        if len(_MRZ_CACHE) > 8:  # bound memory for batch processing
            _MRZ_CACHE.clear()
        _MRZ_CACHE[key] = mrz_to_fields(parsed) if parsed else {}
    return _MRZ_CACHE[key]


# International passport labels (any country, several languages) are used as
# a fallback only when the India-oriented label parser above found nothing.
_INTL_CACHE: dict[int, dict] = {}


def _intl_passport_fields(text: str) -> dict:
    """Cached country-aware passport parse for *text* (MRZ + multilingual labels)."""
    key = hash(text)
    if key not in _INTL_CACHE:
        if len(_INTL_CACHE) > 8:  # bound memory for batch processing
            _INTL_CACHE.clear()
        _INTL_CACHE[key] = passport_fields.extract_passport_fields(
            text, parse_mrz(text)
        )
    return _INTL_CACHE[key]


def extract_field(text, field_name):
    """Extract a field, preferring verified MRZ data and rejecting
    implausible dates.

    The label-based logic lives in :func:`_extract_field_raw`; this wrapper
    adds the two safety properties the rest of the application relies on:
    values encoded in the passport MRZ win over noisy label OCR, and dates
    that cannot belong to the field are dropped instead of reported.
    """
    raw_value = _extract_field_raw(text, field_name)
    value = clean_field_value(field_name, raw_value)

    mrz_value = _mrz_fields(text).get(field_name)
    if mrz_value:
        if not value:
            value = clean_field_value(field_name, mrz_value)
        else:
            existing = re.sub(r"\W+", "", value.lower())
            incoming = re.sub(r"\W+", "", mrz_value.lower())
            if existing == incoming:
                value = mrz_value
            elif field_name in _MRZ_AUTHORITATIVE:
                value = mrz_value
            elif field_name in _NAME_FIELDS and len(incoming) > len(existing):
                value = mrz_value

    if not value:
        intl_key = passport_fields.SCHEMA_FIELD_MAP.get(field_name)
        if intl_key:
            candidate = (_intl_passport_fields(text).get("values") or {}).get(intl_key)
            if candidate:
                value = clean_field_value(field_name, candidate)

    kind = date_kind(field_name)
    if value and kind:
        reference = None
        if kind == "expiry":
            dob = parse_date(_mrz_fields(text).get("Date of Birth") or "")
            issue = parse_date(
                _normalized_date_string(_extract_field_raw(text, "Passport Issue Date"))
            )
            reference = issue or dob
            if dob and reference and dob > reference:
                reference = dob
        if not plausible_date(value, kind, reference):
            logger.info("Rejected implausible %s for %s", kind, field_name)
            return None

    return value


def _normalized_date_string(value):
    """Normalise an OCR'd date for comparison (returns a parseable string)."""
    if not value:
        return ""
    match = re.search(r"\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})\b", str(value))
    return match.group(1) if match else ""


def _extract_field_raw(text, field_name):
    """Label-based extraction from OCR text (no MRZ, no plausibility gates)."""
    lines = [re.sub(r"\s+", " ", line).strip() for line in text.splitlines()]
    lines = [line for line in lines if line]
    normalized_text = "\n".join(lines)
    aliases = ALIASES.get(field_name, []) or [field_name.lower()]

    # ------------------------------------------------------------------
    # PASSPORT — label on one line, value on the next (OCR garbled labels)
    # ------------------------------------------------------------------
    if field_name == "Surname / Family Name":
        val = _multiline_label_value(lines, ["surnarne", "surname", "family name", "nemes"])
        if val:
            cleaned = re.sub(r"^[^A-Za-z]+", "", val).strip()
            # Strip trailing lowercase OCR noise (e.g. "ANNADURAI ef" -> "ANNADURAI")
            cleaned = re.sub(r"\s+[a-z]{1,4}$", "", cleaned).strip()
            if cleaned and re.match(r"^[A-Z][A-Za-z ]+$", cleaned) and not re.search(r"given|name|passport|republic", cleaned, re.I):
                return cleaned
        for line in lines:
            if re.search(r"P<\s*[A-Z0-9]{3}", line.strip()):
                parts = line.strip().split('<<')
                if len(parts) > 1:
                    surname_part = re.sub(r"^.*?P<\s*[A-Z0-9]{3}", "", parts[0])
                    surname = surname_part.replace('<', ' ').strip()
                    if surname and re.match(r"^[A-Z ]+$", surname):
                        return surname
        return _inline_label_value(lines, aliases)

    if field_name == "First Name / Given Name":
        val = _multiline_label_value(lines, ["given name", "given narne", "given narne(s)", "given name(s)", "geen name", "givon name(s)"])
        if val:
            cleaned = re.sub(r"^[^A-Za-z]+", "", val).strip()
            if cleaned and re.match(r"^[A-Z][A-Za-z ]+$", cleaned) and not re.search(r"surname|nationality|sex|date|passport|republic", cleaned, re.I):
                return cleaned
        for idx, line in enumerate(lines):
            if re.search(r"given name|given narne|geen name|givon name", line, re.I):
                for j in range(idx + 1, min(idx + 4, len(lines))):
                    cand = re.sub(r"^[^A-Za-z]+", "", lines[j].strip()).strip()
                    if cand and re.match(r"^[A-Z][A-Za-z ]+$", cand) and not re.search(r"surname|nationality|sex|date|passport|republic", cand, re.I):
                        return cand
        for line in lines:
            if re.search(r"P<\s*[A-Z0-9]{3}", line.strip()) and '<<' in line:
                parts = line.strip().split('<<')
                if len(parts) > 1:
                    given_part = parts[1].replace('<', ' ')
                    given = re.sub(r"[^A-Z ]", "", given_part).strip()
                    given = re.sub(r"[KC]{2,}$", "", given).strip()
                    given = re.split(r"\s{2,}", given)[0].strip()
                    if given and len(given) >= 2:
                        return given
        return _inline_label_value(lines, aliases)

    if field_name == "Middle Name":
        return _inline_label_value(lines, aliases)

    if field_name == "Full Name":
        surname = extract_field(text, "Surname / Family Name")
        given = extract_field(text, "First Name / Given Name")
        if surname and given:
            return f"{given} {surname}"
        if given:
            return given
        return _inline_label_value(lines, ["full name", "name of candidate"])

    def _normalize_date_str(d_str):
        parts = re.split(r"[/\-]", d_str)
        if len(parts) == 3:
            try:
                day, mon, yr = int(parts[0]), int(parts[1]), int(parts[2])
                if yr < 50:
                    yr += 2000
                elif yr < 100:
                    yr += 1900
                if 1 <= mon <= 12 and 1 <= day <= 31:
                    return f"{day:02d}/{mon:02d}/{yr:04d}"
            except (ValueError, TypeError):
                pass
        return d_str

    def _get_sorted_doc_dates():
        raw_dates = re.findall(r"\b(\d{2}[/\-]\d{2}[/\-]\d{2,4})\b", normalized_text)
        valid = []
        for rd in raw_dates:
            norm = _normalize_date_str(rd)
            if re.match(r"^\d{2}/\d{2}/\d{4}$", norm):
                valid.append(norm)
        seen = set()
        unique = []
        for d in valid:
            if d not in seen:
                seen.add(d)
                unique.append(d)
        unique.sort(key=lambda d: tuple(map(int, reversed(d.split("/")))))
        return unique

    if field_name == "Date of Birth":
        val = _multiline_label_value(lines, ["date of birth", "date of banh", "date of binth", "date cf", "date of bath"])
        if val:
            all_m = re.findall(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", val)
            if all_m:
                return _normalize_date_str(all_m[0])
            m2 = re.search(r"(\d{2})", val)
            if m2 and len(val.strip()) <= 4:
                for line in lines:
                    if re.search(r"\b\d{2}[/\-]\d{2}[/\-]\d{4}\b", line):
                        return _normalize_date_str(re.search(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", line).group(1))
        for line in lines:
            if re.search(r"\bdate of birth\b|date of banh|date cf esch|date of bath", line, re.I):
                m = re.search(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", line)
                if m:
                    return _normalize_date_str(m.group(1))
        for line in lines:
            m = re.search(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\s+[MF]\b", line)
            if m:
                return _normalize_date_str(m.group(1))
        for line in lines:
            m = re.search(r"<\d{1,2}[A-Z]{2,3}(\d{6})\d[MF](\d{6})", line)
            if m:
                date_str = m.group(1)
                try:
                    year = int(date_str[0:2])
                    month = int(date_str[2:4])
                    day = int(date_str[4:6])
                    if 1 <= month <= 12 and 1 <= day <= 31:
                        full_year = 1900 + year if year > 50 else 2000 + year
                        return f"{day:02d}/{month:02d}/{full_year}"
                except:
                    pass
            m2 = re.search(r"(?:IND|[A-Z]{3})[<0-9]?(\d{6})[<0-9]?[MF]", line)
            if m2:
                date_str = m2.group(1)
                try:
                    year = int(date_str[0:2])
                    month = int(date_str[2:4])
                    day = int(date_str[4:6])
                    if 1 <= month <= 12 and 1 <= day <= 31:
                        full_year = 1900 + year if year > 50 else 2000 + year
                        return f"{day:02d}/{month:02d}/{full_year}"
                except:
                    pass
        for line in lines:
            if re.match(r"^[A-Z0-9]\d{7}[<0-9]", line.strip()):
                clean = line.strip()
                if len(clean) >= 20:
                    dob_raw = clean[13:19]
                    dob_digits = dob_raw.translate(str.maketrans("BIOSG", "81056"))
                    dob_digits = re.sub(r"[^0-9]", "0", dob_digits)
                    if len(dob_digits) == 6:
                        try:
                            year = int(dob_digits[0:2])
                            month = int(dob_digits[2:4])
                            day = int(dob_digits[4:6])
                            if 1 <= month <= 12 and 1 <= day <= 31:
                                full_year = 1900 + year if year > 50 else 2000 + year
                                return f"{day:02d}/{month:02d}/{full_year}"
                        except (ValueError, IndexError):
                            pass
        sorted_dates = (_get_sorted_doc_dates() if re.search(r"\bINDIAN\b|\bINDIA\b|<IND", normalized_text, re.I) else [])
        if sorted_dates:
            return sorted_dates[0]
        return None

    if field_name == "City of Birth":
        val = _multiline_label_value(lines, ["place of birth", "city of birth", "place of bath", "mace of barth", "place of binth"])
        if val:
            cleaned = re.sub(r"^[^A-Za-z]+", "", val).strip()
            if cleaned and re.match(r"^[A-Z][A-Za-z, ]+$", cleaned) and not re.search(r"file no|address|date|issue", cleaned, re.I):
                return cleaned
        _CITY_NOISE = re.compile(
            r"INDIAN|REPUBLIC|TYPE|PASSPORT|SEX|NATIONALITY|GIVEN|SURNAME|GENDER|\d{4,}",
            re.I)
        for idx, line in enumerate(lines):
            if re.search(r"\bof\s+birth\b|place\s+of\s+birth|place\s+of\s+bath|mace\s+of\s+barth", line, re.I):
                for j in range(idx + 1, min(idx + 9, len(lines))):
                    candidate = re.sub(r"^[^A-Za-z]+", "", lines[j].strip()).strip()
                    if (candidate
                            and re.match(r"^[A-Z][A-Za-z,. ]+$", candidate)
                            and len(candidate) >= 4
                            and not _CITY_NOISE.search(candidate)):
                        return candidate
        return None

    if field_name == "Country of Birth":
        city = extract_field(text, "City of Birth")
        if city and re.search(r"\bINDIAN\b|\bINDIA\b|\bREPUBLIC OF INDIA\b|<IND", normalized_text, re.I):
            return "India"
        if re.search(r"\bINDIAN\b|\bINDIA\b|\bREPUBLIC OF INDIA\b|<IND", normalized_text, re.I):
            return "India"
        return None

    if field_name == "Nationality":
        if re.search(r"\bHTRI/\s*INDIAN\b|\bINDIAN\b|/INDIAN", normalized_text, re.I):
            return "Indian"
        if re.search(r"\bREPUBLIC OF INDIA\b|<IND", normalized_text, re.I):
            return "Indian"
        return None

    if field_name == "Gender":
        m = re.search(r"\b\d{2}[/\-]\d{2}[/\-]\d{4}\s+([MF])\b", normalized_text)
        if m:
            return "Male" if m.group(1) == "M" else "Female"
        m = re.search(r"\d{6}[<0-9]?([MF])\d{6}", normalized_text)
        if m:
            return "Male" if m.group(1) == "M" else "Female"
        for line in lines:
            m = re.search(r"<\d{1,2}[A-Z]{2,3}\d{6}\d([MF])\d{6}", line)
            if m:
                return "Male" if m.group(1) == "M" else "Female"
            m_ind = re.search(r"(?:IND|[A-Z]{3})[<0-9]?\d{6}[<0-9]?([MF])", line)
            if m_ind:
                return "Male" if m_ind.group(1) == "M" else "Female"
            if re.match(r"^[A-Z0-9]\d{7}", line.strip()):
                m2 = re.search(r"\d+([MF])\d{6}", line)
                if m2:
                    return "Male" if m2.group(1) == "M" else "Female"
                m3 = re.search(r"([MF])", line)
                if m3:
                    return "Male" if m3.group(1) == "M" else "Female"
        for idx, line in enumerate(lines):
            if re.search(r"date of lvsue|date of issue|date of vsue|sex|gender", line, re.I):
                for j in range(idx + 1, min(idx + 4, len(lines))):
                    if re.fullmatch(r"[MFX]", lines[j].strip()):
                        return "Male" if lines[j].strip() == "M" else "Female"
        for line in lines:
            if re.fullmatch(r"[MF]", line.strip()):
                return "Male" if line.strip() == "M" else "Female"
        return None

    if field_name == "Passport Number":
        val = _multiline_label_value(lines, ["passport iio", "passport no", "passport number", "ih9leipassport", "pasapor no"])
        if val:
            m = re.search(r"\b([A-Z]\d{7})\b", val.strip())
            if m:
                return m.group(1)
        for line in lines:
            if re.search(r"\bpassport\b|\bpasapor\b", line, re.I):
                m = re.search(r"\b([A-Z]\d{7})\b", line)
                if m:
                    return m.group(1)
        for line in lines:
            if re.fullmatch(r"[A-Z]\d{7}", line.strip()):
                return line.strip()
        for line in lines:
            m = re.search(r"(?:^|[^A-Z0-9])([A-Z]\d{7})[<0-9]", line.strip())
            if m:
                return m.group(1)
            m2 = re.search(r"^2(\d{7})[<0-9]", line.strip())
            if m2:
                return f"Z{m2.group(1)}"
        return None

    if field_name == "Passport Issue Date":
        val = _multiline_label_value(lines,
            ["date of issue", "date of lvsue", "date of vsue", "issue date", "date of tue"])
        if val:
            all_m = re.findall(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", val)
            if all_m:
                norm = _normalize_date_str(all_m[0])
                if int(norm.split('/')[-1]) <= date.today().year:
                    return norm
            m2 = re.search(r"(\d{2})[/\-](\d{6,8})\b", val)
            if m2:
                day, rest = m2.group(1), m2.group(2)
                if len(rest) >= 6:
                    yr = rest[-4:]
                    mon = rest[:-4][:2]
                    if mon.isdigit() and yr.isdigit() and int(yr) <= date.today().year:
                        return f"{day}/{mon}/{yr}"
        for idx, line in enumerate(lines):
            if re.search(r"date of issue|date of lvsue|date of vsue|date of tue", line, re.I):
                for j in range(idx + 1, min(idx + 4, len(lines))):
                    m = re.search(r"\b(\d{2}[/\-]\d{2}[/\-]\d{2,4})\b", lines[j])
                    if m:
                        norm = _normalize_date_str(m.group(1))
                        if int(norm.split('/')[-1]) <= date.today().year:
                            return norm
        sorted_dates = (_get_sorted_doc_dates() if re.search(r"\bINDIAN\b|\bINDIA\b|<IND", normalized_text, re.I) else [])
        # Filter for dates <= 2026 (Issue Date cannot be in the future)
        past_dates = [d for d in sorted_dates if int(d.split('/')[-1]) <= date.today().year]
        if len(past_dates) >= 2:
            return past_dates[-1]  # Middle/latest past date is Issue Date
        elif past_dates:
            return past_dates[0]
        return None

    if field_name == "Passport Expiry Date":
        # MRZ line 2 expiry is authoritative when present
        for line in lines:
            m = re.search(r"[MF](\d{6})", line)
            if m:
                expiry_str = m.group(1)
                try:
                    year = int(expiry_str[0:2])
                    month = int(expiry_str[2:4])
                    day = int(expiry_str[4:6])
                    if 1 <= month <= 12 and 1 <= day <= 31:
                        full_year = 1900 + year if year > 50 else 2000 + year
                        return f"{day:02d}/{month:02d}/{full_year}"
                except:
                    pass
        val = _multiline_label_value(lines, ["date of expiry", "expiry date", "expiration date", "date of laney", "date of lurary"])
        if val:
            all_m = re.findall(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", val)
            if all_m:
                return _normalize_date_str(all_m[-1])
        for idx, line in enumerate(lines):
            if re.search(r"date of expiry|expiry date|expiration date|date of laney|date of lurary", line, re.I):
                for j in range(idx + 1, min(idx + 4, len(lines))):
                    m = re.search(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", lines[j])
                    if m:
                        return _normalize_date_str(m.group(1))
        sorted_dates = (_get_sorted_doc_dates() if re.search(r"\bINDIAN\b|\bINDIA\b|<IND", normalized_text, re.I) else [])
        future_dates = [d for d in sorted_dates if int(d.split('/')[-1]) > date.today().year]
        if future_dates:
            return future_dates[-1]
        if len(sorted_dates) >= 2:
            return sorted_dates[-1]
        return None

    if field_name == "Passport Issue Country":
        if re.search(r"\bREPUBLIC OF INDIA\b|<IND|\bIND\b|\bINDIA\b", normalized_text, re.I):
            return "India"
        if extract_field(text, "Nationality") == "Indian":
            return "India"
        return None

    if field_name == "Passport Issue Place":
        _PLACE_BLACKLIST = re.compile(
            r"file no|fila no|address|guardian|mother|father|spouse|flat|floor|pin:|india$|page|scanner",
            re.I)
        # OCR alias corrections for city names
        _CITY_ALIASES = {"TVISAYAWADA": "VIJAYAWADA", "VIAYAWADA": "VIJAYAWADA"}
        for idx, line in enumerate(lines):
            if re.search(r"\bplace of issue\b|\bissuing authority\b|pace of hae|placo of lestia", line, re.I):
                val = _next_nonempty_line(lines, idx)
                if val:
                    cleaned = re.sub(r"^[^A-Za-z]+", "", val).strip()
                    cleaned = _CITY_ALIASES.get(cleaned.upper(), cleaned)
                    if cleaned and not _PLACE_BLACKLIST.search(cleaned):
                        return cleaned
        for city in (["DELHI", "VIJAYAWADA", "TVISAYAWADA", "BENGALURU", "HYDERABAD", "MUMBAI", "CHENNAI", "KOLKATA"] if re.search(r"\bINDIAN\b|\bINDIA\b|<IND", normalized_text, re.I) else []):
            if re.search(r"\b" + city + r"\b", normalized_text):
                return _CITY_ALIASES.get(city, city)
        for line in (reversed(lines) if re.search(r"\bINDIAN\b|\bINDIA\b|<IND", normalized_text, re.I) else []):
            stripped = re.sub(r"^[^A-Z]+", "", line.strip())
            if re.fullmatch(r"[A-Z]{4,}(?:[A-Z ,]+)?", stripped) and not _PLACE_BLACKLIST.search(stripped):
                return _CITY_ALIASES.get(stripped, stripped)
        return None

    if field_name == "Passport Address":
        # Look for address block near 'address' label
        _ADDR_LABELS = re.compile(
            r"\b(address|permanent\s+address|residential\s+address)\b", re.I)
        for idx, line in enumerate(lines):
            if _ADDR_LABELS.search(line):
                addr_parts = []
                inline_addr = re.sub(r"^.*?address\s*(?:/\s*[A-Za-z\u00C0-\u024F ]+)?\s*[:\-]\s*", "", line, flags=re.I).strip()
                if inline_addr and inline_addr != line.strip() and re.search(r"[A-Za-z0-9]", inline_addr):
                    addr_parts.append(inline_addr)
                for j in range(idx + 1, min(idx + 5, len(lines))):
                    candidate = lines[j].strip()
                    if candidate and not re.search(r"<<", candidate) and not re.fullmatch(r"[A-Z0-9<]{25,}", candidate) and not re.match(
                            r"^(?:guardian|mother|father|spouse|file|pin:|page|scanner)",
                            candidate, re.I):
                        if re.search(r"[A-Za-z0-9]", candidate):
                            addr_parts.append(candidate)
                        else:
                            break
                if addr_parts:
                    return ", ".join(addr_parts)
        return None

    if field_name in ("Father's Name", "Mother's Name"):
        label_map = {
            "Father's Name": ["father", "father's name", "name of father", "legal guardian"],
            "Mother's Name": ["mother", "mother's name", "name of mother"],
        }
        aliases_local = label_map[field_name]
        val = _multiline_label_value(lines, aliases_local)
        if val:
            cleaned = re.sub(r"^[^A-Za-z]+", "", val).strip()
            if cleaned and re.match(r"^[A-Z][A-Za-z .]+$", cleaned) and not re.search(
                    r"nationality|sex|date|passport|republic|address", cleaned, re.I):
                return cleaned
        return _inline_label_value(lines, aliases_local)

    if field_name == "Spouse Name":
        val = _multiline_label_value(lines, ["spouse", "spouse's name", "spouse name"])
        if val:
            cleaned = re.sub(r"^[^A-Za-z]+", "", val).strip()
            if cleaned and re.match(r"^[A-Z][A-Za-z .]+$", cleaned):
                return cleaned
        return _inline_label_value(lines, ["spouse", "spouse's name", "spouse name"])

    if field_name == "Passport Name Match Status":
        # This field is resolved by the UI layer via compare_passport_name().
        # At extract_field time we cannot perform cross-document comparison,
        # so return None and let the caller handle it.
        return None

    # ------------------------------------------------------------------
    # 12th MARKSHEET — CBSE Senior School Certificate layout
    # ------------------------------------------------------------------
    if field_name == "12th Board":
        if re.search(r"\bCENTRAL BOARD OF SECONDARY EDUCATION\b|\bCBSE\b",
                     normalized_text, re.I):
            return "CBSE"
        if re.search(r"\bCOUNCIL FOR THE INDIAN SCHOOL CERTIFICATE\b|\bISC\b|\bCISCE\b",
                     normalized_text, re.I):
            return "CISCE / ISC"
        if re.search(r"\bSTATE BOARD\b", normalized_text, re.I):
            return "State Board"
        return None

    if field_name == "10th Board":
        if re.search(r"\bCENTRAL BOARD OF SECONDARY EDUCATION\b|\bCBSE\b",
                     normalized_text, re.I):
            return "CBSE"
        if re.search(r"\bCOUNCIL FOR THE INDIAN SCHOOL CERTIFICATE\b|\bICSE\b",
                     normalized_text, re.I):
            return "ICSE"
        if re.search(r"\bCISCE\b", normalized_text, re.I):
            return "CISCE"
        if re.search(r"\bSTATE BOARD\b", normalized_text, re.I):
            return "State Board"
        return None

    if field_name == "12th School / College":
        # CBSE: "School" label line → code line → name line; OR name directly
        for idx, line in enumerate(lines):
            if re.search(r"\bSchool\b", line, re.I) and re.match(r"^\d{4,6}$", line.strip()):
                val = _next_nonempty_line(lines, idx)
                if val and re.search(r"\bSCHOOL\b|\bCOLLEGE\b", val, re.I):
                    return val.strip()
        for line in lines:
            if re.search(r"\bSCHOOL\b", line, re.I) and re.search(
                r"\b(?:BANGALORE|BENGALURU|DELHI|CHENNAI|MUMBAI|HRBR|ROAD|NAGAR|CEN)\b",
                line, re.I
            ):
                cleaned = re.sub(r"^.*?\b\d{4,7}\s*[-:]\s*", "", line)
                cleaned = re.sub(r"^[|:;\-\s]+", "", cleaned).strip(" |:-")
                cleaned = re.sub(r"\s+", " ", cleaned)
                if len(cleaned) >= 6:
                    return cleaned
        return None

    if field_name == "10th School Name":
        for line in lines:
            if re.search(r"\bSCHOOL\b", line, re.I) and re.search(
                r"\b(?:BANGALORE|BENGALURU|DELHI|CHENNAI|MUMBAI|HRBR|ROAD|NAGAR)\b",
                line, re.I
            ):
                cleaned = re.sub(r"^.*?\b\d{4,7}\s*[-:]\s*", "", line)
                cleaned = re.sub(r"^[|:;\-\s]+", "", cleaned).strip(" |:-")
                cleaned = re.sub(r"\s+", " ", cleaned)
                if not cleaned or not re.search(r"\bSCHOOL\b", cleaned, re.I):
                    m2 = re.search(r"([A-Z][A-Z .&\'\-]*\bSCHOOL\b.*)", line, re.I)
                    if m2:
                        cleaned = re.sub(r"\s+", " ", m2.group(1)).strip(" |:-")
                if len(cleaned) >= 6:
                    return cleaned
        for index, line in enumerate(lines):
            if re.search(r"\b(?:school name|name of school)\b", line, re.I):
                cleaned = re.sub(
                    r".*?\b(?:school name|name of school)\b\s*[:\-]?\s*", "",
                    line, flags=re.I).strip(" |:-")
                if len(cleaned) >= 4:
                    return cleaned
                if index + 1 < len(lines) and len(lines[index + 1]) >= 4:
                    return lines[index + 1].strip(" |:-")
        return None

    if field_name == "12th Passing Year":
        for line in lines:
            if re.search(r"SENIOR\s+SCHOOL\s+CERTIFICATE\s+EXAMINATION", line, re.I):
                m = re.search(r"\b(19\d{2}|20\d{2})\b", line)
                if m:
                    return m.group(1)
        for line in lines:
            if re.search(
                r"year of passing|passing year|year of pass|passed in|result declared|date of declaration",
                line, re.I
            ):
                m = re.search(r"\b(19\d{2}|20\d{2})\b", line, re.I)
                if m:
                    return m.group(1)
        return None

    if field_name == "10th Passing Year":
        for line in lines:
            if re.search(r"SECONDARY\s+SCHOOL\s+EXAMINATION", line, re.I):
                m = re.search(r"\b(19\d{2}|20\d{2})\b", line)
                if m:
                    return m.group(1)
        for line in lines:
            if re.search(
                r"year of passing|passing year|year of pass|passed in|result declared|date of declaration",
                line, re.I
            ):
                m = re.search(r"\b(19\d{2}|20\d{2})\b", line, re.I)
                if m:
                    return m.group(1)
        return None

    if field_name == "12th Stream":
        for line in lines:
            if re.search(r"\bstream\b", line, re.I):
                m = re.search(r"\b(science|commerce|arts|humanities)\b", line, re.I)
                if m:
                    return m.group(1).capitalize()
        has_physics = bool(re.search(r"\bPHYSICS\b", normalized_text, re.I))
        has_chem = bool(re.search(r"\bCHEMISTRY\b", normalized_text, re.I))
        has_bio = bool(re.search(r"\bBIOLOGY\b", normalized_text, re.I))
        has_math = bool(re.search(r"\bMATHEMATICS\b|\bMATHS\b", normalized_text, re.I))
        has_acc = bool(re.search(r"\bACCOUNTANCY\b", normalized_text, re.I))
        has_eco = bool(re.search(r"\bECONOMICS\b", normalized_text, re.I))
        if has_physics and has_chem and has_bio:
            return "Science (PCB)"
        if has_physics and has_chem and has_math:
            return "Science (PCM)"
        if has_physics and has_chem:
            return "Science"
        if has_acc or has_eco:
            return "Commerce"
        return None

    if field_name in ("12th Percentage / CGPA", "10th Percentage / CGPA"):
        for line in lines:
            if re.search(
                r"overall percentage|aggregate percentage|percentage\s*[:=]|overall cgpa|"
                r"cumulative grade point average|\bCGPA\s*[:=]",
                line, re.I
            ):
                m = re.search(r"\b\d{1,3}(?:\.\d{1,2})?\s*%?\b", line)
                if m:
                    return m.group(0).strip()
        return None

    # ------------------------------------------------------------------
    # DEGREE TRANSCRIPT — REVA University layout
    # ------------------------------------------------------------------
    if field_name == "Bachelor\'s University":
        full_single = re.sub(r"\s+", " ", normalized_text)
        m = re.search(r"\b(REVA\s+UNIVERSITY)\b", full_single, re.I)
        if m:
            return m.group(1).title()
        for idx, line in enumerate(lines):
            if re.search(r"\bUNIVERSITY\b", line, re.I):
                if idx > 0 and 1 <= len(lines[idx - 1].split()) <= 4:
                    candidate = f"{lines[idx-1].strip()} {line.strip()}"
                    return re.sub(r"\s+", " ", candidate).strip()
                return line.strip()
        return None

    if field_name == "Bachelor\'s College":
        return extract_field(text, "Bachelor\'s University")

    if field_name == "Bachelor\'s Degree":
        for line in lines:
            m = re.search(r"Degree\s*:\s*(.+)", line, re.I)
            if m:
                degree_val = m.group(1).strip()
                idx = lines.index(line)
                if idx + 1 < len(lines):
                    next_line = lines[idx + 1].strip()
                    if next_line and not re.search(r"^\d+$|^Sem$|^Course", next_line, re.I):
                        if not re.match(r"^[A-Z0-9]{1,3}$", next_line):
                            degree_val = degree_val.rstrip() + " " + next_line
                return re.sub(r"\s+", " ", degree_val).strip()
        return None

    if field_name == "Bachelor\'s Specialization":
        degree_val = extract_field(text, "Bachelor\'s Degree")
        if degree_val:
            m = re.search(r"\(([^)]+)\)", degree_val)
            if m:
                return m.group(1).strip()
        return None

    if field_name == "Bachelor\'s CGPA":
        m = re.search(
            r"Cumulative\s+Grade\s+Point\s+Average\s*[:\-]\s*(\d+(?:\.\d+)?)",
            normalized_text, re.I)
        if m:
            return m.group(1)
        for idx, line in enumerate(lines):
            if re.search(r"Cumulative\s+Grade\s+Point\s+Average", line, re.I):
                val_line = _next_nonempty_line(lines, idx)
                if val_line:
                    m2 = re.search(r"(\d+(?:\.\d+)?)", val_line)
                    if m2:
                        return m2.group(1)
        return None

    if field_name == "Grading Scale":
        if re.search(r"\bGrade\s+Points\b", normalized_text, re.I):
            cgpa = extract_field(text, "Bachelor\'s CGPA")
            if cgpa:
                try:
                    if float(cgpa) <= 10:
                        return "10-point scale"
                except ValueError:
                    pass
        return None

    if field_name == "Total Credits":
        m = re.search(r"Total\s+Credits\s+Earned\s*[:\-]?\s*(\d+)", normalized_text, re.I)
        if m:
            return m.group(1)
        return None

    if field_name == "Bachelor\'s Completion Date":
        m = re.search(r"Date\s*[:\-]\s*(\d{1,2}\s+[A-Za-z]+\s+\d{4})",
                      normalized_text, re.I)
        if m:
            return m.group(1).strip()
        return None

    if field_name in ("Backlogs / Arrears", "Failed / Repeated Subjects"):
        return None  # not stated on this transcript

    # ------------------------------------------------------------------
    # General label-based extraction for remaining fields
    # ------------------------------------------------------------------
    result = _inline_label_value(lines, aliases)
    if result:
        return result
    return _multiline_label_value(lines, aliases)


def detect_exam_year_conflict(candidate_path):
    """Return distinct years seen in OCR candidate exam headings for review."""
    if not candidate_path.exists():
        return set()
    content = candidate_path.read_text(encoding="utf-8", errors="replace")
    years = set()
    for line in content.splitlines():
        if re.search(r"SECONDARY\s+SCHOOL\s+EXAMINATION", line, re.I):
            years.update(re.findall(r"\b(?:19\d{2}|20\d{2})\b", line))
    return years


def validate_value(value, data_type):
    if value is None or not str(value).strip():
        return "missing"
    kind = str(data_type or "").strip().lower()
    if kind == "email":
        return "extracted" if re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", value) else "needs_review"
    if kind == "date":
        for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y",
                    "%d-%m-%y", "%d %b %Y", "%d %B %Y"):
            try:
                datetime.strptime(value, fmt)
                return "extracted"
            except ValueError:
                pass
        return "needs_review"
    if kind in {"number", "year"}:
        return "extracted" if re.search(r"\d+(?:\.\d+)?", value.replace(",", "")) else "needs_review"
    if kind == "phone":
        return "extracted" if len(re.sub(r"\D", "", value)) >= 7 else "needs_review"
    return "extracted"


_PASSPORT_SENSITIVE = {
    "Passport Number", "Date of Birth", "Passport Expiry Date",
    "Passport Issue Date", "Current Address", "Permanent Address",
    "Passport Address", "Father's Name", "Mother's Name", "Spouse Name",
}


# ---------------------------------------------------------------------------
# Multi-page folder support: process all images in a folder as one document
# ---------------------------------------------------------------------------
_IMG_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif"}


def get_folder_text(folder_path, doc_stem=None):
    """OCR all images in *folder_path* and return combined text.

    Treats the entire folder as a single logical document (e.g., passport
    front + back scanned as separate images).  Pages are concatenated with
    page separators so that field extraction works on the merged text.
    """
    folder_path = Path(folder_path)
    if not folder_path.is_dir():
        raise ValueError(f"Not a directory: {folder_path}")
    image_files = sorted(
        p for p in folder_path.iterdir() if p.suffix.lower() in _IMG_EXTS
    )
    if not image_files:
        raise ValueError(f"No supported images found in {folder_path}")
    page_texts = []
    for idx, img_path in enumerate(image_files, start=1):
        page_text = get_ocr_text(img_path, doc_stem=f"{doc_stem or 'folder'}_p{idx}")
        page_texts.append(f"===== FOLDER PAGE {idx} ({img_path.name}) =====\n{page_text}")
        logger.info("Folder page %d/%d OCR'd: %s", idx, len(image_files), img_path.name)
    combined = "\n\n".join(page_texts)
    stem = doc_stem or "folder"
    out_path = OUTPUT_DIR / f"{stem}_ocr_text.txt"
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    out_path.write_text(combined, encoding="utf-8")
    logger.info("Combined folder text saved to %s", out_path)
    return combined


# ---------------------------------------------------------------------------
# Passport name-match comparison (cross-document)
# ---------------------------------------------------------------------------

def compare_passport_name(passport_name: str, comparison_name: str) -> dict:
    """Compare a name extracted from a passport against a reference name.

    Returns a dict with keys:
      - status: 'MATCH' | 'PARTIAL_MATCH' | 'MISMATCH' | 'NA'
      - passport_name: the passport name used
      - comparison_name: the reference name used
      - similarity: float 0-100
      - notes: human-readable explanation
    """
    if not passport_name or not comparison_name:
        return {
            "status": "NA",
            "passport_name": passport_name or "NA",
            "comparison_name": comparison_name or "NA",
            "similarity": 0,
            "notes": "Comparison not performed: one or both names are missing.",
        }

    try:
        from fuzzywuzzy import fuzz
        ratio = fuzz.token_sort_ratio(
            passport_name.upper().strip(),
            comparison_name.upper().strip(),
        )
    except ImportError:
        # Fallback: simple normalized comparison
        def _normalize(s):
            return re.sub(r"\s+", " ", s.upper().strip())
        a, b = _normalize(passport_name), _normalize(comparison_name)
        ratio = 100 if a == b else (70 if a in b or b in a else 0)

    if ratio >= NAME_MATCH_THRESHOLD:
        status, notes = "MATCH", f"Names match with {ratio}% similarity."
    elif ratio >= NAME_PARTIAL_THRESHOLD:
        status, notes = "PARTIAL_MATCH", (
            f"Partial match ({ratio}%). Possible middle-name difference or OCR noise. "
            "Manual verification recommended."
        )
    else:
        status, notes = "MISMATCH", (
            f"Names do not match ({ratio}% similarity). "
            "Verify document authenticity."
        )

    return {
        "status": status,
        "passport_name": passport_name,
        "comparison_name": comparison_name,
        "similarity": ratio,
        "notes": notes,
    }


def _demo_value(field_name, value):
    if value and field_name in _PASSPORT_SENSITIVE:
        return "***REDACTED FOR DEMO***"
    return value


def main():
    parser = argparse.ArgumentParser(
        description="Extract Excel-defined fields from a document image or PDF.")
    input_group = parser.add_mutually_exclusive_group(required=True)
    input_group.add_argument("--image", help="Path to a document image (PNG/JPG/etc.)")
    input_group.add_argument("--pdf", help="Path to a PDF document (text-based or scanned)")
    parser.add_argument("--document", required=True, choices=sorted(DOCUMENTS.keys()),
                        help="Document type")
    parser.add_argument("--excel", default=DEFAULT_EXCEL, help="Master Excel path")
    args = parser.parse_args()

    excel_path = Path(args.excel)
    input_path = Path(args.pdf if args.pdf else args.image)

    if not excel_path.exists():
        raise FileNotFoundError(f"Excel workbook not found: {excel_path}")
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    schema = load_schema(excel_path)
    selected_fields = choose_fields(schema, args.document)

    if not selected_fields:
        raise ValueError(
            f"No Excel fields matched document type \'{args.document}\'. "
            "Check the Primary Source and Category values in the workbook.")

    doc_stem = f"{args.document}_{input_path.stem}"

    if input_path.suffix.lower() == ".pdf":
        text = get_pdf_text(input_path, doc_stem=doc_stem)
    else:
        text = get_ocr_text(input_path, doc_stem=doc_stem)

    results = []
    exam_year_candidates = detect_exam_year_conflict(OUTPUT_DIR / "ocr_candidates.txt")

    for field in selected_fields:
        value = extract_field(text, field["field_name"])
        status = validate_value(value, field["data_type"])
        review_note = None

        if field["field_name"] in ("10th Passing Year", "12th Passing Year") \
                and len(exam_year_candidates) > 1:
            status = "needs_review"
            review_note = ("OCR candidates disagree on the examination year: " +
                           ", ".join(sorted(exam_year_candidates)))

        evidence = None
        if value:
            for line in text.splitlines():
                if value in line or (len(value) > 4 and value[:10] in line):
                    evidence = line.strip()
                    break

        entry = {**field, "value": value, "status": status,
                 "evidence_snippet": evidence[:200] if evidence else None}
        if review_note:
            entry["review_note"] = review_note
        results.append(entry)

    OUTPUT_DIR.mkdir(exist_ok=True)
    output_path = OUTPUT_DIR / f"{args.document}_extraction.json"

    output = {
        "document_type": args.document,
        "input_file": str(input_path),
        "excel_file": str(excel_path),
        "ocr_text_file": str(OUTPUT_DIR / f"{doc_stem}_ocr_text.txt"),
        "ocr_text_characters": len(text),
        "fields": results,
        "field_count": len(results),
        "extracted_count": sum(x["status"] == "extracted" for x in results),
        "missing_count": sum(x["status"] == "missing" for x in results),
        "review_count": sum(x["status"] == "needs_review" for x in results),
        "note": ("OCR output is not verified. Review extracted values against "
                 "the original document before using them."),
    }

    output_path.write_text(json.dumps(output, indent=2, ensure_ascii=False), encoding="utf-8")

    print(f"\nDocument type    : {args.document}")
    print(f"Input file       : {input_path}")
    print(f"Applicable fields: {len(results)}")
    print(f"Extracted        : {output['extracted_count']}")
    print(f"Missing          : {output['missing_count']}")
    print(f"Needs review     : {output['review_count']}")
    print(f"JSON saved to    : {output_path}")
    print()
    print(f"{'Field':<35} {'Status':<14} Value")
    print("-" * 75)
    for r in results:
        display_val = r["value"] or ""
        if display_val and len(display_val) > 45:
            display_val = display_val[:42] + "..."
        print(f"{r['field_name']:<35} {r['status']:<14} {display_val}")


if __name__ == "__main__":
    main()
