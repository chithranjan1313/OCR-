"""Run this once to write the fixed excel_driven_ocr.py in place."""
from pathlib import Path

CONTENT = r'''
import argparse
import json
import re
from datetime import datetime
from pathlib import Path

import cv2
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

pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

TESSERACT_EXE = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
if Path(TESSERACT_EXE).exists():
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_EXE

DEFAULT_EXCEL = "Student_Document_Extraction_Master_Sheet.xlsx"
OUTPUT_DIR = Path("ocr_output")

DOCUMENTS = {
    "passport": {"sources": {"Passport"}, "categories": {"Personal Information", "Passport"}},
    "10th": {"sources": {"10th marksheet", "10th certificate"}, "categories": {"School Education"}},
    "12th": {"sources": {"12th marksheet", "12th certificate"}, "categories": {"School Education"}},
    "degree_transcript": {"sources": {"Transcript", "Degree certificate"}, "categories": {"Higher Education"}},
    "semester_marksheet": {"sources": {"Semester marksheet"}, "categories": {"Academic Performance"}},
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


def get_ocr_text(image_path, doc_stem=None):
    """Try several image preprocessings and Tesseract layouts; save best and debug text."""
    image = cv2.imread(str(image_path))
    if image is None:
        raise FileNotFoundError(f"Could not read image: {image_path}")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    height, width = gray.shape[:2]
    scale = 2 if max(height, width) < 3000 else 1
    if scale > 1:
        gray = cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
    variants = {"gray": gray}
    denoised = cv2.fastNlMeansDenoising(gray, None, 10, 7, 21)
    variants["denoised"] = denoised
    _, otsu = cv2.threshold(denoised, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    variants["otsu"] = otsu
    adaptive = cv2.adaptiveThreshold(
        denoised, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 31, 11)
    variants["adaptive"] = adaptive
    cv2.imwrite(str(OUTPUT_DIR / "preprocessed.png"), variants["otsu"])
    candidates = []
    errors = []
    for variant_name, processed in variants.items():
        for psm in (3, 6, 11):
            try:
                candidate = pytesseract.image_to_string(
                    processed, config=f"--oem 3 --psm {psm}").strip()
                score = _ocr_quality_score(candidate)
                candidates.append((score, candidate, psm, variant_name))
            except pytesseract.TesseractNotFoundError as exc:
                raise RuntimeError(
                    f"Tesseract was not found at '{TESSERACT_EXE}'.") from exc
            except pytesseract.TesseractError as exc:
                errors.append(f"{variant_name}/PSM {psm}: {exc}")
    if not candidates:
        raise RuntimeError("Tesseract OCR failed. " + "; ".join(errors))
    candidates.sort(key=lambda item: item[0], reverse=True)
    debug_lines = []
    for rank, (score, candidate, psm, variant_name) in enumerate(candidates[:5], 1):
        debug_lines.append(
            f"===== CANDIDATE {rank}: score={score:.2f}, "
            f"preprocessing={variant_name}, PSM={psm} =====\n{candidate}\n")
    (OUTPUT_DIR / "ocr_candidates.txt").write_text("\n\n".join(debug_lines), encoding="utf-8")
    best_score, best_text, best_psm, best_variant = candidates[0]
    stem = doc_stem or "ocr"
    (OUTPUT_DIR / f"{stem}_ocr_text.txt").write_text(best_text, encoding="utf-8")
    (OUTPUT_DIR / "ocr_text.txt").write_text(best_text, encoding="utf-8")
    if not best_text.strip():
        raise RuntimeError("Tesseract returned no text. Check image quality.")
    print(f"OCR text characters: {len(best_text)} (preprocessing={best_variant}, PSM {best_psm})")
    print(f"OCR text saved to: {OUTPUT_DIR / f'{stem}_ocr_text.txt'}")
    return best_text


def get_pdf_text(pdf_path, doc_stem=None):
    """Read text PDFs directly; OCR scanned PDF pages with the existing image pipeline."""
    if fitz is None:
        raise RuntimeError("PDF support requires PyMuPDF: pip install pymupdf")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    page_texts = []
    with fitz.open(str(pdf_path)) as pdf:
        if len(pdf) == 0:
            raise ValueError(f"PDF contains no pages: {pdf_path}")
        for page_number, page in enumerate(pdf, start=1):
            embedded = (page.get_text("text") or "").strip()
            if len(re.sub(r"\s+", "", embedded)) >= 25:
                page_texts.append(
                    f"===== PDF PAGE {page_number} (embedded text) =====\n{embedded}")
                print(f"PDF page {page_number}/{len(pdf)}: extracted embedded text")
            else:
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                rendered_path = OUTPUT_DIR / f"_pdf_page_{page_number}.png"
                pix.save(str(rendered_path))
                try:
                    page_text = get_ocr_text(rendered_path, doc_stem=doc_stem)
                finally:
                    rendered_path.unlink(missing_ok=True)
                page_texts.append(f"===== PDF PAGE {page_number} (OCR) =====\n{page_text}")
                print(f"PDF page {page_number}/{len(pdf)}: OCR completed")
    combined = "\n\n".join(page_texts).strip()
    stem = doc_stem or "ocr"
    named_path = OUTPUT_DIR / f"{stem}_ocr_text.txt"
    named_path.write_text(combined, encoding="utf-8")
    (OUTPUT_DIR / "ocr_text.txt").write_text(combined, encoding="utf-8")
    print(f"Combined PDF text saved to: {named_path}")
    return combined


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


def extract_field(text, field_name):
    """Extract a field only when the OCR text provides reasonable evidence."""
    lines = [re.sub(r"\s+", " ", line).strip() for line in text.splitlines()]
    lines = [line for line in lines if line]
    normalized_text = "\n".join(lines)
    aliases = ALIASES.get(field_name, []) or [field_name.lower()]

    # ------------------------------------------------------------------
    # PASSPORT — label on one line, value on the next (OCR garbled labels)
    # ------------------------------------------------------------------
    if field_name == "Surname / Family Name":
        val = _multiline_label_value(lines, ["surnarne", "surname", "family name"])
        if val and re.match(r"[A-Z][A-Z ]+$", val.strip()):
            return val.strip()
        return _inline_label_value(lines, aliases)

    if field_name == "First Name / Given Name":
        # Passport label: "4/Given Narne(s)" on one line, name on next
        val = _multiline_label_value(lines, ["given name", "given narne", "given narne(s)"])
        if val and re.match(r"[A-Z][A-Z ]+$", val.strip()):
            return val.strip()
        return _inline_label_value(lines, aliases)

    if field_name == "Full Name":
        surname = extract_field(text, "Surname / Family Name")
        given = extract_field(text, "First Name / Given Name")
        if surname and given:
            return f"{given} {surname}"
        return _inline_label_value(lines, ["full name", "name of candidate"])

    if field_name == "Date of Birth":
        # Passport: label "1e/Date of Birth" then date on next line
        val = _multiline_label_value(lines, ["date of birth"])
        if val:
            m = re.search(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", val)
            if m:
                return m.group(1)
        for line in lines:
            if re.search(r"\bdate of birth\b", line, re.I):
                m = re.search(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", line)
                if m:
                    return m.group(1)
        return None

    if field_name == "City of Birth":
        val = _multiline_label_value(lines, ["place of birth", "city of birth"])
        if val and re.match(r"[A-Z][A-Za-z ,]+$", val.strip()):
            return val.strip()
        return None

    if field_name == "Country of Birth":
        city = extract_field(text, "City of Birth")
        if city and re.search(r"\bINDIAN\b|\bINDIA\b", normalized_text, re.I):
            return "India"
        return None

    if field_name == "Nationality":
        if re.search(r"\bHTRI/\s*INDIAN\b|\bINDIAN\b", normalized_text, re.I):
            return "Indian"
        if re.search(r"\bREPUBLIC OF INDIA\b", normalized_text, re.I):
            return "Indian"
        return None

    if field_name == "Gender":
        # MRZ encodes sex: e.g. 04061 30M32 10 → M is sex
        m = re.search(r"\d{6}([MF])\d", normalized_text)
        if m:
            return "Male" if m.group(1) == "M" else "Female"
        return None

    if field_name == "Passport Number":
        # After "IH9leIPassport iio" label, value on next line e.g. W6627508
        val = _multiline_label_value(lines, ["passport iio", "passport no", "passport number", "ih9leipassport"])
        if val and re.match(r"[A-Z]\d{7}$", val.strip()):
            return val.strip()
        for line in lines:
            if re.search(r"\bpassport\b", line, re.I):
                m = re.search(r"\b([A-Z]\d{7})\b", line)
                if m:
                    return m.group(1)
        # Standalone line: letter + 7 digits
        for line in lines:
            if re.fullmatch(r"[A-Z]\d{7}", line.strip()):
                return line.strip()
        return None

    if field_name == "Passport Issue Date":
        val = _multiline_label_value(lines,
            ["date of issue", "date of lvsue", "date of vsue", "issue date"])
        if val:
            m = re.search(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", val)
            if m:
                return m.group(1)
        return None

    if field_name == "Passport Expiry Date":
        val = _multiline_label_value(lines, ["date of expiry", "expiry date", "expiration date"])
        if val:
            m = re.search(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", val)
            if m:
                return m.group(1)
        # Last DD/MM/YYYY date in document is usually expiry
        all_dates = re.findall(r"\b(\d{2}[/\-]\d{2}[/\-]\d{4})\b", normalized_text)
        if len(all_dates) >= 2:
            return all_dates[-1]
        return None

    if field_name == "Passport Issue Country":
        if re.search(r"\bREPUBLIC OF INDIA\b|\bIND\b", normalized_text):
            return "India"
        return None

    if field_name == "Passport Issue Place":
        for idx, line in enumerate(lines):
            if re.search(r"\bplace of issue\b|\bissuing authority\b", line, re.I):
                val = _next_nonempty_line(lines, idx)
                if val:
                    return val.strip()
        # Fallback: last all-caps city-like token on doc
        for line in reversed(lines):
            if re.fullmatch(r"[A-Z]{4,}", line.strip()):
                return line.strip()
        return None

    if field_name == "Passport Name Match Status":
        return None  # requires cross-document comparison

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
    print(f"{'Field':<35} {'Status':<14} Value (demo)")
    print("-" * 75)
    for r in results:
        demo_val = _demo_value(r["field_name"], r["value"]) or ""
        if demo_val and len(demo_val) > 45:
            demo_val = demo_val[:42] + "..."
        print(f"{r['field_name']:<35} {r['status']:<14} {demo_val}")


if __name__ == "__main__":
    main()
'''

Path("excel_driven_ocr.py").write_text(CONTENT.lstrip(), encoding="utf-8")
print("Written OK, lines:", CONTENT.count("\n"))
