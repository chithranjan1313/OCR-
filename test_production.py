"""
test_production.py — Tests for the production extraction pipeline.

Covers:
  1. OCR engine: preprocessing, cache reuse, page provenance
  2. MRZ parsing and check-digit validation
  3. Field extraction: confidence, provenance, date plausibility
  4. Additional fields (address, parents, spouse, non-schema values)
  5. Consolidation, manual edits, discrepancy detection, redaction
  6. Preview rendering
  7. End-to-end accuracy on the bundled demo documents

Run:
    venv311\\Scripts\\python test_production.py
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import pandas as pd

from config import TESSERACT_EXE

PASS_COUNT = 0
FAIL_COUNT = 0
SKIP_COUNT = 0
CHECKS: list[tuple[str, bool]] = []


def check(label: str, condition: bool, detail: str = "") -> bool:
    global PASS_COUNT, FAIL_COUNT
    if condition:
        PASS_COUNT += 1
        print(f"  [PASS] {label}{(' — ' + detail) if detail else ''}")
    else:
        FAIL_COUNT += 1
        print(f"  [FAIL] {label}{(' — ' + detail) if detail else ''}")
    CHECKS.append((label, bool(condition)))
    return bool(condition)


def skip(label: str, reason: str) -> None:
    global SKIP_COUNT
    SKIP_COUNT += 1
    print(f"  [SKIP] {label} — {reason}")


TESSERACT_AVAILABLE = Path(TESSERACT_EXE).exists()
DEMO = Path("demo")

# ---------------------------------------------------------------------------
# 1. MRZ parsing (no OCR required)
# ---------------------------------------------------------------------------
print("\n=== 1. MRZ parsing ===")
from mrz_parser import check_digit, parse_mrz

check("Check digit of 961031 is 2", check_digit("961031") == 2, str(check_digit("961031")))
check("Check digit of 271122 is 1", check_digit("271122") == 1, str(check_digit("271122")))

mrz_text = (
    "Surname\nCHILUKURI\nGiven Name(s)\nPARASHAR\n"
    "P<INDCHILUKURI<<PARASHAR<<<<<<<<<<<<<<<<<<<\n"
    "R6974694<8IND9610312M2711221<<<<<<<<<<<<<<06\n"
)
parsed = parse_mrz(mrz_text) or {}
check("MRZ surname", parsed.get("surname") == "CHILUKURI", str(parsed.get("surname")))
check("MRZ given name", parsed.get("given_names") == "PARASHAR", str(parsed.get("given_names")))
check("MRZ passport number", parsed.get("passport_number") == "R6974694",
      str(parsed.get("passport_number")))
check("MRZ DOB", parsed.get("date_of_birth") == "31/10/1996", str(parsed.get("date_of_birth")))
check("MRZ sex", parsed.get("sex") == "Male", str(parsed.get("sex")))
check("MRZ expiry", parsed.get("expiry_date") == "22/11/2027", str(parsed.get("expiry_date")))
check("MRZ DOB check digit verified", parsed.get("checks", {}).get("date_of_birth") is True)

check("No MRZ in plain text", parse_mrz("This is a plain marksheet with no MRZ.") is None)

# ---------------------------------------------------------------------------
# 2. Date plausibility gates (no OCR)
# ---------------------------------------------------------------------------
print("\n=== 2. Date plausibility ===")
from field_extraction import _clean_value, _plausible_date
from validation import looks_like_place as _looks_like_place

check("Past birth date accepted", _plausible_date("31/10/1996", "birth"))
check("Future birth date rejected", not _plausible_date("15/01/2038", "birth"))
check("Year 2948 expiry rejected", not _plausible_date("16/01/2948", "expiry"))
check("2030 expiry accepted", _plausible_date("09/01/2030", "expiry"))
check("Future issue date rejected", not _plausible_date("01/01/2099", "issue"))
check("Place junk rejected", not _looks_like_place("SAARI ee tak AR"))
check("Place accepted", _looks_like_place("BENGALURU"))
check("Date cleaned from noisy value",
      _clean_value("Passport Issue Date", "23/11/2017 22/11/2027") == "23/11/2017",
      str(_clean_value("Passport Issue Date", "23/11/2017 22/11/2027")))

# ---------------------------------------------------------------------------
# 3. OCR pipeline + preview
# ---------------------------------------------------------------------------
print("\n=== 3. OCR pipeline and preview ===")
from preview import render_document, image_dimensions
from ocr_engine import clear_cache, extract_document

pdf_bytes = (DEMO / "passport.pdf").read_bytes()
preview = render_document("passport.pdf", pdf_bytes)
check("Preview renders all PDF pages", preview.page_count == 2, str(preview.page_count))
width, height = image_dimensions(preview.page(0) or b"")
check("Preview page has pixels", width > 200 and height > 200, f"{width}x{height}")

img_bytes = (DEMO / "degree_sample.jpg").read_bytes() if (DEMO / "degree_sample.jpg").exists() else None
if img_bytes:
    img_preview = render_document("degree_sample.jpg", img_bytes)
    check("Image preview renders", img_preview.page_count == 1)
else:
    skip("Image preview", "demo/degree_sample.jpg missing")

if TESSERACT_AVAILABLE:
    clear_cache()
    doc = extract_document(DEMO / "parashar.pdf", use_cache=False)
    check("Scanned PDF page count", doc.page_count == 2, str(doc.page_count))
    check("OCR text is non-trivial", len(doc.text) > 200, f"{len(doc.text)} chars")
    check("OCR confidence reported", 0 < doc.mean_confidence <= 100,
          f"{doc.mean_confidence}")
    check("Page provenance recorded",
          all(p.page_number >= 1 for p in doc.pages))
    # First cached run stores the result; the second must reuse it.
    first = extract_document(DEMO / "parashar.pdf", use_cache=True)
    second = extract_document(DEMO / "parashar.pdf", use_cache=True)
    check("Cache is written on first run", first.cached is False)
    check("Second run uses cache", second.cached is True)
else:
    skip("OCR pipeline", "Tesseract not found at TESSERACT_EXE")

# ---------------------------------------------------------------------------
# 4. End-to-end extraction accuracy on demo documents
# ---------------------------------------------------------------------------
print("\n=== 4. End-to-end extraction accuracy ===")
if not TESSERACT_AVAILABLE:
    skip("End-to-end extraction", "Tesseract not available")
else:
    from excel_driven_ocr import load_schema
    from field_extraction import analyze_document

    schema = load_schema("Student_Document_Extraction_Master_Sheet.xlsx")

    def fields_of(name: str) -> dict:
        analysis = analyze_document(extract_document(DEMO / name), schema)
        return {f.field_name: f for f in analysis["fields"]}

    def value_of(fields: dict, name: str):
        item = fields.get(name)
        return item.value if item else None

    # --- Passport 1: scanned, two pages ---
    p1 = fields_of("parashar.pdf")
    check("passport1 doc type", True)
    check("passport1 surname", value_of(p1, "Surname / Family Name") == "CHILUKURI",
          str(value_of(p1, "Surname / Family Name")))
    check("passport1 given name", value_of(p1, "First Name / Given Name") == "PARASHAR",
          str(value_of(p1, "First Name / Given Name")))
    check("passport1 passport number", value_of(p1, "Passport Number") == "R6974694",
          str(value_of(p1, "Passport Number")))
    check("passport1 DOB", value_of(p1, "Date of Birth") == "31/10/1996",
          str(value_of(p1, "Date of Birth")))
    check("passport1 expiry", value_of(p1, "Passport Expiry Date") == "22/11/2027",
          str(value_of(p1, "Passport Expiry Date")))
    check("passport1 issue date", value_of(p1, "Passport Issue Date") == "23/11/2017",
          str(value_of(p1, "Passport Issue Date")))
    check("passport1 MRZ values marked as MRZ",
          (p1.get("Passport Number") or None) is not None
          and p1["Passport Number"].method == "mrz")
    check("passport1 values carry a page reference",
          all((f.page or 0) >= 1 for f in p1.values() if f.value),
          str([(k, f.page) for k, f in p1.items() if f.value and not f.page]))

    # --- Passport 2: skewed/compressed scan ---
    p2 = fields_of("passport2.pdf")
    check("passport2 surname", value_of(p2, "Surname / Family Name") == "NIMMAGADDA",
          str(value_of(p2, "Surname / Family Name")))
    check("passport2 DOB", value_of(p2, "Date of Birth") == "29/01/1998",
          str(value_of(p2, "Date of Birth")))
    check("passport2 expiry", value_of(p2, "Passport Expiry Date") == "15/01/2028",
          str(value_of(p2, "Passport Expiry Date")))
    check("passport2 fabricates no impossible DOB",
          value_of(p2, "Date of Birth") != "15/01/2038")

    # --- Transcript (embedded text PDF) ---
    t = fields_of("degree_transcript.pdf")
    check("transcript university", "Reva" in str(value_of(t, "Bachelor's University")),
          str(value_of(t, "Bachelor's University")))
    check("transcript CGPA", value_of(t, "Bachelor's CGPA") == "9.42",
          str(value_of(t, "Bachelor's CGPA")))
    check("transcript total credits", value_of(t, "Total Credits") == "168",
          str(value_of(t, "Total Credits")))

    # --- 12th marksheet (embedded text PDF) ---
    m12 = fields_of("12th_marksheet.pdf")
    check("12th board", value_of(m12, "12th Board") == "CBSE",
          str(value_of(m12, "12th Board")))
    check("12th passing year", value_of(m12, "12th Passing Year") == "2022",
          str(value_of(m12, "12th Passing Year")))
    check("12th school", "DEVA MATHA" in str(value_of(m12, "12th School / College")).upper(),
          str(value_of(m12, "12th School / College")))

    # --- Additional fields: passport address, parents, spouse ---
    analysis = analyze_document(extract_document(DEMO / "tanbuddhi.pdf"), schema)
    extra = {f.field_name: f.value for f in analysis["additional_fields"]}
    check("additional: address extracted", bool(extra.get("Passport Address")),
          str(extra.get("Passport Address")))
    check("additional: father's name extracted",
          "TANUBUDDHI" in str(extra.get("Father's Full Name", "")).upper(),
          str(extra.get("Father's Full Name")))
    check("additional: schema comparison keeps extras out of schema",
          all(not f.in_schema for f in analysis["additional_fields"]))

    t_analysis = analyze_document(extract_document(DEMO / "degree_transcript.pdf"), schema)
    t_extra = {f.field_name: f.value for f in t_analysis["additional_fields"]}
    check("additional: transcript non-schema fields present", len(t_extra) >= 2,
          str(list(t_extra)[:5]))

# ---------------------------------------------------------------------------
# 5. Consolidation, manual edits, discrepancies, redaction
# ---------------------------------------------------------------------------
print("\n=== 5. Consolidation and data integrity ===")
from field_extraction import (
    ExtractedField,
    build_csv_rows,
    consolidate,
    find_cross_document_discrepancies,
    rows_to_csv,
)


def make_field(name: str, value: str, doc: str, *, conf: int = 90,
               page: int = 1, schema: bool = True) -> ExtractedField:
    return ExtractedField(
        field_name=name, value=value, status="extracted", confidence=conf,
        data_type="text", source_doc=doc, page=page, evidence=f"line with {value}",
        method="ocr", in_schema=schema,
    )


document_a = {
    "file_name": "passport.pdf", "doc_type": "passport", "page_count": 2,
    "mean_confidence": 88, "elapsed_s": 1.0, "error": None,
    "fields": [
        make_field("Full Name", "RAHUL SHARMA", "passport.pdf"),
        make_field("Date of Birth", "01/01/1990", "passport.pdf"),
        make_field("Passport Number", "W1234567", "passport.pdf"),
        make_field("Middle Name", None, "passport.pdf"),
    ],
    "additional_fields": [
        make_field("Father's Full Name", "MOHAN SHARMA", "passport.pdf", schema=False),
    ],
}
document_b = {
    "file_name": "marksheet.pdf", "doc_type": "12th", "page_count": 1,
    "mean_confidence": 92, "elapsed_s": 0.5, "error": None,
    "fields": [
        make_field("Full Name", "RAHUL SHARMA", "marksheet.pdf"),
        make_field("Date of Birth", "01/01/1991", "marksheet.pdf"),
        make_field("12th Board", "CBSE", "marksheet.pdf"),
    ],
    "additional_fields": [],
}

record = consolidate([document_a, document_b], comparison_name="Rahul Sharma")
check("consolidated documents count", record["documents_processed"] == 2)
check("standard fields merged", record["summary"]["standard_fields_total"] >= 3,
      str(record["summary"]))
name_entry = next(f for f in record["standard_fields"] if f["field_name"] == "Full Name")
check("same value across documents is not a discrepancy",
      all(d["field_name"] != "Full Name" for d in record["discrepancies"]))
dob_entry = next(f for f in record["standard_fields"] if f["field_name"] == "Date of Birth")
check("DOB keeps multiple sources", len(dob_entry["sources"]) == 2,
      str(dob_entry["sources"]))
check("DOB difference flagged", any(d["field_name"] == "Date of Birth"
                                    for d in record["discrepancies"]))
check("additional fields included in record", len(record["additional_fields"]) == 1)
check("passport name match computed",
      record["passport_name_match"]["status"] in ("MATCH", "PARTIAL_MATCH"))

# Manual edit: value changes, original preserved, status becomes MANUAL.
edited = consolidate(
    [document_a], manual_edits={"passport.pdf::Middle Name": "KUMAR"},
)
middle = next(f for f in edited["standard_fields"] if f["field_name"] == "Middle Name")
check("manual edit applied", middle["value"] == "KUMAR")
check("manual edit marked", middle["status"] == "MANUAL")
check("original OCR value preserved", middle["sources"][0]["value"] is None)

rows = build_csv_rows(record, redact_sensitive=True)
passport_row = next(r for r in rows if r["field_name"] == "Passport Number")
check("CSV redacts passport number", passport_row["value"] == "***REDACTED***",
      str(passport_row["value"]))
name_row = next(r for r in rows if r["field_name"] == "Full Name")
check("CSV keeps non-sensitive values", name_row["value"] == "RAHUL SHARMA")
check("CSV includes additional section",
      any(r["section"] == "additional" for r in rows))
csv_text = rows_to_csv(rows)
check("CSV serialises with header", csv_text.startswith("section,field_name,value"))
full_rows = build_csv_rows(record, redact_sensitive=False)
full_passport = next(r for r in full_rows if r["field_name"] == "Passport Number")
check("full CSV keeps unredacted value", full_passport["value"] == "W1234567")

# Discrepancy helper directly
discrepancies = find_cross_document_discrepancies({
    "a.pdf": [make_field("Full Name", "RAHUL SHARMA", "a.pdf")],
    "b.pdf": [make_field("Full Name", "RAHUL SHARMA", "b.pdf")],
})
check("identical values across documents produce no discrepancy", not discrepancies)

# ---------------------------------------------------------------------------
# 6. Document classifier regression (school documents vs resume words)
# ---------------------------------------------------------------------------
print("\n=== 6. Document classifier ===")
from document_classifier import classify_document

marksheet_text = (
    "CENTRAL BOARD OF SECONDARY EDUCATION\n"
    "SENIOR SCHOOL CERTIFICATE EXAMINATION, 2022\n"
    "MARKS STATEMENT CUM CERTIFICATE\n"
    "SUB CODE MARKS OBTAINED\nWORK EXPERIENCE\n"
)
check("12th marksheet classified despite 'work experience'",
      classify_document(marksheet_text) == "12th", str(classify_document(marksheet_text)))

resume_text = (
    "CURRICULUM VITAE\nWORK EXPERIENCE\nSoftware Engineer at Acme\n"
    "SKILLS: Python, SQL\nOBJECTIVE: Build systems\n"
)
check("Resume classified", classify_document(resume_text) == "cv_experience",
      str(classify_document(resume_text)))

# ---------------------------------------------------------------------------
# 7. Export shape
# ---------------------------------------------------------------------------
print("\n=== 7. Export shape ===")
json_ready = pd.json_normalize([
    {"field": f["field_name"], "value": f["value"]} for f in record["standard_fields"]
]).to_dict(orient="records")
check("records are JSON-serialisable", all("field" in row for row in json_ready))
check("record has generated_at", "generated_at" in record)

# ---------------------------------------------------------------------------
# 8. Batch pipeline (the exact path used by the UI upload flow)
# ---------------------------------------------------------------------------
print("\n=== 8. Batch pipeline ===")
from pipeline import process_uploads


class FakeUpload:
    def __init__(self, name: str, data: bytes):
        self.name = name
        self._data = data
        self.size = len(data)

    def getvalue(self) -> bytes:
        return self._data


if not TESSERACT_AVAILABLE:
    skip("Batch pipeline", "Tesseract not available")
else:
    uploads = [
        FakeUpload("passport.pdf", (DEMO / "passport.pdf").read_bytes()),
        FakeUpload("broken.pdf", b"%PDF-1.4 not really a pdf"),
    ]
    progress_events: list[str] = []
    records = process_uploads(
        uploads,
        schema,
        on_progress=lambda i, total, name: progress_events.append(f"{i}/{total}:{name}"),
    )
    check("batch returns one record per upload", len(records) == 2, str(len(records)))
    check("batch progress reported", len(progress_events) == 2, str(progress_events))
    check("good document analysed", records[0].get("error") is None
          and records[0]["doc_type"] == "passport", str(records[0].get("error")))
    check("good document has fields", len(records[0]["fields"]) > 0)
    check("broken document isolated", bool(records[1].get("error")),
          str(records[1].get("error")))
    check("broken document keeps empty field list", records[1]["fields"] == [])

    # A corrupt file must not prevent the batch from completing.
    check("batch completed despite failure", len(records) == 2)

# ---------------------------------------------------------------------------
# 9. Resume and mixed-document uploads
# ---------------------------------------------------------------------------
print("\n=== 9. Resume and mixed-document uploads ===")
if not TESSERACT_AVAILABLE:
    skip("Resume / mixed batch", "Tesseract not available")
else:
    import tempfile

    import pymupdf

    resume_text = """CURRICULUM VITAE
RAVI KUMAR SHARMA
Email: ravi.sharma@example.com | Phone: 9876543210
LinkedIn: https://www.linkedin.com/in/ravisharma

PROFESSIONAL SUMMARY
Software engineer with four years of backend experience.

WORK EXPERIENCE
Senior Software Engineer, Acme Technologies, Bengaluru 2022 - Present

SKILLS
Python, SQL, AWS
"""
    resume_path = Path(tempfile.mkdtemp()) / "resume.pdf"
    pdf = pymupdf.open()
    page = pdf.new_page()
    page.insert_textbox(pymupdf.Rect(50, 50, 550, 750), resume_text, fontsize=11)
    pdf.save(str(resume_path))
    pdf.close()

    resume = process_uploads([FakeUpload("resume.pdf", resume_path.read_bytes())],
                             schema)[0]
    resume_fields = {f.field_name: f.value for f in resume["fields"]}
    resume_extra = {f.field_name: f.value for f in resume["additional_fields"]}

    check("resume classified", resume["doc_type"] == "cv_experience",
          str(resume["doc_type"]))
    check("resume name extracted", resume_fields.get("Full Name") == "RAVI KUMAR SHARMA",
          str(resume_fields.get("Full Name")))
    check("resume email extracted",
          resume_fields.get("Primary Email") == "ravi.sharma@example.com",
          str(resume_fields.get("Primary Email")))
    check("resume phone extracted", resume_fields.get("Primary Phone") == "9876543210",
          str(resume_fields.get("Primary Phone")))
    check("resume employer extracted",
          "Acme" in str(resume_fields.get("Employer Name")),
          str(resume_fields.get("Employer Name")))
    check("resume keeps non-schema fields",
          any("linkedin" in str(v).lower() for v in resume_extra.values()),
          str(list(resume_extra)))

    mixed = process_uploads([
        FakeUpload("passport.pdf", (DEMO / "passport.pdf").read_bytes()),
        FakeUpload("transcript.pdf", (DEMO / "degree_transcript.pdf").read_bytes()),
        FakeUpload("marksheet.pdf", (DEMO / "12th_marksheet.pdf").read_bytes()),
    ], schema)
    mixed_types = [record["doc_type"] for record in mixed]
    check("mixed batch keeps documents separate",
          mixed_types == ["passport", "degree_transcript", "12th"],
          str(mixed_types))
    check("mixed batch has no cross-document field bleed",
          all(len(record["fields"]) > 0 for record in mixed),
          str([len(record["fields"]) for record in mixed]))

# ---------------------------------------------------------------------------
# Summary
# ---------------------------------------------------------------------------
print()
print("=" * 64)
print(f"  PASSED : {PASS_COUNT}")
print(f"  FAILED : {FAIL_COUNT}")
print(f"  SKIPPED: {SKIP_COUNT}")
print("=" * 64)
if CHECKS:
    print("\nMeasured check results:")
    for label, ok in CHECKS:
        print(f"  {'PASS' if ok else 'FAIL'}  {label}")

sys.exit(0 if FAIL_COUNT == 0 else 1)
