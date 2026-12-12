"""
test_all.py — Comprehensive test suite for OpenBharatOCR student extraction.

Tests:
  1. Config module loads without error
  2. Document classifier on known OCR texts
  3. Passport field extraction (existing + new extended fields)
  4. Passport name-match comparison logic
  5. Multi-page folder OCR (if demo folder available)
  6. Consolidated marksheet extraction
  7. 12th marksheet extraction
  8. Degree transcript extraction
  9. Validate_value function
  10. Redact_sensitive helper

Run:
    venv311\\Scripts\\python.exe test_all.py
"""
import sys
import os

# Ensure project root is on sys.path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

PASS_COUNT = 0
FAIL_COUNT = 0
SKIP_COUNT = 0


def check(label: str, got, expected=None, nonempty: bool = False, skip: bool = False):
    global PASS_COUNT, FAIL_COUNT, SKIP_COUNT
    if skip:
        SKIP_COUNT += 1
        print(f"  [SKIP] {label}")
        return True

    if expected is not None:
        ok = got == expected
    elif nonempty:
        ok = bool(got and str(got).strip())
    else:
        ok = got is not None

    if ok:
        PASS_COUNT += 1
        print(f"  [PASS] {label}: {got!r}")
    else:
        FAIL_COUNT += 1
        print(f"  [FAIL] {label}: got {got!r}, expected {expected!r}")
    return ok


# ============================================================
# 1. Config
# ============================================================
print("\n=== 1. Config module ===")
try:
    from config import TESSERACT_EXE, MASTER_EXCEL, OUTPUT_DIR, SAVE_DEBUG_IMAGES
    check("TESSERACT_EXE is a string", isinstance(TESSERACT_EXE, str), expected=True)
    check("MASTER_EXCEL set", str(MASTER_EXCEL), nonempty=True)
    check("OUTPUT_DIR set", str(OUTPUT_DIR), nonempty=True)
    check("SAVE_DEBUG_IMAGES is bool", isinstance(SAVE_DEBUG_IMAGES, bool), expected=True)
except Exception as e:
    FAIL_COUNT += 1
    print(f"  [FAIL] Config import failed: {e}")

# ============================================================
# 2. Document Classifier
# ============================================================
print("\n=== 2. Document Classifier ===")
try:
    from document_classifier import classify_document, classify_document_with_scores

    passport_text = (
        "REPUBLIC OF INDIA PASSPORT\n"
        "Surname: SHARMA\nGiven Name: RAHUL\n"
        "Place of Issue: DELHI\nDate of Expiry: 01/01/2030\n"
        "P<INDSHARMRA<<RAHUL<<<<<<<<<<<<<<<<<<<<<<<<\n"
    )
    check("Classify passport", classify_document(passport_text), expected="passport")

    marksheet_12_text = (
        "CENTRAL BOARD OF SECONDARY EDUCATION\n"
        "SENIOR SCHOOL CERTIFICATE EXAMINATION 2022\n"
        "Name: PRIYA VERMA\nClass XII\n"
    )
    check("Classify 12th", classify_document(marksheet_12_text), expected="12th")

    ielts_text = (
        "IELTS Test Report Form\nOverall Band Score: 7.5\n"
        "Listening: 8.0  Reading: 7.0  Writing: 7.0  Speaking: 7.5\n"
    )
    check("Classify IELTS", classify_document(ielts_text), expected="english_test")

    consolidated_text = (
        "Consolidated Mark Sheet\nSemester I\nSGPA: 8.5\n"
        "Semester II\nSGPA: 8.9\nCGPA: 8.7\n"
    )
    check("Classify consolidated marksheet",
          classify_document(consolidated_text),
          expected="consolidated_marksheet")

    result_with_scores = classify_document_with_scores(passport_text)
    check("Scores dict has passport", "passport" in result_with_scores["scores"], expected=True)
    check("Confident classification", result_with_scores["confident"], expected=True)

except Exception as e:
    FAIL_COUNT += 1
    print(f"  [FAIL] Document classifier error: {e}")
    import traceback; traceback.print_exc()

# ============================================================
# 3. Passport field extraction (from saved OCR text)
# ============================================================
print("\n=== 3. Passport field extraction ===")
try:
    from excel_driven_ocr import extract_field

    ocr_file = "ocr_output/passport_ocr_text.txt"
    if not __import__("pathlib").Path(ocr_file).exists():
        print(f"  [SKIP] {ocr_file} not found — run extraction first")
        SKIP_COUNT += 1
    else:
        text_pass = open(ocr_file, encoding="utf-8").read()
        check("Passport Number", extract_field(text_pass, "Passport Number"), nonempty=True)
        check("Surname / Family Name", extract_field(text_pass, "Surname / Family Name"), nonempty=True)
        check("First Name / Given Name", extract_field(text_pass, "First Name / Given Name"), nonempty=True)
        check("Full Name", extract_field(text_pass, "Full Name"), nonempty=True)
        check("Date of Birth", extract_field(text_pass, "Date of Birth"), nonempty=True)
        check("Gender", extract_field(text_pass, "Gender"), nonempty=True)
        check("Nationality", extract_field(text_pass, "Nationality"), nonempty=True)
        check("Country of Birth", extract_field(text_pass, "Country of Birth"), nonempty=True)
        check("Passport Issue Date", extract_field(text_pass, "Passport Issue Date"), nonempty=True)
        check("Passport Expiry Date", extract_field(text_pass, "Passport Expiry Date"), nonempty=True)
        check("Passport Issue Country", extract_field(text_pass, "Passport Issue Country"), nonempty=True)

except Exception as e:
    FAIL_COUNT += 1
    print(f"  [FAIL] Passport extraction error: {e}")
    import traceback; traceback.print_exc()

# ============================================================
# 4. Passport Name-Match Comparison
# ============================================================
print("\n=== 4. Passport Name-Match Comparison ===")
try:
    from excel_driven_ocr import compare_passport_name

    r1 = compare_passport_name("RAHUL SHARMA", "Rahul Sharma")
    check("Exact match -> MATCH", r1["status"], expected="MATCH")
    check("Match similarity >= 90", r1["similarity"] >= 90, expected=True)

    r2 = compare_passport_name("RAHUL KUMAR SHARMA", "Rahul Sharma")
    check("Middle name diff -> PARTIAL or MATCH", r2["status"] in ("PARTIAL_MATCH", "MATCH"), expected=True)

    r3 = compare_passport_name("JOHN DOE", "JANE SMITH")
    check("Different names -> MISMATCH", r3["status"], expected="MISMATCH")

    r4 = compare_passport_name("", "Rahul Sharma")
    check("Empty passport name -> NA", r4["status"], expected="NA")

    r5 = compare_passport_name("RAHUL SHARMA", "")
    check("Empty comparison name -> NA", r5["status"], expected="NA")

    r6 = compare_passport_name("", "")
    check("Both empty -> NA", r6["status"], expected="NA")

except Exception as e:
    FAIL_COUNT += 1
    print(f"  [FAIL] Name comparison error: {e}")
    import traceback; traceback.print_exc()

# ============================================================
# 5. Consolidated Marksheet Extraction
# ============================================================
print("\n=== 5. Consolidated Marksheet Extraction ===")
try:
    from marksheet_extractor import extract_consolidated_marksheet

    sample_ms = """
CONSOLIDATED MARK SHEET
Student Name: ARAVIND KRISHNA
Registration No: 1RV18CS001
University: Visvesvaraya Technological University
Course: Bachelor of Engineering
Branch: Computer Science Engineering

Semester: I
Subject Name                     Marks   Credits
Engineering Mathematics I        85      4
Basic Electronics                78      3
Programming in C                 90      4
Engineering Physics              72      4
SGPA: 8.50

Semester: II
Engineering Mathematics II       88      4
Data Structures                  92      4
Digital Electronics              80      3
Environmental Science            75      2
SGPA: 8.80

Cumulative Grade Point Average (CGPA): 8.65
Overall Result: PASS
Year of Passing: 2022
"""
    result = extract_consolidated_marksheet(sample_ms)
    sd = result["student_details"]
    check("Student Name extracted", sd["Student Name"], nonempty=True)
    check("Registration extracted", sd["Registration / Roll Number"], nonempty=True)
    check("Institution extracted", sd["Institution"], nonempty=True)
    check("CGPA extracted or NA", sd["Overall CGPA"] in ("8.65", "NA"), expected=True)
    check("Result extracted", sd["Overall Result"], nonempty=True)
    check("Passing Year extracted", sd["Passing Year"], nonempty=True)
    check("Semesters found >= 2", result["extraction_summary"]["semesters_found"] >= 2, expected=True)
    check("Subjects found > 0", result["extraction_summary"]["subjects_found"] > 0, expected=True)

    # Check semester-level data
    sems = result["semesters"]
    check("Semester 1 SGPA", sems[0]["sgpa"] if sems else None, expected="8.50")
    check("Semester 1 has subjects", len(sems[0]["subjects"]) > 0 if sems else False, expected=True)

except Exception as e:
    FAIL_COUNT += 1
    print(f"  [FAIL] Consolidated marksheet error: {e}")
    import traceback; traceback.print_exc()

# ============================================================
# 6. validate_value function
# ============================================================
print("\n=== 6. validate_value ===")
try:
    from excel_driven_ocr import validate_value

    check("None -> missing", validate_value(None, "text"), expected="missing")
    check("Empty -> missing", validate_value("", "text"), expected="missing")
    check("Text -> extracted", validate_value("RAHUL", "text"), expected="extracted")
    check("Valid date -> extracted", validate_value("15/08/2022", "date"), expected="extracted")
    check("Invalid date -> needs_review", validate_value("99/99/9999", "date"), expected="needs_review")
    check("Valid email -> extracted", validate_value("test@example.com", "email"), expected="extracted")
    check("Invalid email -> needs_review", validate_value("notanemail", "email"), expected="needs_review")
    check("Number -> extracted", validate_value("42", "number"), expected="extracted")

except Exception as e:
    FAIL_COUNT += 1
    print(f"  [FAIL] validate_value error: {e}")

# ============================================================
# 7. Sensitive field redaction
# ============================================================
print("\n=== 7. Sensitive field redaction ===")
try:
    from batch_passport_extractor import redact_sensitive

    check("Passport Number redacted",
          redact_sensitive("Passport Number", "W1234567"),
          expected="***REDACTED***")
    check("DOB redacted",
          redact_sensitive("Date of Birth", "01/01/1990"),
          expected="***REDACTED***")
    check("Name NOT redacted",
          redact_sensitive("Full Name", "RAHUL SHARMA"),
          expected="RAHUL SHARMA")
    # Passport Address is in excel_driven_ocr's _PASSPORT_SENSITIVE set
    from excel_driven_ocr import _PASSPORT_SENSITIVE
    check("Passport Address in sensitive set",
          "Passport Address" in _PASSPORT_SENSITIVE, expected=True)
    check("Father's Name in sensitive set",
          "Father's Name" in _PASSPORT_SENSITIVE, expected=True)

except Exception as e:
    FAIL_COUNT += 1
    print(f"  [FAIL] Redaction error: {e}")

# ============================================================
# 8. 12th Marksheet extraction (from OCR output if available)
# ============================================================
print("\n=== 8. 12th Marksheet extraction ===")
try:
    from excel_driven_ocr import extract_field as ef

    ocr_12 = "ocr_output/12th_ocr_text.txt"
    if not __import__("pathlib").Path(ocr_12).exists():
        print(f"  [SKIP] {ocr_12} not found")
        SKIP_COUNT += 1
    else:
        t12 = open(ocr_12, encoding="utf-8").read()
        check("12th Board", ef(t12, "12th Board"), nonempty=True)
        check("12th Passing Year", ef(t12, "12th Passing Year"), nonempty=True)

except Exception as e:
    FAIL_COUNT += 1
    print(f"  [FAIL] 12th marksheet error: {e}")

# ============================================================
# 9. Degree transcript (from OCR output if available)
# ============================================================
print("\n=== 9. Degree transcript extraction ===")
try:
    ocr_deg = "ocr_output/degree_transcript_ocr_text.txt"
    if not __import__("pathlib").Path(ocr_deg).exists():
        print(f"  [SKIP] {ocr_deg} not found")
        SKIP_COUNT += 1
    else:
        from excel_driven_ocr import extract_field as ef
        tdeg = open(ocr_deg, encoding="utf-8").read()
        check("Bachelor's University", ef(tdeg, "Bachelor's University"), nonempty=True)
        check("Bachelor's CGPA", ef(tdeg, "Bachelor's CGPA"), nonempty=True)
        check("Total Credits", ef(tdeg, "Total Credits"), nonempty=True)

except Exception as e:
    FAIL_COUNT += 1
    print(f"  [FAIL] Degree transcript error: {e}")

# ============================================================
# Summary
# ============================================================
print()
print("=" * 60)
print(f"  PASSED : {PASS_COUNT}")
print(f"  FAILED : {FAIL_COUNT}")
print(f"  SKIPPED: {SKIP_COUNT}")
print("=" * 60)

sys.exit(0 if FAIL_COUNT == 0 else 1)
