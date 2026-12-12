"""Quick smoke test for the fixed extraction functions."""
import sys
from excel_driven_ocr import extract_field

PASS = 0
FAIL = 0

def check(label, got, expected_nonempty=True, expected_val=None):
    global PASS, FAIL
    if expected_val is not None:
        ok = got == expected_val
    elif expected_nonempty:
        ok = bool(got and str(got).strip())
    else:
        ok = got is None
    status = "PASS" if ok else "FAIL"
    if not ok:
        FAIL += 1
    else:
        PASS += 1
    print(f"  [{status}] {label}: {got!r}")
    return ok

text_12 = open("ocr_output/12th_ocr_text.txt", encoding="utf-8").read()
text_pass = open("ocr_output/passport_ocr_text.txt", encoding="utf-8").read()
text_deg = open("ocr_output/degree_transcript_ocr_text.txt", encoding="utf-8").read()

print("=== 12th Marksheet ===")
check("12th Board", extract_field(text_12, "12th Board"), expected_val="CBSE")
check("12th School / College", extract_field(text_12, "12th School / College"))
check("12th Passing Year", extract_field(text_12, "12th Passing Year"), expected_val="2022")
check("12th Stream", extract_field(text_12, "12th Stream"))
check("12th Percentage / CGPA", extract_field(text_12, "12th Percentage / CGPA"), expected_nonempty=False)

print()
print("=== Passport ===")
check("Surname / Family Name", extract_field(text_pass, "Surname / Family Name"), expected_val="SATHI")
check("First Name / Given Name", extract_field(text_pass, "First Name / Given Name"), expected_val="CHITHRANJAN")
check("Full Name", extract_field(text_pass, "Full Name"))
check("Date of Birth", extract_field(text_pass, "Date of Birth"))
check("City of Birth", extract_field(text_pass, "City of Birth"), expected_val="BENGALURU")
check("Country of Birth", extract_field(text_pass, "Country of Birth"), expected_val="India")
check("Nationality", extract_field(text_pass, "Nationality"), expected_val="Indian")
check("Gender", extract_field(text_pass, "Gender"))
check("Passport Number", extract_field(text_pass, "Passport Number"), expected_val="W6627508")
check("Passport Issue Date", extract_field(text_pass, "Passport Issue Date"))
check("Passport Expiry Date", extract_field(text_pass, "Passport Expiry Date"))
check("Passport Issue Country", extract_field(text_pass, "Passport Issue Country"), expected_val="India")

print()
print("=== Degree Transcript ===")
check("Bachelor's University", extract_field(text_deg, "Bachelor's University"))
check("Bachelor's Degree", extract_field(text_deg, "Bachelor's Degree"))
check("Bachelor's Specialization", extract_field(text_deg, "Bachelor's Specialization"))
check("Bachelor's CGPA", extract_field(text_deg, "Bachelor's CGPA"), expected_val="9.42")
check("Grading Scale", extract_field(text_deg, "Grading Scale"))
check("Total Credits", extract_field(text_deg, "Total Credits"), expected_val="168")
check("Bachelor's Completion Date", extract_field(text_deg, "Bachelor's Completion Date"))

print()
print(f"Results: {PASS} passed, {FAIL} failed")
sys.exit(0 if FAIL == 0 else 1)
