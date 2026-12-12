"""
test_international.py — Tests for international passports, semester marksheets
and degree transcripts.

Covers:
  1. Country reference data (codes, nationalities, number formats)
  2. MRZ layouts: TD3 passports, TD2 and TD1 identity documents
  3. Country-aware passport labels (German/French/English layouts)
  4. Passport fields inside the pipeline (standard vs additional fields)
  5. Semester marksheet subject tables (four different layouts)
  6. Degree transcript semester grouping (blocks and semester column)
  7. Additional-field separation from the Excel master schema
  8. Consolidation, exports and redaction of the new fields
  9. End-to-end OCR on generated international passport / marksheet /
     transcript samples (skipped when Tesseract is unavailable)

The OCR samples are generated at runtime from synthetic text — they are not
real passports or real student documents. They exercise layout, MRZ and table
recognition; they are not an accuracy claim for real-world scans.

Run:
    venv311\\Scripts\\python test_international.py
"""
from __future__ import annotations

import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from config import MASTER_EXCEL, TESSERACT_EXE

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


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------
def build_td3(issuing: str, number: str, surname: str, given: str,
              dob: str, sex: str, expiry: str, personal: str = "") -> tuple[str, str]:
    """Build a TD3 MRZ pair with valid ICAO check digits (synthetic)."""
    from mrz_parser import check_digit

    num = number + str(check_digit(number))
    dob_part = dob + str(check_digit(dob))
    exp_part = expiry + str(check_digit(expiry))
    personal_field = personal.ljust(14, "<")
    personal_part = personal_field + str(check_digit(personal_field))
    composite_source = num + dob_part + sex + exp_part + personal_part
    line2 = (num + issuing + dob_part + sex + exp_part + personal_part +
             str(check_digit(composite_source)))
    names = f"{surname}<<{given}".replace(" ", "<")
    line1 = (f"P<{issuing}" + names).ljust(44, "<")
    return line1, line2


def build_td2(issuing: str, number: str, surname: str, given: str,
              dob: str, sex: str, expiry: str) -> tuple[str, str]:
    from mrz_parser import check_digit

    num = number + str(check_digit(number))
    dob_part = dob + str(check_digit(dob))
    exp_part = expiry + str(check_digit(expiry))
    optional = "<" * 7
    line2 = num + issuing + dob_part + sex + exp_part + optional
    line2 += str(check_digit(line2))
    names = f"{surname}<<{given}".replace(" ", "<")
    line1 = (f"I<{issuing}" + names).ljust(36, "<")
    return line1, line2


def build_td1(issuing: str, number: str, surname: str, given: str,
              dob: str, sex: str, expiry: str) -> tuple[str, str, str]:
    from mrz_parser import check_digit

    l1 = (f"I<{issuing}" + number + str(check_digit(number))).ljust(30, "<")
    l2 = (dob + str(check_digit(dob)) + sex + expiry + str(check_digit(expiry)) +
          issuing).ljust(30, "<")
    l3 = f"{surname}<<{given}".replace(" ", "<").ljust(30, "<")
    return l1, l2, l3


# ---------------------------------------------------------------------------
# 1. Country reference data
# ---------------------------------------------------------------------------
print("\n=== 1. Country reference data ===")
import country_data

check("GBR country name", country_data.country_name("GBR") == "United Kingdom",
      str(country_data.country_name("GBR")))
check("GBR nationality", country_data.nationality_name("GBR") == "British",
      str(country_data.nationality_name("GBR")))
check("USA nationality", country_data.nationality_name("USA") == "American",
      str(country_data.nationality_name("USA")))
check("IND nationality unchanged", country_data.nationality_name("IND") == "Indian",
      str(country_data.nationality_name("IND")))
check("Alpha-2 code resolves", country_data.country_name("de") == "Germany",
      str(country_data.country_name("de")))
check("Unknown code kept verbatim", country_data.country_name("XKX") == "XKX",
      str(country_data.country_name("XKX")))
check("Known IND number format validates",
      country_data.validate_passport_number("IND", "R6974694") is True)
check("Known USA number format rejects letters",
      country_data.validate_passport_number("USA", "ABC123456") is False)
check("Unknown format returns None",
      country_data.validate_passport_number("XKX", "ABC123456") is None)
check("Document type from MRZ code",
      country_data.document_type("P<") == "Passport",
      str(country_data.document_type("P<")))
check("Identity card from TD1 code",
      country_data.document_type("I<") == "Identity card",
      str(country_data.document_type("I<")))

# ---------------------------------------------------------------------------
# 2. MRZ layouts
# ---------------------------------------------------------------------------
print("\n=== 2. MRZ layouts (TD3 / TD2 / TD1) ===")
from mrz_parser import check_digit, parse_mrz

line1, line2 = build_td3("GBR", "533016957", "SMITH", "JOHN ANDREW",
                         "880315", "M", "310724", personal="A1234567")
check("TD3 line widths", len(line1) == 44 and len(line2) == 44,
      f"{len(line1)}/{len(line2)}")
gb = parse_mrz(f"PASSPORT\n{line1}\n{line2}") or {}
check("TD3 detected", gb.get("format") == "TD3", str(gb.get("format")))
check("TD3 surname", gb.get("surname") == "SMITH", str(gb.get("surname")))
check("TD3 given names", gb.get("given_names") == "JOHN ANDREW",
      str(gb.get("given_names")))
check("TD3 full name", gb.get("full_name") == "JOHN ANDREW SMITH",
      str(gb.get("full_name")))
check("TD3 passport number", gb.get("passport_number") == "533016957",
      str(gb.get("passport_number")))
check("TD3 British nationality", gb.get("nationality") == "British",
      str(gb.get("nationality")))
check("TD3 issuing country", gb.get("issuing_country") == "United Kingdom",
      str(gb.get("issuing_country")))
check("TD3 DOB", gb.get("date_of_birth") == "15/03/1988",
      str(gb.get("date_of_birth")))
check("TD3 sex", gb.get("sex") == "Male", str(gb.get("sex")))
check("TD3 expiry", gb.get("expiry_date") == "24/07/2031",
      str(gb.get("expiry_date")))
check("TD3 personal number", gb.get("personal_number") == "A1234567",
      str(gb.get("personal_number")))
check("TD3 number check digit verified",
      gb.get("checks", {}).get("passport_number") is True)
check("TD3 DOB check digit verified",
      gb.get("checks", {}).get("date_of_birth") is True)
check("TD3 document type", gb.get("document_type") == "Passport",
      str(gb.get("document_type")))

usa1, usa2 = build_td3("USA", "123456789", "JOHNSON", "MARY ANN",
                       "900101", "F", "300630")
us = parse_mrz(f"{usa1}\n{usa2}") or {}
check("TD3 USA nationality", us.get("nationality") == "American",
      str(us.get("nationality")))
check("TD3 USA sex", us.get("sex") == "Female", str(us.get("sex")))
check("TD3 USA expiry", us.get("expiry_date") == "30/06/2030",
      str(us.get("expiry_date")))

de1, de2 = build_td2("DEU", "X12345678", "MUELLER", "ANNA",
                     "900101", "F", "300630")
de = parse_mrz(f"{de1}\n{de2}") or {}
check("TD2 detected", de.get("format") == "TD2", str(de.get("format")))
check("TD2 surname", de.get("surname") == "MUELLER", str(de.get("surname")))
check("TD2 passport number", de.get("passport_number") == "X12345678",
      str(de.get("passport_number")))
check("TD2 nationality", de.get("nationality") == "German",
      str(de.get("nationality")))
check("TD2 DOB", de.get("date_of_birth") == "01/01/1990",
      str(de.get("date_of_birth")))

td1a, td1b, td1c = build_td1("UTO", "D23145890", "ERIKSSON", "ANNA MARIA",
                             "740812", "F", "120415")
id_card = parse_mrz("\n".join([td1a, td1b, td1c])) or {}
check("TD1 detected", id_card.get("format") == "TD1", str(id_card.get("format")))
check("TD1 surname", id_card.get("surname") == "ERIKSSON",
      str(id_card.get("surname")))
check("TD1 given names", id_card.get("given_names") == "ANNA MARIA",
      str(id_card.get("given_names")))
check("TD1 document number", id_card.get("passport_number") == "D23145890",
      str(id_card.get("passport_number")))
check("TD1 DOB", id_card.get("date_of_birth") == "12/08/1974",
      str(id_card.get("date_of_birth")))
check("TD1 sex", id_card.get("sex") == "Female", str(id_card.get("sex")))
check("TD1 expiry", id_card.get("expiry_date") == "15/04/2012",
      str(id_card.get("expiry_date")))

# OCR damage: lowercase pad glyphs after names, spaces between MRZ characters.
damaged = (
    "P<GBRSMITH<<JOHN<ANDREW<<<<<<<<<<<<<<<<d<d<d\n"
    "5330 16957 1GBR 8803159M3107243A1234567<<<<<<68"
)
damaged_parsed = parse_mrz(damaged) or {}
check("Damaged MRZ still yields surname",
      damaged_parsed.get("surname") == "SMITH",
      str(damaged_parsed.get("surname")))
check("Damaged MRZ still yields given names",
      damaged_parsed.get("given_names") == "JOHN ANDREW",
      str(damaged_parsed.get("given_names")))
check("Junk prose is not read as an MRZ line",
      parse_mrz("Authority: HM PASSPORT OFFICE\nNo MRZ here.") is None)

# ---------------------------------------------------------------------------
# 3. Country-aware passport labels
# ---------------------------------------------------------------------------
print("\n=== 3. Country-aware passport labels ===")
import passport_fields

GERMAN = """
FEDERAL REPUBLIC OF GERMANY / BUNDESREPUBLIK DEUTSCHLAND
PASSPORT / REISEPASS
Passport No. / Reisepass Nr.: C01X00T47
Surname / Name: MUELLER
Given names / Vornamen: ANNA MARIA
Nationality / Staatsangehoerigkeit: DEUTSCH
Date of birth / Geburtsdatum: 01.01.1990
Sex / Geschlecht: F
Place of birth / Geburtsort: BERLIN
Date of issue / Ausstellungsdatum: 12.05.2021
Date of expiry / Gueltig bis: 11.05.2031
Authority / Behoerde: STADT BERLIN
Address / Adresse: ALEXANDERPLATZ 1
10178 BERLIN
"""
de_labels = passport_fields.extract_passport_fields(GERMAN, None)["values"]
check("DE label surname", de_labels.get("surname") == "MUELLER",
      str(de_labels.get("surname")))
check("DE label given names", de_labels.get("given_names") == "ANNA MARIA",
      str(de_labels.get("given_names")))
check("DE label passport number", de_labels.get("passport_number") == "C01X00T47",
      str(de_labels.get("passport_number")))
check("DE label dotted DOB normalised",
      de_labels.get("date_of_birth") == "01/01/1990",
      str(de_labels.get("date_of_birth")))
check("DE label sex", de_labels.get("sex") == "Female",
      str(de_labels.get("sex")))
check("DE label place of birth", de_labels.get("place_of_birth") == "BERLIN",
      str(de_labels.get("place_of_birth")))
check("DE label issue date", de_labels.get("issue_date") == "12/05/2021",
      str(de_labels.get("issue_date")))
check("DE label expiry", de_labels.get("expiry_date") == "11/05/2031",
      str(de_labels.get("expiry_date")))
check("DE label issuing authority",
      de_labels.get("issuing_authority") == "STADT BERLIN",
      str(de_labels.get("issuing_authority")))
check("DE label address block",
      de_labels.get("address") == "ALEXANDERPLATZ 1, 10178 BERLIN",
      str(de_labels.get("address")))
check("No country of birth is invented",
      de_labels.get("country_of_birth") is None,
      str(de_labels.get("country_of_birth")))

FRENCH = """
PASSEPORT / PASSPORT
Nom / Surname: DUPONT
Prenoms / Given names: JEAN PAUL
Nationalite / Nationality: FRANCAISE
Date de naissance / Date of birth: 15.03.1988
Sexe / Sex: M
Lieu de naissance / Place of birth: LYON
Date de delivrance / Date of issue: 20/06/2022
Date d'expiration / Date of expiry: 19/06/2032
Autorite / Authority: PREFECTURE DU RHONE
"""
fr_labels = passport_fields.extract_passport_fields(FRENCH, None)["values"]
check("FR label surname", fr_labels.get("surname") == "DUPONT",
      str(fr_labels.get("surname")))
check("FR label sex", fr_labels.get("sex") == "Male", str(fr_labels.get("sex")))
check("FR label place of birth", fr_labels.get("place_of_birth") == "LYON",
      str(fr_labels.get("place_of_birth")))
check("FR label issue date", fr_labels.get("issue_date") == "20/06/2022",
      str(fr_labels.get("issue_date")))
check("FR label expiry", fr_labels.get("expiry_date") == "19/06/2032",
      str(fr_labels.get("expiry_date")))

SPANISH = """
PASAPORTE
Apellidos: GARCIA LOPEZ
Nombres: MARIA
Nacionalidad: ESPANOLA
Fecha de nacimiento: 02/02/1985
Sexo: F
Lugar de nacimiento: MADRID
Fecha de expedicion: 03/03/2020
Fecha de caducidad: 02/03/2030
Autoridad: DIRECCION GENERAL DE POLICIA
"""
es_labels = passport_fields.extract_passport_fields(SPANISH, None)["values"]
check("ES label surname", es_labels.get("surname") == "GARCIA LOPEZ",
      str(es_labels.get("surname")))
check("ES label DOB", es_labels.get("date_of_birth") == "02/02/1985",
      str(es_labels.get("date_of_birth")))
check("ES label expiry", es_labels.get("expiry_date") == "02/03/2030",
      str(es_labels.get("expiry_date")))
check("ES label authority",
      es_labels.get("issuing_authority") == "DIRECCION GENERAL DE POLICIA",
      str(es_labels.get("issuing_authority")))

mrz_only = passport_fields.extract_passport_fields(
    f"{line1}\n{line2}", parse_mrz(f"{line1}\n{line2}"))["values"]
check("MRZ-only passport has no invented address",
      mrz_only.get("address") is None, str(mrz_only.get("address")))
check("MRZ-only passport has no invented place of birth",
      mrz_only.get("place_of_birth") is None,
      str(mrz_only.get("place_of_birth")))

# ---------------------------------------------------------------------------
# 4. Passport inside the pipeline: standard vs additional fields
# ---------------------------------------------------------------------------
print("\n=== 4. Passport pipeline fields ===")
from field_extraction import analyze_document
from ocr_engine import OcrDocument, OcrLine, OcrPage


def make_document(name: str, page_texts: list[str],
                  confidence: float = 88.0) -> OcrDocument:
    pages = []
    for index, text in enumerate(page_texts, start=1):
        lines = [OcrLine(line.strip(), confidence)
                 for line in text.splitlines() if line.strip()]
        pages.append(OcrPage(index, text, "ocr", confidence, 0, lines))
    joined = "\n\n".join(
        f"===== PDF PAGE {page.page_number} (OCR) =====\n{page.text}"
        for page in pages
    )
    return OcrDocument(name, pages, joined, "auto")


PASSPORT_TEXT = f"""UNITED KINGDOM OF GREAT BRITAIN AND NORTHERN IRELAND
PASSPORT / PASSEPORT
Passport No.: 533016957
Surname: SMITH
Given names: JOHN ANDREW
Nationality: BRITISH
Date of birth: 15.03.1988
Sex: M
Place of birth: LONDON
Date of issue: 01.08.2021
Date of expiry: 24.07.2031
Authority: HM PASSPORT OFFICE
Address: 10 DOWNING STREET
LONDON SW1A 2AA
{line1}
{line2}
"""
passport = analyze_document(make_document("british.png", [PASSPORT_TEXT]), [],
                            schema_available=False)
check("International passport classified", passport["doc_type"] == "passport",
      str(passport["doc_type"]))
standard = {field.field_name: field for field in passport["fields"]}
additional = {field.field_name: field for field in passport["additional_fields"]}
check("Passport number from MRZ",
      standard["Passport Number"].value == "533016957",
      str(standard["Passport Number"].value))
check("Passport nationality country-aware",
      standard["Nationality"].value == "British",
      str(standard["Nationality"].value))
check("Passport DOB from MRZ",
      standard["Date of Birth"].value == "15/03/1988",
      str(standard["Date of Birth"].value))
check("Passport city of birth from label",
      standard["City of Birth"].value == "LONDON",
      str(standard["City of Birth"].value))
check("Passport issue date from label",
      standard["Passport Issue Date"].value == "01/08/2021",
      str(standard["Passport Issue Date"].value))
check("Passport issuing country from MRZ/label",
      standard["Passport Issue Country"].value == "United Kingdom",
      str(standard["Passport Issue Country"].value))
check("Extended address kept as additional field",
      additional.get("Passport Address") is not None and
      "10 DOWNING STREET" in (additional["Passport Address"].value or ""))
check("Issuing authority kept as additional field",
      additional.get("Issuing Authority") is not None and
      additional["Issuing Authority"].value == "HM PASSPORT OFFICE",
      str((additional.get("Issuing Authority") or {}).value
          if additional.get("Issuing Authority") else None))
check("MRZ format reported", additional.get("MRZ Format") is not None and
      additional["MRZ Format"].value == "TD3")
check("Personal number risk flagged as additional",
      additional.get("Personal Number") is not None and
      additional["Personal Number"].value == "A1234567")
check("Additional passport fields carry page",
      additional["Passport Address"].page == 1,
      str(additional["Passport Address"].page))
check("Additional passport fields carry confidence",
      additional["Passport Address"].confidence > 0,
      str(additional["Passport Address"].confidence))
check("Nothing non-schema leaked into standard fields",
      all(field.in_schema for field in passport["fields"]))
check("No fabricated country of birth",
      standard["Country of Birth"].value is None,
      str(standard["Country of Birth"].value))

# Country-specific number validation note.
us1, us2 = build_td3("GBR", "C01X00T47", "JONES", "PETER",
                     "850505", "M", "290415")
odd = analyze_document(
    make_document("odd_number.png", [f"{us1}\n{us2}"]), [], schema_available=False)
odd_fields = {field.field_name: field for field in odd["fields"]}
check("Number format mismatch recorded as a note",
      bool(odd_fields["Passport Number"].note) and
      "format" in (odd_fields["Passport Number"].note or "").lower(),
      str(odd_fields["Passport Number"].note))

# Indian behaviour is preserved, but the inference is labelled as such.
INDIAN_TEXT = """REPUBLIC OF INDIA
Surname
CHILUKURI
Given Name(s)
PARASHAR
Place of Birth
BENGALURU
P<INDCHILUKURI<<PARASHAR<<<<<<<<<<<<<<<<<<<
R6974694<8IND9610312M2711221<<<<<<<<<<<<<<06
"""
indian = analyze_document(make_document("indian.png", [INDIAN_TEXT]), [],
                          schema_available=False)
indian_fields = {field.field_name: field for field in indian["fields"]}
check("Indian passport still reports country of birth",
      indian_fields["Country of Birth"].value == "India",
      str(indian_fields["Country of Birth"].value))
check("Inferred country of birth is marked as derived",
      "Derived" in (indian_fields["Country of Birth"].note or ""),
      str(indian_fields["Country of Birth"].note))

# A foreign passport with no expiry label and no MRZ must not guess a date.
NO_EXPIRY = """FEDERAL REPUBLIC OF GERMANY
PASSPORT
Passport No.: C01X00T47
Surname: MUELLER
Given names: ANNA
Date of birth: 01.01.1990
Date of issue: 12.05.2021
"""
no_expiry = analyze_document(make_document("no_expiry.png", [NO_EXPIRY]), [],
                             schema_available=False)
no_expiry_fields = {field.field_name: field for field in no_expiry["fields"]}
check("Missing expiry date is not fabricated",
      no_expiry_fields["Passport Expiry Date"].value is None,
      str(no_expiry_fields["Passport Expiry Date"].value))

# ---------------------------------------------------------------------------
# 5. Semester marksheet subject tables
# ---------------------------------------------------------------------------
print("\n=== 5. Semester marksheet tables ===")
import subject_extraction
from subject_extraction import (extract_subjects, subject_field_name,
                                subject_field_value)

HEADER_LAYOUT = """
SRI SIDDHARTHA INSTITUTE OF TECHNOLOGY
SEMESTER III EXAMINATION - NOV 2025
Course Code   Course Title              Internal  External  Total  Credits  Grade  Result
CS301         Data Structures           18        52        70     4        A      PASS
CS302         Operating Systems         20        48        68     4        B+     PASS
MA301         Discrete Mathematics      15        45        60     3        B      PASS
"""
rows = extract_subjects(HEADER_LAYOUT)
check("Header layout: three subjects", len(rows) == 3, str(len(rows)))
first = rows[0] if rows else None
check("Header layout: code", getattr(first, "code", None) == "CS301",
      str(getattr(first, "code", None)))
check("Header layout: name", getattr(first, "name", None) == "Data Structures",
      str(getattr(first, "name", None)))
check("Header layout: internal", getattr(first, "internal", None) == "18",
      str(getattr(first, "internal", None)))
check("Header layout: external", getattr(first, "external", None) == "52",
      str(getattr(first, "external", None)))
check("Header layout: total", getattr(first, "total", None) == "70",
      str(getattr(first, "total", None)))
check("Header layout: credits", getattr(first, "credits", None) == "4",
      str(getattr(first, "credits", None)))
check("Header layout: grade", getattr(first, "grade", None) == "A",
      str(getattr(first, "grade", None)))
check("Header layout: result", getattr(first, "result", None) == "PASS",
      str(getattr(first, "result", None)))
check("Header layout: semester label",
      getattr(first, "semester", None) == "3", str(getattr(first, "semester", None)))
check("Header layout: field name is meaningful",
      subject_field_name(first, 1) ==
      "Semester 3 · Subject 01 · CS301 Data Structures",
      subject_field_name(first, 1))

SINGLE_SPACE = """
SEMESTER 4
CS401 Design and Analysis of Algorithms 22 55 77 4 O PASS
CS402 Computer Networks 19 47 66 3 A PASS
"""
rows = extract_subjects(SINGLE_SPACE)
check("Single-space layout: two subjects", len(rows) == 2, str(len(rows)))
first = rows[0] if rows else None
check("Single-space layout: long name preserved",
      getattr(first, "name", None) == "Design and Analysis of Algorithms",
      str(getattr(first, "name", None)))
check("Single-space layout: internal/external/total",
      (getattr(first, "internal", None), getattr(first, "external", None),
       getattr(first, "total", None)) == ("22", "55", "77"),
      str((getattr(first, "internal", None), getattr(first, "external", None),
           getattr(first, "total", None))))
check("Single-space layout: credits/grade/result",
      (getattr(first, "credits", None), getattr(first, "grade", None),
       getattr(first, "result", None)) == ("4", "O", "PASS"),
      str((getattr(first, "credits", None), getattr(first, "grade", None),
           getattr(first, "result", None))))

NO_HEADER = """
Semester 1
Data Structures  18  52  70  4  A
Operating Systems 20 48 68 3 B+
"""
rows = extract_subjects(NO_HEADER)
check("No-header layout: two subjects", len(rows) == 2, str(len(rows)))
first = rows[0] if rows else None
check("No-header layout: sum-derived internal/external/total",
      (getattr(first, "internal", None), getattr(first, "external", None),
       getattr(first, "total", None)) == ("18", "52", "70"),
      str((getattr(first, "internal", None), getattr(first, "external", None),
           getattr(first, "total", None))))
check("No-header layout: credits and grade",
      (getattr(first, "credits", None), getattr(first, "grade", None)) ==
      ("4", "A"),
      str((getattr(first, "credits", None), getattr(first, "grade", None))))

GRADE_ONLY = """
Semester  Course Code  Course Title        Credits  Grade
1         CS101        Programming         4        A
1         MA101        Calculus            4        B
2         CS201        Data Structures     4        A+
"""
rows = extract_subjects(GRADE_ONLY)
check("Grade-only layout: three subjects", len(rows) == 3, str(len(rows)))
check("Grade-only layout: semester column drives grouping",
      [row.semester for row in rows] == ["1", "1", "2"],
      str([row.semester for row in rows]))
check("Grade-only layout: credits and grade",
      (rows[0].credits, rows[0].grade) == ("4", "A"),
      str((rows[0].credits, rows[0].grade)))

PIPE = """
Semester|Subject Code|Subject Name|Internal|External|Total|Credits|Grade|Result
1|CS101|Programming|18|52|70|4|A|PASS
2|CS201|Data Structures|20|50|70|4|A|PASS
"""
rows = extract_subjects(PIPE)
check("Pipe layout: two subjects", len(rows) == 2, str(len(rows)))
check("Pipe layout: values", (rows[0].internal, rows[0].external,
                              rows[0].total, rows[0].credits,
                              rows[0].grade) == ("18", "52", "70", "4", "A"),
      str((rows[0].internal, rows[0].external, rows[0].total,
           rows[0].credits, rows[0].grade)))

check("Header rows never become subjects",
      all("subject" not in row.name.lower() for row in rows))
check("Footer lines never become subjects",
      not any(row.name.upper().startswith("CGPA")
              for row in extract_subjects("Semester 1\nCGPA: 8.5\n")))

# ---------------------------------------------------------------------------
# 6. Degree transcript semester grouping
# ---------------------------------------------------------------------------
print("\n=== 6. Degree transcript grouping ===")
TRANSCRIPT_PAGE_1 = """
VISVESVARAYA TECHNOLOGICAL UNIVERSITY
CONSOLIDATED GRADE CARD - BACHELOR OF ENGINEERING
Student Name: RAVI KUMAR
Semester: III
Course Code   Course Title              Credits  Grade  Result
CS301         Data Structures           4        A      PASS
CS302         Operating Systems         3        B+     PASS
MA301         Discrete Mathematics      4        A      PASS
SGPA: 8.6
"""
TRANSCRIPT_PAGE_2 = """
Semester: IV
Course Code   Course Title              Credits  Grade  Result
CS401         Compiler Design           4        O      PASS
CS402         Computer Networks         3        A      PASS
SGPA: 8.8
Cumulative Grade Point Average (CGPA): 8.42
"""
transcript_doc = analyze_document(
    make_document("transcript.pdf", [TRANSCRIPT_PAGE_1, TRANSCRIPT_PAGE_2]),
    [], schema_available=False)
subjects = transcript_doc["subjects"]
check("Transcript subjects extracted", len(subjects) == 5, str(len(subjects)))
check("Transcript semester grouping preserved",
      [subject["semester"] for subject in subjects] == ["3", "3", "3", "4", "4"],
      str([subject["semester"] for subject in subjects]))
check("Transcript page provenance per subject",
      [subject["page"] for subject in subjects] == [1, 1, 1, 2, 2],
      str([subject["page"] for subject in subjects]))
check("Transcript credits preserved",
      [subject["credits"] for subject in subjects] == ["4", "3", "4", "4", "3"],
      str([subject["credits"] for subject in subjects]))
check("Transcript grades preserved",
      [subject["grade"] for subject in subjects] == ["A", "B+", "A", "O", "A"],
      str([subject["grade"] for subject in subjects]))

additional = {field.field_name: field
              for field in transcript_doc["additional_fields"]}
subject_fields = [name for name in additional if "Subject" in name]
check("Every transcript subject is a separate additional field",
      len(subject_fields) == 5, str(len(subject_fields)))
check("Transcript subject rows keep page and confidence",
      all(additional[name].page and additional[name].confidence > 0
          for name in subject_fields))
check("Transcript subject field keeps semester grouping",
      any(name.startswith("Semester 4 · Subject 01") for name in subject_fields),
      str(subject_fields[:2]))

# ---------------------------------------------------------------------------
# 7. Separation from the Excel master schema
# ---------------------------------------------------------------------------
print("\n=== 7. Excel schema separation ===")
from excel_driven_ocr import load_schema

schema_path = Path(MASTER_EXCEL)
if not schema_path.exists():
    skip("Excel schema separation", f"{schema_path} missing")
    schema = []
    schema_names = set()
else:
    schema = load_schema(schema_path)
    schema_names = {field["field_name"] for field in schema}

passport_with_schema = analyze_document(
    make_document("british.pdf", [PASSPORT_TEXT]), schema,
    schema_available=bool(schema))
check("Schema passport standard fields are schema fields",
      all(field.field_name in schema_names
          for field in passport_with_schema["fields"]),
      str([field.field_name for field in passport_with_schema["fields"]
           if field.field_name not in schema_names][:5]))
check("Schema passport additional fields are outside the schema",
      all(field.field_name not in schema_names
          for field in passport_with_schema["additional_fields"]))
check("Schema passport keeps both sections non-empty",
      bool(passport_with_schema["fields"]) and
      bool(passport_with_schema["additional_fields"]))

marksheet_with_schema = analyze_document(
    make_document("sem3.pdf", [HEADER_LAYOUT]), schema,
    schema_available=bool(schema))
standard_names = {field.field_name for field in marksheet_with_schema["fields"]}
additional_names = {field.field_name
                    for field in marksheet_with_schema["additional_fields"]}
check("Semester marksheet subjects stay outside the schema",
      all("Subject" in name for name in additional_names
          if name.startswith("Semester")))
check("Standard and additional sections do not overlap",
      not (standard_names & additional_names),
      str(list(standard_names & additional_names)[:5]))
check("Subject rows survive alongside schema fields",
      len([name for name in additional_names if "Data Structures" in name]) == 1,
      str([name for name in additional_names if "Data Structures" in name]))

# ---------------------------------------------------------------------------
# 8. Consolidation, exports and redaction
# ---------------------------------------------------------------------------
print("\n=== 8. Consolidation and exports ===")
from field_extraction import build_csv_rows, consolidate

record = consolidate([{
    "file_name": "british.pdf",
    "doc_type": passport_with_schema["doc_type"],
    "page_count": 1,
    "mean_confidence": 88.0,
    "fields": passport_with_schema["fields"],
    "additional_fields": passport_with_schema["additional_fields"],
    "subjects": passport_with_schema["subjects"],
}, {
    "file_name": "sem3.pdf",
    "doc_type": marksheet_with_schema["doc_type"],
    "page_count": 1,
    "mean_confidence": 88.0,
    "fields": marksheet_with_schema["fields"],
    "additional_fields": marksheet_with_schema["additional_fields"],
    "subjects": marksheet_with_schema["subjects"],
}])
check("Consolidated record keeps subjects",
      len(record["subjects"]) == 3, str(len(record["subjects"])))
check("Consolidated summary counts subjects",
      record["summary"]["subjects_extracted"] == 3,
      str(record["summary"].get("subjects_extracted")))
check("Consolidated subjects carry source document",
      all(item.get("source_doc") == "sem3.pdf" for item in record["subjects"]))

csv_rows = build_csv_rows(record)
subject_rows = [row for row in csv_rows
                if row["section"] == "additional" and "Subject" in row["field_name"]]
check("Subject rows exported to CSV", len(subject_rows) == 3,
      str(len(subject_rows)))
check("Subject CSV rows keep page numbers",
      all(str(row["page"]) == "1" for row in subject_rows),
      str([row["page"] for row in subject_rows]))
check("Subject CSV rows keep full subject names",
      any("Data Structures" in row["field_name"] for row in subject_rows))
redacted = {row["field_name"]: row["value"] for row in csv_rows}
check("Redacted CSV masks personal number",
      redacted.get("Personal Number") == "***REDACTED***",
      str(redacted.get("Personal Number")))
check("Redacted CSV keeps MRZ format visible",
      redacted.get("MRZ Format") == "TD3", str(redacted.get("MRZ Format")))

# ---------------------------------------------------------------------------
# 9. End-to-end OCR on generated samples
# ---------------------------------------------------------------------------
print("\n=== 9. End-to-end OCR on generated samples ===")
if not TESSERACT_AVAILABLE:
    skip("OCR international samples", "Tesseract not found at TESSERACT_EXE")
else:
    import pymupdf

    from pipeline import process_uploads

    class Upload:
        def __init__(self, data: bytes, name: str):
            self._data = data
            self.name = name
            self.size = len(data)

        def getvalue(self) -> bytes:
            return self._data

    def render_lines_png(lines, width=700, height=1000) -> bytes:
        doc = pymupdf.open()
        page = doc.new_page(width=width, height=height)
        y = 50
        for text, x, font, size in lines:
            page.insert_text((x, y), text, fontname=font, fontsize=size)
            y += 22
        png = doc[0].get_pixmap(dpi=200).tobytes("png")
        doc.close()
        return png

    def render_table_pages(page_specs, header, rows_per_page, columns,
                           width=820, height=700) -> bytes:
        source = pymupdf.open()
        for spec, rows in zip(page_specs, rows_per_page):
            page = source.new_page(width=width, height=height)
            y = 50
            for text, font, x, size in spec:
                page.insert_text((x, y), text, fontname=font, fontsize=size)
                y += 22
            y += 8
            for label, x in zip(header, columns):
                page.insert_text((x, y), label, fontname="hebo", fontsize=9)
            y += 18
            for row in rows:
                for value, x in zip(row, columns):
                    page.insert_text((x, y), value, fontname="helv", fontsize=9)
                y += 18
        images = [source[i].get_pixmap(dpi=200).tobytes("png")
                  for i in range(len(source))]
        source.close()

        pdf = pymupdf.open()
        for png in images:
            page = pdf.new_page(width=width, height=height)
            page.insert_image(page.rect, stream=png)
        data = pdf.tobytes()
        pdf.close()
        return data

    # --- International passport scan ---
    passport_png = render_lines_png([
        ("UNITED KINGDOM OF GREAT BRITAIN AND NORTHERN IRELAND", 50, "helv", 13),
        ("PASSPORT", 50, "hebo", 16),
        ("Passport No.: 533016957", 50, "helv", 12),
        ("Surname: SMITH", 50, "helv", 12),
        ("Given names: JOHN ANDREW", 50, "helv", 12),
        ("Nationality: BRITISH", 50, "helv", 12),
        ("Date of birth: 15.03.1988", 50, "helv", 12),
        ("Sex: M", 50, "helv", 12),
        ("Place of birth: LONDON", 50, "helv", 12),
        ("Date of issue: 01.08.2021", 50, "helv", 12),
        ("Date of expiry: 24.07.2031", 50, "helv", 12),
        ("Authority: HM PASSPORT OFFICE", 50, "helv", 12),
        ("Address: 10 DOWNING STREET", 50, "helv", 12),
        ("LONDON SW1A 2AA", 50, "helv", 12),
        (line1, 50, "cour", 12),
        (line2, 50, "cour", 12),
    ])
    scanned = process_uploads([Upload(passport_png, "british_scan.png")], None)[0]
    check("OCR passport classified", scanned["doc_type"] == "passport",
          str(scanned["doc_type"]))
    scanned_fields = {field.field_name: field.value for field in scanned["fields"]}
    check("OCR passport number read", scanned_fields.get("Passport Number") ==
          "533016957", str(scanned_fields.get("Passport Number")))
    check("OCR passport surname read", scanned_fields.get("Surname / Family Name") ==
          "SMITH", str(scanned_fields.get("Surname / Family Name")))
    check("OCR passport nationality country-aware",
          scanned_fields.get("Nationality") == "British",
          str(scanned_fields.get("Nationality")))
    check("OCR passport DOB read", scanned_fields.get("Date of Birth") ==
          "15/03/1988", str(scanned_fields.get("Date of Birth")))
    scan_extra = {field.field_name: field.value
                  for field in scanned["additional_fields"]}
    check("OCR passport address read",
          "10 DOWNING STREET" in (scan_extra.get("Passport Address") or ""),
          str(scan_extra.get("Passport Address")))
    check("OCR passport place of birth read",
          scanned_fields.get("City of Birth") == "LONDON",
          str(scanned_fields.get("City of Birth")))

    # --- Individual semester marksheet scan ---
    semester_columns = [50, 120, 430, 495, 560, 625, 675, 730]
    semester_header = ["Code", "Course Title", "Internal", "External",
                       "Total", "Credits", "Grade", "Result"]
    semester_rows = [
        ["CS301", "Data Structures", "18", "52", "70", "4", "A", "PASS"],
        ["CS302", "Operating Systems", "20", "48", "68", "4", "B+", "PASS"],
        ["MA301", "Discrete Mathematics", "15", "45", "60", "3", "B", "PASS"],
    ]
    semester_pdf = render_table_pages(
        [[("JSS SCIENCE AND TECHNOLOGY UNIVERSITY", "hebo", 50, 14),
          ("SEMESTER 3 EXAMINATION - NOV 2025", "helv", 50, 11),
          ("Student Name: ASHA RAO", "helv", 50, 10),
          ("SGPA: 8.4", "helv", 50, 10)]],
        semester_header, [semester_rows], semester_columns)
    semester_scan = process_uploads(
        [Upload(semester_pdf, "semester3.pdf")], None,
        forced_type="semester_marksheet")[0]
    scan_subjects = semester_scan.get("subjects") or []
    check("OCR semester marksheet subjects", len(scan_subjects) == 3,
          str(len(scan_subjects)))
    first_scan = scan_subjects[0] if scan_subjects else {}
    check("OCR semester marks read",
          (first_scan.get("internal"), first_scan.get("external"),
           first_scan.get("total"), first_scan.get("credits"),
           first_scan.get("grade"), first_scan.get("result")) ==
          ("18", "52", "70", "4", "A", "PASS"),
          str((first_scan.get("internal"), first_scan.get("external"),
               first_scan.get("total"), first_scan.get("credits"),
               first_scan.get("grade"), first_scan.get("result"))))
    check("OCR semester grouping", first_scan.get("semester") == "3",
          str(first_scan.get("semester")))
    scan_extra = {field.field_name: field for field
                  in semester_scan["additional_fields"]}
    check("OCR semester subjects shown in Additional Fields",
          sum(1 for name in scan_extra if "Subject" in name) == 3,
          str([name for name in scan_extra if "Subject" in name]))
    check("OCR subject additional fields carry page and confidence",
          all(field.page == 1 and field.confidence > 0
              for name, field in scan_extra.items() if "Subject" in name))

    # --- Degree transcript scan (two pages, two semesters) ---
    transcript_page_specs = [
        [("VISVESVARAYA TECHNOLOGICAL UNIVERSITY", "hebo", 40, 14),
         ("CONSOLIDATED GRADE CARD - BACHELOR OF ENGINEERING", "helv", 40, 11),
         ("Student Name: RAVI KUMAR", "helv", 40, 10),
         ("Semester: III", "hebo", 40, 11)],
        [("Semester: IV", "hebo", 40, 11),
         ("Cumulative Grade Point Average (CGPA): 8.42", "helv", 40, 10)],
    ]
    transcript_columns = [45, 140, 440, 520, 610]
    transcript_header = ["Course Code", "Course Title", "Credits", "Grade",
                         "Result"]
    transcript_rows = [
        [["CS301", "Data Structures", "4", "A", "PASS"],
         ["CS302", "Operating Systems", "3", "B+", "PASS"],
         ["MA301", "Discrete Mathematics", "4", "A", "PASS"]],
        [["CS401", "Compiler Design", "4", "O", "PASS"],
         ["CS402", "Computer Networks", "3", "A", "PASS"]],
    ]
    transcript_pdf = render_table_pages(
        transcript_page_specs, transcript_header, transcript_rows,
        transcript_columns)
    transcript_scan = process_uploads(
        [Upload(transcript_pdf, "degree_transcript_scan.pdf")], None,
        forced_type="degree_transcript")[0]
    scan_subjects = transcript_scan.get("subjects") or []
    check("OCR transcript subjects across pages", len(scan_subjects) == 5,
          str(len(scan_subjects)))
    check("OCR transcript semesters grouped",
          [subject.get("semester") for subject in scan_subjects] ==
          ["3", "3", "3", "4", "4"],
          str([subject.get("semester") for subject in scan_subjects]))
    check("OCR transcript page numbers",
          [subject.get("page") for subject in scan_subjects] == [1, 1, 1, 2, 2],
          str([subject.get("page") for subject in scan_subjects]))
    check("OCR transcript credits read",
          [subject.get("credits") for subject in scan_subjects] ==
          ["4", "3", "4", "4", "3"],
          str([subject.get("credits") for subject in scan_subjects]))

# ---------------------------------------------------------------------------
# Summary
# ---------------------------------------------------------------------------
print("\n" + "=" * 60)
print(f"  PASSED : {PASS_COUNT}")
print(f"  FAILED : {FAIL_COUNT}")
print(f"  SKIPPED: {SKIP_COUNT}")
print("=" * 60)

sys.exit(1 if FAIL_COUNT else 0)
