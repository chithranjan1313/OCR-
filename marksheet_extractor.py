
from __future__ import annotations
import re
from typing import Any

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _clean(val: str) -> str:
    """Strip leading/trailing whitespace and artefacts."""
    return re.sub(r"\s+", " ", val or "").strip(" |:.-\t")


def _first_match(patterns: list[str], text: str, flags: int = re.I) -> str | None:
    """Return group(1) of the first pattern that matches, else None."""
    for pat in patterns:
        m = re.search(pat, text, flags)
        if m:
            val = _clean(m.group(1))
            return val if val else None
    return None

def _extract_student_details(text: str) -> dict[str, Any]:
    """Extract student-level header fields."""
    lines = [_clean(l) for l in text.splitlines() if _clean(l)]
    normalized = "\n".join(lines)

    def ml(labels: list[str]) -> str | None:
        """Multi-line: label on one line, value on next."""
        for idx, line in enumerate(lines):
            lower = line.lower()
            for lbl in labels:
                if re.search(r"(^|[\s/])" + re.escape(lbl) + r"\s*$", lower):
                    for j in range(idx + 1, min(idx + 4, len(lines))):
                        cand = _clean(lines[j])
                        if cand:
                            return cand
        return None

    def inline(labels: list[str]) -> str | None:
        for line in lines:
            for lbl in labels:
                m = re.search(
                    r"(?<!\w)" + re.escape(lbl) + r"\s*[:\-]?\s*(.+?)$", line, re.I)
                if m:
                    val = _clean(m.group(1))
                    if val and not re.fullmatch(
                            r"(?:name|roll|number|reg|registration)", val, re.I):
                        return val
        return None

    student_name = (
        inline(["student name", "name of student", "name of the student", "candidate name"])
        or ml(["student name", "name", "name of student"])
    )
    reg_number = (
        _first_match([
            r"(?:registration\s+no|reg\.?\s*no|register\s+no|enroll(?:ment)?\s+no)[.:\s]+([A-Z0-9/-]{4,20})",
        ], normalized)
        or inline(["registration no", "reg no", "enrolment no"])
    )
    roll_number = (
        _first_match([
            r"(?:roll\s+no|roll\s+number)[.:\s]+([A-Z0-9/-]{3,15})",
        ], normalized)
        or inline(["roll no", "roll number"])
    )
    institution = (
        _first_match([
            r"(?:university|college|institute|institution)\s*[:\-]?\s*([A-Z][A-Za-z &().,'-]{5,80})",
        ], normalized)
        or ml(["university", "college", "institution"])
    )
    course = (
        _first_match([
            r"(?:course|programme|program|degree)\s*[:\-]\s*(.+?)$",
        ], normalized)
        or inline(["course", "programme", "degree"])
    )
    branch = (
        _first_match([
            r"(?:branch|specialization|stream|department)\s*[:\-]\s*(.+?)$",
        ], normalized)
        or inline(["branch", "specialization", "department"])
    )
    cgpa = (
        _first_match([
            r"(?:cumulative\s+grade\s+point\s+average|cgpa|overall\s+cgpa)\s*[:\-]?\s*(\d+(?:\.\d+)?)",
            r"cgpa\s*[:=]\s*(\d+(?:\.\d+)?)",
        ], normalized)
    )
    total_marks_m = _first_match([
        r"(?:grand\s+total|total\s+marks\s+obtained|total\s+marks)\s*[:\-]?\s*(\d+(?:\.\d+)?)",
    ], normalized)
    result = (
        _first_match([
            r"(?:final\s+result|overall\s+result|result)\s*[:\-]\s*(PASS|FAIL|DISTINCTION|FIRST CLASS|SECOND CLASS|[A-Z ]{3,30})",
        ], normalized, re.I)
    )
    passing_year = _first_match([
        r"(?:passing\s+year|year\s+of\s+passing|year\s+of\s+completion|awarded\s+in)\s*[:\-]?\s*(\d{4})",
        r"\b(20\d{2})\b",
    ], normalized)

    return {
        "Student Name": student_name or "NA",
        "Registration / Roll Number": reg_number or roll_number or "NA",
        "Institution": institution or "NA",
        "Course / Qualification": course or "NA",
        "Branch / Specialization": branch or "NA",
        "Overall CGPA": cgpa or "NA",
        "Total Marks": total_marks_m or "NA",
        "Overall Result": result or "NA",
        "Passing Year": passing_year or "NA",
    }


# ---------------------------------------------------------------------------
# Semester / subject table extraction
# ---------------------------------------------------------------------------

_SEM_HEADER = re.compile(
    r"(?:semester|sem)\s*[:\-]?\s*([IVX\d]+)|"
    r"(?:year|yr)\s*[:\-]?\s*([IVX\d]+)",
    re.I,
)

_MARKS_ROW = re.compile(
    r"([A-Za-z][A-Za-z0-9 /&().,\-]{3,60}?)"   # subject name
    r"\s{2,}"                                    # separator
    r"(\d{1,3}(?:\.\d{1,2})?)"                  # marks / grade point
    r"(?:\s+(\d{1,3}(?:\.\d{1,2})?))?",         # optional max marks
)

_GRADE_ROW = re.compile(
    r"([A-Za-z][A-Za-z0-9 /&().,\-]{3,60}?)"   # subject name
    r"\s{2,}"                                    # separator
    r"([A-F][+-]?|\d+(?:\.\d+)?)"               # grade letter or point
    r"(?:\s+(\d+(?:\.\d+)?))?",                 # optional credits
)

_SGPA_LINE = re.compile(
    r"(?:sgpa|semester\s+gpa|semester\s+grade\s+point)\s*[:\-]?\s*(\d+(?:\.\d+)?)",
    re.I,
)

def _extract_semester_data(text: str) -> list[dict]:
    """
    Parse semester blocks from the OCR text.

    Returns a list of semester dicts, each with:
      semester, sgpa, subjects (list of {name, marks_or_grade, credits})
    """
    semesters: list[dict] = []
    current_sem: dict | None = None
    lines = text.splitlines()

    for line in lines:
        line = line.strip()
        if not line:
            continue

        # Detect semester header
        sem_m = _SEM_HEADER.search(line)
        if sem_m and len(line) < 60:
            sem_label = (sem_m.group(1) or sem_m.group(2) or "?").strip()
            current_sem = {
                "semester": sem_label,
                "sgpa": "NA",
                "subjects": [],
            }
            semesters.append(current_sem)
            continue

        if current_sem is None:
            # Skip lines before any semester header
            continue

        # SGPA
        sgpa_m = _SGPA_LINE.search(line)
        if sgpa_m:
            current_sem["sgpa"] = sgpa_m.group(1)
            continue

        # Subject rows
        row_m = _MARKS_ROW.match(line)
        if not row_m:
            row_m = _GRADE_ROW.match(line)
        if row_m:
            subject_name = _clean(row_m.group(1))
            marks_or_grade = _clean(row_m.group(2))
            credits = _clean(row_m.group(3)) if row_m.lastindex >= 3 else "NA"
            # Filter out table header noise
            if not re.match(
                    r"(?:subject|code|name|sl|sr|s\.no|course|theory|practical|total)",
                    subject_name, re.I):
                current_sem["subjects"].append({
                    "subject": subject_name,
                    "marks_or_grade": marks_or_grade,
                    "credits": credits or "NA",
                })

    return semesters

# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------
def extract_consolidated_marksheet(ocr_text: str) -> dict:
    """
    Extract all fields from a consolidated marksheet.

    Returns a dict with:
      - student_details: dict of header fields
      - semesters: list of semester dicts
      - extraction_summary: counts
    """
    student = _extract_student_details(ocr_text)
    semesters = _extract_semester_data(ocr_text)

    total_subjects = sum(len(s["subjects"]) for s in semesters)
    extracted_header = sum(1 for v in student.values() if v and v != "NA")

    return {
        "student_details": student,
        "semesters": semesters,
        "extraction_summary": {
            "header_fields_extracted": extracted_header,
            "header_fields_total": len(student),
            "semesters_found": len(semesters),
            "subjects_found": total_subjects,
        },
    }
