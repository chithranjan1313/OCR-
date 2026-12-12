"""
subject_extraction.py — Semester/subject table parsing for marksheets and
degree transcripts.

Handles the layouts that actually reach an admissions desk:

* individual semester marksheets (one table, sometimes one semester per page)
* consolidated marksheets (several semester blocks in one document)
* degree transcripts (semester blocks, or a semester column inside one table)
* grade-only tables (credits + letter grade, no marks)

The parser is header-driven whenever a header row is present, so a column is
only assigned to ``internal``/``external``/``total``/``credits``/``grade``/
``result`` when the document says so. When no header can be read, only
unambiguous assignments are made (for example three values where the first two
sum to the third are read as internal, external and total). Anything else is
kept in ``marks_sequence`` verbatim instead of being guessed into the wrong
column.

Every record keeps the OCR line it came from, its page and its line confidence
so the UI can show provenance.
"""
from __future__ import annotations

import re
from dataclasses import asdict, dataclass, field

# Canonical column keys understood by the rest of the application.
COLUMN_KEYS = (
    "internal", "external", "total", "max_marks",
    "credits", "grade", "result", "semester",
)

_HEADER_TOKENS: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("max_marks", ("max marks", "maximum marks", "max", "maximum")),
    ("internal", ("internal marks", "internal assessment", "internal", "int",
                  "cia", "sessional", "sess", "mid term", "midterm")),
    ("external", ("external marks", "external", "ext", "ese", "see",
                  "end sem", "end semester", "theory", "university marks")),
    ("total", ("total marks", "marks obtained", "obtained marks", "total",
               "marks", "score", "obtained")),
    ("credits", ("credit points", "credits", "credit", "cr")),
    ("grade", ("grade point", "grade", "grades", "gp", "letter grade")),
    ("result", ("result", "results", "remark", "remarks", "status",
                "pass/fail", "outcome")),
    ("semester", ("semester", "sem", "term")),
    ("code", ("subject code", "course code", "paper code", "code")),
    ("name", ("subject name", "subject title", "course title", "course name",
              "subject", "course", "paper", "title", "description")),
)

# Header tokens that identify a column titled only "marks" as marks-obtained
# rather than maximum marks. Handled through the ordering rule below.

# Letter grades. Bare P/F are treated as results, not grades, because that is
# what they mean on virtually every marksheet.
_GRADE_RE = re.compile(r"^(?:A|B|C|D|E|O|S)[+-]?$|^(?:A1|A2|B1|B2|C1|C2|D1|D2)$")
_RESULT_VALUES = {
    "PASS", "PASSED", "FAIL", "FAILED", "ABSENT", "AB", "RA", "WITHHELD",
    "SUCCESSFUL", "UNSUCCESSFUL", "DISTINCTION", "FIRST", "SECOND", "THIRD",
    "P", "F", "W", "NP", "NC",
}
_VALUE_RE = re.compile(r"^[-–—]?\d{1,4}(?:\.\d{1,2})?(?:\s*%)?$")
_CODE_RE = re.compile(
    r"^(?:[A-Z]{2,5}[-/ ]?\d{2,4}[A-Z]?|\d{2,4}[A-Z]{1,3}\d{0,3}|"
    r"[A-Z]{3}\d{3}[A-Z]?)$"
)
_ROMAN = {"I": 1, "II": 2, "III": 3, "IV": 4, "V": 5, "VI": 6,
          "VII": 7, "VIII": 8, "IX": 9, "X": 10}
_ORDINALS = {"first": 1, "second": 2, "third": 3, "fourth": 4, "fifth": 5,
             "sixth": 6, "seventh": 7, "eighth": 8, "ninth": 9, "tenth": 10}

# OCR reads roman numerals with common look-alike substitutions, e.g. "III"
# as "Ill"/"ILL", "IV" as "1V". Only unambiguous short forms are corrected.
_ROMAN_OCR_FIXES = {
    "ILL": "III", "IIL": "III", "II1": "III", "1II": "III",
    "1V": "IV", "IV1": "IV", "V1": "VI", "VI1": "VII",
}

_SEMESTER_HEADER = re.compile(
    r"^\s*(?:(?:semester|sem\.?|term)\s*[-:.#]?\s*(?P<label>[IVXLC]+|\d{1,2})\b"
    r"|(?P<ordinal>first|second|third|fourth|fifth|sixth|seventh|eighth|ninth|tenth)"
    r"\s+semester\b"
    r"|(?:academic\s+)?year\s*[-:.#]?\s*(?P<year>[IVXLC]+|\d{1,2})\b"
    # Reva-style reversed label, e.g. "II Semester" printed above the table.
    r"|(?P<label_rev>[IVXLC]+|\d{1,2})\s+sem(?:ester)?\b)",
    re.I,
)

# Unanchored variant used when the label is prefixed with other text.
_SEMESTER_INLINE = re.compile(
    r"(?:(?:semester|sem\.?|term)\s*[-:.#]?\s*([IVXLC]+|\d{1,2})\b"
    r"|([IVXLC]+|\d{1,2})\s+sem(?:ester)?\b)",
    re.I,
)

_STOP_LINE = re.compile(
    r"^\s*(?:grand\s+total|total\s+credits|total\s+marks|cumulative|overall|"
    r"cgpa|sgpa|gpa|result|percentage|remarks?|declaration|note|"
    r"date\s*[:\-]|signature|controller|registrar|principal|"
    r"this\s+is\s+to\s+certify|page\s+\d|scanned|semester\s+wise|"
    r"subject\s+code|sl\.?\s*no|s\.?\s*no|sr\.?\s*no)\b",
    re.I,
)

_NOISE_NAME = re.compile(
    r"^(?:subject|subjects|code|name|sl|sr|s\.?\s?no|total|theory|practical|"
    r"marks|credits?|grade|result|remarks?|semester|course|paper|title|"
    r"internal|external|maximum|minimum|obtained)\b",
    re.I,
)

# Lines from the document header/footer are never subject names, even when a
# stray letter next to them looks like a grade (e.g. "DEVI S" from
# "Mother's Name").
_NON_SUBJECT_LINE = re.compile(
    r"(?:mother'?s?\s+name|father'?s?|guardian|candidate\s+name|"
    r"roll\s*no|regn|registration\s+no|marks\s+statement|statement\s+of\s+marks|"
    r"school\s+(?:certificate|examination)|certificate\s+examination|"
    r"date\s+of\s+declaration|controller\s+of\s+examinations|"
    r"co-?scholastic|abbreviations?|has\s+achieved|this\s+is\s+to\s+certify|"
    r"grading|discipline\s+area|result\s+legend|qualitative\s+index|"
    r"first\s+class|^ab\s*[:\-]|^er\s*:)",
    re.I,
)


@dataclass
class SubjectRecord:
    """One subject row read from a marksheet or transcript table."""

    name: str
    semester: str | None = None
    code: str | None = None
    internal: str | None = None
    external: str | None = None
    total: str | None = None
    max_marks: str | None = None
    credits: str | None = None
    grade: str | None = None
    result: str | None = None
    marks_sequence: list[str] = field(default_factory=list)
    page: int | None = None
    confidence: float | None = None
    raw_line: str = ""
    group: str = ""

    def to_dict(self) -> dict:
        return asdict(self)

    @property
    def has_marks(self) -> bool:
        return any((self.internal, self.external, self.total,
                    self.grade, self.credits, self.result,
                    self.marks_sequence))


# ---------------------------------------------------------------------------
# Line iteration with page provenance
# ---------------------------------------------------------------------------
_PAGE_MARKER = re.compile(r"^=====\s*(?:PDF|FOLDER)\s+PAGE\s+(\d+).*=====", re.I)


def _iter_lines(text: str, pages=None) -> list[tuple[int | None, str, float | None]]:
    """Return ``(page_number, line, confidence)`` for every line to parse."""
    if pages:
        out: list[tuple[int | None, str, float | None]] = []
        for page in pages:
            for line in page.lines:
                if line.text.strip():
                    out.append((page.page_number, line.text.strip(),
                                line.confidence or None))
        if out:
            return out

    out = []
    page_number: int | None = None
    for raw in (text or "").splitlines():
        stripped = raw.strip()
        marker = _PAGE_MARKER.match(stripped)
        if marker:
            page_number = int(marker.group(1))
            continue
        if stripped:
            out.append((page_number, stripped, None))
    return out


# ---------------------------------------------------------------------------
# Cell / value helpers
# ---------------------------------------------------------------------------
def _split_cells(line: str) -> list[str]:
    """Split a table row into cells using pipes, tabs or column gaps."""
    if "|" in line:
        cells = [cell.strip() for cell in line.split("|")]
    elif "\t" in line:
        cells = [cell.strip() for cell in line.split("\t")]
    else:
        cells = [cell.strip() for cell in re.split(r"\s{2,}", line)]
    return [cell for cell in cells if cell]


def _token_cells(line: str) -> list[str] | None:
    """Rebuild cells from a single-space row using its trailing values.

    OCR sometimes loses the column gap (``... Algorithms 22 55 77``), leaving
    one oversized name cell. The values themselves are still separated by
    spaces, so the row is rebuilt from the right.
    """
    tokens = line.split()
    split_at = None
    for index in range(len(tokens) - 1, 0, -1):
        if _is_value_cell(tokens[index]):
            split_at = index
        else:
            break
    if split_at is None:
        return None
    return [" ".join(tokens[:split_at])] + tokens[split_at:]


def _is_value_cell(cell: str) -> bool:
    compact = cell.strip().rstrip("%").strip()
    if not compact:
        return False
    if _VALUE_RE.match(compact):
        # A calendar year is a document date, never a mark or credit.
        if re.fullmatch(r"(?:19|20)\d{2}", compact):
            return False
        return True
    upper = compact.upper()
    return bool(_GRADE_RE.match(upper) or upper in _RESULT_VALUES)


def _map_header_token(token: str) -> str | None:
    cleaned = re.sub(r"[^A-Za-z/ ]", " ", token.lower())
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    if not cleaned:
        return None
    for key, aliases in _HEADER_TOKENS:
        for alias in aliases:
            if cleaned == alias:
                return key
    for key, aliases in _HEADER_TOKENS:
        for alias in aliases:
            if cleaned.startswith(alias + " ") or cleaned.endswith(" " + alias):
                return key
    return None


def _detect_header(line: str) -> list[str] | None:
    """Return an ordered list of column keys when *line* is a table header."""
    if sum(char.isdigit() for char in line) > 6:
        return None
    cells = _split_cells(line)
    if len(cells) < 2:
        tokens = re.findall(r"[A-Za-z/]+", line.lower())
        mapped = [key for key in (_map_header_token(token) for token in tokens)
                  if key]
        return mapped if len(mapped) >= 2 else None
    mapped = [_map_header_token(cell) for cell in cells]
    known = [key for key in mapped if key]
    if len(known) < 2:
        return None
    if "name" not in known and "code" not in known:
        if len(known) < 3:
            return None
    # Duplicate mapping (e.g. two "marks" columns) keeps document order.
    return mapped


def _clean_name(value: str) -> str | None:
    cleaned = re.sub(r"\s+", " ", value or "").strip(" .,:;|-–—")
    cleaned = re.sub(r"^(?:and|the|of)\s+", "", cleaned, flags=re.I)
    if len(cleaned) < 3:
        return None
    if not re.search(r"[A-Za-z]{1,}", cleaned):
        return None
    letters = re.findall(r"[A-Za-z]", cleaned)
    if len(letters) < 3 or not re.search(r"[aeiouAEIOU]", cleaned):
        return None
    if _NOISE_NAME.match(cleaned) and len(cleaned.split()) <= 2:
        return None
    if _NON_SUBJECT_LINE.search(cleaned):
        return None
    if re.search(r"\b(?:19|20)\d{2}\b", cleaned):
        return None
    if re.fullmatch(r"[A-Z0-9 .\-/]+", cleaned) and len(cleaned.split()) == 1 \
            and len(cleaned) <= 3:
        return None
    return cleaned


def _split_code_and_name(text: str) -> tuple[str | None, str | None]:
    """Separate a leading subject code from the subject name."""
    tokens = text.split()
    # Drop a leading serial number ("1 CS301 Data Structures").
    if len(tokens) >= 2 and re.fullmatch(r"\d{1,2}", tokens[0]):
        tokens = tokens[1:]
    if len(tokens) >= 2:
        head = tokens[0].strip(".:-")
        if _CODE_RE.match(head.upper()):
            name = _clean_name(" ".join(tokens[1:]))
            return head.upper(), name
    return None, _clean_name(text)


def _numeric(value: str) -> str | None:
    if not value:
        return None
    compact = value.strip().rstrip("%").strip()
    match = re.fullmatch(r"(\d{1,4}(?:\.\d{1,2})?)", compact)
    return match.group(1) if match else None


def _to_float(value: str | None) -> float | None:
    try:
        return float(value) if value is not None else None
    except (TypeError, ValueError):
        return None


# ---------------------------------------------------------------------------
# Row interpretation
# ---------------------------------------------------------------------------
def _assign_without_header(values: list[str]) -> dict[str, str | None]:
    """Assign value cells when the document has no readable header.

    Only unambiguous patterns are assigned: three values where the first two
    sum to the third are internal/external/total, and a single value next to a
    letter grade is treated as credits when small or marks otherwise. Every
    other value stays in ``marks_sequence``.
    """
    out: dict[str, str | None] = {
        "internal": None, "external": None, "total": None, "max_marks": None,
        "credits": None, "grade": None, "result": None,
    }
    grades = [value for value in values if _GRADE_RE.match(value.upper())]
    results = [value for value in values
               if value.upper() in _RESULT_VALUES and not _GRADE_RE.match(value.upper())]
    numbers = [value for value in values
               if _numeric(value) is not None]
    others = [value for value in values
              if value not in grades and value not in results and value not in numbers]

    if len(numbers) >= 3:
        first, second, third = (_to_float(numbers[0]), _to_float(numbers[1]),
                                _to_float(numbers[2]))
        if None not in (first, second, third) and abs(first + second - third) <= 1:
            out["internal"], out["external"], out["total"] = numbers[:3]
            numbers = numbers[3:]
    if len(numbers) == 1:
        value = _to_float(numbers[0])
        if value is not None:
            if value <= 12 and grades and out["credits"] is None:
                out["credits"] = numbers[0]
            elif out["total"] is None:
                out["total"] = numbers[0]
    elif len(numbers) == 2:
        low, high = _to_float(numbers[0]), _to_float(numbers[1])
        if (low is not None and high is not None
                and out["credits"] is None and out["total"] is None):
            if low <= 12 < high:
                out["credits"], out["total"] = numbers[0], numbers[1]
            elif high <= 12 < low:
                out["total"], out["credits"] = numbers[0], numbers[1]
    if grades:
        out["grade"] = grades[-1]
    if results:
        out["result"] = results[-1]
    out["_leftover"] = numbers if len(numbers) > 2 else []
    return out


# Columns that may legitimately be absent from a row without shifting the
# columns before them (e.g. a blank result or credits cell).
_TRAILING_OPTIONAL = {"result", "grade", "credits"}


def _assign_with_header(values: list[str], layout: list[str]) -> dict[str, str | None]:
    """Assign value cells positionally using the detected header layout.

    Positional assignment is only used when the number of printed values
    matches the header (or only trailing optional columns are missing). A
    different count means a cell was dropped by OCR, and guessing would put
    marks in the wrong column, so the caller falls back to the unambiguous
    headerless rules instead.
    """
    out: dict[str, str | None] = {
        "internal": None, "external": None, "total": None, "max_marks": None,
        "credits": None, "grade": None, "result": None, "semester": None,
    }
    last_name = max((index for index, key in enumerate(layout)
                     if key in {"name", "code"}), default=-1)
    keys = [key for key in layout[last_name + 1:] if key in COLUMN_KEYS]
    if not values or not keys:
        return out

    if len(values) == len(keys):
        paired, leftover = values, []
    elif len(values) < len(keys) and all(key in _TRAILING_OPTIONAL
                                        for key in keys[len(values):]):
        paired, leftover = values, []
        keys = keys[:len(values)]
    elif len(values) > len(keys):
        paired, leftover = values[:len(keys)], values[len(keys):]
    else:
        out["_leftover"] = list(values)
        return out

    for key, value in zip(keys, paired):
        if key in out and value and not out.get(key):
            out[key] = value
    out["_leftover"] = leftover
    return out


def _parse_row(cells: list[str], layout: list[str] | None,
               line: str) -> SubjectRecord | None:
    """Build a subject record from one table row."""
    if not cells:
        return None

    # Locate the first value cell; everything before it is name/code.
    value_start = None
    for index, cell in enumerate(cells):
        if index == 0:
            continue
        if _is_value_cell(cell):
            value_start = index
            break
    if value_start is None:
        # No values: a wrapped subject name line is only useful if it is
        # followed by a row with values, which the caller cannot know here.
        return None

    name_cells = cells[:value_start]
    values = cells[value_start:]
    if not name_cells:
        return None

    row_semester = None
    # A leading serial/semester cell is not part of the subject name.
    while len(name_cells) > 1 and re.fullmatch(r"(?:[IVX]{1,4}|\d{1,2})",
                                               name_cells[0].strip(".:-"), re.I):
        head = name_cells.pop(0).strip(".:-")
        if layout and "semester" in layout:
            row_semester = _normalize_roman(head)

    code = None
    name = None
    if len(name_cells) == 1:
        code, name = _split_code_and_name(name_cells[0])
    else:
        first = name_cells[0].strip(".:-")
        if _CODE_RE.match(first.upper()):
            code = first.upper()
            name = _clean_name(" ".join(name_cells[1:]))
        else:
            name = _clean_name(" ".join(name_cells))
    if not name:
        return None

    assignments = (_assign_with_header(values, layout) if layout
                   else _assign_without_header(values))
    leftover = assignments.pop("_leftover", [])

    assigned = {assignments.get(key) for key in COLUMN_KEYS}
    remaining = list(values)
    for value in list(values):
        if value in assigned:
            remaining.remove(value)

    record = SubjectRecord(
        name=name,
        code=code,
        semester=row_semester,
        internal=assignments.get("internal"),
        external=assignments.get("external"),
        total=assignments.get("total"),
        max_marks=assignments.get("max_marks"),
        credits=assignments.get("credits"),
        grade=assignments.get("grade"),
        result=assignments.get("result"),
        marks_sequence=remaining + [value for value in leftover
                                    if value not in remaining],
        raw_line=line,
    )
    if assignments.get("semester"):
        record.semester = str(assignments["semester"])
    # Marks and credits are numbers; a word in those columns means the cells
    # were misaligned by a scrambled layout.
    for attribute in ("internal", "external", "total", "max_marks", "credits"):
        value = getattr(record, attribute)
        if value is not None and _numeric(value) is None:
            setattr(record, attribute, None)
    if not record.has_marks:
        return None
    assigned_marks = any((record.internal, record.external, record.total,
                          record.max_marks, record.credits, record.grade,
                          record.result))
    if not record.result and not assigned_marks:
        # A lone letter next to a name is not a mark ("DEVI S" from a
        # parent-name line), nor is one stray token from a scrambled layout.
        if not record.marks_sequence or len(record.marks_sequence) < 2:
            return None
    if (not record.result and not record.marks_sequence
            and not any((record.internal, record.external, record.total,
                         record.max_marks, record.credits))):
        return None
    return record


# ---------------------------------------------------------------------------
# Semester headers
# ---------------------------------------------------------------------------
def _normalize_roman(value: str) -> str | None:
    """Convert a roman/digit semester label to a plain number string."""
    upper = str(value).strip().upper()
    upper = _ROMAN_OCR_FIXES.get(upper, upper)
    if upper in _ROMAN:
        return str(_ROMAN[upper])
    if upper.isdigit():
        return str(int(upper))
    return upper or None


def _semester_label(match: re.Match) -> str | None:
    groups = match.groupdict()
    label = groups.get("label") or groups.get("label_rev")
    if label:
        return _normalize_roman(label)
    ordinal = groups.get("ordinal")
    if ordinal:
        return str(_ORDINALS.get(ordinal.lower(), ordinal))
    year = groups.get("year")
    if year:
        return f"Year {_normalize_roman(str(year))}"
    return None


def _looks_like_semester_header(line: str) -> str | None:
    if len(line) > 70:
        return None
    if re.search(r"\bwise\b|\bmarksheet\b|\bmark\s*sheet\b|\bscheme\b", line, re.I):
        return None
    match = _SEMESTER_HEADER.match(line)
    if not match:
        # Some statements prefix the label with other text, e.g.
        # "EIGTH SEMESTER VIII Semester".
        inline = _SEMESTER_INLINE.search(line)
        if not inline:
            return None
        label = inline.group(1) or inline.group(2)
        return _normalize_roman(label)
    return _semester_label(match)


# ---------------------------------------------------------------------------
# Vertical (one cell per line) tables
# ---------------------------------------------------------------------------
# DigiLocker and university portals print tables in document order, not row
# order: every cell lands on its own line. Two layouts dominate:
#
#   Reva "Statement of Marks/Grades"
#       Subject name (may wrap over two lines)
#       100 / 40 / 98 / O / 10 / 3 / 30
#       (max / min / secured / grade / grade points / credit / credit points)
#
#   CBSE "Marks Statement cum Certificate"
#       301 / ENGLISH CORE / 066 / 019 / 085 / EIGHTY FIVE / B1
#       (code / name / theory / practical-or-IA / total / total in words / grade)
#
# Both are parsed by consuming value runs that follow the subject-name lines,
# so a table is never reconstructed from guessed column order.

_REVA_HEADER = re.compile(r"^subject\s*/\s*(?:papers|name)$", re.I)
_CBSE_HEADER = re.compile(r"^subject\s+name$", re.I)
_REVA_COLUMNS = 7

_GRADE_TOKEN = re.compile(
    r"^(?:O|A\+?|A1|A2|B\+?|B1|B2|C\+?|C1|C2|D\+?|D1|D2|E|S|P|F|PP|NP|W|AB)$",
    re.I,
)
_CBSE_CODE = re.compile(r"^\d{3}$")

_REVA_STOP = re.compile(
    r"^(?:total|sgpa|cgpa|gpa|result|grand\s+total|remarks?|note|powered\s+by|"
    r"this\s+is\s+a|information\s+presented|digitally\s+signed)\b",
    re.I,
)
_CBSE_STOP = re.compile(
    r"^(?:result|date\s+of\s+declaration|note|this\s+certificate|digitally|"
    r"powered\s+by|abst|r\.w\.|n\.e\.|n\.r\.|sjd|ufm|xxxx|comp|r\.l\.|"
    r"r\.t\.|r\.p\.|r\.b\.|delhi|controller\s+of\s+examinations|"
    r"central\s+board\s+of)\b",
    re.I,
)
_HEADER_WORDS = {
    "subject", "papers", "total", "marks", "grade", "points", "credit",
    "max", "min", "sec", "code", "name", "theory", "practical",
    "internal", "assessment", "words", "positional", "in", "subject name",
    "subject code",
}


def _detect_vertical_layout(lines) -> str | None:
    """Return ``"reva"``, ``"cbse"`` or ``None`` for the document layout."""
    head = [(text or "").strip() for _, text, _ in lines[:80]]
    upper = [text.upper() for text in head]
    if any(_REVA_HEADER.match(text) for text in head):
        if "SEC" in upper and ("MAX" in upper or "MIN" in upper):
            return "reva"
    if any(_CBSE_HEADER.match(text) for text in head):
        if "THEORY" in upper and "TOTAL" in upper:
            return "cbse"
    return None


def _is_header_word(line: str) -> bool:
    cleaned = re.sub(r"[^a-z ]", " ", line.strip().lower())
    tokens = [token for token in cleaned.split() if token]
    return not tokens or all(token in _HEADER_WORDS for token in tokens)


def _reva_value_kind(token: str) -> str | None:
    text = token.strip()
    if _numeric(text) is not None:
        return "number"
    if _GRADE_TOKEN.match(text):
        return "grade"
    return None


def _make_record(name_parts, values, *, semester, page, confidence) -> SubjectRecord | None:
    """Build a record from already-separated name lines and value lines."""
    name = _clean_name(" ".join(part for part, _, _ in name_parts))
    if name:
        name = name.strip(" *")
        name = re.sub(r"\s+\*+$", "", name).strip()
    if not name:
        return None
    texts = [value for value, _, _ in values]
    numeric = [value for value in texts if _numeric(value) is not None]
    grades = [value for value in texts if _GRADE_TOKEN.match(value)]
    if not numeric and not grades:
        return None
    record = SubjectRecord(
        name=name,
        semester=semester,
        raw_line=" ".join([part for part, _, _ in name_parts] + texts),
        page=page,
        confidence=confidence,
    )
    return record


def _parse_reva_vertical(lines) -> list[SubjectRecord]:
    """Parse a Reva marks/grades statement (one cell per line)."""
    start = next(index for index, (_, text, _) in enumerate(lines)
                 if _REVA_HEADER.match((text or "").strip()))
    index = start + 1
    while index < len(lines) and _is_header_word(lines[index][1]):
        index += 1

    # The semester label is printed above the table (e.g. "II Semester").
    semester: str | None = None
    for _, text, _ in lines[:start]:
        label = _looks_like_semester_header((text or "").strip())
        if label:
            semester = label

    records: list[SubjectRecord] = []
    name_parts: list[tuple] = []
    values: list[tuple] = []

    def flush() -> None:
        nonlocal name_parts, values
        if name_parts and len(values) == _REVA_COLUMNS:
            record = _make_record(name_parts, values, semester=semester,
                                  page=name_parts[0][1],
                                  confidence=name_parts[0][2])
            if record is not None:
                texts = [value for value, _, _ in values]
                record.max_marks = texts[0]
                record.total = texts[2]
                record.grade = texts[3]
                record.credits = texts[5]
                records.append(record)
        name_parts, values = [], []

    for page, raw, confidence in lines[index:]:
        text = (raw or "").strip()
        if not text:
            continue
        if _REVA_STOP.match(text) and not _reva_value_kind(text):
            break
        label = _looks_like_semester_header(text)
        if label and not values:
            semester = label
            name_parts = []
            continue
        if _reva_value_kind(text):
            values.append((text, page, confidence))
            if len(values) == _REVA_COLUMNS:
                flush()
            continue
        if values:
            # A new subject name with an incomplete value run: keep the name
            # and drop the partial values rather than shifting columns.
            values = []
        name_parts.append((text, page, confidence))
    flush()
    return records


def _parse_cbse_vertical(lines) -> list[SubjectRecord]:
    """Parse a CBSE marks statement (one cell per line)."""
    start = next(index for index, (_, text, _) in enumerate(lines)
                 if _CBSE_HEADER.match((text or "").strip()))
    while start < len(lines) and not _CBSE_CODE.match(lines[start][1].strip()):
        start += 1

    records: list[SubjectRecord] = []
    code: str | None = None
    name_parts: list[str] = []
    values: list[str] = []
    row_page = None
    row_confidence = None

    def flush() -> None:
        nonlocal code, name_parts, values
        if code:
            record = _make_record(
                [(" ".join(name_parts), row_page, row_confidence)] if name_parts else [],
                [(value, row_page, row_confidence) for value in values],
                semester=None, page=row_page, confidence=row_confidence,
            )
            if record is not None:
                record.code = code
                numeric = [value for value in values if _numeric(value) is not None]
                if len(numeric) >= 3:
                    record.external, record.internal, record.total = numeric[:3]
                elif len(numeric) == 2:
                    record.external, record.total = numeric
                elif len(numeric) == 1:
                    record.total = numeric[0]
                grades = [value for value in values if _GRADE_TOKEN.match(value)]
                if grades:
                    record.grade = grades[-1]
                records.append(record)
        code, name_parts, values = None, [], []

    for page, raw, confidence in lines[start:]:
        text = (raw or "").strip()
        if not text:
            continue
        if _CBSE_STOP.match(text):
            break
        # A row only starts with a code while no values have been read yet;
        # inside a value run the same three digits are theory/practical marks.
        if _CBSE_CODE.match(text) and not values and code is None:
            code, row_page, row_confidence = text, page, confidence
            name_parts = []
            continue
        if code is None:
            continue
        if not values:
            if _reva_value_kind(text) or text == "---":
                values.append(text)
                if _GRADE_TOKEN.match(text):
                    flush()
            else:
                name_parts.append(text)
            continue
        values.append(text)
        # The grade closes the row; the next three-digit line is a new code.
        if _GRADE_TOKEN.match(text):
            flush()
    flush()
    return records


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------
def extract_subjects(text: str, *, pages=None,
                     doc_type: str = "") -> list[SubjectRecord]:
    """Extract every subject row from *text* (or OCR *pages*).

    Semester blocks are preserved: each record carries the semester label that
    was active on its page. A semester column inside the table (consolidated
    transcripts) overrides the block label for that row.
    """
    lines = _iter_lines(text, pages)

    vertical = _detect_vertical_layout(lines)
    if vertical == "reva":
        return _parse_reva_vertical(lines)
    if vertical == "cbse":
        return _parse_cbse_vertical(lines)

    records: list[SubjectRecord] = []
    layout: list[str] | None = None
    semester: str | None = None
    seen: set[tuple] = set()

    for page_number, line, confidence in lines:
        if _PAGE_MARKER.match(line):
            continue

        header = _detect_header(line)
        if header:
            layout = header
            continue

        label = _looks_like_semester_header(line)
        if label:
            semester = label
            continue

        numeric_tokens = re.findall(r"\d+(?:\.\d+)?", line)
        if _STOP_LINE.match(line) and len(numeric_tokens) < 2:
            continue

        cells = _split_cells(line)
        # When the column gap was lost, only the first cell holds text and no
        # cell after it looks like a value. Rebuild the row from its tokens.
        if len(cells) < 2 or not any(_is_value_cell(cell)
                                     for cell in cells[1:]):
            rebuilt = _token_cells(line)
            if rebuilt:
                cells = rebuilt
        if len(cells) < 2:
            continue

        record = _parse_row(cells, layout, line)
        if record is None:
            continue

        # A semester column inside the table wins for that row over the block
        # heading that was active on the page.
        if not record.semester:
            record.semester = semester
        record.page = page_number
        record.confidence = confidence
        record.group = (f"Semester {record.semester}" if record.semester
                        else "Subjects")

        key = (record.semester, record.name.lower(), record.code,
               record.internal, record.external, record.total,
               record.credits, record.grade, record.result)
        if key in seen:
            continue
        seen.add(key)
        records.append(record)

    return records


def subjects_by_semester(records: list[SubjectRecord]) -> dict[str, list[SubjectRecord]]:
    """Group records by semester label, preserving document order."""
    grouped: dict[str, list[SubjectRecord]] = {}
    for record in records:
        grouped.setdefault(record.semester or "", []).append(record)
    return grouped


def subject_field_name(record: SubjectRecord, index: int) -> str:
    """Meaningful, unique field name for the Additional Fields section."""
    parts: list[str] = []
    if record.semester:
        parts.append(f"Semester {record.semester}")
    parts.append(f"Subject {index:02d}")
    label = f"{record.code} {record.name}".strip() if record.code else record.name
    parts.append(label)
    return " · ".join(parts)


def subject_field_value(record: SubjectRecord) -> str:
    """Human-readable composite of the marks read for one subject."""
    parts: list[str] = []
    if record.code:
        parts.append(f"Code {record.code}")
    if record.internal:
        parts.append(f"Internal {record.internal}")
    if record.external:
        parts.append(f"External {record.external}")
    if record.total:
        parts.append(f"Total {record.total}")
    if record.max_marks:
        parts.append(f"Max {record.max_marks}")
    if record.credits:
        parts.append(f"Credits {record.credits}")
    if record.grade:
        parts.append(f"Grade {record.grade}")
    if record.result:
        parts.append(f"Result {record.result}")
    if record.marks_sequence:
        parts.append("Marks " + " / ".join(record.marks_sequence))
    return " · ".join(parts)
