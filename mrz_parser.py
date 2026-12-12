"""
mrz_parser.py — ICAO 9303 machine-readable-zone parser (TD1, TD2, TD3).

The MRZ printed at the bottom of a passport or identity-card data page is far
more reliable than OCR of the printed labels above it. Parsing it (and
validating the ICAO 9303 check digits) lets the pipeline report verified values
instead of guessing from noisy label text.

Supported layouts
-----------------
* **TD3** — 2 lines x 44 characters (passports, booklet format).
* **TD2** — 2 lines x 36 characters (ID cards, some passports).
* **TD1** — 3 lines x 30 characters (ID cards, some travel documents).

The parser is country-aware: the issuing state and nationality are decoded
through :mod:`country_data`, so a British, American or German document yields
"British", "American" or "German" instead of assuming "Indian". Unknown codes
are reported verbatim.

Nothing is invented: only values decoded from the MRZ are returned, and every
field carries a check-digit verification flag where the layout allows it. When
a line is too damaged to decode positionally, tolerant OCR recovery is used and
the value is left unverified rather than dropped.
"""
from __future__ import annotations

import re
from datetime import date

import country_data

# OCR commonly substitutes these glyphs for digits inside numeric fields.
_DIGIT_FIX = str.maketrans({
    "O": "0", "Q": "0", "D": "0",
    "I": "1", "L": "1", "|": "1",
    "Z": "2",
    "A": "4",
    "S": "5",
    "G": "6",
    "T": "7",
    "B": "8",
    "P": "9",
})

# Glyphs Tesseract frequently substitutes for the '<' pad character.
_FILLER_GLYPHS = "KXSCDE"

_CHECK_WEIGHTS = (7, 3, 1)

# Widths of each ICAO 9303 layout.
TD3 = "TD3"
TD2 = "TD2"
TD1 = "TD1"
_FORMAT_WIDTHS = {TD3: 44, TD2: 36, TD1: 30}


def _char_value(char: str) -> int:
    if char == "<":
        return 0
    if char.isdigit():
        return int(char)
    if "A" <= char <= "Z":
        return ord(char) - 55
    return 0


def check_digit(value: str) -> int:
    """ICAO 9303 check digit over ``value``."""
    total = 0
    for index, char in enumerate(value):
        total += _char_value(char) * _CHECK_WEIGHTS[index % 3]
    return total % 10


def _fix_digits(value: str) -> str:
    return value.translate(_DIGIT_FIX)


def _mrz_date(raw: str) -> str | None:
    """Convert a YYMMDD MRZ date to DD/MM/YYYY, rejecting impossible dates."""
    digits = _fix_digits(raw)
    if not re.fullmatch(r"\d{6}", digits):
        return None
    year, month, day = int(digits[0:2]), int(digits[2:4]), int(digits[4:6])
    full_year = 1900 + year if year > 50 else 2000 + year
    try:
        date(full_year, month, day)
    except ValueError:
        return None
    return f"{day:02d}/{month:02d}/{full_year:04d}"


def _normalize_name_segment(segment: str) -> str:
    """Turn OCR'd filler glyph runs back into MRZ '<' pads.

    Tesseract reads ``<`` as K/X/S/C/D/E, often repeating the last letter of
    the name into the pad run (``KOWSHIK`` + ``<<<<`` -> ``KOWSHIKKKKK``).
    Only runs at the end of a token (before a real pad or the line end) are
    collapsed, so names that legitimately contain repeated letters survive.
    """
    text = segment.upper()
    return re.sub(
        rf"(?<=[A-Z])[{_FILLER_GLYPHS}]{{3,}}(?=[<\s]|$)",
        lambda m: m.group(0)[0],
        text,
    )


def _clean_name_token(token: str) -> str:
    token = token.strip("<> ")
    if not token:
        return ""
    token = re.sub(r"[0-9<>]+", "", token)
    return token.strip("<> ")


def _clean_names(segment: str) -> tuple[str | None, str | None]:
    """Split ``SURNAME<<GIVEN<<GIVEN`` into surname and given names."""
    normalized = _normalize_name_segment(segment)
    tokens = [p for p in re.split(r"<{1,}", normalized) if p.strip("<> ")]
    cleaned: list[str] = []
    for token in tokens:
        token = _clean_name_token(token)
        if (
            len(token) >= 2
            and re.fullmatch(r"[A-Z][A-Z .'\u2019-]*", token)
            and not re.fullmatch(rf"[{_FILLER_GLYPHS}]+", token)
        ):
            cleaned.append(token)
    if not cleaned:
        return None, None
    surname = cleaned[0]
    given = " ".join(cleaned[1:]) or None
    return surname, given


def _looks_like_data_line(line: str) -> bool:
    numeric = _fix_digits(line)
    if re.search(r"\d{6}\d?[MF<]\d{6}", numeric):
        return True
    # Document number (6-9 chars) + check + 3-letter nationality + DOB.
    return bool(re.match(r"^[A-Z0-9<]{6,9}\d?[A-Z<]{3}\d{6}", numeric))


def _looks_like_name_line(line: str) -> bool:
    if "<<" not in line or len(line) < 25:
        return False
    return bool(re.match(r"^[PIAVC]<?[A-Z<]{2}", line))


def _strict_data_line(line: str) -> bool:
    """True for an MRZ data line, judged on the characters actually printed.

    ``_looks_like_data_line`` deliberately tolerates OCR digit substitutions,
    which makes it too permissive to use as a filter: prose such as
    ``AUTHORITYHMPASSPORTOFFICE`` contains enough O/I/S glyphs to look
    numeric. Candidate lines are therefore gated on real structure first.
    """
    return bool(
        re.match(r"^[A-Z0-9]{6,9}\d?[A-Z<]{3}\d{6}", line)
        or re.match(r"^\d{6}\d?[MF<]\d{6}\d?[A-Z]{3}", line)
    )


def find_mrz_lines(text: str) -> list[str]:
    """Return candidate MRZ lines found in arbitrary OCR text."""
    candidates: list[str] = []
    for raw_line in text.splitlines():
        compact = re.sub(r"[^A-Z0-9<]", "", raw_line.upper())
        if len(compact) < 20:
            continue
        if compact.count("<") >= 2:
            candidates.append(compact)
        elif len(compact) >= 28 and _strict_data_line(compact):
            candidates.append(compact)
    return candidates


def detect_mrz_format(lines: list[str]) -> str | None:
    """Best-guess ICAO layout for a set of candidate MRZ lines."""
    name_lines = [line for line in lines if _looks_like_name_line(line)]
    data_lines = [line for line in lines if _looks_like_data_line(line)]

    widths = [len(line) for line in name_lines + data_lines]
    if not widths:
        return None
    widest = max(widths)
    if widest >= 40:
        return TD3
    if widest >= 33:
        return TD2
    if data_lines and widest >= 26:
        return TD1
    return None


def _score_date_candidate(digits: str, check: str, kind: str) -> int:
    """Prefer dates that pass their check digit and are chronologically sane."""
    score = 0
    parsed = _mrz_date(digits)
    if not parsed:
        return -10
    day, month, year = (int(part) for part in parsed.split("/"))
    today = date.today()
    if kind == "birth":
        age = today.year - year
        if not 5 <= age <= 100:
            return -5
        score += 2
    else:  # expiry
        if year < 1990 or year > today.year + 25:
            return -5
        score += 2
    if check.isdigit() and int(check) == check_digit(digits):
        score += 3
    return score


def _best_date(numeric: str, tail_start: int, kind: str):
    """Tolerantly locate a ``YYMMDD`` + check + sex/expiry sequence."""
    best = None
    for match in re.finditer(r"(\d{6})(\d?)([MF])", numeric[tail_start:]):
        digits, check, sex = match.group(1), match.group(2), match.group(3)
        score = _score_date_candidate(digits, check, kind)
        if score < 0:
            continue
        if best is None or score > best[0]:
            best = (score, match, sex)
    if best is None:
        return None
    score, match, sex = best
    start = match.start() + tail_start
    end = match.end() + tail_start
    return {
        "date": _mrz_date(match.group(1)),
        "sex": "Male" if sex == "M" else "Female",
        "verified": bool(match.group(2).isdigit()
                         and int(match.group(2)) == check_digit(match.group(1))),
        "start": start,
        "end": end,
    }


def _tolerant_document_number(data: str) -> str | None:
    """Recover a document number when the positional field is damaged."""
    head = _fix_digits(data[:15])
    for match in re.finditer(r"[A-Z0-9<]{6,9}", head):
        candidate = match.group(0).strip("<")
        if 6 <= len(candidate) <= 9 and re.search(r"\d", candidate):
            letter_part = re.sub(r"[^A-Z]", "", candidate)
            if len(letter_part) <= 2:
                return candidate
    return None


def _tolerant_nationality(data: str, issuing_code: str | None) -> tuple[str | None, str | None]:
    """Return (nationality code, issuing code) recovered from a damaged line."""
    segment = re.sub(r"[^A-Z]", "", _fix_digits(data)[8:20])
    for code in re.finditer(r"[A-Z]{3}", segment):
        value = code.group(0)
        if country_data.lookup(value):
            return value, issuing_code
    # Fall back to the issuing state printed on the name line.
    if issuing_code and country_data.lookup(issuing_code):
        return issuing_code, issuing_code
    return None, issuing_code


def _check_digit_matches(raw: str, check: str) -> bool:
    if not check.isdigit():
        return False
    return int(check) == check_digit(raw)


def _slice(line: str, start: int, end: int) -> str:
    return line[start:end] if len(line) > start else ""


def _parse_td3(line1: str, line2: str) -> dict:
    """Decode a TD3 (2 x 44) MRZ."""
    padded = (line2 + "<" * 44)[:44]
    out: dict = {"checks": {}}
    number = _slice(padded, 0, 9).replace("<", "")
    out["passport_number"] = number or None
    if number:
        if len(number) == 9 and _check_digit_matches(padded[0:9], padded[9]):
            out["checks"]["passport_number"] = True
    nationality_code = re.sub(r"[^A-Z]", "", _slice(padded, 10, 13)) or None
    out["nationality_code"] = nationality_code
    dob = _best_date(_fix_digits(padded), 8, "birth")
    if dob:
        out["date_of_birth"] = dob["date"]
        out["sex"] = dob["sex"]
        out["checks"]["date_of_birth"] = dob["verified"]
        expiry_match = re.search(r"(\d{6})(\d?)(?=[A-Z0-9<]|$)",
                                 _fix_digits(padded)[dob["end"]:])
        if expiry_match:
            digits, check = expiry_match.group(1), expiry_match.group(2)
            if _score_date_candidate(digits, check, "expiry") >= 0:
                out["expiry_date"] = _mrz_date(digits)
                out["checks"]["expiry_date"] = _check_digit_matches(digits, check)
    personal = _slice(padded, 28, 42).strip("<")
    if personal and re.search(r"\w", personal):
        out["personal_number"] = personal
        if _check_digit_matches(padded[28:42], padded[42]):
            out["checks"]["personal_number"] = True
    composite_source = padded[0:10] + padded[13:20] + padded[21:28] + padded[28:43]
    if _check_digit_matches(composite_source, padded[43]):
        out["checks"]["composite"] = True
    return out


def _parse_td2(line1: str, line2: str) -> dict:
    """Decode a TD2 (2 x 36) MRZ."""
    padded = (line2 + "<" * 36)[:36]
    out: dict = {"checks": {}}
    number = _slice(padded, 0, 9).replace("<", "")
    out["passport_number"] = number or None
    if number and _check_digit_matches(padded[0:9], padded[9]):
        out["checks"]["passport_number"] = True
    out["nationality_code"] = re.sub(r"[^A-Z]", "", _slice(padded, 10, 13)) or None
    dob = _best_date(_fix_digits(padded), 8, "birth")
    if dob:
        out["date_of_birth"] = dob["date"]
        out["sex"] = dob["sex"]
        out["checks"]["date_of_birth"] = dob["verified"]
        expiry_match = re.search(r"(\d{6})(\d?)(?=[A-Z0-9<]|$)",
                                 _fix_digits(padded)[dob["end"]:])
        if expiry_match:
            digits, check = expiry_match.group(1), expiry_match.group(2)
            if _score_date_candidate(digits, check, "expiry") >= 0:
                out["expiry_date"] = _mrz_date(digits)
                out["checks"]["expiry_date"] = _check_digit_matches(digits, check)
    optional = _slice(padded, 28, 35).strip("<")
    if optional:
        out["optional_data"] = optional
    return out


def _parse_td1(line1: str, line2: str) -> dict:
    """Decode a TD1 (3 x 30) MRZ. ``line1`` holds the document number."""
    l1 = (line1 + "<" * 30)[:30]
    l2 = (line2 + "<" * 30)[:30]
    out: dict = {"checks": {}}
    number = _slice(l1, 5, 14).replace("<", "")
    out["passport_number"] = number or None
    if number and _check_digit_matches(l1[5:14], l1[14]):
        out["checks"]["passport_number"] = True
    out["nationality_code"] = re.sub(r"[^A-Z]", "", l2[15:18]) or None
    dob_match = re.match(r"(\d{6})(\d?)([MF<])", _fix_digits(l2))
    if dob_match:
        parsed = _mrz_date(dob_match.group(1))
        if parsed:
            out["date_of_birth"] = parsed
            sex = dob_match.group(3)
            out["sex"] = {"M": "Male", "F": "Female"}.get(sex)
            out["checks"]["date_of_birth"] = _check_digit_matches(
                l2[0:6], l2[6]
            )
    expiry_match = re.search(r"(\d{6})(\d?)", _fix_digits(l2)[8:])
    if expiry_match:
        digits, check = expiry_match.group(1), expiry_match.group(2)
        if _score_date_candidate(digits, check, "expiry") >= 0:
            out["expiry_date"] = _mrz_date(digits)
            out["checks"]["expiry_date"] = _check_digit_matches(digits, check)
    optional = (_slice(l1, 15, 30) + _slice(l2, 18, 29)).strip("<")
    if optional:
        out["optional_data"] = optional
    return out


def _merge_mrz_formats(name_line: str, data_line: str,
                       lines: list[str]) -> tuple[dict, str | None]:
    """Decode whichever layout the candidate lines fit."""
    detected = detect_mrz_format([line for line in (name_line, data_line) if line])
    if detected is None:
        # A TD1 name line does not start with a document code, so look for any
        # remaining name-bearing line before giving up.
        detected = detect_mrz_format(lines)

    if detected == TD1:
        index = next((i for i, line in enumerate(lines)
                      if _looks_like_data_line(line) and len(line) <= 34), None)
        if index is not None:
            document_line = lines[index - 1] if index > 0 else ""
            details = _parse_td1(document_line, lines[index])
            name_line = next((line for line in lines[index + 1:]
                              if "<<" in line), name_line or "")
            return details, TD1
    if detected == TD2:
        return _parse_td2(name_line or "", data_line or ""), TD2
    return _parse_td3(name_line or "", data_line or ""), detected or TD3


def parse_mrz(text: str) -> dict | None:
    """Parse the first MRZ found in *text*.

    Returns a dict with keys ``format``, ``surname``, ``given_names``,
    ``full_name``, ``document_code``, ``document_type``,
    ``issuing_country_code``, ``issuing_country``, ``passport_number``,
    ``nationality_code``, ``nationality``, ``date_of_birth``, ``sex``,
    ``expiry_date``, ``personal_number``, ``optional_data``, ``checks`` and
    ``confidence``. Name and data lines are parsed independently, so a
    partially OCR'd MRZ still yields usable data.
    """
    lines = find_mrz_lines(text)
    if not lines:
        return None

    name_line = next((line for line in lines if _looks_like_name_line(line)), None)
    data_line = next((line for line in lines if _looks_like_data_line(line)), None)
    if name_line is None and data_line is None:
        return None

    result: dict = {
        "format": None,
        "surname": None,
        "given_names": None,
        "full_name": None,
        "country_code": None,
        "document_code": None,
        "document_type": None,
        "issuing_country_code": None,
        "issuing_country": None,
        "passport_number": None,
        "nationality_code": None,
        "nationality": None,
        "date_of_birth": None,
        "sex": None,
        "expiry_date": None,
        "personal_number": None,
        "optional_data": None,
        "checks": {},
        "confidence": 70.0,
    }

    issuing_code = None
    if name_line:
        issuing_code = re.sub(r"[^A-Z]", "", name_line[2:5]) or None
        result["document_code"] = re.sub(r"[^A-Z<]", "", name_line[0:2]) or None
        result["document_type"] = country_data.document_type(result["document_code"])
        result["country_code"] = issuing_code
        result["issuing_country_code"] = issuing_code
        result["issuing_country"] = country_data.country_name(issuing_code)
        surname, given = _clean_names(name_line[5:])
        result["surname"] = surname
        result["given_names"] = given
        if surname:
            result["full_name"] = " ".join(part for part in (given, surname) if part)

    details: dict = {}
    fmt = None
    if data_line:
        details, fmt = _merge_mrz_formats(name_line or "", data_line, lines)
        result["format"] = fmt
        result.update(details)
        # TD1 keeps the names on the third line, which carries no document
        # code, so it can only be decoded once the layout is known.
        if fmt == TD1:
            index = next((i for i, line in enumerate(lines)
                          if line == data_line), None)
            document_line = lines[index - 1] if index else ""
            td1_issuing = re.sub(r"[^A-Z]", "", document_line[2:5]) or None
            if td1_issuing and country_data.lookup(td1_issuing):
                result["document_code"] = re.sub(
                    r"[^A-Z<]", "", document_line[0:2]) or None
                result["document_type"] = country_data.document_type(
                    result["document_code"])
                result["country_code"] = td1_issuing
                result["issuing_country_code"] = td1_issuing
                result["issuing_country"] = country_data.country_name(td1_issuing)
            if not result.get("surname"):
                after = lines[index + 1:] if index is not None else []
                candidate = next((line for line in after
                                  if "<<" in line and len(line) <= 34), None)
                if candidate is None:
                    candidate = next((line for line in lines
                                      if "<<" in line and line != data_line
                                      and not re.search(r"\d{4,}", line)
                                      and len(line) <= 34), None)
                if candidate:
                    surname, given = _clean_names(candidate)
                    result["surname"] = surname
                    result["given_names"] = given
                    if surname:
                        result["full_name"] = " ".join(
                            part for part in (given, surname) if part
                        )
        # TD1 carries the issuing state on the document-number line, which may
        # be the only line OCR preserved.
        if not issuing_code and len(data_line) >= 5:
            issuing_code = re.sub(r"[^A-Z]", "", data_line[0:5]) or None
    elif name_line:
        result["format"] = detect_mrz_format(lines)

    if not result.get("passport_number") and data_line:
        result["passport_number"] = _tolerant_document_number(data_line)
    if not result.get("nationality_code") and data_line:
        nationality_code, issuing_code = _tolerant_nationality(data_line, issuing_code)
        result["nationality_code"] = nationality_code
        if issuing_code:
            result["issuing_country_code"] = result.get("issuing_country_code") or issuing_code
            result["issuing_country"] = result.get("issuing_country") or \
                country_data.country_name(issuing_code)
            result["country_code"] = result.get("country_code") or issuing_code

    if result.get("nationality_code"):
        result["nationality"] = country_data.nationality_name(result["nationality_code"])

    checks = {key: value for key, value in (result.get("checks") or {}).items()
              if value}
    verified = len(checks)
    if verified:
        result["confidence"] = min(98.0, 80.0 + verified * 4.0)
    elif result["passport_number"] or result["date_of_birth"]:
        result["confidence"] = 72.0
    return result


def mrz_to_fields(mrz: dict) -> dict[str, str]:
    """Map parsed MRZ values onto the schema's field names."""
    mapping = {
        "Full Name": mrz.get("full_name"),
        "Surname / Family Name": mrz.get("surname"),
        "First Name / Given Name": mrz.get("given_names"),
        "Date of Birth": mrz.get("date_of_birth"),
        "Gender": mrz.get("sex"),
        "Passport Number": mrz.get("passport_number"),
        "Passport Expiry Date": mrz.get("expiry_date"),
        "Nationality": mrz.get("nationality"),
        "Passport Issue Country": mrz.get("issuing_country"),
    }
    return {key: value for key, value in mapping.items() if value}
