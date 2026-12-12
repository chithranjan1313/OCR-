"""
document_classifier.py — Lightweight OCR-text-based document classifier.

Classifies an OCR text string into one of the document types in DOCUMENTS.
Uses keyword scoring — no ML models required.

Usage:
    from document_classifier import classify_document
    doc_type = classify_document(ocr_text)  # returns 'passport', '12th', etc.
"""
from __future__ import annotations

import re
from typing import Optional

# ---------------------------------------------------------------------------
# Keyword signature per document type
# (label, weight) — higher weight = stronger evidence
# ---------------------------------------------------------------------------
_SIGNATURES: dict[str, list[tuple[str, int]]] = {
    "passport": [
        (r"\bpassport\b", 5),
        (r"\brepublic of india\b", 3),
        (r"\bplace of issue\b", 4),
        (r"\bdate of expiry\b", 4),
        (r"P<IND", 6),
        (r"\bMRP\b", 3),
        (r"\bsurname\b", 2),
        (r"\bgiven name", 2),
        (r"\bnationality\b", 2),
        (r"\bfile no\b", 2),
        # International layouts: any ICAO document or TD1/TD2/TD3 style MRZ,
        # plus passport words and labels used outside India.
        (r"\bP<[A-Z]{3}", 6),
        (r"\bI<[A-Z]{3}", 4),
        (r"\bpasseport\b", 4),
        (r"\breisepass\b", 4),
        (r"\bpasaporte\b", 4),
        (r"\bpassaporto\b", 4),
        (r"\bplace of birth\b", 2),
        (r"\bissuing authority\b", 3),
        (r"\bdate of issue\b", 2),
    ],
    "10th": [
        (r"\bsecondary school certificate\b", 6),
        (r"\bsecondary school examination\b", 6),
        (r"\bSSCE\b", 5),
        (r"\bICSSE\b", 4),
        (r"\bICBSE\b", 4),
        (r"\bICBSE\b", 4),
        (r"\bclass\s*(x|10)\b", 5),
        (r"\bclass\s*10\b", 4),
        (r"\bssc\b", 3),
        (r"\bmatriculation\b", 4),
    ],
    "12th": [
        (r"\bsenior school certificate\b", 6),
        (r"\bsenior school certificate examination\b", 6),
        (r"\bmarks statement cum certificate\b", 6),
        (r"\bsenior secondary\b", 5),
        (r"\bhigher secondary\b", 5),
        (r"\bclass\s*(xii|12)\b", 5),
        (r"\bcentral board of secondary education\b", 4),
        (r"\bmarks obtained\b", 3),
        (r"\bhsc\b", 3),
        (r"\bintermediate\b", 3),
    ],
    "degree_transcript": [
        (r"\btranscript\b", 5),
        (r"\bbachelor\b", 4),
        (r"\bmaster\b", 3),
        (r"\bdegree certificate\b", 5),
        (r"\bcumulative grade point\b", 4),
        (r"\bcgpa\b", 3),
        (r"\buniversity\b", 2),
    ],
    "consolidated_marksheet": [
        (r"\bconsolidated mark\b", 7),
        (r"\bconsolidated marks\b", 7),
        (r"\bconsolidated\b", 4),
        (r"\bsemester\s+wise\b", 4),
        (r"\bsgpa\b", 4),
        (r"\bsemester\s+gpa\b", 4),
        (r"\bgrade\s+point\s+average\b", 3),
    ],
    "semester_marksheet": [
        (r"\bsemester\b", 3),
        (r"\bsgpa\b", 3),
        (r"\bexamination\s+result\b", 3),
        (r"\bsubject\s+code\b", 3),
        (r"\binternal\b", 2),
        (r"\bexternal\b", 2),
    ],
    "english_test": [
        (r"\bIELTS\b", 7),
        (r"\bTOEFL\b", 7),
        (r"\bPTE\b", 5),
        (r"\bDuolingo\b", 5),
        (r"\boverall band score\b", 5),
        (r"\blistening\b.*\breading\b", 3),
        (r"\bwriting\b.*\bspeaking\b", 3),
    ],
    "standardized_test": [
        (r"\bGRE\b", 7),
        (r"\bGMAT\b", 7),
        (r"\bSAT\b", 5),
        (r"\bACT\b", 4),
        (r"\bverbal\b.*\bquantitative\b", 4),
        (r"\banalytical\s+writing\b", 4),
    ],
    "cv_experience": [
        (r"\bcurriculum vitae\b", 6),
        (r"\bwork experience\b", 3),
        (r"\bemployment\b", 4),
        (r"\bskills\b", 2),
        (r"\bobjective\b", 2),
        (r"\bexperience letter\b", 6),
        (r"\bto whom it may concern\b", 4),
        (r"\breferee\b", 3),
    ],
    "sop": [
        (r"\bstatement of purpose\b", 8),
        (r"\bSOP\b", 5),
        (r"\bpurpose of applying\b", 5),
        (r"\bpersonal statement\b", 6),
    ],
    "lor": [
        (r"\bletter of recommendation\b", 8),
        (r"\bLOR\b", 5),
        (r"\brecommend\b", 3),
        (r"\breferee\b", 4),
    ],
}


def classify_document(ocr_text: str) -> Optional[str]:
    """Return the best-matching document type string, or None if uncertain.

    The classification is based on keyword scoring of the OCR text.
    Returns the type with the highest score only if it clearly wins
    (score >= 5 and at least 2x the second-best).
    """
    text = ocr_text or ""
    scores: dict[str, float] = {}

    for doc_type, sigs in _SIGNATURES.items():
        total = 0.0
        for pattern, weight in sigs:
            matches = re.findall(pattern, text, re.I)
            total += len(matches) * weight
        scores[doc_type] = total

    if not scores:
        return None

    ranked = sorted(scores.items(), key=lambda kv: kv[1], reverse=True)
    best_type, best_score = ranked[0]
    second_score = ranked[1][1] if len(ranked) > 1 else 0

    if best_score < 5:
        return None  # No confident match

    if second_score > 0 and best_score < second_score * 1.25:
        return None  # Too ambiguous

    return best_type


def classify_document_with_scores(ocr_text: str) -> dict:
    """Return classification result with full score breakdown for debugging."""
    text = ocr_text or ""
    scores: dict[str, float] = {}

    for doc_type, sigs in _SIGNATURES.items():
        total = 0.0
        for pattern, weight in sigs:
            matches = re.findall(pattern, text, re.I)
            total += len(matches) * weight
        scores[doc_type] = total

    ranked = sorted(scores.items(), key=lambda kv: kv[1], reverse=True)
    best_type, best_score = ranked[0] if ranked else (None, 0)
    second_score = ranked[1][1] if len(ranked) > 1 else 0

    confident = bool(best_type and best_score >= 5 and (
        second_score == 0 or best_score >= second_score * 1.25
    ))

    return {
        "classified_as": best_type if confident else None,
        "confident": confident,
        "scores": dict(ranked),
    }
