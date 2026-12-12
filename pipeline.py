"""
pipeline.py — Batch processing pipeline shared by the UI and tests.

Keeps the Streamlit layer thin: uploads go in, analysed document records come
out. Each document is processed independently so one bad file cannot abort a
batch, and every failure is reported on its own record.
"""
from __future__ import annotations

import logging
import time
from typing import Callable, Iterable, Protocol

from field_extraction import analyze_document
from ocr_engine import extract_document

logger = logging.getLogger("openbharatocr.pipeline")


class UploadLike(Protocol):
    name: str
    size: int

    def getvalue(self) -> bytes: ...


ProgressCallback = Callable[[int, int, str], None]

# Documents whose value comes from columns/tables: use the layout-preserving
# OCR page-segmentation mode when the operator forces the type.
TABLE_DOC_TYPES = {"consolidated_marksheet", "semester_marksheet",
                   "degree_transcript"}


def process_uploads(
    files: Iterable[UploadLike],
    schema: list[dict] | None,
    *,
    forced_type: str | None = None,
    force_ocr: bool = False,
    max_pages: int | None = None,
    on_progress: ProgressCallback | None = None,
) -> list[dict]:
    """Analyse every upload and return one record per file.

    Records contain the document type, page count, OCR confidence, extracted
    schema fields, additional fields, per-page OCR text and any error.
    """
    files = list(files)
    results: list[dict] = []
    total = len(files)

    for index, file in enumerate(files, start=1):
        started = time.time()
        if on_progress:
            on_progress(index, total, file.name)

        try:
            hint = "table" if forced_type in TABLE_DOC_TYPES else "auto"
            document = extract_document(
                file.getvalue(),
                source_name=file.name,
                doc_type_hint=hint,
                force_ocr=force_ocr,
                max_pages=max_pages,
            )
            analysis = analyze_document(
                document,
                schema or [],
                schema_available=bool(schema),
                forced_type=forced_type,
            )
            analysis["elapsed_s"] = round(time.time() - started, 1)
            logger.info(
                "Processed %s: type=%s pages=%d confidence=%.1f",
                file.name, analysis["doc_type"],
                analysis["page_count"], analysis["mean_confidence"],
            )
            results.append(analysis)
        except Exception as exc:
            logger.exception("Extraction failed for %s", file.name)
            results.append({
                "file_name": file.name,
                "doc_type": "unclassified",
                "page_count": 0,
                "mean_confidence": 0,
                "low_confidence_pages": [],
                "cached": False,
                "fields": [],
                "additional_fields": [],
                "classification": {"scores": {}},
                "ocr_pages": [],
                "elapsed_s": round(time.time() - started, 1),
                "error": str(exc),
            })

    return results
