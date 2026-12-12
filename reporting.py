"""
reporting.py — Pure report builders for the workspace exports.

Kept free of Streamlit so the consolidated payload, comparison CSV and the
individual-report ZIP can be tested directly and reused by any front end.
"""
from __future__ import annotations

import io
import json
import re
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Iterable

import custom_schema as cs
from field_extraction import build_csv_rows, redact, rows_to_csv


def safe_stem(name: str) -> str:
    """Filesystem-safe stem for an uploaded document name."""
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(name).stem).strip("._-")
    return (stem or "document")[:70]


def build_consolidated_payload(record: dict, schema: list[dict] | None,
                               store: dict, doc_types: Iterable[str]) -> dict:
    """Consolidated record plus both comparison layers and the table definitions."""
    payload = dict(record)
    if schema:
        payload["excel_schema_comparison"] = cs.compare_with_excel(
            record, schema, doc_types
        )
    payload["custom_table_comparisons"] = cs.compare_all_tables(record, store)
    payload["custom_tables"] = store.get("tables", [])
    return payload


def comparison_rows(record: dict, schema: list[dict] | None, store: dict,
                    doc_types: Iterable[str]) -> list[dict]:
    """Flat rows for the comparison CSV (sensitive values redacted)."""
    rows: list[dict] = []
    if schema:
        for item in cs.compare_with_excel(record, schema, doc_types):
            rows.append({
                "section": "excel_schema",
                "table": "Excel master schema",
                "field": item["Field"],
                "value": redact(item["Field"], item["Extracted value"]),
                "status": item["Status"],
                "confidence": item["Confidence"],
                "source": item["Source"],
                "detail": item.get("Validation rule") or "",
            })
    for result in cs.compare_all_tables(record, store):
        for item in result["rows"]:
            rows.append({
                "section": "custom_table",
                "table": result["table_name"],
                "field": item["Column"],
                "value": redact(item["Column"], item["Extracted value"]),
                "status": item["Status"],
                "confidence": item["Confidence"],
                "source": item["Source"],
                "detail": item["Note"],
            })
    return rows


def comparison_csv(record: dict, schema: list[dict] | None, store: dict,
                   doc_types: Iterable[str]) -> str:
    rows = comparison_rows(record, schema, store, doc_types)
    return rows_to_csv(rows) or (
        "section,table,field,value,status,confidence,source,detail\n"
    )


def build_individual_reports_zip(documents: list[dict]) -> bytes:
    """ZIP of per-document JSON + redacted CSV plus a manifest.

    ``documents`` entries are ``{"file_name", "doc_type", "page_count",
    "error", "payload"}`` where payload is the complete per-document record.
    """
    if not documents:
        return b""
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        manifest = {
            "generated_at": datetime.now().isoformat(timespec="seconds"),
            "documents": [],
        }
        for index, document in enumerate(documents, start=1):
            stem = f"{index:02d}_{safe_stem(document.get('file_name', 'document'))}"
            payload = document.get("payload") or {}
            archive.writestr(
                f"{stem}.json",
                json.dumps(payload, indent=2, ensure_ascii=False, default=str),
            )
            archive.writestr(
                f"{stem}.csv",
                rows_to_csv(build_csv_rows(payload, redact_sensitive=True)),
            )
            manifest["documents"].append({
                "file": document.get("file_name"),
                "doc_type": document.get("doc_type"),
                "pages": document.get("page_count"),
                "error": document.get("error"),
                "json": f"{stem}.json",
                "csv": f"{stem}.csv",
            })
        archive.writestr("manifest.json",
                         json.dumps(manifest, indent=2, ensure_ascii=False))
    return buffer.getvalue()
