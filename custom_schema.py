"""
custom_schema.py — User-defined comparison tables and schema comparisons.

The master Excel workbook stays the canonical schema. This module adds a second,
fully user-managed layer: custom comparison tables whose columns are checked
against the values actually extracted from the uploaded documents.

Design rules
------------
* Storage is a small JSON document (``config.CUSTOM_TABLES_FILE``), written
  atomically so a crash cannot leave a half-written file.
* Every table and column has a stable id, so edits and deletes do not depend on
  display order or names.
* A column can point at an extracted field explicitly (``match_field``). When
  it does not, its own name is matched against standard / additional fields.
* Comparison never invents a value: a column that is absent from the extracted
  data is reported as missing.
"""
from __future__ import annotations

import json
import logging
import os
import re
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable

from config import CUSTOM_TABLES_FILE, REVIEW_CONFIDENCE
from excel_driven_ocr import choose_fields, validate_value

logger = logging.getLogger("openbharatocr.custom_schema")

STORE_VERSION = 1
DATA_TYPES = ["text", "date", "number", "year", "email", "phone"]

STATUS_MATCH = "match"
STATUS_REVIEW = "needs_review"
STATUS_TYPE = "type_mismatch"
STATUS_MISSING = "missing"

STATUS_LABELS = {
    STATUS_MATCH: "Matches",
    STATUS_REVIEW: "Needs review",
    STATUS_TYPE: "Type mismatch",
    STATUS_MISSING: "Not extracted",
}


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------
def normalize_label(value: str | None) -> str:
    """Normalise a field/column label for matching ("Date of Birth" == "date_of_birth")."""
    return re.sub(r"[^a-z0-9]", "", (value or "").lower())


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


def _new_id() -> str:
    return uuid.uuid4().hex[:12]


def default_store() -> dict:
    return {"version": STORE_VERSION, "tables": []}


def _store_path(path: str | Path | None) -> Path:
    return Path(path) if path else Path(CUSTOM_TABLES_FILE)


# ---------------------------------------------------------------------------
# Persistence
# ---------------------------------------------------------------------------
def load_store(path: str | Path | None = None) -> dict:
    """Load the custom-table store, returning an empty store when absent/corrupt."""
    store_path = _store_path(path)
    if not store_path.exists():
        return default_store()
    try:
        data = json.loads(store_path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        logger.warning("Could not read custom tables (%s): %s", store_path, exc)
        return default_store()

    if isinstance(data, list):  # tolerate a bare list from an older hand edit
        data = {"version": STORE_VERSION, "tables": data}
    if not isinstance(data, dict) or not isinstance(data.get("tables"), list):
        logger.warning("Custom table store has an unexpected shape: %s", store_path)
        return default_store()
    data.setdefault("version", STORE_VERSION)
    data["tables"] = [t for t in data["tables"] if isinstance(t, dict)]
    for table in data["tables"]:
        table.setdefault("id", _new_id())
        table.setdefault("name", "Untitled table")
        table.setdefault("description", "")
        table.setdefault("columns", [])
        table["columns"] = [c for c in table["columns"] if isinstance(c, dict)]
        for column in table["columns"]:
            column.setdefault("id", _new_id())
            column.setdefault("name", "Untitled column")
            column.setdefault("data_type", "text")
            column.setdefault("match_field", "")
    return data


def save_store(store: dict, path: str | Path | None = None) -> Path:
    """Atomically persist *store* and return the path written."""
    store_path = _store_path(path)
    store_path.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(store, indent=2, ensure_ascii=False)
    temp_path = store_path.with_suffix(store_path.suffix + ".tmp")
    temp_path.write_text(payload, encoding="utf-8")
    os.replace(temp_path, store_path)
    return store_path


# ---------------------------------------------------------------------------
# CRUD
# ---------------------------------------------------------------------------
def find_table(store: dict, table_id: str) -> dict | None:
    return next((t for t in store.get("tables", []) if t.get("id") == table_id), None)


def table_name_exists(store: dict, name: str, *, exclude_id: str | None = None) -> bool:
    wanted = normalize_label(name)
    return any(
        normalize_label(t.get("name")) == wanted and t.get("id") != exclude_id
        for t in store.get("tables", [])
    )


def column_name_exists(table: dict, name: str, *, exclude_id: str | None = None) -> bool:
    wanted = normalize_label(name)
    return any(
        normalize_label(c.get("name")) == wanted and c.get("id") != exclude_id
        for c in table.get("columns", [])
    )


def create_table(
    store: dict,
    name: str,
    description: str = "",
    columns: Iterable[dict | str] | None = None,
) -> dict:
    """Add a table to *store* (in memory). Caller persists with save_store()."""
    clean_name = (name or "").strip()
    if not clean_name:
        raise ValueError("Table name is required.")
    if table_name_exists(store, clean_name):
        raise ValueError(f"A table named '{clean_name}' already exists.")

    table = {
        "id": _new_id(),
        "name": clean_name,
        "description": (description or "").strip(),
        "created_at": _now(),
        "updated_at": _now(),
        "columns": [],
    }
    for spec in columns or []:
        if isinstance(spec, str):
            spec = {"name": spec}
        try:
            table["columns"].append(_build_column(**spec))
        except ValueError:
            continue
    store.setdefault("tables", []).append(table)
    return table


def update_table(store: dict, table_id: str, *, name: str | None = None,
                 description: str | None = None) -> dict:
    table = find_table(store, table_id)
    if table is None:
        raise ValueError("Table not found.")
    if name is not None:
        clean_name = name.strip()
        if not clean_name:
            raise ValueError("Table name is required.")
        if table_name_exists(store, clean_name, exclude_id=table_id):
            raise ValueError(f"A table named '{clean_name}' already exists.")
        table["name"] = clean_name
    if description is not None:
        table["description"] = description.strip()
    table["updated_at"] = _now()
    return table


def delete_table(store: dict, table_id: str) -> bool:
    before = len(store.get("tables", []))
    store["tables"] = [t for t in store.get("tables", []) if t.get("id") != table_id]
    return len(store["tables"]) < before


def _build_column(name: str, data_type: str = "text", match_field: str = "",
                  column_id: str | None = None) -> dict:
    clean_name = (name or "").strip()
    if not clean_name:
        raise ValueError("Column name is required.")
    kind = (data_type or "text").strip().lower()
    if kind not in DATA_TYPES:
        kind = "text"
    return {
        "id": column_id or _new_id(),
        "name": clean_name,
        "data_type": kind,
        "match_field": (match_field or "").strip(),
    }


def add_column(store: dict, table_id: str, name: str, data_type: str = "text",
               match_field: str = "") -> dict:
    table = find_table(store, table_id)
    if table is None:
        raise ValueError("Table not found.")
    if column_name_exists(table, name):
        raise ValueError(f"A column named '{name.strip()}' already exists.")
    column = _build_column(name, data_type, match_field)
    table.setdefault("columns", []).append(column)
    table["updated_at"] = _now()
    return column


def update_column(store: dict, table_id: str, column_id: str, *,
                  name: str | None = None, data_type: str | None = None,
                  match_field: str | None = None) -> dict:
    table = find_table(store, table_id)
    if table is None:
        raise ValueError("Table not found.")
    column = next((c for c in table.get("columns", []) if c.get("id") == column_id), None)
    if column is None:
        raise ValueError("Column not found.")
    if name is not None:
        if not name.strip():
            raise ValueError("Column name is required.")
        if column_name_exists(table, name, exclude_id=column_id):
            raise ValueError(f"A column named '{name.strip()}' already exists.")
        column["name"] = name.strip()
    if data_type is not None:
        column["data_type"] = data_type if data_type in DATA_TYPES else "text"
    if match_field is not None:
        column["match_field"] = match_field.strip()
    table["updated_at"] = _now()
    return column


def replace_columns(store: dict, table_id: str, rows: Iterable[dict]) -> dict:
    """Replace a table's columns from editor rows, preserving existing ids."""
    table = find_table(store, table_id)
    if table is None:
        raise ValueError("Table not found.")
    columns: list[dict] = []
    seen: set[str] = set()
    for row in rows:
        name = str(row.get("name") or row.get("Column") or "").strip()
        if not name:
            continue
        key = normalize_label(name)
        if key in seen:
            raise ValueError(f"Column '{name}' is listed twice.")
        seen.add(key)
        data_type = str(row.get("data_type") or row.get("Data type") or "text")
        match_field = str(row.get("match_field") or row.get("Matched field") or "")
        column_id = row.get("id") or row.get("_id")
        if not column_id or (isinstance(column_id, float) and column_id != column_id):
            column_id = None
        columns.append(_build_column(name, data_type, match_field,
                                     column_id=str(column_id) if column_id else None))
    table["columns"] = columns
    table["updated_at"] = _now()
    return table


def delete_column(store: dict, table_id: str, column_id: str) -> bool:
    table = find_table(store, table_id)
    if table is None:
        return False
    before = len(table.get("columns", []))
    table["columns"] = [c for c in table.get("columns", []) if c.get("id") != column_id]
    table["updated_at"] = _now()
    return len(table["columns"]) < before


def reset_store(store: dict) -> None:
    """Remove every custom table in memory."""
    store["tables"] = []


# ---------------------------------------------------------------------------
# Comparison
# ---------------------------------------------------------------------------
def record_value_index(record: dict) -> dict[str, dict]:
    """Index consolidated values by normalised field name.

    Standard fields win over additional fields with the same name; sources from
    both are merged so provenance is not lost.
    """
    index: dict[str, dict] = {}

    def _merge(key: str, entry: dict) -> None:
        existing = index.get(key)
        if existing is None:
            index[key] = entry
            return
        existing["sources"] = list({
            (s.get("source_doc"), s.get("page")) for s in
            existing.get("sources", []) + entry.get("sources", [])
        })
        sources = [{"source_doc": doc, "page": page}
                   for doc, page in existing["sources"]]
        existing["sources"] = sources
        if entry.get("confidence", 0) > existing.get("confidence", 0):
            for field in ("value", "status", "confidence", "in_schema", "group"):
                existing[field] = entry.get(field)

    for item in record.get("standard_fields", []):
        if not item.get("value"):
            continue
        key = normalize_label(item.get("field_name"))
        if not key:
            continue
        _merge(key, {
            "field_name": item.get("field_name"),
            "value": item.get("value"),
            "status": item.get("status"),
            "confidence": item.get("confidence", 0),
            "group": item.get("group"),
            "in_schema": item.get("in_schema", True),
            "sources": [
                {"source_doc": s.get("source_doc"), "page": s.get("page")}
                for s in item.get("sources", [])
                if s.get("source_doc")
            ],
        })
    for item in record.get("additional_fields", []):
        if not item.get("value"):
            continue
        key = normalize_label(item.get("field_name"))
        if not key:
            continue
        _merge(key, {
            "field_name": item.get("field_name"),
            "value": item.get("value"),
            "status": item.get("status"),
            "confidence": item.get("confidence", 0),
            "group": item.get("group"),
            "in_schema": False,
            "sources": [{"source_doc": item.get("source_doc"),
                         "page": item.get("page")}]
            if item.get("source_doc") else [],
        })
    return index


def _source_text(sources: list[dict]) -> str:
    parts = []
    for source in sources:
        doc = source.get("source_doc")
        page = source.get("page")
        if doc:
            parts.append(f"{doc}" + (f" p{page}" if page else ""))
    return ", ".join(dict.fromkeys(parts))


def compare_table(record: dict, table: dict) -> dict:
    """Compare every column of *table* against the extracted record values."""
    index = record_value_index(record)
    rows: list[dict] = []
    counts = {STATUS_MATCH: 0, STATUS_REVIEW: 0, STATUS_TYPE: 0, STATUS_MISSING: 0}

    for column in table.get("columns", []):
        target = column.get("match_field") or column.get("name") or ""
        entry = index.get(normalize_label(target))
        if entry:
            value = entry.get("value")
            confidence = int(entry.get("confidence") or 0)
            type_status = validate_value(value, column.get("data_type", "text"))
            if type_status == "needs_review":
                status = STATUS_TYPE
                note = (f"Value does not look like a {column.get('data_type', 'text')} "
                        f"value; verify it.")
            elif entry.get("status") == "needs_review" or confidence < REVIEW_CONFIDENCE:
                status = STATUS_REVIEW
                note = "Extracted with low confidence; verify against the source page."
            else:
                status = STATUS_MATCH
                note = "Found in the extracted data."
            row = {
                "Column": column.get("name"),
                "Data type": column.get("data_type", "text"),
                "Field matched": entry.get("field_name"),
                "Extracted value": value,
                "Confidence": confidence,
                "Source": _source_text(entry.get("sources", [])),
                "Status": STATUS_LABELS[status],
                "_status": status,
                "Note": note,
            }
        else:
            status = STATUS_MISSING
            row = {
                "Column": column.get("name"),
                "Data type": column.get("data_type", "text"),
                "Field matched": "—",
                "Extracted value": "NA",
                "Confidence": 0,
                "Source": "—",
                "Status": STATUS_LABELS[status],
                "_status": status,
                "Note": ("No extracted field matches this column. Add it manually "
                         "or map the column to an extracted field name."),
            }
        counts[status] += 1
        rows.append(row)

    total = len(rows)
    return {
        "table_id": table.get("id"),
        "table_name": table.get("name"),
        "description": table.get("description", ""),
        "columns": total,
        "rows": rows,
        "summary": {
            "columns": total,
            "matched": counts[STATUS_MATCH],
            "needs_review": counts[STATUS_REVIEW],
            "type_mismatch": counts[STATUS_TYPE],
            "missing": counts[STATUS_MISSING],
            "coverage": round(100 * counts[STATUS_MATCH] / total) if total else 0,
        },
    }


def compare_all_tables(record: dict, store: dict) -> list[dict]:
    return [compare_table(record, table) for table in store.get("tables", [])]


# ---------------------------------------------------------------------------
# Excel schema comparison
# ---------------------------------------------------------------------------
def schema_fields_for(doc_types: Iterable[str], schema: list[dict]) -> list[dict]:
    """Return the unique schema fields applicable to the processed doc types."""
    selected: list[dict] = []
    seen: set[str] = set()
    for doc_type in doc_types:
        try:
            fields = choose_fields(schema, doc_type)
        except (KeyError, TypeError):
            continue
        for field in fields:
            name = field.get("field_name")
            if not name or name in seen:
                continue
            seen.add(name)
            selected.append(field)
    return selected


def field_in_schema(field_name: str, doc_types: Iterable[str],
                    schema: list[dict]) -> bool:
    """True when *field_name* is an Excel-schema field for any given doc type."""
    wanted = normalize_label(field_name)
    return any(normalize_label(f.get("field_name")) == wanted
               for f in schema_fields_for(doc_types, schema))


def compare_with_excel(record: dict, schema: list[dict],
                       doc_types: Iterable[str]) -> list[dict]:
    """Compare consolidated extracted values against the Excel master schema."""
    index = record_value_index(record)
    rows: list[dict] = []
    for field in schema_fields_for(doc_types, schema):
        name = field.get("field_name")
        entry = index.get(normalize_label(name))
        expected_type = field.get("data_type") or "text"
        if not entry or not entry.get("value"):
            rows.append({
                "Field": name,
                "Category": field.get("category") or "",
                "Expected document": field.get("source_expected_document") or "",
                "Data type": expected_type,
                "Validation rule": field.get("validation_rule") or "",
                "Extracted value": "NA",
                "Confidence": 0,
                "Source": "—",
                "Status": STATUS_LABELS[STATUS_MISSING],
                "_status": STATUS_MISSING,
            })
            continue
        value = entry.get("value")
        confidence = int(entry.get("confidence") or 0)
        type_status = validate_value(value, expected_type)
        if type_status == "needs_review":
            status = STATUS_TYPE
        elif entry.get("status") == "needs_review" or confidence < REVIEW_CONFIDENCE:
            status = STATUS_REVIEW
        else:
            status = STATUS_MATCH
        rows.append({
            "Field": name,
            "Category": field.get("category") or "",
            "Expected document": field.get("source_expected_document") or "",
            "Data type": expected_type,
            "Validation rule": field.get("validation_rule") or "",
            "Extracted value": value,
            "Confidence": confidence,
            "Source": _source_text(entry.get("sources", [])),
            "Status": STATUS_LABELS[status],
            "_status": status,
        })
    return rows


def schema_summary(rows: list[dict]) -> dict:
    counts = {STATUS_MATCH: 0, STATUS_REVIEW: 0, STATUS_TYPE: 0, STATUS_MISSING: 0}
    for row in rows:
        counts[row.get("_status", STATUS_MISSING)] = \
            counts.get(row.get("_status", STATUS_MISSING), 0) + 1
    total = len(rows)
    return {
        "fields": total,
        "matched": counts[STATUS_MATCH],
        "needs_review": counts[STATUS_REVIEW],
        "type_mismatch": counts[STATUS_TYPE],
        "missing": counts[STATUS_MISSING],
        "coverage": round(100 * counts[STATUS_MATCH] / total) if total else 0,
    }


def known_field_names(schema: list[dict], doc_types: Iterable[str],
                      record: dict | None = None) -> list[str]:
    """Names offered when mapping a custom column to an extracted field."""
    names: list[str] = []
    for field in schema_fields_for(doc_types, schema):
        if field.get("field_name"):
            names.append(field["field_name"])
    if record:
        for item in record.get("standard_fields", []) + record.get("additional_fields", []):
            if item.get("field_name"):
                names.append(item["field_name"])
    return sorted(dict.fromkeys(names), key=str.casefold)
