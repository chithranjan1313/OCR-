"""
student_ui.py — OpenBharatOCR student document workspace.

Layout
------
Left panel (sidebar): the Excel master schema and custom comparison-table
management only.
Main area: upload, per-document extraction results, manual entry, comparisons
and exports, with a working document preview beside the results.

Run:
    venv311\\Scripts\\streamlit run student_ui.py

All processing is local. Logs are PII-redacted (see config.PiiRedactingFilter).
"""
from __future__ import annotations

import base64
import hashlib
import json
import logging
import re
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st

import custom_schema as cs
from config import (
    CUSTOM_TABLES_FILE,
    MASTER_EXCEL,
    MAX_BATCH_FILES,
    MAX_UPLOAD_MB,
    PREVIEW_ZOOM_MAX,
    PREVIEW_ZOOM_MIN,
    PREVIEW_ZOOM_STEP,
    REVIEW_CONFIDENCE,
)
from excel_driven_ocr import load_schema
from field_extraction import build_csv_rows, consolidate, rows_to_csv
from ocr_engine import clear_cache
from pipeline import process_uploads
from preview import clear_preview_cache, render_document
from reporting import (
    build_consolidated_payload,
    build_individual_reports_zip,
    comparison_csv as build_comparison_csv,
    safe_stem,
)

logger = logging.getLogger("openbharatocr.ui")

SUPPORTED_TYPES = ["pdf", "jpg", "jpeg", "png", "bmp", "tif", "tiff", "webp"]
DOC_TYPE_OPTIONS = [
    "passport", "10th", "12th", "degree_transcript", "consolidated_marksheet",
    "semester_marksheet", "english_test", "standardized_test", "cv_experience",
    "sop", "lor",
]
STATUS_LABEL = {
    "extracted": "Extracted",
    "needs_review": "Needs review",
    "missing": "Not found",
    "MANUAL": "Manual",
}
STATUS_BADGE = {
    "extracted": "badge-ok",
    "needs_review": "badge-warn",
    "missing": "badge-muted",
    "MANUAL": "badge-manual",
}

st.set_page_config(
    page_title="OpenBharatOCR — Document Extraction Workspace",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------------------------------------------------------------------------
# Styling — flat, high-contrast, demo-ready. No decorative animation.
# ---------------------------------------------------------------------------
st.markdown(
    """
<style>
:root {
    --ink: #0f172a;
    --muted: #64748b;
    --line: #e2e8f0;
    --surface: #ffffff;
    --canvas: #f6f7fb;
    --brand: #4338ca;
    --brand-soft: #eef2ff;
    --ok: #15803d;
    --ok-soft: #dcfce7;
    --warn: #b45309;
    --warn-soft: #fef3c7;
    --err: #b91c1c;
    --err-soft: #fee2e2;
}

html, body, [class*="css"] {
    font-family: 'Inter', 'Segoe UI', system-ui, -apple-system, sans-serif;
}
.stApp { background: var(--canvas); color: var(--ink); }
.block-container { padding-top: 1.2rem; padding-bottom: 2.6rem; max-width: 1500px; }
header[data-testid="stHeader"] { background: transparent; }
#MainMenu, footer { visibility: hidden; }

section[data-testid="stSidebar"] {
    background: var(--surface);
    border-right: 1px solid var(--line);
}
section[data-testid="stSidebar"] > div { padding-top: 1.2rem; }

h1, h2, h3, h4 { color: var(--ink); letter-spacing: -0.015em; }

.hero {
    display: flex; justify-content: space-between; align-items: flex-start;
    gap: 1rem; padding: 1.15rem 1.35rem; margin-bottom: 1rem;
    background: linear-gradient(135deg, #ffffff 0%, #f8faff 100%);
    border: 1px solid var(--line); border-radius: 16px;
}
.hero-eyebrow {
    font-size: 0.7rem; font-weight: 700; letter-spacing: 0.12em;
    text-transform: uppercase; color: var(--brand); margin-bottom: 0.35rem;
}
.hero-title { font-size: 1.55rem; font-weight: 700; color: var(--ink); line-height: 1.2; }
.hero-sub { font-size: 0.88rem; color: var(--muted); margin-top: 0.35rem; max-width: 62ch; }
.local-pill {
    display: inline-flex; align-items: center; gap: 6px; white-space: nowrap;
    background: var(--ok-soft); color: var(--ok); font-size: 0.72rem;
    font-weight: 600; padding: 5px 10px; border-radius: 999px;
}
.local-dot { width: 7px; height: 7px; border-radius: 50%; background: var(--ok); }

.side-brand { font-size: 0.95rem; font-weight: 700; color: var(--ink); }
.side-brand span { color: var(--brand); }
.side-caption { font-size: 0.74rem; color: var(--muted); margin-bottom: 0.9rem; }
.side-heading {
    font-size: 0.7rem; font-weight: 700; letter-spacing: 0.09em;
    text-transform: uppercase; color: var(--muted); margin: 0.15rem 0 0.45rem;
}

.section-kicker {
    font-size: 0.7rem; font-weight: 700; letter-spacing: 0.1em;
    text-transform: uppercase; color: var(--brand); margin-bottom: 0.2rem;
}
.section-title { font-size: 1rem; font-weight: 600; color: var(--ink); margin: 0.15rem 0 0.55rem; }
.section-note { font-size: 0.8rem; color: var(--muted); margin-bottom: 0.65rem; }

.badge {
    display: inline-block; padding: 2px 9px; border-radius: 999px;
    font-size: 0.7rem; font-weight: 600; letter-spacing: 0.01em;
}
.badge-doc { background: var(--brand-soft); color: var(--brand); }
.badge-ok { background: var(--ok-soft); color: var(--ok); }
.badge-warn { background: var(--warn-soft); color: var(--warn); }
.badge-err { background: var(--err-soft); color: var(--err); }
.badge-muted { background: #f1f5f9; color: #475569; }
.badge-manual { background: #f3e8ff; color: #7e22ce; }

.meta-row { color: var(--muted); font-size: 0.8rem; }
.hint { color: var(--muted); font-size: 0.8rem; line-height: 1.45; }
hr { margin: 0.7rem 0; border-color: var(--line); }

div[data-testid="stMetric"] {
    background: var(--surface); border: 1px solid var(--line);
    border-radius: 12px; padding: 0.6rem 0.8rem;
}
div[data-testid="stMetricLabel"] p { font-size: 0.75rem; color: var(--muted); }
div[data-testid="stMetricValue"] { font-size: 1.35rem; color: var(--ink); }
div[data-testid="stMetricDelta"] { font-size: 0.72rem; }

div[data-testid="stVerticalBlockBorderWrapper"] {
    background: var(--surface); border-radius: 14px;
}
div[data-testid="stTabs"] button[data-baseweb="tab"] {
    font-size: 0.85rem; font-weight: 600; color: var(--muted);
}
div[data-testid="stTabs"] button[data-baseweb="tab"][aria-selected="true"] {
    color: var(--brand);
}

.preview-scroll {
    max-height: 76vh; overflow: auto; padding: 10px;
    background: #f1f5f9; border: 1px solid var(--line); border-radius: 10px;
    text-align: center;
}
.preview-scroll img {
    display: block; margin: 0 auto; max-width: none; height: auto;
    background: #ffffff; box-shadow: 0 1px 4px rgba(15, 23, 42, 0.12);
}
.preview-placeholder {
    border: 1px dashed #cbd5e1; border-radius: 10px; padding: 2.2rem 1rem;
    text-align: center; color: var(--muted); font-size: 0.85rem; background: #fbfcfe;
}
.entry-chip {
    display: inline-block; padding: 2px 8px; border-radius: 6px;
    background: #f3e8ff; color: #7e22ce; font-size: 0.68rem; font-weight: 600;
}

.stButton > button, .stDownloadButton > button {
    border-radius: 9px; font-weight: 600; font-size: 0.83rem;
    border-color: #cbd5e1;
}
.stButton > button[kind="primary"] {
    background: var(--brand); border-color: var(--brand);
}
.stDataFrame, .stDataEditor { border-radius: 10px; }
</style>
""",
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Session state
# ---------------------------------------------------------------------------
DEFAULTS: dict[str, Any] = {
    "previews": {},
    "upload_digest": None,
    "analyses": [],
    "manual_edits": {},
    "manual_entries": [],
    "run_log": [],
}
for key, default in DEFAULTS.items():
    if key not in st.session_state:
        st.session_state[key] = default


def reset_session() -> None:
    for key, default in DEFAULTS.items():
        st.session_state[key] = {} if isinstance(default, dict) else (
            [] if isinstance(default, list) else default
        )


def _notify(message: str, kind: str = "success") -> None:
    st.session_state["_notice"] = (kind, message)
    st.rerun()


def _show_pending_notice() -> None:
    notice = st.session_state.pop("_notice", None)
    if not notice:
        return
    kind, message = notice
    getattr(st, kind, st.info)(message)


@st.cache_data(show_spinner=False)
def _load_schema_cached(path: str) -> tuple[list[dict] | None, str | None]:
    try:
        return load_schema(path), None
    except Exception as exc:  # surfaced in the UI, never silently swallowed
        return None, str(exc)


def _status_text(value: str | None, status: str, confidence: int) -> str:
    if not value:
        return STATUS_LABEL["missing"]
    if status == "MANUAL":
        return STATUS_LABEL["MANUAL"]
    if status == "needs_review" or confidence < REVIEW_CONFIDENCE:
        return STATUS_LABEL["needs_review"]
    return STATUS_LABEL["extracted"]


def _doc_types() -> list[str]:
    return sorted({
        analysis.get("doc_type") for analysis in st.session_state.analyses
        if analysis.get("doc_type") and analysis.get("doc_type") != "unclassified"
    })


def _infer_data_type(field_name: str) -> str:
    lowered = (field_name or "").lower()
    if "date" in lowered or re.search(r"\bdob\b", lowered):
        return "date"
    if "email" in lowered:
        return "email"
    if "phone" in lowered or "mobile" in lowered:
        return "phone"
    if "year" in lowered:
        return "year"
    if any(token in lowered for token in ("cgpa", "percentage", "score",
                                          "marks", "credits", "number")):
        return "number"
    return "text"


def _schema_meta_for(field_name: str, doc_type: str | None,
                     schema: list[dict] | None) -> tuple[bool, str, str]:
    """Return (in_schema, data_type, group) for a manually entered field name."""
    if not schema or not doc_type:
        return False, _infer_data_type(field_name), "Manual entry"
    wanted = cs.normalize_label(field_name)
    for candidate in cs.schema_fields_for([doc_type], schema):
        if cs.normalize_label(candidate.get("field_name")) == wanted:
            return (
                True,
                str(candidate.get("data_type") or "text"),
                str(candidate.get("category") or "Manual entry"),
            )
    return False, _infer_data_type(field_name), "Manual entry"


def _filtered_edits(file_name: str) -> dict[str, str]:
    prefix = f"{file_name}::"
    return {k: v for k, v in st.session_state.manual_edits.items()
            if k.startswith(prefix)}


def _filtered_entries(file_name: str | None = None) -> list[dict]:
    entries = st.session_state.manual_entries
    if file_name is None:
        return list(entries)
    return [entry for entry in entries if entry.get("document") == file_name]


def _remove_manual_edits(file_name: str, field_name: str) -> None:
    key = f"{file_name}::{field_name}"
    st.session_state.manual_edits.pop(key, None)


def _build_record() -> dict:
    """Consolidated record for the current batch (OCR + manual values)."""
    documents = [{
        "file_name": analysis["file_name"],
        "doc_type": analysis.get("doc_type"),
        "page_count": analysis.get("page_count"),
        "mean_confidence": analysis.get("mean_confidence"),
        "cached": analysis.get("cached", False),
        "elapsed_s": analysis.get("elapsed_s"),
        "error": analysis.get("error"),
        "fields": analysis.get("fields", []),
        "additional_fields": analysis.get("additional_fields", []),
        "subjects": analysis.get("subjects", []),
    } for analysis in st.session_state.analyses]
    return consolidate(
        documents,
        comparison_name=st.session_state.get("comparison_name_input", "").strip(),
        manual_edits=st.session_state.manual_edits,
        manual_entries=st.session_state.manual_entries,
    )


def _document_record(analysis: dict) -> dict:
    return consolidate(
        [{
            "file_name": analysis["file_name"],
            "doc_type": analysis.get("doc_type"),
            "page_count": analysis.get("page_count"),
            "mean_confidence": analysis.get("mean_confidence"),
            "cached": analysis.get("cached", False),
            "elapsed_s": analysis.get("elapsed_s"),
            "error": analysis.get("error"),
            "fields": analysis.get("fields", []),
            "additional_fields": analysis.get("additional_fields", []),
            "subjects": analysis.get("subjects", []),
        }],
        comparison_name="",
        manual_edits=_filtered_edits(analysis["file_name"]),
        manual_entries=_filtered_entries(analysis["file_name"]),
    )


# ---------------------------------------------------------------------------
# Left panel — schema + custom comparison tables (nothing else)
# ---------------------------------------------------------------------------
def _render_schema_section(schema: list[dict] | None, schema_error: str | None) -> None:
    st.text_input(
        "Master schema (Excel)",
        key="excel_path_input",
        help="Canonical field list, data types and validation rules. Relative "
             "paths resolve from the folder Streamlit is launched in.",
    )
    if schema is None:
        st.error("The master schema could not be loaded. Built-in field lists "
                 f"will be used. Details: {schema_error}")
        return

    categories = {field.get("category") for field in schema if field.get("category")}
    col_a, col_b = st.columns(2)
    col_a.metric("Fields", len(schema))
    col_b.metric("Categories", len(categories))

    query = st.text_input(
        "Search fields", key="schema_search",
        placeholder="Field, category or document",
        label_visibility="collapsed",
    ).strip().lower()
    filtered = schema
    if query:
        filtered = [
            field for field in schema
            if query in " ".join(str(value or "") for value in (
                field.get("field_name"), field.get("category"),
                field.get("source_expected_document"), field.get("data_type"),
            )).lower()
        ]
    # The sidebar is narrow: keep the field name readable and let the search
    # box cover category/expected-document matches.
    frame = pd.DataFrame([{
        "Field": field.get("field_name") or "—",
        "Type": field.get("data_type") or "text",
    } for field in filtered])
    st.dataframe(
        frame, width="stretch", hide_index=True, height=340,
        column_config={
            "Field": st.column_config.TextColumn(width=200),
            "Type": st.column_config.TextColumn(width=70),
        },
    )
    st.caption(f"Showing {len(filtered)} of {len(schema)} schema fields. "
               "Extraction is driven by this workbook.")


def _render_custom_tables_section(store: dict, schema: list[dict] | None) -> None:
    st.caption(
        "Define the columns your team must verify. Each column is compared with "
        "the extracted OCR values (and any manual entries)."
    )
    with st.expander("＋ New comparison table"):
        with st.form("create_table_form", clear_on_submit=True):
            name = st.text_input("Table name", key="new_table_name",
                                 placeholder="e.g. Admission checklist")
            description = st.text_input("Description (optional)",
                                        key="new_table_desc")
            columns_text = st.text_input(
                "Columns (comma-separated, optional)", key="new_table_cols",
                placeholder="Full Name, Date of Birth, Passport Number",
            )
            submitted = st.form_submit_button(
                "Create table", type="primary", width="stretch"
            )
        if submitted:
            try:
                columns = [part.strip() for part in columns_text.split(",")
                           if part.strip()]
                cs.create_table(store, name, description, columns)
                cs.save_store(store)
                _notify(f"Comparison table '{name.strip()}' created.")
            except Exception as exc:
                st.error(str(exc))

    if not store.get("tables"):
        st.markdown(
            '<div class="hint">No custom tables yet. Create one above or keep '
            "working from the Excel schema alone.</div>",
            unsafe_allow_html=True,
        )
        return

    for table in store.get("tables", []):
        table_id = table["id"]
        column_count = len(table.get("columns", []))
        with st.expander(f"{table['name']}  ·  {column_count} column(s)"):
            if table.get("description"):
                st.caption(table["description"])

            name_key = f"tname_{table_id}"
            desc_key = f"tdesc_{table_id}"
            st.session_state.setdefault(name_key, table["name"])
            st.session_state.setdefault(desc_key, table.get("description", ""))
            with st.form(f"meta_{table_id}"):
                new_name = st.text_input("Table name", key=name_key)
                new_desc = st.text_area("Description", height=64, key=desc_key)
                if st.form_submit_button("Save table details", width="stretch"):
                    try:
                        cs.update_table(store, table_id, name=new_name,
                                        description=new_desc)
                        cs.save_store(store)
                        _notify("Table details saved.")
                    except Exception as exc:
                        st.error(str(exc))

            st.markdown('<div class="side-heading">Columns</div>',
                        unsafe_allow_html=True)
            editable = pd.DataFrame([{
                "_id": column.get("id"),
                "Column": column.get("name"),
                "Data type": column.get("data_type", "text"),
                "Matched field": column.get("match_field", ""),
            } for column in table.get("columns", [])],
                columns=["_id", "Column", "Data type", "Matched field"])
            edited = st.data_editor(
                editable, width="stretch", hide_index=True,
                num_rows="dynamic",
                key=f"cols_{table_id}",
                column_config={
                    "_id": None,
                    "Column": st.column_config.TextColumn(
                        "Column", required=True, width="medium"),
                    "Data type": st.column_config.SelectboxColumn(
                        "Data type", options=cs.DATA_TYPES, width="small"),
                    "Matched field": st.column_config.TextColumn(
                        "Matched field", width="medium",
                        help="Optional extracted field name. Leave blank to match "
                             "the column name. Use this when the labels differ."),
                },
            )
            st.caption("Add rows for new columns; clear a row's name to delete it.")
            if st.button("Save columns", key=f"savecols_{table_id}",
                         type="primary", width="stretch"):
                try:
                    rows = []
                    for row in edited.to_dict("records"):
                        rows.append({
                            "id": row.get("_id"),
                            "name": row.get("Column"),
                            "data_type": row.get("Data type"),
                            "match_field": row.get("Matched field"),
                        })
                    cs.replace_columns(store, table_id, rows)
                    cs.save_store(store)
                    _notify("Columns saved.")
                except Exception as exc:
                    st.error(str(exc))

            confirm = st.checkbox("Confirm deletion", key=f"confirm_del_{table_id}")
            if st.button("Delete table", key=f"del_{table_id}",
                         disabled=not confirm, width="stretch"):
                cs.delete_table(store, table_id)
                cs.save_store(store)
                _notify(f"Table '{table['name']}' deleted.")

    st.caption(f"Stored locally at {CUSTOM_TABLES_FILE} (git-ignored).")


def _render_sidebar(schema: list[dict] | None, schema_error: str | None,
                    store: dict) -> None:
    with st.sidebar:
        st.markdown(
            '<div class="side-brand">OpenBharat<span>OCR</span></div>'
            '<div class="side-caption">Student workspace · schema controls</div>',
            unsafe_allow_html=True,
        )
        schema_tab, tables_tab = st.tabs(["Excel schema", "Comparison tables"])
        with schema_tab:
            _render_schema_section(schema, schema_error)
        with tables_tab:
            _render_custom_tables_section(store, schema)
        st.divider()
        st.markdown(
            '<div class="hint">This panel is limited to schema and table '
            "management. Extraction settings, results and exports are in the "
            "main workspace.</div>",
            unsafe_allow_html=True,
        )


# ---------------------------------------------------------------------------
# Preview panel
# ---------------------------------------------------------------------------
def _change_preview_page(document: str, delta: int, page_count: int) -> None:
    """Update the page in a callback so Prev/Next disabled states are correct
    on the rerun that follows the click."""
    key = f"preview_page::{document}"
    current = int(st.session_state.get(key, 1) or 1)
    st.session_state[key] = min(page_count, max(1, current + delta))


def _render_preview_panel() -> None:
    st.markdown('<div class="section-kicker">Document preview</div>',
                unsafe_allow_html=True)
    previews = st.session_state.previews
    names = [a["file_name"] for a in st.session_state.analyses] or list(previews.keys())
    if not names:
        st.markdown(
            '<div class="preview-placeholder">Upload a document to see its '
            "pages here. The preview stays available while you review values." 
            "</div>",
            unsafe_allow_html=True,
        )
        return

    if st.session_state.get("preview_doc") not in names:
        st.session_state["preview_doc"] = names[0]
    selected = st.selectbox("Document", options=names, key="preview_doc",
                            label_visibility="collapsed")
    preview = previews.get(selected)
    analysis = next((a for a in st.session_state.analyses
                     if a["file_name"] == selected), None)

    badges: list[str] = []
    if analysis:
        badges.append(f'<span class="badge badge-doc">{analysis["doc_type"]}</span>')
        conf = analysis.get("mean_confidence") or 0
        badge = "badge-ok" if conf >= 70 else ("badge-warn" if conf >= 50 else "badge-err")
        badges.append(f'<span class="badge {badge}">OCR {conf:.0f}%</span>')
        if analysis.get("cached"):
            badges.append('<span class="badge badge-muted">cached</span>')
    badges.append(f'<span class="badge badge-muted">{Path(selected).name}</span>')
    st.markdown(" ".join(badges), unsafe_allow_html=True)

    if preview is None:
        st.warning("Preview not available for this file.")
        return

    page_count = max(1, preview.page_count)
    page_key = f"preview_page::{selected}"
    if page_key not in st.session_state or not 1 <= st.session_state[page_key] <= page_count:
        st.session_state[page_key] = 1

    nav_left, nav_mid, nav_right = st.columns([1, 2, 1], vertical_alignment="center")
    nav_left.button(
        "◀ Prev", key=f"prev_{selected}", width="stretch",
        disabled=page_count <= 1 or st.session_state[page_key] <= 1,
        on_click=_change_preview_page, args=(selected, -1, page_count),
    )
    nav_right.button(
        "Next ▶", key=f"next_{selected}", width="stretch",
        disabled=page_count <= 1 or st.session_state[page_key] >= page_count,
        on_click=_change_preview_page, args=(selected, 1, page_count),
    )
    nav_mid.markdown(
        f'<div style="text-align:center;color:#475569;font-size:0.82rem;">'
        f"Page {st.session_state[page_key]} of {page_count}</div>",
        unsafe_allow_html=True,
    )

    if page_count > 1:
        st.slider("Go to page", 1, page_count, key=page_key,
                  label_visibility="collapsed")
    page_index = st.session_state[page_key] - 1

    zoom_key = f"preview_zoom::{selected}"
    st.session_state.setdefault(zoom_key, 100)
    zoom_col, fit_col = st.columns([3, 1], vertical_alignment="bottom")
    if fit_col.button("Fit width", key=f"fit_{selected}", width="stretch"):
        st.session_state[zoom_key] = 100
    zoom = zoom_col.slider(
        "Zoom (% of panel width)", PREVIEW_ZOOM_MIN, PREVIEW_ZOOM_MAX,
        step=PREVIEW_ZOOM_STEP, key=zoom_key,
        help="100% fits the panel width. Higher values scroll horizontally.",
    )

    png = preview.page(page_index)
    if png is None:
        st.warning("This page could not be rendered.")
        return

    encoded = base64.b64encode(png).decode("ascii")
    st.markdown(
        f'<div class="preview-scroll"><img alt="Page preview" '
        f'src="data:image/png;base64,{encoded}" style="width:{zoom}%;"/></div>',
        unsafe_allow_html=True,
    )
    st.markdown(
        f'<div class="meta-row">Page {page_index + 1} of {page_count} · '
        f"{zoom}% zoom · scroll inside the panel to pan</div>",
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------------------------
# Per-document results
# ---------------------------------------------------------------------------
def _manual_entry_for(file_name: str, field_name: str) -> dict | None:
    wanted = cs.normalize_label(field_name)
    return next((entry for entry in st.session_state.manual_entries
                 if entry.get("document") == file_name
                 and cs.normalize_label(entry.get("field_name")) == wanted), None)


def _standard_rows(analysis: dict) -> list[dict]:
    """Schema-field rows with manual entries and inline corrections applied."""
    file_name = analysis["file_name"]
    manual: dict[str, dict] = {}
    for entry in _filtered_entries(file_name):
        if entry.get("in_schema"):
            manual.setdefault(cs.normalize_label(entry.get("field_name")), entry)

    rows: list[dict] = []
    consumed: set[str] = set()
    for field in analysis.get("fields", []):
        normalized = cs.normalize_label(field.field_name)
        entry = manual.get(normalized)
        edit_key = f"{file_name}::{field.field_name}"
        edited = st.session_state.manual_edits.get(edit_key)
        value, status, confidence = field.value, field.status, field.confidence
        method = field.method.upper()
        is_manual = False
        if entry is not None:
            value, status, confidence, method = entry["value"], "MANUAL", 99, "MANUAL"
            is_manual = True
            consumed.add(normalized)
        if edited not in (None, ""):
            value, status, confidence, method = str(edited).strip(), "MANUAL", 99, "MANUAL"
            is_manual = True
        rows.append({
            "Field": field.field_name,
            "Value": value or "NA",
            "Status": _status_text(value, status, confidence),
            "Confidence": confidence,
            "Source": (file_name if is_manual else field.source_doc) or "—",
            "Page": str(field.page) if field.page and not is_manual else "—",
            "Method": method,
            "_key": edit_key,
            "_original": field.original_ocr_value or "",
            "_manual_entry": is_manual,
            "_field_name": field.field_name,
        })

    # Manual entries that filled a schema field the OCR never found.
    for normalized, entry in manual.items():
        if normalized in consumed:
            continue
        edit_key = f"{file_name}::{entry['field_name']}"
        edited = st.session_state.manual_edits.get(edit_key)
        value = str(edited).strip() if edited not in (None, "") else entry["value"]
        rows.append({
            "Field": entry["field_name"],
            "Value": value or "NA",
            "Status": "Manual",
            "Confidence": 99,
            "Source": file_name,
            "Page": "—",
            "Method": "MANUAL",
            "_key": edit_key,
            "_original": "",
            "_manual_entry": True,
            "_field_name": entry["field_name"],
        })
    return rows


def _additional_rows(analysis: dict) -> list[dict]:
    file_name = analysis["file_name"]
    manual: dict[str, dict] = {}
    for entry in _filtered_entries(file_name):
        if not entry.get("in_schema"):
            manual.setdefault(cs.normalize_label(entry.get("field_name")), entry)

    rows: list[dict] = []
    consumed: set[str] = set()
    for item in analysis.get("additional_fields") or []:
        normalized = cs.normalize_label(item.field_name)
        entry = manual.get(normalized)
        value, status, confidence, method = (
            item.value, item.status, item.confidence, item.method.upper()
        )
        is_manual = False
        if entry is not None:
            value, status, confidence, method = entry["value"], "MANUAL", 99, "MANUAL"
            is_manual = True
            consumed.add(normalized)
        rows.append({
            "Field": item.field_name,
            "Value": value or "NA",
            "Group": "Manual entry" if is_manual else (item.group or "Other details"),
            "Status": _status_text(value, status, confidence),
            "Confidence": confidence,
            "Source": file_name if is_manual else item.source_doc,
            "Page": "—" if is_manual else (str(item.page) if item.page else "—"),
            "Method": method,
        })
    for normalized, entry in manual.items():
        if normalized in consumed:
            continue
        rows.append({
            "Field": entry["field_name"],
            "Value": entry["value"] or "NA",
            "Group": entry.get("group") or "Manual entry",
            "Status": "Manual",
            "Confidence": 99,
            "Source": file_name,
            "Page": "—",
            "Method": "MANUAL",
        })
    return rows


def _render_standard_editor(analysis: dict) -> None:
    rows = _standard_rows(analysis)
    if not rows:
        st.info("No schema fields are defined for this document type.")
        return

    # Source is always this document and is kept in the exports; showing it
    # here only squeezed the status and confidence columns off-screen.
    frame = pd.DataFrame([{
        "Field": row["Field"],
        "Value": row["Value"],
        "Status": row["Status"],
        "Confidence": row["Confidence"],
        "Page": row["Page"],
    } for row in rows])
    edited = st.data_editor(
        frame, width="stretch", hide_index=True,
        disabled=["Field", "Status", "Confidence", "Page"],
        column_config={
            "Field": st.column_config.TextColumn("Field", width=160),
            "Confidence": st.column_config.ProgressColumn(
                "Confidence", min_value=0, max_value=100, format="%d%%",
                width=80),
            "Value": st.column_config.TextColumn(
                "Value", width=240,
                help="Correct a value, or type a missing one. Manual values are "
                     "marked MANUAL in every export."),
            "Status": st.column_config.TextColumn(width=104),
            "Page": st.column_config.TextColumn(width=40),
        },
        key=f"editor_{analysis['file_name']}",
    )

    file_name = analysis["file_name"]
    changes = 0
    for index, row in edited.iterrows():
        original_row = rows[index]
        raw_value = row["Value"]
        new_value = "" if raw_value is None or pd.isna(raw_value) else str(raw_value).strip()
        shown_value = original_row["Value"] or ""
        if new_value == shown_value:
            continue
        entry = _manual_entry_for(file_name, original_row["_field_name"])
        if new_value in ("", "NA"):
            if original_row["_manual_entry"] and entry is not None:
                st.session_state.manual_entries = [
                    item for item in st.session_state.manual_entries if item is not entry
                ]
                changes += 1
            continue
        if original_row["_manual_entry"] and entry is not None:
            entry["value"] = new_value
            entry["updated_at"] = datetime.now().isoformat(timespec="seconds")
        else:
            st.session_state.manual_edits[original_row["_key"]] = new_value
        changes += 1

    if changes:
        st.caption(f"{changes} value(s) updated — they are included in comparisons "
                   "and exports as MANUAL.")

    if st.button("Reset manual values for this document",
                 key=f"reset_{file_name}"):
        prefix = f"{file_name}::"
        st.session_state.manual_edits = {
            key: value for key, value in st.session_state.manual_edits.items()
            if not key.startswith(prefix)
        }
        st.session_state.manual_entries = [
            entry for entry in st.session_state.manual_entries
            if entry.get("document") != file_name
        ]
        st.rerun()


def _document_export_payload(analysis: dict, schema: list[dict] | None,
                            store: dict) -> dict:
    record = _document_record(analysis)
    if schema:
        record["excel_schema_comparison"] = cs.compare_with_excel(
            record, schema, [analysis.get("doc_type") or ""]
        )
    record["custom_table_comparisons"] = cs.compare_all_tables(record, store)
    return record


def _render_document_tabs(schema: list[dict] | None, store: dict) -> None:
    analyses = st.session_state.analyses
    labels = [
        f"{'✓' if not analysis.get('error') else '!'} "
        f"{Path(analysis['file_name']).name}"
        for analysis in analyses
    ]
    tabs = st.tabs(labels)
    show_evidence = st.session_state.get("show_evidence_input", True)

    for tab, analysis in zip(tabs, analyses):
        with tab:
            if analysis.get("error"):
                st.error(f"Extraction failed: {analysis['error']}")
                continue

            head_left, head_right = st.columns([4, 1], vertical_alignment="center")
            with head_left:
                conf = analysis.get("mean_confidence") or 0
                badge = "badge-ok" if conf >= 70 else ("badge-warn" if conf >= 50 else "badge-err")
                st.markdown(
                    f'<span class="badge badge-doc">{analysis["doc_type"]}</span> '
                    f'<span class="badge {badge}">OCR {conf:.0f}%</span> '
                    f'<span class="meta-row">{analysis["page_count"]} page(s) · '
                    f'{analysis.get("elapsed_s", "—")}s</span>',
                    unsafe_allow_html=True,
                )
            with head_right:
                if st.button("Preview", key=f"showprev_{analysis['file_name']}",
                             width="stretch",
                             help="Open this document in the preview panel"):
                    st.session_state["preview_doc"] = analysis["file_name"]
                    st.rerun()

            low_pages = analysis.get("low_confidence_pages") or []
            if low_pages:
                st.caption("Low-confidence pages: "
                           + ", ".join(str(page) for page in low_pages)
                           + " — verify these against the preview.")

            if analysis.get("doc_type") == "unclassified":
                st.warning(
                    "This document could not be classified. Set a document type "
                    "override under Extraction settings and run extraction again."
                )
                with st.expander("Classification scores"):
                    scores = analysis.get("classification", {}).get("scores", {})
                    for name, score in sorted(scores.items(), key=lambda kv: -kv[1]):
                        if score:
                            st.text(f"{name:<24} {score:.1f}")
                continue

            st.markdown('<div class="section-title">Standard fields · Excel schema</div>',
                        unsafe_allow_html=True)
            _render_standard_editor(analysis)
            rows = _standard_rows(analysis)
            found = sum(1 for row in rows if row["Value"] not in (None, "", "NA"))
            st.caption(f"{found} of {len(rows)} schema fields have a value.")

            st.markdown('<div class="section-title">Additional fields · outside the schema</div>',
                        unsafe_allow_html=True)
            extra_rows = _additional_rows(analysis)
            if extra_rows:
                # Source, group and method are kept in the exports; dropping
                # them here keeps the status and confidence columns visible.
                visible = ["Field", "Value", "Group", "Status", "Confidence",
                           "Page"]
                st.dataframe(
                    pd.DataFrame(extra_rows)[visible], width="stretch",
                    hide_index=True,
                    column_config={
                        "Field": st.column_config.TextColumn(width=160),
                        "Confidence": st.column_config.ProgressColumn(
                            "Confidence", min_value=0, max_value=100, format="%d%%",
                            width=80),
                        "Value": st.column_config.TextColumn(width=240),
                        "Status": st.column_config.TextColumn(width=104),
                        "Page": st.column_config.TextColumn(width=40),
                    },
                )
                st.caption("Extra values are preserved in the exports; nothing "
                           "outside the workbook is discarded.")
            else:
                st.caption("No additional fields were found in this document.")

            subjects = analysis.get("subjects") or []
            if subjects:
                with st.expander(
                        f"Semester subject table · {len(subjects)} subject(s)"):
                    st.dataframe(
                        pd.DataFrame([{
                            "Semester": subject.get("semester") or "—",
                            "Code": subject.get("code") or "—",
                            "Subject": subject.get("name") or "—",
                            "Internal": subject.get("internal") or "—",
                            "External": subject.get("external") or "—",
                            "Total": subject.get("total") or "—",
                            "Credits": subject.get("credits") or "—",
                            "Grade": subject.get("grade") or "—",
                            "Result": subject.get("result") or "—",
                            "Page": subject.get("page") or "—",
                        } for subject in subjects]),
                        width="stretch", hide_index=True,
                    )
                    st.caption("Rows are also listed individually in Additional "
                               "fields above and in every export.")

            with st.expander("Evidence for extracted values"):
                if show_evidence:
                    evidence_rows = [{
                        "Field": field.field_name,
                        "Value": field.value,
                        "Evidence line": field.evidence or "—",
                        "Page": str(field.page) if field.page else "—",
                        "Method": field.method.upper(),
                        "Note": field.note or "",
                    } for field in analysis.get("fields", []) if field.value]
                    if evidence_rows:
                        st.dataframe(pd.DataFrame(evidence_rows), width="stretch",
                                     hide_index=True)
                    else:
                        st.caption("No extracted values to show evidence for.")
                else:
                    st.caption("Evidence is disabled in Extraction settings.")

            with st.expander("Raw OCR text (per page)"):
                pages = analysis.get("ocr_pages") or []
                if pages:
                    page_labels = [
                        f"Page {page['page']} · "
                        f"{'embedded text' if page['method'] == 'embedded' else 'OCR'}"
                        f" · {page['confidence']:.0f}%"
                        for page in pages
                    ]
                    chosen_label = st.selectbox(
                        "Page", options=page_labels,
                        key=f"raw_page_{analysis['file_name']}",
                        label_visibility="collapsed",
                    )
                    chosen = (page_labels.index(chosen_label)
                              if chosen_label in page_labels else 0)
                    st.text_area("Raw OCR text", value=pages[chosen]["text"],
                                 height=220, key=f"raw_{analysis['file_name']}",
                                 label_visibility="collapsed")
                st.caption("Page text is written to the git-ignored ocr_output/ "
                           "folder for audit and is never logged.")

            with st.expander("Individual report"):
                payload = _document_export_payload(analysis, schema, store)
                json_text = json.dumps(payload, indent=2, ensure_ascii=False,
                                       default=str)
                csv_text = rows_to_csv(build_csv_rows(payload, redact_sensitive=True))
                stem = safe_stem(analysis["file_name"])
                export_cols = st.columns(2)
                export_cols[0].download_button(
                    "Download JSON", data=json_text,
                    file_name=f"{stem}_extraction.json", mime="application/json",
                    width="stretch",
                )
                export_cols[1].download_button(
                    "Download CSV (redacted)", data=csv_text,
                    file_name=f"{stem}_extraction.csv", mime="text/csv",
                    width="stretch",
                )


# ---------------------------------------------------------------------------
# Manual entry
# ---------------------------------------------------------------------------
def _render_manual_entry_tab(schema: list[dict] | None) -> None:
    st.markdown('<div class="section-title">Manual entry</div>',
                unsafe_allow_html=True)
    st.markdown(
        '<div class="section-note">Add missing details one at a time. Each entry '
        "is bound to a document, shown as <span class='entry-chip'>MANUAL</span> "
        "and compared against the Excel and custom schemas. A name that exists "
        "in the schema fills that standard field; any other name becomes an "
        "additional field.</div>",
        unsafe_allow_html=True,
    )
    analyses = st.session_state.analyses
    if not analyses:
        st.info("Run extraction first; manual entries must be attached to an "
                "uploaded document.")
        return

    names = [analysis["file_name"] for analysis in analyses]
    if st.session_state.get("manual_doc") not in names:
        st.session_state["manual_doc"] = names[0]
    with st.form("manual_entry_form"):
        col_doc, col_field, col_value = st.columns([2, 2, 3])
        document = col_doc.selectbox("Document", options=names, key="manual_doc")
        field_name = col_field.text_input(
            "Field name", key="manual_field",
            placeholder="e.g. Passport Number",
        )
        value = col_value.text_input(
            "Value", key="manual_value", placeholder="Value read from the document"
        )
        submitted = st.form_submit_button("Add manual entry", type="primary")

    if submitted:
        clean_name = (field_name or "").strip()
        clean_value = (value or "").strip()
        if not clean_name or not clean_value:
            st.warning("Enter both a field name and a value.")
        else:
            analysis = next((a for a in analyses if a["file_name"] == document), None)
            doc_type = analysis.get("doc_type") if analysis else None
            in_schema, data_type, group = _schema_meta_for(clean_name, doc_type, schema)
            now = datetime.now().isoformat(timespec="seconds")
            existing = _manual_entry_for(document, clean_name)
            if existing is not None:
                existing.update({
                    "value": clean_value,
                    "in_schema": in_schema,
                    "data_type": data_type,
                    "group": group,
                    "updated_at": now,
                })
            else:
                st.session_state.manual_entries.append({
                    "document": document,
                    "field_name": clean_name,
                    "value": clean_value,
                    "in_schema": in_schema,
                    "data_type": data_type,
                    "group": group,
                    "created_at": now,
                    "updated_at": now,
                })
            _remove_manual_edits(document, clean_name)
            st.session_state.pop("manual_field", None)
            st.session_state.pop("manual_value", None)
            kind = "standard" if in_schema else "additional"
            _notify(f"'{clean_name}' added as a {kind} field for "
                    f"{Path(document).name}.")

    entries = st.session_state.manual_entries
    st.markdown('<div class="section-title">Entered values</div>',
                unsafe_allow_html=True)
    if not entries:
        st.caption("No manual entries yet.")
        return

    table = pd.DataFrame([{
        "#": index + 1,
        "Document": Path(entry.get("document", "")).name,
        "Field": entry.get("field_name"),
        "Value": entry.get("value"),
        "Classification": "Standard" if entry.get("in_schema") else "Additional",
        "Data type": entry.get("data_type", "text"),
    } for index, entry in enumerate(entries)])
    st.dataframe(table, width="stretch", hide_index=True)

    labels = {
        index: f"{index + 1}. {Path(entry.get('document', '')).name} · "
                 f"{entry.get('field_name')}"
        for index, entry in enumerate(entries)
    }
    remove_col, clear_col = st.columns([3, 1], vertical_alignment="bottom")
    selected = remove_col.multiselect(
        "Remove entries", options=list(labels), format_func=lambda i: labels[i],
        placeholder="Select entries to remove",
    )
    if remove_col.button("Remove selected", disabled=not selected,
                         key="remove_manual_entries"):
        st.session_state.manual_entries = [
            entry for index, entry in enumerate(entries) if index not in selected
        ]
        _notify("Selected manual entries removed.")

    confirm_clear = clear_col.checkbox("Confirm", key="confirm_clear_manual")
    if clear_col.button("Clear all", disabled=not confirm_clear,
                        key="clear_manual_entries"):
        st.session_state.manual_entries = []
        _notify("All manual entries cleared.")

    st.caption(f"{len(entries)} manual value(s) · included in comparisons and "
               "exports · never presented as OCR output.")


# ---------------------------------------------------------------------------
# Comparison
# ---------------------------------------------------------------------------
def _style_status(frame: pd.DataFrame) -> Any:
    colors = {
        "Matches": "background-color:#dcfce7;color:#166534;font-weight:600",
        "Needs review": "background-color:#fef3c7;color:#92400e;font-weight:600",
        "Type mismatch": "background-color:#fee2e2;color:#991b1b;font-weight:600",
        "Not extracted": "background-color:#f1f5f9;color:#475569;font-weight:600",
    }
    try:
        return frame.style.map(lambda value: colors.get(str(value), ""),
                               subset=["Status"])
    except Exception:  # styling must never break the table
        return frame


def _render_comparison_tab(record: dict, schema: list[dict] | None,
                           store: dict) -> None:
    doc_types = _doc_types()
    st.markdown('<div class="section-title">Excel master schema comparison</div>',
                unsafe_allow_html=True)
    if not schema:
        st.warning("The Excel master schema is not loaded, so no Excel "
                   "comparison is available.")
    else:
        excel_rows = cs.compare_with_excel(record, schema, doc_types)
        summary = cs.schema_summary(excel_rows)
        metric_cols = st.columns(5)
        metric_cols[0].metric("Schema fields", summary["fields"])
        metric_cols[1].metric("Matched", summary["matched"])
        metric_cols[2].metric("Needs review", summary["needs_review"])
        metric_cols[3].metric("Type mismatch", summary["type_mismatch"])
        metric_cols[4].metric("Coverage", f"{summary['coverage']}%")

        if excel_rows:
            only_gaps = st.checkbox(
                "Show only gaps (missing, review or type mismatch)",
                key="excel_gaps_only",
            )
            display_rows = [row for row in excel_rows
                            if not only_gaps or row["_status"] != cs.STATUS_MATCH]
            frame = pd.DataFrame([
                {key: value for key, value in row.items() if not key.startswith("_")}
                for row in display_rows
            ])
            if frame.empty:
                st.success("Every applicable schema field matched the extracted data.")
            else:
                st.dataframe(
                    _style_status(frame), width="stretch", hide_index=True,
                    column_config={
                        "Confidence": st.column_config.ProgressColumn(
                            "Confidence", min_value=0, max_value=100, format="%d%%"),
                        "Status": st.column_config.TextColumn(width="small"),
                        "Validation rule": st.column_config.TextColumn(width="medium"),
                    },
                )
        else:
            st.caption("No schema fields apply to the classified document types.")

    st.divider()
    st.markdown('<div class="section-title">Custom comparison tables</div>',
                unsafe_allow_html=True)
    st.markdown(
        '<div class="section-note">Each custom column is checked against the '
        "extracted and manually entered values, including type validation. "
        "Manage the tables in the left panel.</div>",
        unsafe_allow_html=True,
    )
    results = cs.compare_all_tables(record, store)
    if not results:
        st.info("No custom comparison tables are defined yet. Create one in the "
                "left panel to compare against your own column list.")
    for result in results:
        summary = result["summary"]
        st.markdown(f"**{result['table_name']}**")
        if result.get("description"):
            st.caption(result["description"])
        if not result["columns"]:
            st.caption("This table has no columns yet.")
            continue
        cols = st.columns(4)
        cols[0].metric("Coverage", f"{summary['coverage']}%")
        cols[1].metric("Matched", summary["matched"])
        cols[2].metric("Needs review", summary["needs_review"])
        cols[3].metric("Not extracted", summary["missing"])
        frame = pd.DataFrame([
            {key: value for key, value in row.items() if not key.startswith("_")}
            for row in result["rows"]
        ])
        st.dataframe(
            _style_status(frame), width="stretch", hide_index=True,
            column_config={
                "Confidence": st.column_config.ProgressColumn(
                    "Confidence", min_value=0, max_value=100, format="%d%%"),
                "Status": st.column_config.TextColumn(width="small"),
                "Note": st.column_config.TextColumn(width="large"),
            },
        )

    st.divider()
    with st.expander("Cross-document discrepancies", expanded=bool(record["discrepancies"])):
        if record["discrepancies"]:
            st.warning("The same field has different values in different documents. "
                       "Verify against the originals before submitting.")
            for item in record["discrepancies"]:
                st.markdown(
                    f'<span class="badge '
                    f'{"badge-err" if item["severity"] == "high" else "badge-warn"}">'
                    f'{item["field_name"]}</span> {item["message"]}',
                    unsafe_allow_html=True,
                )
        else:
            st.success("No cross-document discrepancies detected.")

    with st.expander("Validation warnings", expanded=bool(record["validation_issues"])):
        if record["validation_issues"]:
            st.dataframe(
                pd.DataFrame([{
                    "Level": issue["level"].upper(),
                    "Field": issue["field"],
                    "Message": issue["message"],
                    "Source": issue.get("source_doc", ""),
                } for issue in record["validation_issues"]]),
                width="stretch", hide_index=True,
            )
        else:
            st.success("No validation issues found.")


# ---------------------------------------------------------------------------
# Exports
# ---------------------------------------------------------------------------
def _consistent_payload(record: dict, schema: list[dict] | None,
                        store: dict) -> dict:
    return build_consolidated_payload(record, schema, store, _doc_types())


def _individual_reports_zip(schema: list[dict] | None, store: dict) -> bytes:
    documents = [{
        "file_name": analysis["file_name"],
        "doc_type": analysis.get("doc_type"),
        "page_count": analysis.get("page_count"),
        "error": analysis.get("error"),
        "payload": _document_export_payload(analysis, schema, store),
    } for analysis in st.session_state.analyses]
    return build_individual_reports_zip(documents)


def _render_summary_metrics(record: dict) -> None:
    summary = record["summary"]
    cols = st.columns(5)
    cols[0].metric("Documents", record["documents_processed"])
    cols[1].metric("Fields",
                   f"{summary['standard_fields_extracted']}/"
                   f"{summary['standard_fields_total']}",
                   help="Schema fields with a value across the batch")
    cols[2].metric("Additional", summary["additional_fields_count"],
                   help="Values found outside the Excel schema")
    cols[3].metric("Needs review", summary["standard_fields_needs_review"])
    cols[4].metric("Manual", summary["manually_edited"])


def _render_export_tab(record: dict, schema: list[dict] | None,
                       store: dict) -> None:
    payload = _consistent_payload(record, schema, store)
    json_text = json.dumps(payload, indent=2, ensure_ascii=False, default=str)
    csv_redacted = rows_to_csv(build_csv_rows(payload, redact_sensitive=True))
    csv_full = rows_to_csv(build_csv_rows(payload, redact_sensitive=False))
    comparison_csv_text = build_comparison_csv(
        record, schema, store, _doc_types()
    )
    individual_zip = _individual_reports_zip(schema, store)

    st.markdown('<div class="section-title">Consolidated reports</div>',
                unsafe_allow_html=True)
    st.caption("One record for the whole batch. JSON is complete; the shareable "
               "CSV redacts sensitive identifiers.")
    col_a, col_b = st.columns(2)
    col_a.download_button(
        "Download consolidated JSON", data=json_text,
        file_name="student_extraction_complete.json", mime="application/json",
        width="stretch",
        help="All fields, provenance, manual entries, comparisons and warnings.",
    )
    col_b.download_button(
        "Download consolidated CSV (redacted)", data=csv_redacted,
        file_name="student_extraction_redacted.csv", mime="text/csv",
        width="stretch",
    )

    with st.expander("Full CSV (contains personal data)"):
        st.caption("Handle this file as sensitive personal data. Sensitive "
                   "values are not redacted.")
        st.download_button(
            "Download consolidated CSV (unredacted)", data=csv_full,
            file_name="student_extraction_full.csv", mime="text/csv",
            width="stretch",
        )

    st.markdown('<div class="section-title">Comparison report</div>',
                unsafe_allow_html=True)
    st.download_button(
        "Download comparison CSV (redacted)", data=comparison_csv_text,
        file_name="comparison_report.csv", mime="text/csv", width="stretch",
        help="Excel-schema and custom-table comparison results, one row per column.",
    )

    st.markdown('<div class="section-title">Individual reports</div>',
                unsafe_allow_html=True)
    st.caption("One JSON (complete) and one redacted CSV per document, plus a "
               "manifest, in a single ZIP.")
    st.download_button(
        "Download individual reports (ZIP)", data=individual_zip,
        file_name="individual_extraction_reports.zip", mime="application/zip",
        width="stretch", disabled=not individual_zip,
    )

    st.markdown('<div class="section-title">Export contents</div>',
                unsafe_allow_html=True)
    summary = record["summary"]
    st.markdown(
        f"- **{summary['standard_fields_total']}** schema fields "
        f"({summary['standard_fields_extracted']} with values)\n"
        f"- **{summary['additional_fields_count']}** additional fields\n"
        f"- **{summary['manually_edited']}** manual values\n"
        f"- **{len(record['manual_entries'])}** explicit manual entries\n"
        f"- **{len(record['discrepancies'])}** cross-document discrepancies\n"
        f"- **{len(record['validation_issues'])}** validation warnings\n"
        f"- **{len(store.get('tables', []))}** custom comparison tables"
    )
    st.caption("OCR output is never assumed correct. Verify every value against "
               "the source document before official use.")


# ---------------------------------------------------------------------------
# Extraction
# ---------------------------------------------------------------------------
def _run_extraction(files: list, schema: list[dict] | None, *,
                    forced_type: str | None, force_ocr: bool,
                    max_pages: int | None) -> None:
    st.session_state.analyses = []
    progress = st.progress(0.0, text="Starting extraction…")
    status_box = st.status("Extracting documents…", expanded=True)

    def _report(index: int, total: int, name: str) -> None:
        progress.progress((index - 1) / max(1, total),
                          text=f"Processing {name} ({index}/{total})")
        status_box.write(f"→ {name}")

    st.session_state.analyses = process_uploads(
        files, schema, forced_type=forced_type, force_ocr=force_ocr,
        max_pages=max_pages, on_progress=_report,
    )
    for analysis in st.session_state.analyses:
        if analysis.get("error"):
            status_box.write(f"   ✗ {analysis['file_name']}: {analysis['error']}")
        else:
            status_box.write(
                f"   ✓ {analysis['file_name']} → {analysis['doc_type']} · "
                f"{analysis['page_count']} page(s) · OCR "
                f"{analysis['mean_confidence']:.0f}% · {analysis.get('elapsed_s')}s"
            )
    progress.progress(1.0, text="Extraction complete")
    status_box.update(label="Extraction complete", state="complete", expanded=False)


# ---------------------------------------------------------------------------
# Main layout
# ---------------------------------------------------------------------------
_show_pending_notice()

st.session_state.setdefault("excel_path_input", str(MASTER_EXCEL))
excel_path = st.session_state["excel_path_input"]
schema, schema_error = _load_schema_cached(excel_path)
store = cs.load_store()

_render_sidebar(schema, schema_error, store)

st.markdown(
    '<div class="hero">'
    '<div>'
    '<div class="hero-eyebrow">OpenBharatOCR · Student workspace</div>'
    '<div class="hero-title">Document extraction workspace</div>'
    '<div class="hero-sub">Upload a student\'s document set, verify every value '
    "against the source page, add anything missing, and export separate and "
    "consolidated reports. All processing stays on this machine.</div>"
    '</div>'
    '<div class="local-pill"><span class="local-dot"></span>Local processing</div>'
    '</div>',
    unsafe_allow_html=True,
)

process_clicked = False
uploaded_files = None
forced_type_choice = "Auto-detect"
force_ocr = False
max_pages_value = 0

with st.container(border=True):
    st.markdown('<div class="section-kicker">01 · Upload</div>',
                unsafe_allow_html=True)
    st.markdown('<div class="section-title">Student documents</div>',
                unsafe_allow_html=True)
    uploaded_files = st.file_uploader(
        "Choose PDF, JPG, PNG, TIFF or WebP files — multiple allowed",
        type=SUPPORTED_TYPES, accept_multiple_files=True,
        label_visibility="collapsed",
    )

    st.session_state.setdefault("force_ocr_input", False)
    st.session_state.setdefault("max_pages_input", 0)
    st.session_state.setdefault("show_evidence_input", True)
    with st.expander("Extraction & comparison settings"):
        setting_left, setting_right = st.columns(2)
        comparison_name = setting_left.text_input(
            "Applicant name (optional)", key="comparison_name_input",
            placeholder="Name to compare against the passport",
            help="Used for the passport name-match check. Leave blank to skip.",
        )
        forced_type_choice = setting_right.selectbox(
            "Document type override", ["Auto-detect"] + DOC_TYPE_OPTIONS,
            key="forced_type_input",
            help="Force one type when auto-classification is wrong.",
        )
        ocr_left, ocr_right = st.columns(2)
        force_ocr = ocr_left.toggle(
            "Re-run OCR on text PDFs", key="force_ocr_input",
            help="Text PDFs normally use embedded text. Enable to OCR rendered "
                 "pages instead (slower).",
        )
        max_pages_value = ocr_left.number_input(
            "Max pages per PDF (0 = all)", min_value=0, max_value=200,
            step=1, key="max_pages_input",
        )
        ocr_right.toggle(
            "Show evidence column", key="show_evidence_input",
            help="Show the OCR line that supports each extracted value.",
        )
        action_left, action_right = st.columns(2)
        if action_left.button("Clear results", width="stretch", key="clear_results"):
            reset_session()
            st.rerun()
        if action_right.button(
            "Clear caches", width="stretch", key="clear_caches",
            help="Remove cached OCR text and rendered previews.",
        ):
            removed_ocr = clear_cache()
            removed_preview = clear_preview_cache()
            st.success(f"Removed {removed_ocr} OCR and {removed_preview} "
                       "preview cache entries.")

    if uploaded_files:
        digest = hashlib.sha256()
        for file in uploaded_files:
            digest.update(file.name.encode())
            digest.update(str(file.size).encode())
            digest.update(file.getbuffer()[:4096])
        digest_value = digest.hexdigest()

        if digest_value != st.session_state.upload_digest:
            st.session_state.upload_digest = digest_value
            st.session_state.previews = {}
            st.session_state.analyses = []
            st.session_state.manual_edits = {}
            st.session_state.manual_entries = []
            for key in list(st.session_state.keys()):
                if key.startswith(("preview_page::", "preview_zoom::",
                                   "editor_", "raw_page_", "raw_", "showprev_")):
                    st.session_state.pop(key, None)

            preview_errors: list[str] = []
            with st.spinner("Preparing document previews…"):
                for file in uploaded_files:
                    try:
                        st.session_state.previews[file.name] = render_document(
                            file.name, file.getvalue()
                        )
                    except Exception as exc:
                        logger.exception("Preview failed for %s", file.name)
                        preview_errors.append(f"{file.name}: {exc}")
            for message in preview_errors:
                st.warning(f"Preview unavailable — {message}")

        usable_files = [
            file for file in uploaded_files
            if file.size <= MAX_UPLOAD_MB * 1024 * 1024
        ][:MAX_BATCH_FILES]
        total_mb = sum(file.size for file in uploaded_files) / (1024 * 1024)
        info_col, action_col = st.columns([3, 1], vertical_alignment="center")
        with info_col:
            names = ", ".join(file.name for file in uploaded_files)
            st.markdown(
                f'<span class="badge badge-doc">{len(uploaded_files)} file(s)</span> '
                f'<span class="meta-row">{total_mb:.1f} MB · {names}</span>',
                unsafe_allow_html=True,
            )
        with action_col:
            process_clicked = st.button(
                "Run extraction", type="primary", width="stretch",
                key="run_extraction",
            )

        oversized = [file.name for file in uploaded_files
                     if file.size > MAX_UPLOAD_MB * 1024 * 1024]
        if oversized:
            st.error(f"These files exceed the {MAX_UPLOAD_MB} MB limit and will "
                     "be skipped: " + ", ".join(oversized))
        if len(uploaded_files) > MAX_BATCH_FILES:
            st.error(f"Batch limit is {MAX_BATCH_FILES} files. Only the first "
                     f"{MAX_BATCH_FILES} will be processed.")

if uploaded_files or st.session_state.analyses:
    results_col, preview_col = st.columns([7, 5], gap="large")

    with results_col:
        st.markdown('<div class="section-kicker">02 · Review</div>',
                    unsafe_allow_html=True)

        if process_clicked and uploaded_files:
            with st.spinner("Extracting documents…"):
                _run_extraction(
                    usable_files, schema,
                    forced_type=(None if forced_type_choice == "Auto-detect"
                                 else forced_type_choice),
                    force_ocr=force_ocr,
                    max_pages=int(max_pages_value) or None,
                )

        if st.session_state.analyses:
            record = _build_record()
            _render_summary_metrics(record)
            documents_tab, manual_tab, comparison_tab, export_tab = st.tabs([
                "Documents",
                f"Manual entry ({len(st.session_state.manual_entries)})",
                "Comparison",
                "Export",
            ])
            with documents_tab:
                _render_document_tabs(schema, store)
            with manual_tab:
                _render_manual_entry_tab(schema)
            with comparison_tab:
                _render_comparison_tab(_build_record(), schema, store)
            with export_tab:
                _render_export_tab(_build_record(), schema, store)
        else:
            st.markdown(
                '<div class="preview-placeholder">The preview is ready. '
                "Select <b>Run extraction</b> to classify the files and read "
                "their fields.</div>",
                unsafe_allow_html=True,
            )

    with preview_col:
        with st.container(border=True):
            _render_preview_panel()
else:
    with st.container(border=True):
        st.markdown('<div class="section-kicker">Getting started</div>',
                    unsafe_allow_html=True)
        st.markdown('<div class="section-title">Four steps, no data leaves '
                    'this machine</div>', unsafe_allow_html=True)
        steps = st.columns(4)
        step_text = [
            ("01", "Upload", "Passport, marksheets, transcripts, test reports, "
                              "resume or letters."),
            ("02", "Extract", "Each file is classified and OCR'd independently, "
                               "with page provenance."),
            ("03", "Review", "Check every value against the preview, add missing "
                              "details, run comparisons."),
            ("04", "Export", "Separate JSON/CSV per document plus one consolidated "
                              "report."),
        ]
        for column, (number, title, text) in zip(steps, step_text):
            column.markdown(
                f'<div class="meta-row" style="font-weight:700;color:#4338ca;">'
                f'{number}</div><div style="font-weight:600;margin:2px 0 4px;">'
                f'{title}</div><div class="hint">{text}</div>',
                unsafe_allow_html=True,
            )
        st.divider()
        st.markdown(
            '<div class="hint">Text PDFs use their embedded text; scanned pages '
            "are deskewed, denoised and OCR'd with orientation correction. "
            "Passport identity fields are verified against the MRZ check digits. "
            "Uncertain values are flagged for review rather than guessed.</div>",
            unsafe_allow_html=True,
        )

st.divider()
st.caption(
    "OpenBharatOCR · Student Document Extraction · Local processing · "
    "Sensitive values redacted in shared CSV exports"
)





