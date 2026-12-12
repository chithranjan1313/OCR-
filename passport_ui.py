"""Streamlit web UI for Passport OCR extraction and batch report inspection."""
import json
import csv
import io
import time
from pathlib import Path
import tempfile
import sys

import streamlit as st

# Add parent directory to path for imports
sys.path.insert(0, str(Path(__file__).parent))

from excel_driven_ocr import (
    get_pdf_text, get_ocr_text, load_schema, choose_fields,
    extract_field, validate_value, OUTPUT_DIR, DEFAULT_EXCEL
)
from batch_passport_extractor import redact_sensitive, batch_process_passports

st.set_page_config(
    page_title="Passport OCR Extractor & Intelligence Demo",
    page_icon="🛂",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom Styling
st.markdown("""
<style>
    .main-title {
        font-size: 2.2rem;
        font-weight: 700;
        margin-bottom: 0.2rem;
    }
    .sub-title {
        color: #888888;
        font-size: 1rem;
        margin-bottom: 1.5rem;
    }
    .metric-card {
        background-color: #f8f9fa;
        border-radius: 8px;
        padding: 16px;
        border-left: 4px solid #1E88E5;
    }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-title">🛂 Passport OCR Extractor & Verification</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">Local, secure document extraction powered by OpenBharatOCR and Tesseract</div>', unsafe_allow_html=True)

# Sidebar
st.sidebar.header("Configuration")
excel_path = st.sidebar.text_input("Master Schema (Excel)", value=DEFAULT_EXCEL)
st.sidebar.caption("Defines the canonical 67-row extraction schema.")

# Mode Tabs
tab_upload, tab_batch = st.tabs(["📄 Live Document Extraction", "📊 Batch Processing Reports"])

# ==============================================================================
# TAB 1: Live Document Extraction
# ==============================================================================
with tab_upload:
    st.subheader("Upload Passport Document")
    uploaded_file = st.file_uploader(
        "Choose a Passport file (PDF, JPG, PNG)",
        type=["pdf", "jpg", "jpeg", "png"],
        help="Upload an Indian passport scan or digital PDF"
    )

    if uploaded_file:
        col_meta1, col_meta2 = st.columns([2, 1])
        with col_meta1:
            st.info(f"📁 Selected: **{uploaded_file.name}** ({uploaded_file.size / 1024:.1f} KB)")
        with col_meta2:
            extract_clicked = st.button("🚀 Extract Passport Data", type="primary", use_container_width=True)

        if extract_clicked:
            start_time = time.time()
            with st.spinner("Extracting text and verifying fields against schema..."):
                try:
                    # Save temporary file
                    suffix = Path(uploaded_file.name).suffix
                    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
                        tmp.write(uploaded_file.getbuffer())
                        tmp_path = Path(tmp.name)

                    # Load schema
                    try:
                        schema = load_schema(excel_path)
                        selected_fields = choose_fields(schema, "passport")
                    except Exception as e:
                        st.error(f"Failed to load schema: {e}")
                        tmp_path.unlink(missing_ok=True)
                        st.stop()

                    # Perform OCR
                    doc_stem = f"passport_{tmp_path.stem}"
                    try:
                        if tmp_path.suffix.lower() == ".pdf":
                            text = get_pdf_text(tmp_path, doc_stem=doc_stem)
                        else:
                            text = get_ocr_text(tmp_path, doc_stem=doc_stem)
                    except Exception as e:
                        st.error(f"OCR processing failed: {e}")
                        tmp_path.unlink(missing_ok=True)
                        st.stop()

                    # Extract & validate fields
                    results = []
                    for field in selected_fields:
                        val = extract_field(text, field["field_name"])
                        stat = validate_value(val, field["data_type"])
                        results.append({
                            "field_name": field["field_name"],
                            "value": val,
                            "status": stat,
                            "data_type": field["data_type"],
                            "redacted_value": redact_sensitive(field["field_name"], val),
                        })

                    elapsed = time.time() - start_time
                    tmp_path.unlink(missing_ok=True)

                    # Metrics
                    extracted_count = sum(1 for r in results if r["status"] == "extracted")
                    missing_count = sum(1 for r in results if r["status"] == "missing")
                    review_count = sum(1 for r in results if r["status"] == "needs_review")
                    rate = (extracted_count / len(results) * 100) if results else 0

                    st.success(f"Processing finished in {elapsed:.2f}s — Extraction Rate: **{rate:.1f}%** ({extracted_count}/{len(results)} fields)")

                    # Metric cards
                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("Extracted", extracted_count, delta=f"{rate:.1f}%")
                    m2.metric("Missing (N/A)", missing_count)
                    m3.metric("Needs Review", review_count)
                    m4.metric("Total Schema Fields", len(results))

                    # Display Field Results Table
                    st.markdown("### 📋 Extracted Field Summary")
                    display_data = []
                    for r in results:
                        status_badge = "✅ Extracted" if r["status"] == "extracted" else ("⚠️ Review" if r["status"] == "needs_review" else "❌ Missing")
                        display_data.append({
                            "Field Name": r["field_name"],
                            "Extracted Value": r["value"] if r["value"] is not None else "(None)",
                            "Data Type": r["data_type"],
                            "Status": status_badge,
                        })
                    st.table(display_data)

                    # Downloads
                    st.markdown("### 💾 Export Results")
                    dcol1, dcol2 = st.columns(2)

                    json_output = {
                        "file_name": uploaded_file.name,
                        "extraction_rate": f"{rate:.1f}%",
                        "total_fields": len(results),
                        "extracted_count": extracted_count,
                        "missing_count": missing_count,
                        "fields": [
                            {"field_name": r["field_name"], "value": r["value"], "status": r["status"]}
                            for r in results
                        ]
                    }
                    dcol1.download_button(
                        label="📥 Download JSON (Complete)",
                        data=json.dumps(json_output, indent=2, ensure_ascii=False),
                        file_name=f"{Path(uploaded_file.name).stem}_passport_extracted.json",
                        mime="application/json",
                        use_container_width=True
                    )

                    csv_output = io.StringIO()
                    writer = csv.writer(csv_output)
                    writer.writerow(["Field Name", "Value", "Status"])
                    for r in results:
                        writer.writerow([r["field_name"], r["redacted_value"], r["status"]])

                    dcol2.download_button(
                        label="📥 Download CSV (Redacted)",
                        data=csv_output.getvalue(),
                        file_name=f"{Path(uploaded_file.name).stem}_passport_extracted.csv",
                        mime="text/csv",
                        use_container_width=True
                    )

                    # Collapsible OCR Debug View
                    with st.expander("🔍 Inspect Full OCR Text"):
                        st.text_area("Raw Text", text, height=250)

                except Exception as e:
                    st.error(f"Unexpected error: {e}")
                    import traceback
                    st.code(traceback.format_exc())

# ==============================================================================
# TAB 2: Batch Reports & Analytics
# ==============================================================================
with tab_batch:
    st.subheader("Batch Test Execution & Reports")
    st.markdown("Inspect performance metrics across all demo passports and re-run batch evaluation.")

    report_dir = Path("batch_reports")
    json_report_path = report_dir / "passport_batch_report.json"
    csv_report_path = report_dir / "passport_batch_report.csv"

    b_col1, b_col2 = st.columns([1, 3])
    with b_col1:
        rerun_batch = st.button("🔄 Run Batch Evaluation", type="primary", use_container_width=True)

    if rerun_batch:
        with st.spinner("Processing all passport documents in demo/ directory..."):
            try:
                report = batch_process_passports(demo_dir="demo", excel_path=excel_path, output_dir=str(report_dir))
                st.success("Batch evaluation completed successfully!")
            except Exception as e:
                st.error(f"Batch execution failed: {e}")

    # Load and display latest report
    if json_report_path.exists():
        try:
            with open(json_report_path, "r", encoding="utf-8") as f:
                batch_data = json.load(f)

            # Overview metrics
            m_total = batch_data.get("total_files_processed", 0)
            m_success = batch_data.get("successful_extractions", 0)
            m_rate = batch_data.get("average_extraction_rate", "N/A")

            bm1, bm2, bm3 = st.columns(3)
            bm1.metric("Passports Tested", m_total)
            bm2.metric("Successful Extractions", m_success)
            bm3.metric("Average Extraction Rate", m_rate)

            # Per-document summary table
            st.markdown("#### Document Results Breakdown")
            doc_rows = []
            for item in batch_data.get("results", []):
                doc_rows.append({
                    "Document File": item.get("file_name"),
                    "Extraction Rate": item.get("extraction_rate"),
                    "Extracted Fields": f"{item.get('extracted_count')}/{item.get('total_fields')}",
                    "Missing (N/A)": item.get("missing_count"),
                    "Needs Review": item.get("review_count"),
                })
            st.dataframe(doc_rows, use_container_width=True)

            # Download Batch Reports
            st.markdown("#### Export Batch Reports")
            bd1, bd2 = st.columns(2)
            with open(json_report_path, "r", encoding="utf-8") as f:
                json_bytes = f.read()
            bd1.download_button(
                "📥 Download Batch Report (JSON)",
                data=json_bytes,
                file_name="passport_batch_report.json",
                mime="application/json",
                use_container_width=True
            )

            if csv_report_path.exists():
                with open(csv_report_path, "r", encoding="utf-8") as f:
                    csv_bytes = f.read()
                bd2.download_button(
                    "📥 Download Batch Report (CSV)",
                    data=csv_bytes,
                    file_name="passport_batch_report.csv",
                    mime="text/csv",
                    use_container_width=True
                )

        except Exception as e:
            st.error(f"Error loading batch report: {e}")
    else:
        st.info("No batch reports found yet. Click 'Run Batch Evaluation' above to generate one.")

st.divider()
st.caption("OpenBharatOCR • High-Accuracy Passport OCR & Verification • Built with Streamlit & Tesseract")
