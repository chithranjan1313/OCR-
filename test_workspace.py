"""
test_workspace.py — Tests for the v3.1 workspace features.

Covers:
  * custom comparison-table CRUD + persistence
  * comparison against custom tables and the Excel schema
  * document-bound manual entries in consolidation/exports
  * preview rendering and dimensional sanity
  * real-document extraction isolation (passport / 12th / transcript)
"""
from __future__ import annotations

import tempfile
from pathlib import Path

import custom_schema as cs
import reporting
from excel_driven_ocr import load_schema
from field_extraction import build_csv_rows, consolidate, rows_to_csv
from pipeline import process_uploads
from preview import image_dimensions, render_document

PASSED = 0
FAILED = 0
SKIPPED = 0


def check(label: str, condition: bool, detail: str = "") -> None:
    global PASSED, FAILED
    if condition:
        PASSED += 1
        print(f"  [PASS] {label}")
    else:
        FAILED += 1
        print(f"  [FAIL] {label}" + (f" — {detail}" if detail else ""))


def skip(label: str, reason: str) -> None:
    global SKIPPED
    SKIPPED += 1
    print(f"  [SKIP] {label} — {reason}")


class Upload:
    def __init__(self, path: Path):
        self.name = path.name
        self._data = path.read_bytes()
        self.size = len(self._data)

    def getvalue(self) -> bytes:
        return self._data


def main() -> None:
    print("=" * 64)
    print(" OpenBharatOCR workspace tests")
    print("=" * 64)

    demo = Path("demo")
    schema = load_schema("Student_Document_Extraction_Master_Sheet.xlsx")

    # ------------------------------------------------------------------
    print("\n=== 1. Custom table CRUD + persistence ===")
    with tempfile.TemporaryDirectory() as temp:
        store_path = Path(temp) / "tables.json"
        store = cs.default_store()
        table = cs.create_table(
            store, "Admission checklist", "Fields the counsellor verifies",
            ["Full Name", {"name": "Date of Birth", "data_type": "date"}],
        )
        check("table created", table["name"] == "Admission checklist")
        check("initial columns", len(table["columns"]) == 2)
        try:
            cs.create_table(store, "admission checklist")
            check("duplicate table rejected", False)
        except ValueError:
            check("duplicate table rejected", True)

        column = cs.add_column(store, table["id"], "Passport Number", "text")
        check("column added", len(table["columns"]) == 3)
        cs.update_column(store, table["id"], column["id"], name="Passport No.")
        check("column renamed", table["columns"][2]["name"] == "Passport No.")
        cs.update_table(store, table["id"], name="Admission checks")
        check("table renamed", table["name"] == "Admission checks")
        cs.save_store(store, store_path)
        reloaded = cs.load_store(store_path)
        check("store persisted", len(reloaded["tables"]) == 1)
        check("columns persisted", len(reloaded["tables"][0]["columns"]) == 3)

        cs.delete_column(reloaded, table["id"], column["id"])
        check("column deleted", len(reloaded["tables"][0]["columns"]) == 2)
        cs.replace_columns(reloaded, table["id"], [
            {"name": "Full Name", "data_type": "text"},
            {"name": "Email", "data_type": "email",
             "match_field": "Email Address"},
        ])
        check("columns replaced from editor",
              [c["name"] for c in reloaded["tables"][0]["columns"]]
              == ["Full Name", "Email"])
        check("replacement keeps type/mapping",
              reloaded["tables"][0]["columns"][1]["data_type"] == "email"
              and reloaded["tables"][0]["columns"][1]["match_field"] == "Email Address")
        check("delete table", cs.delete_table(reloaded, table["id"]))
        check("store empty after delete", reloaded["tables"] == [])

    # ------------------------------------------------------------------
    print("\n=== 2. Schema-aware helpers ===")
    check("schema field recognised",
          cs.field_in_schema("Passport Number", ["passport"], schema))
    check("custom field outside schema",
          not cs.field_in_schema("Visa Category", ["passport"], schema))
    excel_fields = cs.schema_fields_for(["passport"], schema)
    check("passport schema fields selected", len(excel_fields) > 5)

    # ------------------------------------------------------------------
    print("\n=== 3. Real documents: per-document isolation ===")
    doc_paths = [demo / "parashar.pdf", demo / "12th_marksheet.pdf",
                 demo / "degree_transcript.pdf"]
    missing = [str(path) for path in doc_paths if not path.exists()]
    if missing:
        skip("real-document extraction", f"missing demo files: {missing}")
        analyses = []
    else:
        analyses = process_uploads([Upload(path) for path in doc_paths], schema)
        check("one result per document", len(analyses) == 3)
        by_name = {analysis["file_name"]: analysis for analysis in analyses}
        check("no extraction errors",
              all(not analysis.get("error") for analysis in analyses),
              str([(a["file_name"], a.get("error")) for a in analyses]))
        passport = by_name["parashar.pdf"]
        twelfth = by_name["12th_marksheet.pdf"]
        degree = by_name["degree_transcript.pdf"]
        check("passport classified", passport["doc_type"] == "passport",
              passport["doc_type"])
        check("12th classified", twelfth["doc_type"] == "12th",
              twelfth["doc_type"])
        check("transcript classified", degree["doc_type"] == "degree_transcript",
              degree["doc_type"])

        p_names = {field.field_name for field in passport["fields"]}
        t_names = {field.field_name for field in twelfth["fields"]}
        check("passport fields include Passport Number",
              "Passport Number" in p_names)
        check("marksheet fields exclude passport fields",
              "Passport Number" not in t_names)

        populated = [field for field in passport["fields"] if field.value]
        check("passport has populated fields", len(populated) >= 4,
              f"only {len(populated)}")
        check("all populated passport fields name their source",
              all(field.source_doc == "parashar.pdf" for field in populated))
        passport_number = next(
            (field for field in passport["fields"]
             if field.field_name == "Passport Number" and field.value), None
        )
        check("passport number has a source page",
              passport_number is not None and passport_number.page is not None,
              str(passport_number))
        check("passport additional fields preserved",
              len(passport.get("additional_fields") or []) > 0)

    # ------------------------------------------------------------------
    print("\n=== 4. Manual entries + consolidation ===")
    if not analyses:
        skip("manual entries", "real-document extraction skipped")
        record = {}
    else:
        manual_entries = [
            {"document": "parashar.pdf", "field_name": "Passport Number",
             "value": "Z9999999", "in_schema": True, "data_type": "text",
             "group": "Manual entry"},
            {"document": "parashar.pdf", "field_name": "Visa Category",
             "value": "Student", "in_schema": False, "data_type": "text",
             "group": "Manual entry"},
            {"document": "12th_marksheet.pdf", "field_name": "Board Roll Note",
             "value": "Verified", "in_schema": False, "data_type": "text",
             "group": "Manual entry"},
        ]
        record = consolidate(
            analyses, manual_entries=manual_entries,
            comparison_name="",
        )
        standard = {item["field_name"]: item for item in record["standard_fields"]}
        number = standard.get("Passport Number")
        check("manual standard value applied",
              number is not None and number["value"] == "Z9999999",
              str(number))
        check("manual standard value marked MANUAL",
              number is not None and number["status"] == "MANUAL"
              and number["manually_edited"])
        extras = {item["field_name"]: item for item in record["additional_fields"]}
        visa = extras.get("Visa Category")
        check("custom manual value is an additional field",
              visa is not None and visa["value"] == "Student"
              and not visa["in_schema"], str(visa))
        check("manual entry bound to its document",
              visa is not None and visa["source_doc"] == "parashar.pdf")
        check("manual entries reported",
              len(record["manual_entries"]) == 3)
        check("manual values counted in summary",
              record["summary"]["manually_edited"] >= 2)

        redacted_csv = rows_to_csv(build_csv_rows(record, redact_sensitive=True))
        check("manual passport number redacted in shareable CSV",
              "Z9999999" not in redacted_csv and "***REDACTED***" in redacted_csv)
        full_csv = rows_to_csv(build_csv_rows(record, redact_sensitive=False))
        check("manual value present in full CSV", "Z9999999" in full_csv)

    # ------------------------------------------------------------------
    print("\n=== 5. Custom + Excel comparison ===")
    if not record:
        skip("comparison", "consolidation skipped")
    else:
        store = cs.default_store()
        table = cs.create_table(
            store, "Visa check",
            columns=[
                {"name": "Passport Number", "data_type": "text"},
                {"name": "Visa Type", "data_type": "text",
                 "match_field": "Visa Category"},
                {"name": "Guardian Email", "data_type": "email",
                 "match_field": "Guardian Email"},
                {"name": "Missing Field", "data_type": "text"},
            ],
        )
        result = cs.compare_table(record, table)
        rows = {row["Column"]: row for row in result["rows"]}
        check("named column matches extracted value",
              rows["Passport Number"]["_status"] == cs.STATUS_MATCH,
              rows["Passport Number"])
        check("explicitly mapped column matches",
              rows["Visa Type"]["_status"] == cs.STATUS_MATCH,
              rows["Visa Type"])
        check("unknown column is reported missing",
              rows["Missing Field"]["_status"] == cs.STATUS_MISSING)
        check("coverage summary computed", result["summary"]["columns"] == 4)

        # Type mismatch: a manual "Guardian Email" value that is not an email.
        email_record = dict(record)
        email_record["additional_fields"] = list(record["additional_fields"]) + [{
            "field_name": "Guardian Email", "value": "not-an-email",
            "status": "MANUAL", "confidence": 99, "group": "Manual entry",
            "source_doc": "parashar.pdf", "page": None, "in_schema": False,
            "manually_edited": True,
        }]
        email_result = cs.compare_table(email_record, table)
        email_row = {row["Column"]: row for row in email_result["rows"]}["Guardian Email"]
        check("non-email value raises a type mismatch",
              email_row["_status"] == cs.STATUS_TYPE, email_row)

        excel_rows = cs.compare_with_excel(record, schema, ["passport", "12th",
                                                            "degree_transcript"])
        excel_names = {row["Field"] for row in excel_rows}
        check("Excel comparison covers schema fields", len(excel_rows) > 10)
        check("Excel comparison includes Passport Number",
              "Passport Number" in excel_names)
        excel_summary = cs.schema_summary(excel_rows)
        check("Excel comparison summary totals match",
              excel_summary["fields"] == len(excel_rows))
        check("matched + gaps equals total",
              excel_summary["matched"] + excel_summary["needs_review"]
              + excel_summary["type_mismatch"] + excel_summary["missing"]
              == len(excel_rows))

    # ------------------------------------------------------------------
    print("\n=== 6. Marksheet table rows as additional fields ===")
    import pymupdf

    with tempfile.TemporaryDirectory() as temp:
        marksheet_path = Path(temp) / "consolidated.pdf"
        pdf = pymupdf.open()
        page = pdf.new_page()
        page.insert_textbox(
            pymupdf.Rect(40, 40, 560, 760),
            "CONSOLIDATED MARKSHEET\n"
            "Student Name: ASHA RAO\n"
            "Registration No: 2021CS1042\n"
            "Semester 1\n"
            "Subject            Marks   Credits\n"
            "Mathematics        87      4\n"
            "Programming        91      4\n"
            "SGPA: 8.9\n"
            "Semester 2\n"
            "Databases          84      3\n"
            "SGPA: 8.6\n",
            fontsize=11,
        )
        pdf.save(str(marksheet_path))
        pdf.close()
        table_analysis = process_uploads(
            [Upload(marksheet_path)], schema,
            forced_type="consolidated_marksheet",
        )[0]
        check("forced table type classified",
              table_analysis["doc_type"] == "consolidated_marksheet")
        extras = {field.field_name: field
                  for field in table_analysis["additional_fields"]}
        check("semester SGPA extracted",
              any("Semester 1 SGPA" == name for name in extras),
              str(list(extras)[:8]))
        subject_names = [name for name in extras if "Mathematics" in name]
        check("subject table row extracted", bool(subject_names),
              str(list(extras)[:8]))
        if subject_names:
            subject = extras[subject_names[0]]
            check("subject row keeps source page", subject.page == 1,
                  str(subject.page))
            check("subject row is outside the schema", not subject.in_schema)

    # ------------------------------------------------------------------
    print("\n=== 7. Preview rendering ===")
    if not (demo / "12th_marksheet.pdf").exists():
        skip("preview", "demo file missing")
    else:
        data = (demo / "12th_marksheet.pdf").read_bytes()
        preview = render_document("12th_marksheet.pdf", data)
        check("preview returned pages", preview.page_count >= 1)
        png = preview.page(0)
        check("preview page is PNG", png is not None and png[:8] == b"\x89PNG\r\n\x1a\n")
        width, height = image_dimensions(png or b"")
        check("preview dimensions usable", width > 200 and height > 200,
              f"{width}x{height}")
        cached = render_document("12th_marksheet.pdf", data)
        check("cached preview matches", cached.page_count == preview.page_count)

        image_path = demo / "degree_sample.jpg"
        if image_path.exists():
            image_preview = render_document(image_path.name, image_path.read_bytes())
            image_png = image_preview.page(0)
            check("image preview renders", image_png is not None
                  and image_png[:8] == b"\x89PNG\r\n\x1a\n")
            image_size = image_dimensions(image_png or b"")
            check("image preview dimensions usable",
                  image_size[0] > 200 and image_size[1] > 200,
                  str(image_size))
        else:
            skip("image preview", "demo image missing")

        from PIL import Image

        with tempfile.TemporaryDirectory() as temp:
            tiff_path = Path(temp) / "two_pages.tif"
            first = Image.new("RGB", (300, 420), "white")
            second = Image.new("RGB", (300, 420), "white")
            first.save(tiff_path, save_all=True, append_images=[second])
            tiff_preview = render_document(tiff_path.name, tiff_path.read_bytes())
            check("multi-frame TIFF renders every page",
                  tiff_preview.page_count == 2, str(tiff_preview.page_count))

    # ------------------------------------------------------------------
    print("\n=== 8. Export builders ===")
    if not record:
        skip("exports", "consolidation skipped")
    else:
        export_store = cs.default_store()
        cs.create_table(export_store, "Export check",
                        columns=["Passport Number", "Visa Category"])
        payload = reporting.build_consolidated_payload(
            record, schema, export_store, ["passport", "12th", "degree_transcript"]
        )
        check("consolidated payload has comparisons",
              "excel_schema_comparison" in payload
              and "custom_table_comparisons" in payload)
        check("consolidated payload keeps manual entries",
              len(payload["manual_entries"]) == 3)
        check("consolidated payload keeps custom table definitions",
              len(payload["custom_tables"]) == 1)

        comp_csv = reporting.comparison_csv(
            record, schema, export_store, ["passport", "12th"]
        )
        check("comparison CSV has both sections",
              "excel_schema" in comp_csv and "custom_table" in comp_csv)
        check("comparison CSV redacts passport number",
              "Z9999999" not in comp_csv)

        import io
        import json as _json
        import zipfile as _zipfile

        archive_bytes = reporting.build_individual_reports_zip([{
            "file_name": "parashar.pdf", "doc_type": "passport",
            "page_count": 2, "error": None, "payload": payload,
        }, {
            "file_name": "12th_marksheet.pdf", "doc_type": "12th",
            "page_count": 1, "error": None, "payload": record,
        }])
        check("individual ZIP has PK magic", archive_bytes[:2] == b"PK")
        with _zipfile.ZipFile(io.BytesIO(archive_bytes)) as archive:
            names = archive.namelist()
            check("individual ZIP has JSON/CSV per document",
                  sum(name.endswith(".json") for name in names) == 3
                  and sum(name.endswith(".csv") for name in names) == 2,
                  str(names))
            check("individual ZIP has a manifest","manifest.json" in names)
            first_json = _json.loads(archive.read("01_parashar.json"))
            check("individual JSON parses and keeps fields",
                  bool(first_json.get("standard_fields")))
            first_csv = archive.read("01_parashar.csv").decode()
            check("individual CSV redacts sensitive values",
                  "Z9999999" not in first_csv and "***REDACTED***" in first_csv)

    # ------------------------------------------------------------------
    print("\n" + "=" * 64)
    print(f"  PASSED : {PASSED}")
    print(f"  FAILED : {FAILED}")
    print(f"  SKIPPED: {SKIPPED}")
    print("=" * 64)
    raise SystemExit(1 if FAILED else 0)


if __name__ == "__main__":
    main()
