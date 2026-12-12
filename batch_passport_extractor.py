"""Batch passport extraction with CSV/JSON reporting."""
import json
import csv
from pathlib import Path
from datetime import datetime
import sys

# Add parent directory to path for imports
sys.path.insert(0, str(Path(__file__).parent))

from excel_driven_ocr import (
    get_pdf_text, get_ocr_text, load_schema, choose_fields,
    extract_field, validate_value, OUTPUT_DIR, DEFAULT_EXCEL
)

_PASSPORT_SENSITIVE = {
    "Passport Number", "Date of Birth", "Passport Expiry Date",
    "Passport Issue Date", "Current Address", "Permanent Address",
}


def redact_sensitive(field_name, value):
    """Redact sensitive passport data for reports."""
    if value and field_name in _PASSPORT_SENSITIVE:
        return "***REDACTED***"
    return value


def process_passport_file(file_path, excel_path):
    """Process a single passport file and return extraction results."""
    file_path = Path(file_path)
    excel_path = Path(excel_path)

    if not file_path.exists():
        return {"error": f"File not found: {file_path}"}

    try:
        schema = load_schema(excel_path)
        selected_fields = choose_fields(schema, "passport")
    except Exception as e:
        return {"error": f"Failed to load schema: {e}"}

    doc_stem = f"passport_{file_path.stem}"

    try:
        if file_path.suffix.lower() == ".pdf":
            text = get_pdf_text(file_path, doc_stem=doc_stem)
        else:
            text = get_ocr_text(file_path, doc_stem=doc_stem)
    except Exception as e:
        return {"error": f"OCR failed: {e}"}

    results = []
    for field in selected_fields:
        value = extract_field(text, field["field_name"])
        status = validate_value(value, field["data_type"])

        results.append({
            "field_name": field["field_name"],
            "value": value,
            "status": status,
            "redacted_value": redact_sensitive(field["field_name"], value),
        })

    extracted_count = sum(1 for r in results if r["status"] == "extracted")
    missing_count = sum(1 for r in results if r["status"] == "missing")
    review_count = sum(1 for r in results if r["status"] == "needs_review")

    return {
        "file_name": file_path.name,
        "file_path": str(file_path),
        "total_fields": len(results),
        "extracted_count": extracted_count,
        "missing_count": missing_count,
        "review_count": review_count,
        "extraction_rate": f"{(extracted_count / len(results) * 100):.1f}%" if results else "0%",
        "fields": results,
        "error": None,
    }


def batch_process_passports(demo_dir, excel_path, output_dir):
    """Process all passport files in demo directory."""
    demo_dir = Path(demo_dir)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Support standard passport names and individual applicant passport files
    passport_patterns = [
        "passport*.pdf", "passport*.jpg", "passport*.png",
        "aravind.pdf", "chaitanya1.pdf", "koushik.pdf", "parashar.pdf",
        "saichandra.pdf", "tanbuddhi.pdf"
    ]
    passport_files = []
    seen = set()
    for pat in passport_patterns:
        for p in sorted(demo_dir.glob(pat)):
            if p.name not in seen:
                seen.add(p.name)
                passport_files.append(p)

    if not passport_files:
        print(f"No passport files found in {demo_dir}")
        return

    print(f"Found {len(passport_files)} passport file(s)")
    print("-" * 60)

    all_results = []
    csv_rows = []

    for file_path in passport_files:
        print(f"Processing: {file_path.name}")
        result = process_passport_file(file_path, excel_path)

        if result.get("error"):
            print(f"  ERROR: {result['error']}")
            csv_rows.append({
                "file_name": file_path.name,
                "total_fields": 0,
                "extracted_count": 0,
                "missing_count": 0,
                "review_count": 0,
                "extraction_rate": "0%",
                "error": result["error"],
            })
            continue

        print(f"  Extracted: {result['extracted_count']}/{result['total_fields']} ({result['extraction_rate']})")

        # Add to CSV with field-level summary
        csv_row = {
            "file_name": result["file_name"],
            "total_fields": result["total_fields"],
            "extracted_count": result["extracted_count"],
            "missing_count": result["missing_count"],
            "review_count": result["review_count"],
            "extraction_rate": result["extraction_rate"],
            "error": "",
        }

        # Add each field as a column with status
        for field in result["fields"]:
            csv_row[f"{field['field_name']}_value"] = field["redacted_value"]
            csv_row[f"{field['field_name']}_status"] = field["status"]

        csv_rows.append(csv_row)
        all_results.append(result)

    # Generate CSV report
    if csv_rows:
        csv_path = output_dir / "passport_batch_report.csv"
        fieldnames = list(csv_rows[0].keys())
        with open(csv_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(csv_rows)
        print(f"\nCSV report saved to: {csv_path}")

    # Generate JSON report
    json_path = output_dir / "passport_batch_report.json"
    report = {
        "generated_at": datetime.now().isoformat(),
        "total_files_processed": len(passport_files),
        "successful_extractions": len([r for r in all_results if not r.get("error")]),
        "failed_extractions": len([r for r in all_results if r.get("error")]),
        "average_extraction_rate": "N/A",
        "results": all_results,
    }

    if all_results:
        total_fields = sum(r["total_fields"] for r in all_results if not r.get("error"))
        total_extracted = sum(r["extracted_count"] for r in all_results if not r.get("error"))
        if total_fields > 0:
            report["average_extraction_rate"] = f"{(total_extracted / total_fields * 100):.1f}%"

    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(report, f, indent=2, ensure_ascii=False)
    print(f"JSON report saved to: {json_path}")

    # Print summary
    print("\n" + "=" * 60)
    print("BATCH PROCESSING SUMMARY")
    print("=" * 60)
    print(f"Total files processed: {len(passport_files)}")
    print(f"Successful: {report['successful_extractions']}")
    print(f"Failed: {report['failed_extractions']}")
    print(f"Average extraction rate: {report['average_extraction_rate']}")
    print("=" * 60)

    return report


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Batch process passport files")
    parser.add_argument("--demo-dir", default="demo", help="Directory containing passport files")
    parser.add_argument("--excel", default=DEFAULT_EXCEL, help="Master Excel path")
    parser.add_argument("--output-dir", default="batch_reports", help="Output directory for reports")
    args = parser.parse_args()

    batch_process_passports(args.demo_dir, args.excel, args.output_dir)
