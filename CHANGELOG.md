# Changelog

All notable changes to the OpenBharatOCR project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [3.2.0] - 2026-11

### Added
- `country_data.py`: ICAO/ISO country code reference with country names,
  nationality demonyms, MRZ document types and known passport-number formats.
- `passport_fields.py`: country-aware passport label extraction in English,
  German, French, Spanish, Italian, Dutch, Portuguese and Turkish, handling
  bilingual label lines.
- `mrz_parser.py`: TD2 (2x36) and TD1 (3x30) layouts in addition to TD3, with
  format detection, issuing-state/nationality decoding and per-field check
  digits. MRZ candidate detection now requires real MRZ structure.
- `subject_extraction.py`: header-driven semester/subject table parser for
  individual semester marksheets, consolidated marksheets and degree
  transcripts, including semester blocks, semester columns and grade-only
  tables.
- Every subject is reported as its own Additional Field (semester, code, name,
  internal, external, total, max, credits, grade, result, page, confidence) and
  in a per-document semester table expander.
- Extended passport fields outside the Excel schema: place/country of birth,
  issuing authority, place of issue, passport type, personal number, issuing
  country code, nationality code, MRZ format and MRZ optional data.
- Consolidated records and exports now include a structured `subjects` list and
  a `subjects_extracted` count.
- `test_international.py`: 148 checks covering country data, TD3/TD2/TD1,
  multilingual labels, five marksheet layouts, transcript grouping, schema
  separation, exports, and end-to-end OCR on generated international passport,
  semester marksheet and degree transcript samples.

### Changed
- Table-oriented OCR passes are ranked by table structure as well as text
  quality; degree transcripts now use the layout-preserving OCR mode.
- Passport issue-place and country-of-birth heuristics only run for Indian
  documents, so they no longer misfire on foreign passports; country-aware
  label/MRZ values are used as a fallback for every passport field.
- Additional-field provenance lookup compares digited dates, so dotted date
  formats keep their source page.
- `MAX_TABLE_SUBJECTS` default raised from 200 to 500.
- OCR cache engine version bumped to `v4` so pages are re-OCR'd once.

### Fixed
- Marksheet subject tables printed one cell per line (DigiLocker Reva
  "Statement of Marks/Grades" and CBSE "Marks Statement cum Certificate")
  are now parsed by consuming value runs after the subject names. Subject
  names, secured marks, credits and grades match the bundled demo documents,
  and the extracted marks reconcile with each statement's printed TOTAL.
- Wrapped subject names (for example a two-line subject title) are joined
  instead of truncated, and the reversed semester heading ("II Semester") is
  read as semester 2, including the misspelled "EIGTH SEMESTER" prefix.
- Document header/footer lines (parent names, calendar years, result legends)
  can no longer be reported as subjects with marks.
- Passport addresses no longer absorb the following MRZ lines.
- Prose lines containing O/I/S glyphs can no longer be parsed as an MRZ data
  line (which previously produced values such as a passport number read from
  the word `AUTHORITY`).
- Passport-number format mismatches are surfaced as a review note on the
  standard field instead of being silently accepted.

## [3.1.0] - 2026-11

### Added
- `custom_schema.py`: persistent custom comparison tables with table/column
  create, rename, map, replace and delete operations, plus Excel-schema and
  custom-table comparison with type validation, coverage metrics and source
  references.
- `reporting.py`: pure builders for consolidated JSON/CSV, comparison CSV and
  the individual-report ZIP with manifest.
- `test_workspace.py`: 66 checks covering table CRUD, comparison statuses,
  document-bound manual entries, marksheet table rows, preview rendering and
  export contents.
- Sidebar schema browser (search + field/category counts) and custom-table
  manager, keeping the left panel limited to schema management.
- Manual-entry tab: multiple custom-named values, each bound to a document and
  marked MANUAL in comparisons and exports.
- Per-document JSON/redacted CSV downloads and a ZIP of all individual reports.
- New `.env` settings for review/name thresholds, additional-field confidence,
  table row caps, preview DPI/zoom and the custom-table store path.

### Changed
- `student_ui.py` redesigned around the required layout: schema sidebar,
  results + preview, manual entry, comparison and export tabs.
- Preview now uses a scrollable image panel with fit-to-width, 50-400% zoom,
  page navigation and configurable DPI; fixed the empty-cache-directory hit.
- Forced table document types use table-oriented OCR segmentation.
- Marksheet semester/subject tables now contribute additional fields with
  source page and confidence.
- Additional-field evidence lookup falls back to the strongest token for
  composite values.
- Name-match thresholds are read from central configuration.

### Fixed
- Headless UI runs completed without exceptions for the empty, populated,
  manual-entry and custom-table workflows.
- Custom tables survive reruns and restarts in a git-ignored JSON store.

## [3.0.0] - 2026-11

### Added
- `ocr_engine.py`: production OCR pipeline (upscaling, border trimming,
  OSD orientation with quality confirmation, evidence-based deskew, CLAHE,
  denoising, adaptive/Otsu binarisation, early exit, disk cache,
  page-level confidence and provenance).
- `mrz_parser.py`: passport TD3 MRZ parsing with ICAO 9303 check digits.
- `field_extraction.py`: confidence scoring, source page/evidence per field,
  additional (non-schema) field extraction, date plausibility gates,
  cross-document discrepancy and cross-field validation, consolidated
  JSON/CSV export with redaction.
- `preview.py`: PDF/image rendering for the document preview panel.
- `pipeline.py`: batch processing shared by the UI and tests.
- New workspace UI in `student_ui.py`: persistent preview side panel
  (multi-document, page navigation, zoom), standard and additional field
  tables, confidence indicators, manual review editor, discrepancy report and
  consolidated downloads.
- `validation.py`: shared date/place/contact rules used by both the CLI and
  the field-extraction layer.
- Resume-aware extraction: name, email, phone, role and employer are derived
  from the resume layout, and non-schema details (skills, links, profile) are
  kept as additional fields.
- `test_production.py`: 85 checks covering MRZ, plausibility, preview, batch
  isolation, resumes, mixed uploads and end-to-end accuracy on the demo
  documents.

### Changed
- `excel_driven_ocr.get_ocr_text` / `get_pdf_text` now delegate to the new
  engine; their signatures and text output format are unchanged.
- Passport extraction prefers MRZ values over label OCR and records conflicts.
- Document classifier: added marksheet-specific signatures so 12th marksheets
  are no longer confused with resumes that contain "work experience".
- Robustness fix: deskew only rotates when text alignment measurably improves,
  which previously degraded straight passport scans.

### Fixed
- Passport pages that were rotated or skewed by a compression artefact are no
  longer OCR'd into garbage.
- Fabricated dates (e.g. DOB 2038, expiry 2948) are rejected instead of reported.
- Sensitive values (passport number, DOB, email, phone) are redacted in logs via
  a PII filter in `config.py`.

## [0.4.2] - 2024

### Added
- Enhanced PaddleOCR integration with multiple fallback initialization strategies
- Improved image preprocessing with CLAHE, denoising, and sharpening techniques
- Support for region-of-interest cropping for better accuracy
- Comprehensive bank list for passbook processing
- Better error handling and fallback mechanisms
- Extended classifiers in setup.py for better package discovery

### Changed
- Updated documentation with clearer examples and return types
- Improved requirements.txt organization with categorized dependencies
- Enhanced setup.py with proper encoding and metadata
- Refactored __init__.py with proper convenience functions

### Fixed
- Fixed import issues with paddlex OCRResult
- Improved text extraction confidence filtering
- Better handling of multi-language text in documents

## [0.4.1] - Previous Release

### Added
- Water bill document support
- Birth certificate OCR functionality
- Degree certificate processing

### Changed
- Upgraded PaddlePaddle to version 3.0.0
- Updated EasyOCR to version 1.7.1

## [0.4.0] - Previous Release

### Added
- Vehicle registration card/certificate support
- Enhanced Voter ID processing with YOLO models
- Passbook OCR functionality

### Changed
- Improved pattern matching for document-specific fields
- Better handling of Hindi text alongside English

## [0.3.0] - Previous Release

### Added
- Passport OCR support
- Driving license extraction
- Multi-language support (English and Hindi)

### Changed
- Migrated from pure Tesseract to PaddleOCR as primary engine
- Improved accuracy for Aadhaar and PAN cards

## [0.2.0] - Initial Public Release

### Added
- Basic PAN card OCR functionality
- Aadhaar card front and back processing
- Initial test suite
- CI/CD pipeline with AWS CodeBuild

### Changed
- Project structure reorganization
- Added pre-commit hooks

## [0.1.0] - Internal Release

### Added
- Initial project setup
- Basic OCR functionality with Tesseract
- Support for PAN and Aadhaar cards

---

## Upcoming Features (Roadmap)

### Planned for Next Release
- [ ] Ration card support
- [ ] Electricity bill processing
- [ ] Property documents OCR
- [ ] Enhanced multi-page document support
- [ ] REST API interface
- [ ] Docker containerization
- [ ] GPU acceleration support
- [ ] Batch processing capabilities
- [ ] Cloud storage integration (S3, Google Cloud Storage)
- [ ] Web interface for testing

### Long-term Goals
- [ ] Support for all Indian regional languages
- [ ] Machine learning-based field validation
- [ ] Automated document classification
- [ ] Integration with government APIs for verification
- [ ] Mobile SDK (iOS/Android)