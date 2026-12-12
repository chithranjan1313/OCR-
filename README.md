# OpenBharatOCR — Student Document Extraction

Local, privacy-first OCR extraction for Indian student documents.
All processing runs on your machine — no data leaves your system.

---

## Quick Start

### 1. Prerequisites

| Requirement | Version |
|---|---|
| Python | 3.11 |
| Tesseract OCR | 5.x |
| Windows / Linux / macOS | — |

Install Tesseract: https://github.com/UB-Mannheim/tesseract/wiki (Windows)

### 2. Setup

```bash
# Clone / open project
cd openbharatocr

# Create and activate virtual environment (if not already done)
python -m venv venv311
venv311\Scripts\activate        # Windows
# source venv311/bin/activate   # Linux/macOS

# Install dependencies
pip install -r requirements.txt

# Configure environment
copy .env.example .env
# Edit .env and set TESSERACT_EXE if Tesseract is not at the default path
```

### 3. Run the Student Workspace (recommended)

```bash
venv311\Scripts\streamlit run student_ui.py
```

Opens at **http://localhost:8501**

Upload a student's document set in one shot. The workspace keeps a live
document preview beside the results, shows standard and additional fields with
per-field confidence, lets you correct values, and exports a consolidated
JSON/CSV.

### 4. Run the Passport-only UI

```bash
venv311\Scripts\streamlit run passport_ui.py
```

### 5. Command-line extraction

```bash
# Extract from a passport PDF
venv311\Scripts\python excel_driven_ocr.py --pdf demo/parashar.pdf --document passport

# Extract from a 12th marksheet image
venv311\Scripts\python excel_driven_ocr.py --image demo/12th_marksheet.pdf --document 12th

# Extract from a degree transcript
venv311\Scripts\python excel_driven_ocr.py --pdf demo/degree_transcript.pdf --document degree_transcript
```

### 6. Run tests

```bash
venv311\Scripts\python test_all.py           # core extraction + classifier + validation
venv311\Scripts\python test_production.py    # OCR pipeline, MRZ, confidence, exports
venv311\Scripts\python test_workspace.py     # custom tables, manual entries, preview, reports
venv311\Scripts\python test_international.py # international passports + subject tables
```

Expected on the bundled demo documents: **56/56**, **85/85**, **66/66** and
**148/148** checks passing (`test_production.py` and `test_international.py`
skip their OCR-dependent sections when Tesseract is not installed at
`TESSERACT_EXE`).

`test_international.py` generates its international passport, semester
marksheet and degree-transcript samples at runtime from synthetic text. They
are layout/MRZ/table fixtures, not real passports or real student documents, so
they are not an accuracy claim for real-world scans.

---

## v3.2 — International passports and subject-level academic tables

### International passport extraction
- `mrz_parser.py` now decodes **TD3** (2x44, passports), **TD2** (2x36) and
  **TD1** (3x30, identity cards/travel documents) and reports the detected
  layout.
- Country-aware parsing through `country_data.py`: the issuing state and
  nationality codes are translated to country names and demonyms
  (`GBR` -> United Kingdom / British, `USA` -> American). Unknown codes are
  reported verbatim, never replaced by a guess.
- ICAO check digits are validated for the document number, DOB and expiry in
  every layout, and additionally for the personal number and composite check
  on TD3. Unverified values are still reported; the per-field result is kept
  in the parse's `checks` map.
- `passport_fields.py` reads printed labels in several languages (English,
  German, French, Spanish, Italian, Dutch, Portuguese, Turkish) with bilingual
  lines such as `Surname / Name: MUELLER` handled in one pass.
- Fields available wherever the document prints them: passport number, full
  name, nationality, DOB, sex, place/country of birth, address, parents'
  names, spouse name, issue/expiry dates, place of issue and issuing
  authority. MRZ values win over label OCR; labels fill everything else.
- Passport numbers are checked against known national formats when one is
  registered for the issuing country. A mismatch is recorded as a note for
  review; a country with no registered format is never rejected.
- Indian-passport heuristics (issue-place city list, India-only country of
  birth inference) now only run when the document is actually Indian, so they
  cannot misfire on a foreign passport. The inferred country of birth is
  annotated as derived from the issuing country, not presented as printed.
- Passport/date heuristics no longer guess a missing expiry or issue date on
  foreign documents: without an MRZ or an explicit label the field stays empty.

### Individual semester marksheets
- `subject_extraction.py` parses subject tables from layout-preserved OCR
  lines, pipes/tabs or single-space rows.
- Tables printed with **one cell per line** are supported: DigiLocker Reva
  `Statement of Marks/Grades` (name, then max/min/secured/grade/credits) and
  CBSE `Marks Statement cum Certificate` (code, name, theory, practical/IA,
  total, total in words, grade). Wrapped subject titles are joined, the
  reversed `II Semester` heading is used for grouping, and the secured marks
  reconcile with each statement's printed TOTAL (non-credit `PP` courses are
  excluded exactly as the document does).
- Column meaning comes from the document's own header row: internal, external,
  total, maximum, credits, grade, result and a semester column are mapped when
  present. When no header can be read, only unambiguous assignments are made
  (three values where the first two sum to the third become internal/external/
  total); everything else is kept as a raw marks sequence instead of being put
  in the wrong column.
- Each subject is one separate entry in **Additional fields** (no truncation of
  the subject name, semester kept in the name and the group column), with its
  source document, page and line confidence. The same rows are also available
  as a grouped table in a per-document expander.

### Degree transcripts
- Semester blocks (`Semester III`, `SEM-3`, `Third Semester`, `Year 2`) and a
  semester column inside the table are both supported, so semester grouping and
  subject-level marks/grades/credits/results are preserved.
- Grader-only transcripts (credits + letter grade, no marks) parse without
  inventing marks that are not printed.
- Extracted subjects are included in the per-document JSON, the consolidated
  JSON (`subjects`) and the CSV exports (as additional-field rows).

### Additional fields
- Every passport value the Excel workbook does not define is added
  automatically: place of birth, country of birth, issuing authority, place of
  issue, passport type, personal number, issuing country code, nationality
  code, MRZ format and MRZ optional data.
- Additional fields keep source document, page, evidence line, confidence,
  group and method (`mrz`/`ocr`/`manual`); standard Excel fields and additional
  fields are never mixed.
- Values already captured by a standard field (or by an Excel column) are not
  duplicated into the additional section.

### OCR and table recognition
- Tabular OCR passes are scored for table structure (rows with a label plus two
  or more numeric cells) and the best column-preserving pass wins, not merely
  the longest text.
- Degree transcripts now use the layout-preserving OCR mode alongside
  consolidated and semester marksheets.
- MRZ candidate detection requires real MRZ structure, so prose lines that
  contain O/I/S glyphs can no longer be misread as a data line.
- Date evidence lookup compares digited values, so `12.05.2021` on the document
  still maps to the normalised `12/05/2021` value for provenance.
- The OCR cache key was bumped (`v4`); existing cached pages are re-OCR'd once.

### New environment setting
- `MAX_TABLE_SUBJECTS` now defaults to **500** (was 200) so large consolidated
  transcripts are not truncated by default.

---

## v3.1 — Schema management, manual entry and reports

### Left panel: Excel schema + custom comparison tables
- The sidebar is now limited to schema and table management.
- The full Excel master schema is shown with field count, category count and
  a search filter; extraction is still driven by the workbook.
- Custom comparison tables can be created, renamed, described and deleted.
  Columns are added, edited, mapped to an extracted field name, or removed from
  an inline editor. Tables persist locally in
  `ocr_output/custom_tables.json` (git-ignored).
- Every custom column is compared with the extracted values, including type
  validation (date/number/year/email/phone) and a source document/page.

### Manual entry (document-bound)
- A compact form adds missing values with any field name and value, bound to a
  specific uploaded document.
- Names that exist in the Excel schema fill that standard field; other names
  become additional fields. Everything is marked `MANUAL`/`Manual` and kept
  separate from OCR provenance.
- Multiple entries are supported, can be removed individually or cleared, and
  are included in both comparison layers and every export.
- Inline value corrections in the per-document table remain available and are
  also marked MANUAL; the original OCR value is preserved in the JSON.

### Comparison
- Excel comparison: every schema field applicable to the processed document
  types, with extracted value, confidence, source, expected document,
  validation rule and one of **Matches / Needs review / Type mismatch / Not
  extracted**. Coverage metrics are shown above the table.
- Custom-table comparison: one metric row and table per user table, using the
  same status vocabulary.
- Cross-document discrepancies and validation warnings are kept alongside the
  comparisons.

### Exports
- Per-document JSON (complete) and redacted CSV, directly in each document tab.
- Consolidated JSON (complete), redacted CSV, unredacted CSV behind an
  expander, comparison CSV, and a ZIP of all individual reports plus a
  manifest.
- Consolidated and per-document JSON include the Excel/custom comparisons and
  the custom table definitions.

### Preview fixes
- The preview is rendered as a scrollable image panel: **100% fits the panel
  width**, higher zoom scrolls horizontally instead of being clipped.
- Zoom range is configurable (default 50–400%), with a **Fit width** button; page
  navigation uses Prev/Next plus a page slider and works for multi-page PDFs.
- Preview DPI is now configurable (default 140) and the cache no longer treats
  an empty directory as a rendered document.

### OCR and table improvements
- Forced table document types (`consolidated_marksheet`, `semester_marksheet`)
  now use the layout-preserving OCR page-segmentation mode.
- The existing semester/subject parser now feeds the additional-field layer:
  `Semester N SGPA` and `Semester N · <subject>` rows are reported with source
  page and confidence. Rows are bounded by `MAX_TABLE_SEMESTERS` and
  `MAX_TABLE_SUBJECTS` to avoid noise.
- Composite additional values (addresses, "marks (credits)") fall back to their
  strongest token when looking up the evidence line, so the page is preserved.
- Values still pass the existing confidence, format and date-plausibility gates;
  nothing is inferred from another field.

### New environment settings (`.env` / `.env.example`)
`REVIEW_CONFIDENCE`, `NAME_EQUIVALENCE`, `NAME_MATCH_THRESHOLD`,
`NAME_PARTIAL_THRESHOLD`, `ADDITIONAL_MIN_LINE_CONFIDENCE`,
`MAX_TABLE_SEMESTERS`, `MAX_TABLE_SUBJECTS`, `CUSTOM_TABLES_FILE`,
`PREVIEW_DPI`, `PREVIEW_MAX_PAGES`, `PREVIEW_MAX_SIDE`, `PREVIEW_ZOOM_MIN`,
`PREVIEW_ZOOM_MAX`, `PREVIEW_ZOOM_STEP`.
`.env` remains git-ignored; no credentials, paths or thresholds were added to
source.

---

## v3.0 — Production Workspace

### Document preview side panel
- Persistent preview beside the results, available before, during and after
  extraction (including while correcting values).
- Multiple documents with a switcher, page navigation (buttons + slider),
  50–250% zoom, page count and render metadata.
- Works for every supported document type and format: PDF (each page
  rasterised), JPG/PNG/BMP/TIFF/WebP. Previews are cached by content hash.

### OCR accuracy
- Preprocessing: upscaling to a usable text size, scanner-border trimming,
  orientation detection, deskew (accepted only when it provably improves text
  alignment), CLAHE contrast normalisation, denoising and adaptive/Otsu
  binarisation.
- Strategy per document kind: text PDFs use their embedded text (validated for
  quality), scanned PDFs and images are OCR'd at 200 DPI, tabular documents use
  a layout-preserving page-segmentation mode.
- Word positions are used to rebuild column gaps, so marksheet tables keep
  their layout for parsing.
- Early exit once a page yields a strong result, so multi-page documents do not
  pay for redundant OCR passes (a 2-page scanned passport takes ~5 s here
  instead of ~26 s).
- Page-level confidence and provenance (embedded vs OCR, rotation applied,
  low-confidence pages).

### Passport MRZ parser (`mrz_parser.py`)
- Parses the TD3 machine-readable zone and validates ICAO 9303 check digits.
- MRZ is authoritative for surname, given names, DOB, sex, expiry and passport
  number, and is OCR-tolerant (glyph fixes, filler-glyph pads, per-field date
  scoring). Values that fail their check digit are still reported, but flagged.
- Conflicting printed-label OCR vs MRZ values are recorded as a note rather
  than silently overwritten.

### Additional fields (outside the Excel schema)
- Passport: **address**, **father's full name**, **mother's full name**,
  **spouse full name**, file number — always reported even though the master
  workbook does not define them.
- Transcripts, marksheets and resumes: labelled key/value pairs, emails, phones,
  profile links, registration/roll numbers, SGPA records, skills and other
  identifiable details found in the text.
- Every additional field is shown in its own section with a meaningful column
  name, value, source document, page and confidence — and is included in the
  JSON/CSV exports. Nothing outside the schema is discarded.

### Confidence and data integrity
- Per-field confidence (0–99) blends OCR word confidence, MRZ check digits,
  format validation and field-specific plausibility.
- Values below 60% (or failing validation) are marked **Needs review**.
- Plausibility gates reject impossible data instead of guessing: birth dates
  implying an age outside 5–100, expiry dates in the past or >30 years ahead,
  future issue dates, country/place values that are really label text.
- `NA` is used for unavailable information — a field is never filled by
  inference from another field.
- Source document and page are recorded for every extracted value.
- Cross-document comparisons flag conflicting values (high severity for names,
  DOB and passport number); issue-date/expiry/DOB ordering is validated.
- Manual corrections are marked `MANUAL`, and the original OCR value is kept in
  the JSON export alongside the corrected value.

### UI and exports
- Clean, responsive workspace: upload → run extraction → review → export.
- Flat card/table styling, consistent typography and spacing, status badges,
  confidence progress bars and explicit missing-field indicators.
- Consolidated JSON (complete), redacted CSV (shareable) and an explicitly
  labelled unredacted CSV behind an expander.

---

## New Features (v2.0)

### Passport Extraction — Extended Fields
- Passport Number, Full Name, Surname, Given Name
- Date of Birth, Gender, Nationality, Country of Birth, City of Birth
- Issue Date, Issue Place, Issue Country, Expiry Date
- **Passport Address** (redacted in CSV exports)
- **Father's Name, Mother's Name, Spouse Name** (redacted in CSV exports)
- **Passport Name Match Status** — fuzzy comparison of passport name vs. application name (MATCH / PARTIAL_MATCH / MISMATCH / NA). Never claims a match unless comparison name is provided.

### Environment Variables (no hardcoded secrets)
- All paths and credentials read from `.env`
- `.env` is git-ignored; `.env.example` provided with safe placeholders
- Secrets never appear in console logs or reports

### Multi-Page Document Support
- Multi-page PDFs: each page OCR'd and combined (front + back passport, full marksheets)
- Multi-image folders: `get_folder_text(folder_path)` merges all images as one document
- Page separators preserved in OCR text for field extraction

### Consolidated Marksheet Extraction
- Student details: name, registration/roll number, institution, course, branch
- Overall CGPA, total marks, result, passing year
- **Semester-wise** subject list with marks/grades, credits, SGPA per semester
- Auto-detects consolidated marksheets even when doc type is unclear

### One-Shot Multi-Document Upload UI (`student_ui.py`)
- Upload passport + marksheets + transcripts + certificates in one go
- Auto-classifies each uploaded file using keyword scoring
- Fields isolated per student — no mixing between documents
- Progress bar, per-document status, per-file tabs

### Two-Stage Validation
| Stage | Description |
|---|---|
| Stage 1 — Quick Field Check | Fast extraction, basic format validation, counts extracted/missing/review |
| Stage 2 — Full Document Scan | Evidence snippet per field, cross-document classification scores, deeper review |

### Manual Review / Edit Fallback
- NA and needs_review fields highlighted in a collapsible editor
- Reviewer can enter or correct values
- Manually entered values marked `MANUAL` in exports
- Original OCR value preserved alongside manual edit

### Output and Exports
| Export | Content |
|---|---|
| JSON (complete) | All fields, statuses, evidence, original OCR values, name match result |
| CSV (redacted) | Sensitive fields replaced with `***REDACTED***` — safe to share |

---

## Project Structure

```
openbharatocr/
├── .env                      # Local config (git-ignored)
├── .env.example              # Safe config template
├── config.py                 # Central env-based configuration + PII log filter
├── ocr_engine.py             # Preprocessing, orientation, OCR, page provenance
├── mrz_parser.py             # TD3/TD2/TD1 MRZ parser with check-digit validation
├── country_data.py           # ICAO/ISO country, nationality and number formats
├── passport_fields.py        # Country-aware passport label extraction
├── subject_extraction.py     # Semester/subject table parser (marksheets, transcripts)
├── field_extraction.py       # Fields, confidence, additional fields, validation
├── preview.py                # PDF/image rendering for the preview panel
├── custom_schema.py          # Custom comparison tables (CRUD + comparison)
├── reporting.py              # Pure consolidated/comparison/individual exports
├── pipeline.py               # Batch processing used by the UI
├── excel_driven_ocr.py       # Core field extraction engine (CLI compatible)
├── document_classifier.py    # Keyword-based doc type classifier
├── marksheet_extractor.py    # Consolidated marksheet extraction
├── batch_passport_extractor.py  # Batch passport processing
├── student_ui.py             # Production workspace UI (recommended)
├── passport_ui.py            # Passport-only UI (existing)
├── validation.py             # Shared date/place/contact validation rules
├── test_all.py               # Core test suite (56 checks)
├── test_production.py        # Pipeline/MRZ/export tests (85 checks)
├── test_workspace.py         # Custom tables, manual entry, preview, reports (66 checks)
├── test_international.py     # International passports + subject tables (148 checks)
├── requirements.txt          # Python dependencies
├── Student_Document_Extraction_Master_Sheet.xlsx  # 67-field schema
├── demo/                     # Sample documents
│   ├── parashar.pdf
│   ├── aravind.pdf
│   ├── degree_transcript.pdf
│   └── 12th_marksheet.pdf
└── ocr_output/               # OCR text, cache, previews and custom_tables.json (git-ignored)
```

---

## Supported Document Types

| Type Key | Documents |
|---|---|
| `passport` | International passports (TD3) and identity documents (TD1/TD2), front + back |
| `10th` | 10th / SSC marksheet or certificate |
| `12th` | 12th / HSC marksheet or certificate |
| `degree_transcript` | Degree certificate, university transcript |
| `consolidated_marksheet` | Consolidated / semester-wise marksheet |
| `semester_marksheet` | Individual semester marksheet |
| `english_test` | IELTS, TOEFL, PTE, Duolingo |
| `standardized_test` | GRE, GMAT, SAT |
| `cv_experience` | CV, experience letter |
| `sop` | Statement of purpose |
| `lor` | Letter of recommendation |

---

## Privacy & Security

- `.env` is **git-ignored** — never commit credentials
- `ocr_output/` is **git-ignored** — contains student PII, OCR cache and previews
- `batch_reports/` is **git-ignored** — contains extracted data
- CSV exports **redact** passport number, DOB, address, parent names and contact
  details; the unredacted CSV is explicitly labelled and behind an expander
- A logging filter (`config.PiiRedactingFilter`) masks passport numbers, dates,
  emails and phone numbers in every log record, at every log level
- The UI never prints OCR text to the console; raw page text is only shown in
  the app and written to the git-ignored `ocr_output/` directory
- Cached OCR results are stored locally under `ocr_output/cache/` and can be
  cleared from the sidebar ("Clear caches")
- No network calls are made: Tesseract, PyMuPDF and all parsing run locally

---

## Measured accuracy (bundled demo documents and generated fixtures)

These figures come from `test_production.py` on the demo files in this repo and
`test_international.py` on generated fixtures. They are a small regression
baseline, not a general accuracy claim.

| Document | Field | Result |
|---|---|---|
| `parashar.pdf` (scanned, 2 pages) | Surname / Given / Passport No. / DOB / Expiry / Issue date | all correct (MRZ-verified) |
| `passport2.pdf` (compressed scan) | Surname / DOB / Expiry | all correct |
| `passport2.pdf` | Passport Number | correct via MRZ, label OCR unreadable |
| `degree_transcript.pdf` (text PDF) | University / CGPA / Credits | all correct |
| `12th_marksheet.pdf` (text PDF) | Board / Passing year / School | all correct |
| `tanbuddhi.pdf` (scanned) | Address / Father's name | extracted from back page |
| `koushik.pdf` (scanned) | Mother's name / address | extracted from back page |
| `aravind.pdf` (18-page scan) | Name / DOB / MRZ fields | correct; low-confidence page fields flagged, noisy extras suppressed |
| generated resume (text PDF) | Name / email / phone / employer / role / LinkedIn | all correct |
| generated UK passport fixture (MRZ only) | Surname / given names / number / DOB / sex / expiry / nationality | all correct (check-digit verified) |
| generated UK passport scan (200 DPI) | Number / surname / nationality / DOB / place of birth / address | all correct |
| generated semester marksheet scan (200 DPI) | 3 subjects: internal / external / total / credits / grade / result | all correct |
| generated degree transcript scan (2 pages, 200 DPI) | 5 subjects with semester grouping, page, credits and grades | all correct |

Observed per-page runtime on this machine: ~2.5 s for a 200 DPI scanned
passport page after preprocessing improvements.

The last four rows come from the synthetic fixtures in `test_international.py`
(clean text rendered to an image, then OCR'd). They verify the layout, MRZ and
table handling — they are **not** an accuracy measurement for real foreign
passports or real university marksheets.

## Limitations

- OCR accuracy depends on scan quality; heavily compressed or low-resolution
  scans still produce noise. Such fields are flagged **Needs review** rather
  than trusted.
- Fields without an MRZ equivalent (issue place, city of birth, address,
  parents) rely on label OCR, which is affected by the bilingual Hindi/English
  layout. Expect occasional misses on poor scans.
- Passport pages that are partially upside-down (some back pages are) are only
  corrected when OCR confirms the rotation; one demo page still contains
  inverted address lines that are ignored by the parser.
- Subject-table extraction is header-driven and conservative. Tables with no
  readable header row only receive assignments that are unambiguous (for
  example internal + external = total); other numbers are kept as a raw marks
  sequence rather than placed in a guessed column.
- `demo/12th_marksheet.pdf` and `demo/degree_transcript.pdf` store their table
  cells in column-block order (not row order) and `demo/degree_sample.jpg` is
  a noisy scan. Their subject tables cannot be rebuilt from text alone, so
  they yield no subject rows (or one low-quality row) instead of a guessed
  table; the scalar fields of those documents (board, CGPA, credits) are still
  extracted. The DigiLocker marksheets and CBSE statements in `demo/` are
  parsed in full.
- Semester labels printed as roman numerals can be misread by OCR (for example
  `III` -> `II`); common look-alikes are corrected, but the label should be
  verified when the page is blurry.
- Passport label parsing covers the languages in `passport_fields.LABELS`.
  Labels printed only in another script (for example Cyrillic or Arabic) are
  not read; the MRZ fields still are.
- Country-specific passport-number validation exists only for countries with a
  well-established format. For others the number is reported unvalidated and
  no format note is produced.
- No real international passports or foreign university marksheets are bundled.
  The international tests use generated fixtures; validate a few real client
  samples before relying on a particular layout.
- Consolidated marksheet semester extraction in `marksheet_extractor.py` still
  uses its original pattern matching for SGPA/student details; the new
  `subject_extraction.py` parser handles subject rows and semester grouping.
- Resume/transcript additional-field extraction is heuristic: it captures
  labelled pairs, contacts, profile links and academic identifiers, not a full
  semantic parse of free text.
- Name matching uses fuzzy string similarity — always verify manually for
  official use.
- MRZ name fields can inherit OCR padding artefacts (e.g. a truncated final
  letter) on very noisy scans; the label OCR value is preferred when it is
  longer and equivalent.
- The application processes one student's document set per session; uploading
  several different students' passports in one batch deliberately triggers
  cross-document discrepancy warnings.
- Custom-table matching is label/mapping based, not semantic: a column finds a
  value when its name (or its configured **Matched field**) matches an extracted
  field name. Use the mapping column when labels differ.
- Manual entries are user-supplied values; the app records them as MANUAL but
  cannot verify them against the source document.
- Semester/subject extraction from marksheets remains heuristic and depends on
  readable column spacing; highly non-standard tables still need manual review.
- The redesigned workspace was exercised with Streamlit's headless test harness
  (zero runtime exceptions) and real demo documents; a final visual check in a
  browser on the client's display is recommended before the live demo.

---

## Changelog

### v3.2 (2026-11)
- International passport support: TD3/TD2/TD1 MRZ, country-aware nationality
  and issuing state, multilingual label parsing, extended passport fields.
- Semester marksheet and degree transcript subject tables: every subject as an
  additional field with marks, credits, grade, result, page and confidence.
- Additional fields now identify every extracted value outside the Excel
  schema, including place of birth, issuing authority, passport type and
  personal number.
- Table-aware OCR pass selection; MRZ candidate filtering hardened against
  prose lines.
- `test_international.py` added (148 checks).

### v2.0 (2026-10)
- Added `config.py` — all settings from `.env`, zero hardcoded paths
- Added `document_classifier.py` — keyword scoring classifier
- Added `marksheet_extractor.py` — semester-wise consolidated marksheet extraction
- Added `student_ui.py` — one-shot multi-document upload UI
- Extended passport fields: address, parents, spouse, name match
- Added `compare_passport_name()` with fuzzy matching
- Added `get_folder_text()` for multi-image folder as one document
- Updated `.gitignore` to protect PII outputs
- Test suite expanded to 56 tests, all passing

### v1.x
- Passport, 12th, degree transcript extraction
- Passport UI with batch processing
- Excel-driven field schema
