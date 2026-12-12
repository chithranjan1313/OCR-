"""
config.py — Central configuration loaded from .env
All modules should import settings from here; never hardcode paths or secrets.
"""
import logging
import os
import re
from pathlib import Path

from dotenv import load_dotenv

# Load .env from the project root (same directory as this file)
_PROJECT_ROOT = Path(__file__).parent
load_dotenv(_PROJECT_ROOT / ".env", override=False)

# ── Tesseract ───────────────────────────────────────────────────────────────
TESSERACT_EXE: str = os.getenv(
    "TESSERACT_EXE",
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
)

# ── Paths ───────────────────────────────────────────────────────────────────
MASTER_EXCEL: Path = Path(os.getenv("MASTER_EXCEL", "Student_Document_Extraction_Master_Sheet.xlsx"))
OUTPUT_DIR: Path = Path(os.getenv("OUTPUT_DIR", "ocr_output"))
DEMO_DIR: Path = Path(os.getenv("DEMO_DIR", "demo"))

# ── Logging ─────────────────────────────────────────────────────────────────
_LOG_LEVEL_STR = os.getenv("LOG_LEVEL", "INFO").upper()
LOG_LEVEL: int = getattr(logging, _LOG_LEVEL_STR, logging.INFO)

# ── Feature flags ───────────────────────────────────────────────────────────
SAVE_DEBUG_IMAGES: bool = os.getenv("SAVE_DEBUG_IMAGES", "0") == "1"
MAX_PDF_PAGES: int = int(os.getenv("MAX_PDF_PAGES", "0"))  # 0 = no limit

# ── OCR engine ──────────────────────────────────────────────────────────────
# Render DPI used when a scanned PDF page must be rasterised before OCR.
OCR_DPI: int = int(os.getenv("OCR_DPI", "200"))
# Images narrower than this are upscaled; wider than the max are downscaled.
OCR_MIN_IMAGE_WIDTH: int = int(os.getenv("OCR_MIN_IMAGE_WIDTH", "1600"))
OCR_MAX_IMAGE_WIDTH: int = int(os.getenv("OCR_MAX_IMAGE_WIDTH", "3500"))
# Tesseract language pack(s), e.g. "eng" or "eng+hin".
OCR_LANG: str = os.getenv("OCR_LANG", "eng").strip()
# Stop trying further OCR passes once a candidate reaches this quality score.
OCR_QUALITY_THRESHOLD: float = float(os.getenv("OCR_QUALITY_THRESHOLD", "3.2"))
# Cache OCR results on disk (keyed by content hash) to avoid re-OCR on reruns.
OCR_ENABLE_CACHE: bool = os.getenv("OCR_ENABLE_CACHE", "1") == "1"

# ── UI / upload limits ──────────────────────────────────────────────────────
# Maximum size of a single uploaded file (MB).
MAX_UPLOAD_MB: int = int(os.getenv("MAX_UPLOAD_MB", "40"))
# Maximum number of files processed in one batch.
MAX_BATCH_FILES: int = int(os.getenv("MAX_BATCH_FILES", "25"))

# ── Review thresholds ───────────────────────────────────────────────────────
# Extracted values below this confidence are marked "Needs review".
REVIEW_CONFIDENCE: int = int(os.getenv("REVIEW_CONFIDENCE", "60"))
# Fuzzy similarity (0-100) required for two names to count as consistent.
NAME_EQUIVALENCE: int = int(os.getenv("NAME_EQUIVALENCE", "88"))
# Similarity bands for the passport/application name-match status.
NAME_MATCH_THRESHOLD: int = int(os.getenv("NAME_MATCH_THRESHOLD", "90"))
NAME_PARTIAL_THRESHOLD: int = int(os.getenv("NAME_PARTIAL_THRESHOLD", "70"))
# Additional (non-schema) fields read from OCR lines below this line
# confidence are discarded rather than presented as data.
ADDITIONAL_MIN_LINE_CONFIDENCE: float = float(
    os.getenv("ADDITIONAL_MIN_LINE_CONFIDENCE", "40")
)
# Caps on marksheet table rows surfaced as additional fields (noise bound).
MAX_TABLE_SEMESTERS: int = int(os.getenv("MAX_TABLE_SEMESTERS", "12"))
MAX_TABLE_SUBJECTS: int = int(os.getenv("MAX_TABLE_SUBJECTS", "500"))

# ── Document preview ────────────────────────────────────────────────────────
# Rasterisation DPI for the preview panel (higher = sharper, larger cache).
PREVIEW_DPI: int = int(os.getenv("PREVIEW_DPI", "140"))
# Maximum number of pages rendered for a single preview document.
PREVIEW_MAX_PAGES: int = int(os.getenv("PREVIEW_MAX_PAGES", "200"))
# Longest side (px) an uploaded image preview is downscaled to.
PREVIEW_MAX_SIDE: int = int(os.getenv("PREVIEW_MAX_SIDE", "2200"))
# Zoom range shown in the preview panel, as a percentage of panel width.
PREVIEW_ZOOM_MIN: int = int(os.getenv("PREVIEW_ZOOM_MIN", "50"))
PREVIEW_ZOOM_MAX: int = int(os.getenv("PREVIEW_ZOOM_MAX", "400"))
PREVIEW_ZOOM_STEP: int = int(os.getenv("PREVIEW_ZOOM_STEP", "10"))

# ── Custom comparison tables ────────────────────────────────────────────────
# JSON file holding user-defined comparison tables and columns. Kept inside
# OUTPUT_DIR by default (git-ignored). A relative path resolves to the project
# root so the app works no matter which directory Streamlit is launched from.
_custom_tables_raw = os.getenv(
    "CUSTOM_TABLES_FILE", str(OUTPUT_DIR / "custom_tables.json")
)
CUSTOM_TABLES_FILE: Path = (
    Path(_custom_tables_raw)
    if Path(_custom_tables_raw).is_absolute()
    else _PROJECT_ROOT / _custom_tables_raw
)

# ── Configure root logger (call once at import time) ────────────────────────
logging.basicConfig(
    level=LOG_LEVEL,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("openbharatocr")

# ── PII-safe log filter ─────────────────────────────────────────────────────
_PII_PATTERNS = [
    (re.compile(r"\b[A-Z]\d{7}\b"), "***PASSPORT***"),
    (re.compile(r"\b\d{2}[/\-]\d{2}[/\-]\d{4}\b"), "***DATE***"),
    (re.compile(r"[\w.+-]+@[\w-]+\.[\w.]+"), "***EMAIL***"),
    (re.compile(r"(?<!\d)(?:\+?91[\s-]?)?[6-9]\d{9}(?!\d)"), "***PHONE***"),
]


class PiiRedactingFilter(logging.Filter):
    """Strip common personal identifiers from log records.

    Logs must never contain passport numbers, dates of birth, emails or
    phone numbers, even at DEBUG level.
    """

    def filter(self, record: logging.LogRecord) -> bool:
        try:
            message = record.getMessage()
        except Exception:  # pragma: no cover - malformed record
            return True
        for pattern, replacement in _PII_PATTERNS:
            message = pattern.sub(replacement, message)
        record.msg = message
        record.args = ()
        return True


for _handler in logging.getLogger().handlers:
    _handler.addFilter(PiiRedactingFilter())
