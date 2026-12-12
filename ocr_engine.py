"""
ocr_engine.py — Production OCR pipeline for OpenBharatOCR.

Responsibilities
----------------
* Image preprocessing: upscaling, border trimming, deskew, illumination
  normalisation (CLAHE), noise removal and binarisation.
* Orientation detection and correction (Tesseract OSD).
* Strategy selection per document kind (scanned PDF, text PDF, image,
  tabular document) with an early-exit quality threshold so pages are not
  re-OCR'd once a good result is available.
* Page-level provenance: every page keeps its source method
  (``embedded`` vs ``ocr``), rotation applied, and mean word confidence.
* A small disk cache keyed by content hash so the UI does not re-OCR the
  same upload on every Streamlit rerun.

The public API is intentionally independent of Streamlit so the engine can
be reused from the CLI, batch jobs or tests.
"""
from __future__ import annotations

import hashlib
import json
import logging
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

import cv2
import numpy as np
import pytesseract

try:  # preferred modern name; falls back to legacy fitz
    import pymupdf as fitz
except ImportError:  # pragma: no cover - depends on installed PyMuPDF
    try:
        import fitz
    except ImportError:
        fitz = None

from config import (
    TESSERACT_EXE,
    OUTPUT_DIR,
    SAVE_DEBUG_IMAGES,
    MAX_PDF_PAGES,
    OCR_DPI,
    OCR_MAX_IMAGE_WIDTH,
    OCR_MIN_IMAGE_WIDTH,
    OCR_LANG,
    OCR_QUALITY_THRESHOLD,
    OCR_ENABLE_CACHE,
)

logger = logging.getLogger("openbharatocr.ocr_engine")

if TESSERACT_EXE and Path(TESSERACT_EXE).exists():
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_EXE

IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"}
PDF_EXTENSIONS = {".pdf"}

# Characters commonly produced when Tesseract trips over Indian
# bilingual (Hindi + English) labels. They are noise for field parsing.
_GARBLE_CHARS = "|_~`{}[]$^\\"


# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------
@dataclass
class OcrLine:
    """A single OCR text line with its confidence."""

    text: str
    confidence: float = 0.0

    def to_dict(self) -> dict:
        return {"text": self.text, "confidence": round(self.confidence, 1)}

    @classmethod
    def from_dict(cls, raw: dict) -> "OcrLine":
        return cls(text=str(raw.get("text", "")), confidence=float(raw.get("confidence") or 0.0))


@dataclass
class OcrPage:
    """Extracted text for one page of a document."""

    page_number: int
    text: str
    method: str = "ocr"          # "ocr" | "embedded"
    confidence: float = 0.0      # mean word confidence (0-100)
    rotation: int = 0            # degrees rotated during preprocessing
    lines: list[OcrLine] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {
            "page_number": self.page_number,
            "text": self.text,
            "method": self.method,
            "confidence": round(self.confidence, 1),
            "rotation": self.rotation,
            "lines": [line.to_dict() for line in self.lines],
        }

    @classmethod
    def from_dict(cls, raw: dict) -> "OcrPage":
        return cls(
            page_number=int(raw.get("page_number") or 1),
            text=str(raw.get("text") or ""),
            method=str(raw.get("method") or "ocr"),
            confidence=float(raw.get("confidence") or 0.0),
            rotation=int(raw.get("rotation") or 0),
            lines=[OcrLine.from_dict(line) for line in raw.get("lines") or []],
        )


@dataclass
class OcrDocument:
    """OCR result for a whole document (one or more pages)."""

    source_name: str
    pages: list[OcrPage]
    text: str
    doc_type_hint: str = "auto"
    cached: bool = False

    @property
    def page_count(self) -> int:
        return len(self.pages)

    @property
    def mean_confidence(self) -> float:
        scanned = [p.confidence for p in self.pages if p.method == "ocr" and p.confidence]
        if not scanned:
            return 100.0 if self.pages else 0.0
        return round(sum(scanned) / len(scanned), 1)

    @property
    def low_confidence_pages(self) -> list[int]:
        return [p.page_number for p in self.pages
                if p.method == "ocr" and p.confidence and p.confidence < 60]

    def page(self, page_number: int) -> OcrPage | None:
        for p in self.pages:
            if p.page_number == page_number:
                return p
        return None

    def to_dict(self) -> dict:
        return {
            "source_name": self.source_name,
            "doc_type_hint": self.doc_type_hint,
            "mean_confidence": self.mean_confidence,
            "pages": [p.to_dict() for p in self.pages],
        }

    @classmethod
    def from_dict(cls, raw: dict) -> "OcrDocument":
        pages = [OcrPage.from_dict(p) for p in raw.get("pages") or []]
        doc = cls(
            source_name=str(raw.get("source_name") or ""),
            pages=pages,
            text=_join_pages(pages),
            doc_type_hint=str(raw.get("doc_type_hint") or "auto"),
        )
        return doc


def _join_pages(pages: list[OcrPage]) -> str:
    chunks = []
    for page in pages:
        label = "embedded text" if page.method == "embedded" else "OCR"
        chunks.append(
            f"===== PDF PAGE {page.page_number} ({label}) =====\n{page.text}".strip()
        )
    return "\n\n".join(chunks).strip()


# ---------------------------------------------------------------------------
# Preprocessing
# ---------------------------------------------------------------------------
def _to_gray(image: np.ndarray) -> np.ndarray:
    if image.ndim == 2:
        return image
    if image.shape[2] == 4:
        return cv2.cvtColor(image, cv2.COLOR_BGRA2GRAY)
    return cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)


def _upscale(gray: np.ndarray) -> np.ndarray:
    """Bring small scans up to at least OCR_MIN_IMAGE_WIDTH, cap the maximum."""
    height, width = gray.shape[:2]
    if width <= 0 or height <= 0:
        return gray
    scale = 1.0
    if width < OCR_MIN_IMAGE_WIDTH:
        scale = min(3.0, OCR_MIN_IMAGE_WIDTH / float(width))
    if width * scale > OCR_MAX_IMAGE_WIDTH:
        scale = OCR_MAX_IMAGE_WIDTH / float(width)
    if abs(scale - 1.0) < 0.05:
        return gray
    interpolation = cv2.INTER_CUBIC if scale > 1 else cv2.INTER_AREA
    return cv2.resize(gray, None, fx=scale, fy=scale, interpolation=interpolation)


def _trim_borders(gray: np.ndarray) -> np.ndarray:
    """Remove solid scanner borders (rows/columns that are almost all white)."""
    if gray.size == 0:
        return gray
    binary = gray < 200
    row_has = binary.any(axis=1)
    col_has = binary.any(axis=0)
    if not row_has.any() or not col_has.any():
        return gray
    rows = np.where(row_has)[0]
    cols = np.where(col_has)[0]
    top, bottom = int(rows[0]), int(rows[-1])
    left, right = int(cols[0]), int(cols[-1])
    # Keep a small margin so glyphs are never clipped.
    pad = 6
    top = max(0, top - pad)
    left = max(0, left - pad)
    bottom = min(gray.shape[0] - 1, bottom + pad)
    right = min(gray.shape[1] - 1, right + pad)
    if bottom - top < 50 or right - left < 50:
        return gray
    return gray[top:bottom + 1, left:right + 1]


def _text_alignment_score(gray: np.ndarray) -> float:
    """Sharpness of the horizontal ink projection (higher = better aligned)."""
    small = cv2.resize(gray, (600, max(1, int(gray.shape[0] * 600 / gray.shape[1]))),
                       interpolation=cv2.INTER_AREA)
    binary = (small < 160).astype(np.float32)
    profile = binary.mean(axis=1)
    if profile.size < 4:
        return 0.0
    return float(np.square(np.diff(profile)).sum())


def _deskew(gray: np.ndarray) -> tuple[np.ndarray, float]:
    """Rotate small skews away only when the correction provably helps.

    ``minAreaRect`` alone over-rotates portrait layouts (passport data pages)
    where the ink bounding box is not aligned with the text lines. The rotation
    is therefore accepted only if it improves the horizontal ink projection.
    """
    try:
        h, w = gray.shape[:2]
        scale = 800.0 / max(h, w) if max(h, w) > 800 else 1.0
        small = cv2.resize(gray, None, fx=scale, fy=scale,
                           interpolation=cv2.INTER_AREA) if scale != 1.0 else gray
        _, binary = cv2.threshold(small, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
        coords = cv2.findNonZero(binary)
        if coords is None or len(coords) < 200:
            return gray, 0.0
        angle = cv2.minAreaRect(coords)[-1]
        angle = -(90 + angle) if angle < -45 else -angle
        if abs(angle) < 0.4 or abs(angle) > 10:
            return gray, 0.0

        hh, ww = gray.shape[:2]
        matrix = cv2.getRotationMatrix2D((ww / 2.0, hh / 2.0), angle, 1.0)
        rotated = cv2.warpAffine(
            gray, matrix, (ww, hh),
            flags=cv2.INTER_CUBIC,
            borderMode=cv2.BORDER_REPLICATE,
        )
        before = _text_alignment_score(gray)
        after = _text_alignment_score(rotated)
        if before and after < before * 1.02:
            logger.debug("Deskew rejected: %.2f -> %.2f (no gain)", before, after)
            return gray, 0.0
        return rotated, float(round(angle, 2))
    except Exception as exc:  # pragma: no cover - defensive
        logger.debug("Deskew skipped: %s", exc)
        return gray, 0.0


def detect_orientation(image: np.ndarray) -> int:
    """Return the rotation (0/90/180/270) Tesseract OSD recommends."""
    try:
        osd = pytesseract.image_to_osd(image, config="--psm 0")
    except Exception as exc:  # TesseractError, missing OSD data, etc.
        logger.debug("OSD unavailable: %s", exc)
        return 0
    match = re.search(r"Rotate:\s*(\d+)", osd)
    if not match:
        return 0
    rotation = int(match.group(1)) % 360
    return rotation if rotation in (90, 180, 270) else 0


def _rotate(image: np.ndarray, degrees: int) -> np.ndarray:
    if degrees == 90:
        return cv2.rotate(image, cv2.ROTATE_90_CLOCKWISE)
    if degrees == 180:
        return cv2.rotate(image, cv2.ROTATE_180)
    if degrees == 270:
        return cv2.rotate(image, cv2.ROTATE_90_COUNTERCLOCKWISE)
    return image


def _denoise(gray: np.ndarray) -> np.ndarray:
    """Cheap for large scans, stronger for small ones."""
    if gray.size > 6_000_000:
        return cv2.medianBlur(gray, 3)
    return cv2.fastNlMeansDenoising(gray, None, 8, 7, 21)


def _normalize_contrast(gray: np.ndarray) -> np.ndarray:
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    return clahe.apply(gray)


def _binarize_adaptive(gray: np.ndarray) -> np.ndarray:
    block = max(15, (gray.shape[1] // 40) | 1)
    return cv2.adaptiveThreshold(
        gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, block, 12
    )


def _binarize_otsu(gray: np.ndarray) -> np.ndarray:
    _, otsu = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    return otsu


def build_preprocessing_variants(gray: np.ndarray) -> dict[str, np.ndarray]:
    """Return the binarised variants worth OCR-ing for this image."""
    denoised = _denoise(gray)
    enhanced = _normalize_contrast(denoised)
    return {
        "adaptive": _binarize_adaptive(enhanced),
        "otsu": _binarize_otsu(enhanced),
    }


def preprocess_image(
    image: np.ndarray,
    *,
    auto_orient: bool = True,
    upscale: bool = True,
    deskew: bool = True,
) -> tuple[np.ndarray, int, float]:
    """Return (grayscale, rotation_applied, skew_angle) for OCR."""
    gray = _to_gray(image)
    if upscale:
        gray = _upscale(gray)
    gray = _trim_borders(gray)
    rotation = 0
    if auto_orient:
        rotation = detect_orientation(gray)
        if rotation:
            gray = _rotate(gray, rotation)
    skew = 0.0
    if deskew:
        gray, skew = _deskew(gray)
    return gray, rotation, skew


# ---------------------------------------------------------------------------
# Text quality / confidence
# ---------------------------------------------------------------------------
def _text_quality(text: str) -> float:
    """Heuristic readability score used to pick the best OCR candidate."""
    if not text or not text.strip():
        return -1.0
    chars = [c for c in text if not c.isspace()]
    if not chars:
        return -1.0
    alnum_ratio = sum(c.isalnum() for c in chars) / len(chars)
    garble_ratio = sum(c in _GARBLE_CHARS for c in chars) / len(chars)
    words = re.findall(r"[A-Za-z]{3,}", text)
    useful = {
        "statement", "certificate", "certify", "school", "secondary",
        "education", "board", "examination", "marks", "marksheet", "roll",
        "number", "name", "date", "birth", "passed", "passing", "year",
        "result", "subject", "total", "grade", "percentage", "central",
        "delhi", "cbse", "icse", "student", "class", "semester", "sgpa",
        "cgpa", "university", "college", "course", "transcript", "passport",
        "republic", "india", "indian", "given", "surname", "place", "issue",
        "expiry", "nationality", "father", "mother", "address", "email",
        "phone", "skills", "experience", "project", "education", "degree",
    }
    useful_hits = sum(word.lower() in useful for word in words)
    long_ratio = sum(len(word) >= 4 for word in words) / max(1, len(words))
    return alnum_ratio * 4 + long_ratio * 2 + min(useful_hits, 20) * 0.25 - garble_ratio * 6


def _table_score(text: str) -> float:
    """How table-like a candidate OCR text is.

    Counts rows that hold a text label plus at least two numeric cells. Used
    only to break ties between OCR passes for tabular documents, so a pass
    that preserves columns wins over one that reads the same words as prose.
    """
    rows = 0
    for line in (text or "").splitlines():
        cells = [cell.strip() for cell in
                 re.split(r"\s{2,}|\t+|\s*\|\s*", line.strip()) if cell.strip()]
        if len(cells) < 3:
            continue
        numeric = sum(
            1 for cell in cells
            if re.fullmatch(r"[-\u2013\u2014]?\d{1,4}(?:\.\d{1,2})?%?", cell)
        )
        labels = sum(1 for cell in cells if re.search(r"[A-Za-z]{3,}", cell))
        if numeric >= 2 and labels:
            rows += 1
    return min(rows, 40) * 0.15


def _data_to_lines(data: dict) -> tuple[list[OcrLine], float]:
    """Convert ``image_to_data`` output to lines with confidence.

    Word positions are used to rebuild column gaps (two spaces) so tabular
    documents keep their layout, which downstream parsers rely on.
    """
    texts = data.get("text") or []
    grouped: dict[tuple[int, int, int], list[tuple[int, int, str, float]]] = {}
    for i, raw in enumerate(texts):
        word = (raw or "").strip()
        if not word:
            continue
        try:
            conf = float(data["conf"][i])
        except (TypeError, ValueError, KeyError):
            conf = -1.0
        key = (
            int(data["block_num"][i]),
            int(data["par_num"][i]),
            int(data["line_num"][i]),
        )
        grouped.setdefault(key, []).append(
            (int(data["left"][i]), int(data["width"][i]), word, conf)
        )

    lines: list[OcrLine] = []
    all_conf: list[float] = []
    for key in sorted(grouped):
        words = sorted(grouped[key], key=lambda item: item[0])
        char_widths = [len(w[2]) for w in words]
        total_chars = max(1, sum(char_widths))
        avg_char_width = sum(w[1] for w in words) / total_chars
        parts: list[str] = []
        prev_right: int | None = None
        confs: list[float] = []
        for left, width, word, conf in words:
            if prev_right is not None:
                gap = left - prev_right
                parts.append("  " if gap > max(8, 0.9 * avg_char_width) else " ")
            parts.append(word)
            prev_right = left + width
            if conf >= 0:
                confs.append(conf)
                all_conf.append(conf)
        line_text = "".join(parts).strip()
        if not line_text:
            continue
        line_conf = sum(confs) / len(confs) if confs else 0.0
        lines.append(OcrLine(text=line_text, confidence=round(line_conf, 1)))

    mean_conf = sum(all_conf) / len(all_conf) if all_conf else 0.0
    return lines, round(mean_conf, 1)


def _psm_candidates(mode: str) -> tuple[int, ...]:
    if mode == "table":
        return (6, 4)
    if mode == "sparse":
        return (11, 6)
    return (3, 6)


def _run_tesseract(
    image: np.ndarray,
    psm: int,
    variant: str,
) -> tuple[str, list[OcrLine], float]:
    config = f"--oem 3 --psm {psm}"
    if OCR_LANG:
        config += f" -l {OCR_LANG}"
    data = pytesseract.image_to_data(
        image, config=config, output_type=pytesseract.Output.DICT
    )
    lines, mean_conf = _data_to_lines(data)
    text = "\n".join(line.text for line in lines).strip()
    return text, lines, mean_conf


def ocr_image_array(
    image: np.ndarray,
    *,
    mode: str = "auto",
    auto_orient: bool = True,
    debug_name: str | None = None,
) -> OcrPage:
    """OCR a single image array and return the best page result."""
    # Preprocess without rotating first; OSD is unreliable on sparse pages.
    gray, _, skew = preprocess_image(image, auto_orient=False)
    variants = build_preprocessing_variants(gray)

    candidates: list[tuple[float, str, list[OcrLine], float, str, int, float]] = []
    errors: list[str] = []
    best_quality = -1.0
    best_table = 0.0

    for variant_name, processed in variants.items():
        for psm in _psm_candidates(mode):
            try:
                text, lines, conf = _run_tesseract(processed, psm, variant_name)
            except pytesseract.TesseractNotFoundError as exc:
                raise RuntimeError(
                    f"Tesseract was not found at '{TESSERACT_EXE}'. "
                    "Install Tesseract 5.x or set TESSERACT_EXE in .env."
                ) from exc
            except pytesseract.TesseractError as exc:
                errors.append(f"{variant_name}/PSM {psm}: {exc}")
                continue
            quality = _text_quality(text)
            table_score = _table_score(text) if mode == "table" else 0.0
            candidates.append((quality, text, lines, conf, variant_name, psm,
                               table_score))
            best_quality = max(best_quality, quality)
            best_table = max(best_table, table_score)
            # Early exit: only when the text is genuinely readable, and for
            # tables only once the columns survived as well.
            if quality >= OCR_QUALITY_THRESHOLD and (
                    mode != "table" or table_score >= 0.6):
                break
        if best_quality >= OCR_QUALITY_THRESHOLD and (
                mode != "table" or best_table >= 0.6):
            break

    if not candidates:
        raise RuntimeError("Tesseract OCR failed. " + "; ".join(errors))

    if mode == "table":
        # Prefer readable text that also kept its column structure.
        candidates.sort(key=lambda item: (item[0], item[6], item[3]),
                        reverse=True)
    else:
        candidates.sort(key=lambda item: (item[0], item[3]), reverse=True)
    quality, text, lines, conf, variant, psm, _ = candidates[0]
    rotation = 0

    # Orientation: trust OSD only when rotating also produces clearly better
    # OCR. Sparse pages (photos, stamps) frequently confuse OSD.
    if auto_orient:
        suggested = detect_orientation(gray)
        if suggested:
            rotated = _rotate(gray, suggested)
            rotated_variants = build_preprocessing_variants(rotated)
            rot_text, rot_lines, rot_conf = _run_tesseract(
                rotated_variants["adaptive"], 3, "adaptive"
            )
            rot_quality = _text_quality(rot_text)
            if rot_quality > quality + 0.75 and rot_conf > conf:
                quality, text, lines, conf = rot_quality, rot_text, rot_lines, rot_conf
                variant, psm, rotation = "adaptive", 3, suggested

    if SAVE_DEBUG_IMAGES:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        cv2.imwrite(str(OUTPUT_DIR / f"preprocessed_{(debug_name or 'page')}.png"),
                    variants[variant])
        ranked = sorted(candidates, key=lambda item: item[0], reverse=True)[:5]
        dump = "\n\n".join(
            f"===== CANDIDATE {rank}: quality={c[0]:.2f} conf={c[3]:.1f} "
            f"variant={c[4]} PSM={c[5]} =====\n{c[1]}"
            for rank, c in enumerate(ranked, 1)
        )
        (OUTPUT_DIR / "ocr_candidates.txt").write_text(dump, encoding="utf-8")

    if not text.strip():
        raise RuntimeError("Tesseract returned no text. Check image quality.")

    logger.info(
        "OCR done: chars=%d conf=%.1f variant=%s psm=%s skew=%.2f rot=%d",
        len(text), conf, variant, psm, skew, rotation,
    )
    return OcrPage(
        page_number=1,
        text=text,
        method="ocr",
        confidence=conf,
        rotation=rotation,
        lines=lines,
    )


# ---------------------------------------------------------------------------
# Loading / document level
# ---------------------------------------------------------------------------
def load_image(path: str | Path) -> np.ndarray:
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"Image not found: {path}")
    # np.fromfile + imdecode handles non-ASCII Windows paths reliably.
    buffer = np.fromfile(str(path), dtype=np.uint8)
    image = cv2.imdecode(buffer, cv2.IMREAD_COLOR)
    if image is None:
        raise ValueError(f"Could not read image: {path}")
    return image


def _read_bytes(path_or_bytes: str | Path | bytes) -> bytes:
    if isinstance(path_or_bytes, (bytes, bytearray)):
        return bytes(path_or_bytes)
    return Path(path_or_bytes).read_bytes()


def _suffix(name: str) -> str:
    return Path(name).suffix.lower()


def _cache_path(key: str) -> Path:
    return OUTPUT_DIR / "cache" / f"{key}.json"


# Bump when preprocessing or parsing changes, so stale results are not reused.
_ENGINE_VERSION = "v4"


def _cache_key(data: bytes, doc_type_hint: str) -> str:
    digest = hashlib.sha256(data).hexdigest()[:32]
    raw = (f"ocr_{digest}_{doc_type_hint}_{OCR_DPI}_"
           f"{OCR_LANG or 'eng'}_{_ENGINE_VERSION}")
    # ':' (and other separators) are invalid in Windows filenames; a colon
    # silently creates an NTFS alternate data stream instead of a real file.
    return re.sub(r"[^A-Za-z0-9_.-]", "_", raw)


def _embedded_text_quality(text: str) -> bool:
    """Decide whether a PDF page's embedded text is usable as-is."""
    stripped = re.sub(r"\s+", "", text or "")
    if len(stripped) < 25:
        return False
    noise = sum(c in _GARBLE_CHARS for c in text)
    noise_ratio = noise / max(1, len(stripped))
    if noise_ratio > 0.02:
        return False
    words = re.findall(r"\b[A-Za-z]{3,}\b", text)
    return len(words) >= 5


def _embedded_page(page, page_number: int) -> OcrPage:
    text = (page.get_text("text") or "").strip()
    lines = [OcrLine(text=line.strip(), confidence=100.0)
             for line in text.splitlines() if line.strip()]
    return OcrPage(
        page_number=page_number,
        text=text,
        method="embedded",
        confidence=100.0,
        rotation=0,
        lines=lines,
    )


def extract_document(
    source: str | Path | bytes,
    *,
    source_name: str | None = None,
    doc_type_hint: str = "auto",
    use_cache: bool | None = None,
    max_pages: int | None = None,
    force_ocr: bool = False,
) -> OcrDocument:
    """Extract text (and per-page provenance) from a PDF or image.

    * Text PDFs: embedded text is used when it is clean.
    * Scanned PDFs / images: full preprocessing + multi-pass OCR.
    * ``doc_type_hint`` selects the OCR strategy ("table" keeps columns).
    """
    if use_cache is None:
        use_cache = OCR_ENABLE_CACHE
    data = _read_bytes(source)
    if not data:
        raise ValueError("Empty file received.")

    name = source_name or (Path(source).name if not isinstance(source, bytes) else "upload")
    suffix = _suffix(name or "")
    if not suffix:
        # Sniff PDF magic when the caller passed raw bytes without a name.
        suffix = ".pdf" if data[:4] == b"%PDF" else ".png"

    if suffix not in IMAGE_EXTENSIONS | PDF_EXTENSIONS:
        raise ValueError(f"Unsupported file type: {suffix or 'unknown'}")

    key = _cache_key(data, f"{doc_type_hint}:{int(force_ocr)}")
    cache_file = _cache_path(key)
    if use_cache and cache_file.exists():
        try:
            cached = OcrDocument.from_dict(json.loads(cache_file.read_text(encoding="utf-8")))
            cached.source_name = name
            cached.cached = True
            logger.info("OCR cache hit for %s", name)
            return cached
        except Exception as exc:  # corrupt cache should never break a run
            logger.warning("Ignoring corrupt OCR cache entry %s: %s", cache_file, exc)

    mode = doc_type_hint if doc_type_hint in {"table", "sparse"} else "auto"
    limit = max_pages if max_pages is not None else MAX_PDF_PAGES
    pages: list[OcrPage] = []

    if suffix in PDF_EXTENSIONS:
        if fitz is None:
            raise RuntimeError("PDF support requires PyMuPDF: pip install pymupdf")
        with fitz.open(stream=data, filetype="pdf") if isinstance(source, bytes) else \
                fitz.open(str(source)) as pdf:
            if len(pdf) == 0:
                raise ValueError(f"PDF contains no pages: {name}")
            total = len(pdf) if not limit else min(len(pdf), limit)
            for index in range(total):
                page = pdf[index]
                page_number = index + 1
                if not force_ocr and _embedded_text_quality(page.get_text("text") or ""):
                    pages.append(_embedded_page(page, page_number))
                    logger.info("PDF page %d/%d: embedded text", page_number, total)
                    continue
                pix = page.get_pixmap(matrix=fitz.Matrix(OCR_DPI / 72.0, OCR_DPI / 72.0),
                                      alpha=False)
                array = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
                    pix.height, pix.width, pix.n
                )
                image = cv2.cvtColor(array, cv2.COLOR_RGB2BGR) if pix.n >= 3 else array
                result = ocr_image_array(image, mode=mode,
                                         debug_name=f"{Path(name).stem}_p{page_number}")
                result.page_number = page_number
                pages.append(result)
                logger.info("PDF page %d/%d: OCR done", page_number, total)
    else:
        image = cv2.imdecode(np.frombuffer(data, dtype=np.uint8), cv2.IMREAD_COLOR)
        if image is None:
            raise ValueError(f"Could not decode image: {name}")
        result = ocr_image_array(image, mode=mode, debug_name=Path(name).stem)
        result.page_number = 1
        pages.append(result)

    if not pages:
        raise RuntimeError(f"No readable pages found in {name}")

    doc = OcrDocument(
        source_name=name,
        pages=pages,
        text=_join_pages(pages),
        doc_type_hint=doc_type_hint,
    )

    # Persist plain text outputs (existing tooling / debugging relies on these).
    try:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        stem = Path(name).stem or "ocr"
        (OUTPUT_DIR / f"{stem}_ocr_text.txt").write_text(doc.text, encoding="utf-8")
        (OUTPUT_DIR / "ocr_text.txt").write_text(doc.text, encoding="utf-8")
    except OSError as exc:  # pragma: no cover - disk issues only
        logger.warning("Could not write OCR text output: %s", exc)

    if use_cache:
        try:
            cache_file.parent.mkdir(parents=True, exist_ok=True)
            cache_file.write_text(
                json.dumps(doc.to_dict(), ensure_ascii=False), encoding="utf-8"
            )
        except OSError as exc:  # pragma: no cover
            logger.warning("Could not write OCR cache: %s", exc)

    return doc


def ocr_image_path(path: str | Path, doc_stem: str | None = None) -> str:
    """Backwards-compatible single-image OCR returning plain text."""
    doc = extract_document(path, source_name=doc_stem and f"{doc_stem}{Path(path).suffix}" or None,
                           use_cache=False)
    return doc.text


def iter_text_lines(pages: Iterable[OcrPage]) -> Iterable[tuple[int, OcrLine]]:
    """Yield (page_number, line) pairs across pages, useful for evidence lookup."""
    for page in pages:
        for line in page.lines:
            yield page.page_number, line


def clear_cache(older_than_days: int | None = None) -> int:
    """Delete cached OCR results; returns the number of files removed."""
    cache_dir = OUTPUT_DIR / "cache"
    if not cache_dir.exists():
        return 0
    removed = 0
    now = __import__("time").time()
    for path in cache_dir.glob("*.json"):
        try:
            if older_than_days is not None:
                age_days = (now - path.stat().st_mtime) / 86400
                if age_days < older_than_days:
                    continue
            os.remove(path)
            removed += 1
        except OSError:  # pragma: no cover
            continue
    return removed
