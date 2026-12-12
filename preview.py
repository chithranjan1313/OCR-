"""
preview.py — Render uploaded PDFs and images to PNG for the preview panel.

Results are cached on disk by content hash so that switching pages, zooming
or rerunning the Streamlit app never re-rasterises the same document.
"""
from __future__ import annotations

import hashlib
import io
import logging
from dataclasses import dataclass
from pathlib import Path

import numpy as np
from PIL import Image, ImageSequence

try:
    import pymupdf as fitz
except ImportError:  # pragma: no cover
    try:
        import fitz
    except ImportError:
        fitz = None

from config import (
    OUTPUT_DIR,
    PREVIEW_DPI,
    PREVIEW_MAX_PAGES,
    PREVIEW_MAX_SIDE,
)

logger = logging.getLogger("openbharatocr.preview")

PREVIEW_DIR = OUTPUT_DIR / "preview"


@dataclass
class PreviewDocument:
    """Rendered preview for one uploaded file."""

    name: str
    pages: list[bytes]
    suffix: str

    @property
    def page_count(self) -> int:
        return len(self.pages)

    def page(self, index: int) -> bytes | None:
        if 0 <= index < len(self.pages):
            return self.pages[index]
        return None


def _cache_dir(key: str) -> Path:
    directory = PREVIEW_DIR / key
    directory.mkdir(parents=True, exist_ok=True)
    return directory


def _key(data: bytes, dpi: int) -> str:
    return f"{hashlib.sha256(data).hexdigest()[:24]}_{dpi}"


def _render_pdf(data: bytes, dpi: int) -> list[bytes]:
    if fitz is None:
        raise RuntimeError("PDF preview requires PyMuPDF: pip install pymupdf")
    pages: list[bytes] = []
    with fitz.open(stream=data, filetype="pdf") as pdf:
        for index, page in enumerate(pdf):
            if index >= PREVIEW_MAX_PAGES:
                logger.warning("Preview truncated at %d pages", PREVIEW_MAX_PAGES)
                break
            pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72.0, dpi / 72.0),
                                  alpha=False)
            pages.append(pix.tobytes("png"))
    return pages


def _render_image(data: bytes) -> list[bytes]:
    """Render every frame of an image (multi-page TIFF/WebP included)."""
    pages: list[bytes] = []
    with Image.open(io.BytesIO(data)) as image:
        for index, frame in enumerate(ImageSequence.Iterator(image)):
            if index >= PREVIEW_MAX_PAGES:
                logger.warning("Image preview truncated at %d frames",
                               PREVIEW_MAX_PAGES)
                break
            rendered = frame.copy()
            if rendered.mode not in ("RGB", "L"):
                rendered = rendered.convert("RGB")
            # Bound the preview size: very large scans need to stay responsive.
            if max(rendered.size) > PREVIEW_MAX_SIDE:
                ratio = PREVIEW_MAX_SIDE / max(rendered.size)
                rendered = rendered.resize(
                    (max(1, int(rendered.width * ratio)),
                     max(1, int(rendered.height * ratio))),
                    Image.LANCZOS,
                )
            buffer = io.BytesIO()
            rendered.save(buffer, format="PNG")
            pages.append(buffer.getvalue())
    return pages


def render_document(
    name: str,
    data: bytes,
    *,
    dpi: int | None = None,
    use_cache: bool = True,
) -> PreviewDocument:
    """Render *data* (PDF or image bytes) into PNG previews."""
    if dpi is None:
        dpi = PREVIEW_DPI
    suffix = Path(name).suffix.lower()
    key = _key(data, dpi)
    cache = PREVIEW_DIR / key

    # Read the cache without creating the directory first: an empty directory
    # must not be mistaken for a rendered document.
    if use_cache and cache.is_dir():
        cached_pages = sorted(cache.glob("page_*.png"))
        if cached_pages:
            return PreviewDocument(
                name=name,
                pages=[path.read_bytes() for path in cached_pages],
                suffix=suffix,
            )

    if suffix == ".pdf":
        pages = _render_pdf(data, dpi)
    elif suffix in {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"}:
        pages = _render_image(data)
    else:
        raise ValueError(f"Unsupported preview type: {suffix or 'unknown'}")

    if not pages:
        raise ValueError(f"Nothing to preview in {name}")

    if use_cache:
        try:
            cache.mkdir(parents=True, exist_ok=True)
            for index, page in enumerate(pages, start=1):
                (cache / f"page_{index:03d}.png").write_bytes(page)
        except OSError as exc:  # pragma: no cover
            logger.warning("Could not cache preview for %s: %s", name, exc)

    return PreviewDocument(name=name, pages=pages, suffix=suffix)


def image_dimensions(png_bytes: bytes) -> tuple[int, int]:
    """Return (width, height) for a PNG byte string."""
    try:
        image = Image.open(io.BytesIO(png_bytes))
        return image.width, image.height
    except Exception:  # pragma: no cover - corrupt image
        return 0, 0


def thumbnail(png_bytes: bytes, width: int = 220) -> bytes:
    """Return a small PNG thumbnail (used in document switchers)."""
    image = Image.open(io.BytesIO(png_bytes))
    ratio = width / max(1, image.width)
    image = image.resize((width, max(1, int(image.height * ratio))), Image.LANCZOS)
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    return buffer.getvalue()


def clear_preview_cache() -> int:
    """Remove cached previews; returns the number of directories removed."""
    if not PREVIEW_DIR.exists():
        return 0
    removed = 0
    for directory in PREVIEW_DIR.iterdir():
        if not directory.is_dir():
            continue
        for file in directory.glob("*.png"):
            try:
                file.unlink()
            except OSError:  # pragma: no cover
                continue
        try:
            directory.rmdir()
            removed += 1
        except OSError:
            continue
    return removed


def to_numpy(png_bytes: bytes) -> np.ndarray:
    """Decode PNG bytes to an RGB numpy array (used by tests/tools)."""
    image = Image.open(io.BytesIO(png_bytes)).convert("RGB")
    return np.array(image)
