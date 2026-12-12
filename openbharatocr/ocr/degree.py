
import re
from pathlib import Path

import cv2
import numpy as np
import pytesseract
from pytesseract import Output

# Load Tesseract path from project config (respects .env)
try:
    from config import TESSERACT_EXE as _TESS_EXE
    if Path(_TESS_EXE).exists():
        pytesseract.pytesseract.tesseract_cmd = _TESS_EXE
except ImportError:
    pass  # config not available; rely on system PATH


def _load_image(image_input):
    """Load an image from a path or accept an existing OpenCV image array."""
    if isinstance(image_input, np.ndarray):
        image = image_input
    else:
        image_path = str(Path(image_input))
        image = cv2.imread(image_path)

        if image is None:
            raise ValueError(f"Could not read image: {image_path}")

    if image.size == 0:
        raise ValueError("The input image is empty.")

    return image


def preprocess_image(image_path):
    """
    Load and preprocess a degree certificate image.

    Accepts a file path or an OpenCV image array.
    Returns a processed grayscale image.
    """
    image = _load_image(image_path)

    if len(image.shape) == 2:
        gray = image.copy()
    elif image.shape[2] == 4:
        gray = cv2.cvtColor(image, cv2.COLOR_BGRA2GRAY)
    else:
        gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)

    # Improve contrast.
    gray = cv2.equalizeHist(gray)

    # Reduce small noise while preserving text edges.
    gray = cv2.GaussianBlur(gray, (3, 3), 0)

    # Sharpen text slightly.
    sharpen_kernel = np.array(
        [
            [-1, -1, -1],
            [-1,  9, -1],
            [-1, -1, -1],
        ],
        dtype=np.float32,
    )

    processed = cv2.filter2D(gray, -1, sharpen_kernel)

    return processed


def extract_name(text):
    """Extract a likely recipient name from degree-certificate text."""
    patterns = [
        r"(?:conferred\s+on|conferred\s+upon|awarded\s+to|"
        r"certify\s+that|certifies\s+that|testify\s+that|"
        r"known\s+that|admit(?:s|ted)?\s+that|granted\s+to)"
        r"\s+(?:Mr\.?|Mrs\.?|Ms\.?|Miss|Dr\.?)?\s*"
        r"([A-Z][A-Za-z'’-]+(?:\s+[A-Z][A-Za-z'’-]+){0,5})"
    ]

    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)

        if match:
            name = match.group(1).strip(" .,:;\n\t")
            if name:
                return name

    return None


def extract_degree_name(text):
    """Extract a likely degree or qualification name."""
    pattern = re.compile(
        r"\b(?:"
        r"Bachelor(?:'s)?|Master(?:'s)?|Doctor(?:ate)?|Associate"
        r"|B\.?\s?A\.?|B\.?\s?Sc\.?|M\.?\s?A\.?|M\.?\s?Sc\.?"
        r"|Ph\.?\s?D\.?|M\.?\s?B\.?\s?A\.?|B\.?\s?E\.?"
        r"|B\.?\s?Tech\.?|M\.?\s?E\.?|M\.?\s?Tech\.?"
        r"|B\.?\s?Com\.?|M\.?\s?Com\.?|B\.?\s?Ed\.?|M\.?\s?Ed\.?"
        r"|B\.?\s?Pharm\.?|M\.?\s?Pharm\.?|B\.?\s?Arch\.?"
        r"|M\.?\s?Arch\.?|LL\.?\s?B\.?|LL\.?\s?M\.?"
        r"|BFA|MFA|MRes|MSt"
        r")\b"
        r"(?:\s+(?:of|in|for)\s+[A-Za-z&'-]+(?:\s+[A-Za-z&'-]+){0,5})?",
        re.IGNORECASE,
    )

    match = pattern.search(text)

    if match:
        return match.group(0).strip()

    return None


def extract_institution_name(text):
    """Extract a likely institution name from degree-certificate text."""
    patterns = [
        r"(?:awarded\s+by|conferred\s+by|issued\s+by|"
        r"university\s+of|college\s+of)\s+"
        r"([A-Z][A-Za-z&.,' -]{2,100})",
        r"([A-Z][A-Za-z&.,' -]{2,80}"
        r"(?:University|College|Institute))",
        r"((?:University|College|Institute)"
        r"\s+of\s+[A-Z][A-Za-z&.,' -]{2,80})",
    ]

    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)

        if match:
            candidate = match.group(1).strip(" .,:;\n\t")

            # Avoid returning a sentence that includes later certificate text.
            candidate = re.split(
                r"\b(?:hereby|having|who|after|in recognition|"
                r"dated|on the)\b",
                candidate,
                maxsplit=1,
                flags=re.IGNORECASE,
            )[0].strip()

            if candidate:
                return candidate

    return None


def extract_year_of_passing(text):
    """Extract a four-digit year, preferably near a graduation-related label."""
    patterns = [
        r"(?:year\s+of\s+passing|graduated\s+in|"
        r"passed\s+in|completed\s+in|awarded\s+in|"
        r"conferred\s+in)\D{0,30}(19\d{2}|20\d{2})",
        r"\b(19\d{2}|20\d{2})\b",
    ]

    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)

        if match:
            return match.group(1)

    return None


def check_image_quality(image_path):
    """
    Perform a basic image-quality check.

    This is a heuristic, not a guarantee that OCR will succeed.
    """
    try:
        image = _load_image(image_path)

        if len(image.shape) == 2:
            gray = image
        elif image.shape[2] == 4:
            gray = cv2.cvtColor(image, cv2.COLOR_BGRA2GRAY)
        else:
            gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)

        if gray.shape[0] < 100 or gray.shape[1] < 100:
            return False

        sharpness = cv2.Laplacian(gray, cv2.CV_64F).var()
        brightness = float(gray.mean())

        return sharpness > 20 and 30 < brightness < 250

    except (ValueError, cv2.error, TypeError):
        return False


def parse_degree_certificate(image_path):
    """
    Extract likely degree-certificate fields using Tesseract OCR.

    Returns a dictionary with Name, Degree Name, University Name,
    and Year of Passing. A value of None means the field was not
    identified by the extraction rules; it does not prove absence.
    """
    image = _load_image(image_path)

    if not check_image_quality(image):
        raise ValueError(
            "Image quality is too low or the image is unsuitable. "
            "Try a sharper, properly lit, higher-resolution image."
        )

    preprocessed_image = preprocess_image(image)

    # Extract text from the processed image.
    extracted_text = pytesseract.image_to_string(
        preprocessed_image,
        config="--psm 6",
        output_type=Output.STRING,
    )
    print("\n--- RAW OCR TEXT ---")
    print(repr(extracted_text))
    print("--- END RAW OCR TEXT ---\n")

    degree_info = {
        "Name": extract_name(extracted_text),
        "Degree Name": extract_degree_name(extracted_text),
        "University Name": extract_institution_name(extracted_text),
        "Year of Passing": extract_year_of_passing(extracted_text),
    }

    return degree_info


def degree(image_path):
    """Compatibility wrapper for the existing package API."""
    return parse_degree_certificate(image_path)


if __name__ == "__main__":
    sample_path = input(
        "Enter the path to a degree certificate image: "
    ).strip().strip('"')

    try:
        import json

        result = degree(sample_path)
        print(json.dumps(result, indent=2, ensure_ascii=False))

    except Exception as exc:
        print(f"Extraction failed: {type(exc).__name__}: {exc}")
