
import re
from pathlib import Path

import cv2
import pytesseract

# Update this path if Tesseract is installed elsewhere.
pytesseract.pytesseract.tesseract_cmd = (
    r"C:\Program Files\Tesseract-OCR\tesseract.exe"
)

image_path = Path("demo/degree_sample.jpg")

# 1. Load image safely
image = cv2.imread(str(image_path))

if image is None:
    raise FileNotFoundError(
        f"Cannot read image: {image_path.resolve()}"
    )

# 2. Convert image to grayscale
gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)

# 3. Perform OCR
text = pytesseract.image_to_string(
    gray,
    lang="eng",
    config="--oem 3 --psm 6"
)

# 4. Normalize OCR text
normalized = re.sub(r"\s+", " ", text).strip()


# 5. Safe extraction helper
def extract(pattern, source=normalized, flags=re.IGNORECASE):
    match = re.search(pattern, source, flags)
    return match.group(1).strip() if match else None


# 6. Extract result date from the line containing "Dated"
result_date = None

for line in text.splitlines():
    if re.search(r"\bDated\b", line, re.IGNORECASE):
        date_match = re.search(
            r"\b(\d{2}-\d{2}-\d{4})\b",
            line
        )
        if date_match:
            result_date = date_match.group(1)
            break

# Fallback: find a date in DD-MM-YYYY format anywhere in the OCR text.
# This helps if Tesseract places "Dated" and the date on separate lines.
if result_date is None:
    result_date = extract(
        r"\b(\d{2}-\d{2}-\d{4})\b"
    )


# 7. Extract fields
result = {
    "Document Type": (
        "CBSE marks statement"
        if re.search(
            r"MARKS STATEMENT|SECONDARY SCHOOL EXAMINATION",
            text,
            re.IGNORECASE
        )
        else "Unknown"
    ),

    "Student Name": extract(
        r"This is to certify that\s+([A-Z][A-Z .'-]*?):"
    ),

    "Roll Number": extract(
        r"Roll No\.?\s*([0-9]+)"
    ),

    "Date of Birth": extract(
        r"Date of Birth\s+(\d{2}/\d{2}/\d{4})"
    ),

    "Examination Year": extract(
        r"SECONDARY SCHOOL EXAMINATION,\s*(\d{4})"
    ),

    "Result Date": result_date,
}


# 8. Display extracted results
print("\n--- MARKSHEET EXTRACTION RESULT ---")

for field, value in result.items():
    print(f"{field}: {value}")

print("\n--- RAW OCR TEXT ---")
print(text)

# 9. Flag possible inconsistencies for manual review
year = result.get("Examination Year")
date = result.get("Result Date")

if year and date and year != date[-4:]:
    print(
        "\nMANUAL REVIEW REQUIRED: "
        "Examination year and result date year differ."
    )
