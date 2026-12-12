
from pathlib import Path

import cv2
import pytesseract

pytesseract.pytesseract.tesseract_cmd = (
    r"C:\Program Files\Tesseract-OCR\tesseract.exe"
)

image_path = Path("demo/degree_sample.jpg")
image = cv2.imread(str(image_path))

if image is None:
    raise FileNotFoundError(f"Cannot read image: {image_path.resolve()}")

gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)

print("Image dimensions:", image.shape)
print("OCR language:", pytesseract.get_languages(config=""))

for psm in (3, 6, 11):
    text = pytesseract.image_to_string(
        gray,
        lang="eng",
        config=f"--oem 3 --psm {psm}"
    )
    print(f"\n{'=' * 15} PSM {psm} {'=' * 15}")
    print(text)
