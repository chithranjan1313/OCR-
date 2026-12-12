
import json
import time
from pathlib import Path

from openbharatocr import degree

# Change this path if your sample image has a different name.
image_path = Path("demo/degree_sample.jpg")

if not image_path.is_file():
    print(f"ERROR: Image not found: {image_path.resolve()}")
    raise SystemExit(1)

print("Starting OpenBharatOCR...")
start = time.perf_counter()

try:
    result = degree(str(image_path.resolve()))
    elapsed = time.perf_counter() - start

    print("\n--- OCR RESULT ---")
    print(json.dumps(result, indent=2, ensure_ascii=False, default=str))

    print(f"\nProcessing time: {elapsed:.2f} seconds")
    print(f"Result type: {type(result).__name__}")

    if isinstance(result, dict):
        print("\n--- EXTRACTED FIELDS ---")
        for key, value in result.items():
            print(f"{key}: {value}")

except Exception as exc:
    print(f"\nOCR FAILED: {type(exc).__name__}: {exc}")
    raise
