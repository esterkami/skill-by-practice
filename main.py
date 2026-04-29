from pathlib import Path
import subprocess

INPUT_DIR = Path("input")
OUTPUT_DIR = Path("output")

INPUT_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

input_files = list(INPUT_DIR.glob("*.xlsx"))

if not input_files:
    raise Exception("No Excel file found in input folder")

input_excel = input_files[0]
corrected_excel = OUTPUT_DIR / "corrected.xlsx"

subprocess.run(
    ["python", "scripts/normalize_excel.py", str(input_excel), str(corrected_excel)],
    check=True
)

print("Corrected Excel created:")
print(corrected_excel)
print()
print("Download output/corrected.xlsx and check it manually.")