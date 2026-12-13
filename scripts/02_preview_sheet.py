
from pathlib import Path
import pandas as pd

raw_dir = Path("data/raw")
out_dir = Path("data/interim")
out_dir.mkdir(parents=True, exist_ok=True)

# Worksheets selected for initial inspection
sheets_to_preview = [
    {
        "file": "2023 MUNICIPAL MARINE FISHERIES  PRODUCTION MONITORING FORM.xlsx",
        "sheet": "JA. BFAR"
    },
    {
        "file": "2024 MUNICIPAL MARINE FISHERIES  PRODUCTION MONITORING FORM(AutoRecovered).xlsx",
        "sheet": "january 2024"
    },
    {
        "file": "2025 MUNICIPAL FISHERIES.xlsx",
        "sheet": "JANUARY 2025"
    },
    {
        "file": "2025 MUNICIPAL FISHERIES.xlsx",
        "sheet": "JANUARY 2025 (2)"
    },
    {
        "file": "2025 MUNICIPAL FISHERIES.xlsx",
        "sheet": "APRIL BPLO"
    }
]

preview_file = out_dir / "sheet_previews.txt"

with open(preview_file, "w", encoding="utf-8") as output:

    for item in sheets_to_preview:

        file_path = raw_dir / item["file"]
        sheet_name = item["sheet"]

        print(f"\nInspecting: {file_path.name} | {sheet_name}")

        if not file_path.exists():
            print("ERROR: Workbook not found.")
            continue

        try:
            df = pd.read_excel(
                file_path,
                sheet_name=sheet_name,
                header=None
            )

            preview = df.head(20).to_string(
                index=True,
                header=False
            )

            report = (
                f"\n{'=' * 80}\n"
                f"FILE: {file_path.name}\n"
                f"SHEET: {sheet_name}\n"
                f"SHAPE: {df.shape}\n"
                f"{'=' * 80}\n"
                f"{preview}\n"
            )

            print(report)
            output.write(report)

        except Exception as error:
            print(f"ERROR: {error}")

print("\nPreview completed!")
print(f"Results saved to: {preview_file}")
