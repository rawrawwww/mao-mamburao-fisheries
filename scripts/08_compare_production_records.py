
from pathlib import Path
from openpyxl import load_workbook
import pandas as pd

file_path = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")
wb = load_workbook(file_path, data_only=True)

sheet_a = wb["JANUARY 2025"]
sheet_b = wb["JANUARY 2025 (2)"]

columns = list(range(1, 16))  # A to O
results = []

for row in range(7, 198):  # Exclude header and total/signature rows
    differences = []

    for col in columns:
        value_a = sheet_a.cell(row, col).value
        value_b = sheet_b.cell(row, col).value

        if value_a != value_b:
            differences.append({
                "column": sheet_a.cell(row, col).column_letter,
                "sheet_a": value_a,
                "sheet_b": value_b
            })

    if differences:
        results.append({
            "excel_row": row,
            "differences": differences
        })

output = Path("data/interim/january_2025_record_comparison.csv")
output.parent.mkdir(parents=True, exist_ok=True)

flat_results = []

for item in results:
    for diff in item["differences"]:
        flat_results.append({
            "excel_row": item["excel_row"],
            "column": diff["column"],
            "january_2025": diff["sheet_a"],
            "january_2025_copy": diff["sheet_b"]
        })

pd.DataFrame(
    flat_results,
    columns=["excel_row", "column", "january_2025", "january_2025_copy"]
).to_csv(output, index=False, encoding="utf-8-sig")

print("Production record comparison completed.")
print(f"Rows with differences: {len(results)}")
print(f"Individual cell differences: {len(flat_results)}")
print(f"Output: {output}")
