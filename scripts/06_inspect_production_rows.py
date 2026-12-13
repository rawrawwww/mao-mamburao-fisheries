
from pathlib import Path
from openpyxl import load_workbook
import pandas as pd

file_path = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")

wb = load_workbook(file_path, data_only=True)

sheets = ["JANUARY 2025", "JANUARY 2025 (2)"]

results = []

for sheet_name in sheets:
    ws = wb[sheet_name]

    for row in range(7, ws.max_row + 1):
        values = {
            "source_sheet": sheet_name,
            "excel_row": row,
            "record_no": ws[f"A{row}"].value,
            "operator": ws[f"B{row}"].value,
            "barangay": ws[f"C{row}"].value,
            "home_port": ws[f"D{row}"].value,
            "shipment_date": ws[f"F{row}"].value,
            "tuna_species": ws[f"J{row}"].value,
            "tuna_production": ws[f"K{row}"].value,
            "other_species": ws[f"L{row}"].value,
            "other_production": ws[f"M{row}"].value,
            "fee_required": ws[f"N{row}"].value,
            "market_destination": ws[f"O{row}"].value,
        }

        if any(values[key] not in (None, "") for key in [
            "operator", "shipment_date", "tuna_production",
            "other_species", "other_production"
        ]):
            results.append(values)

df = pd.DataFrame(results)

output = Path("data/interim/january_2025_production_rows.csv")
output.parent.mkdir(parents=True, exist_ok=True)

df.to_csv(output, index=False, encoding="utf-8-sig")

print("Inspection completed.")
print(f"Total extracted worksheet rows: {len(df)}")
print(f"Output: {output}")

print("\nRows with both tuna and other-species production:")
both = df[
    df["tuna_production"].notna() &
    df["other_production"].notna()
]
print(both.to_string(index=False))

print("\nRows with missing operator names:")
missing = df[df["operator"].isna()]
print(missing.to_string(index=False))
