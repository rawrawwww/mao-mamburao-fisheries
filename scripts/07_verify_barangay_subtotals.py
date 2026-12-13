
import re
from pathlib import Path
from collections import defaultdict
from openpyxl import load_workbook

file_path = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")

wb = load_workbook(file_path, data_only=False)
ws = wb["JANUARY 2025 (2)"]

formula_rows = [7, 8, 10, 12, 26, 51]

all_references = defaultdict(list)

for formula_row in formula_rows:
    formula = ws[f"P{formula_row}"].value
    references = re.findall(r"([KM])(\d+)", formula)

    print("\n" + "=" * 90)
    print(f"FORMULA: P{formula_row}")
    print("=" * 90)

    for column, row_number in references:
        row_number = int(row_number)
        all_references[f"{column}{row_number}"].append(f"P{formula_row}")

        print(f"\nReferenced cell: {column}{row_number}")

        # Display the complete row A:O
        for col in range(1, 16):
            cell = ws.cell(row=row_number, column=col)

            if cell.value is not None:
                print(f"  {cell.coordinate}: {cell.value}")

        # Find nearest preceding non-empty barangay
        barangay = ws.cell(row=row_number, column=3).value

        if not barangay:
            for previous_row in range(row_number - 1, 6, -1):
                previous_barangay = ws.cell(
                    row=previous_row,
                    column=3
                ).value

                if previous_barangay:
                    print(
                        "  Previous non-empty barangay: "
                        f"{previous_barangay} "
                        f"(row {previous_row})"
                    )
                    break

print("\n" + "=" * 90)
print("CHECKING FOR OVERLAPPING FORMULA REFERENCES")
print("=" * 90)

overlaps_found = False

for cell, formulas in all_references.items():
    if len(formulas) > 1:
        overlaps_found = True
        print(f"{cell} appears in: {', '.join(formulas)}")

if not overlaps_found:
    print("No overlapping referenced cells found.")

print("\nVerification completed!")
