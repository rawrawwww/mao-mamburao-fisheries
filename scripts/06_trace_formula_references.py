
import re
from pathlib import Path
from openpyxl import load_workbook

file_path = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")

wb_formula = load_workbook(file_path, data_only=False)
wb_values = load_workbook(file_path, data_only=True)

sheet_name = "JANUARY 2025 (2)"
ws = wb_formula[sheet_name]
ws_values = wb_values[sheet_name]

formula_rows = [7, 8, 10, 12, 26, 51]

for formula_row in formula_rows:
    formula = ws[f"P{formula_row}"].value
    cached_result = ws_values[f"P{formula_row}"].value

    print("\n" + "=" * 100)
    print(f"FORMULA CELL: P{formula_row}")
    print(f"FORMULA: {formula}")
    print(f"CACHED RESULT: {cached_result}")
    print("=" * 100)

    references = re.findall(r"([KM])(\d+)", formula)

    print("\nREFERENCED RECORDS:")
    print(
        f"{'CELL':<8} {'OPERATOR':<25} {'BARANGAY':<15} "
        f"{'SPECIES':<20} {'VALUE':>12}"
    )
    print("-" * 100)

    calculated_sum = 0

    for column, row_number in references:
        row_number = int(row_number)

        operator = ws.cell(row_number, 2).value
        barangay = ws.cell(row_number, 3).value
        species = ws.cell(row_number, 11 if column == "K" else 12).value
        value = ws.cell(row_number, 11 if column == "K" else 13).value

        # Correct species and quantity fields for each reference column
        if column == "K":
            species = ws.cell(row_number, 11).value
            value = ws.cell(row_number, 11).value
        else:
            species = ws.cell(row_number, 12).value
            value = ws.cell(row_number, 13).value

        if isinstance(value, (int, float)):
            calculated_sum += value

        print(
            f"{column}{row_number:<7} "
            f"{str(operator or '')[:24]:<25} "
            f"{str(barangay or '')[:14]:<15} "
            f"{str(species or '')[:19]:<20} "
            f"{str(value or ''):>12}"
        )

    print("-" * 100)
    print(f"SUM OF REFERENCED VALUES: {calculated_sum}")
    print(f"WORKBOOK CACHED RESULT:  {cached_result}")

print("\nFormula tracing completed!")
