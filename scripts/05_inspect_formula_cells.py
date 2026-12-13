
from pathlib import Path
from openpyxl import load_workbook

file_path = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")

# Load formulas and calculated values separately
wb_formula = load_workbook(file_path, data_only=False)
wb_values = load_workbook(file_path, data_only=True)

sheet_names = ["JANUARY 2025", "JANUARY 2025 (2)"]

for sheet_name in sheet_names:
    ws_formula = wb_formula[sheet_name]
    ws_values = wb_values[sheet_name]

    print("\n" + "=" * 90)
    print(f"WORKSHEET: {sheet_name}")
    print("=" * 90)

    print("\nFORMULA CELLS IN COLUMN P:")

    for row in range(1, ws_formula.max_row + 1):
        formula = ws_formula.cell(row=row, column=16).value
        result = ws_values.cell(row=row, column=16).value

        if formula is not None:
            print(f"\nCell: P{row}")
            print(f"Formula: {formula}")
            print(f"Cached result: {result}")

    print("\nCOLUMN P CELL FORMATTING:")

    for row in range(1, ws_formula.max_row + 1):
        cell = ws_formula.cell(row=row, column=16)

        if cell.value is not None:
            print(
                f"P{row}: "
                f"Style ID={cell.style_id}, "
                f"Number Format={cell.number_format}, "
                f"Fill={cell.fill.fgColor.rgb}, "
                f"Border={cell.border.bottom.style}"
            )

print("\nInspection completed!")
