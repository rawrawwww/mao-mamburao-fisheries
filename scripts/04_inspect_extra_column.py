
from pathlib import Path
from openpyxl import load_workbook

file_path = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")

workbook = load_workbook(file_path, data_only=False)

sheet_names = ["JANUARY 2025", "JANUARY 2025 (2)"]

for sheet_name in sheet_names:

    ws = workbook[sheet_name]

    print("\n" + "=" * 80)
    print(f"WORKSHEET: {sheet_name}")
    print("=" * 80)

    print("\nHEADER AND TITLE ROWS:")

    for row in range(1, 8):
        values = []

        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)

            if cell.value is not None:
                values.append(f"{cell.coordinate} = {cell.value}")

        print(f"Row {row}: {' | '.join(values)}")

    print("\nCOLUMN P VALUES:")

    for row in range(1, 205):
        value = ws.cell(row=row, column=16).value

        if value is not None:
            print(f"Row {row}: {value}")

    print("\nMERGED CELLS INVOLVING COLUMN P:")

    for merged_range in ws.merged_cells.ranges:
        if "P" in str(merged_range):
            print(merged_range)

print("\nInspection completed!")
