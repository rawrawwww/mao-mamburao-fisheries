
from pathlib import Path
from openpyxl import load_workbook

file_path = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")
wb = load_workbook(file_path, data_only=True)

ws = wb["JANUARY 2025"]

# Rows identified as having production but no operator.
target_rows = [
    16, 28, 35, 39, 54, 63, 67, 75,
    80, 87, 125, 131, 142, 171, 190
]

# Also inspect the row containing two production values.
target_rows.append(77)

output_path = Path("data/interim/january_2025_continuation_inspection.txt")
output_path.parent.mkdir(parents=True, exist_ok=True)

with output_path.open("w", encoding="utf-8") as file:

    for target in sorted(target_rows):
        file.write("\n" + "=" * 100 + "\n")
        file.write(f"TARGET EXCEL ROW: {target}\n")
        file.write("=" * 100 + "\n")

        # Show two rows before and after the target.
        start = max(7, target - 2)
        end = min(ws.max_row, target + 2)

        for row in range(start, end + 1):
            file.write(f"\nEXCEL ROW {row}\n")

            for col in range(1, 16):
                cell = ws.cell(row=row, column=col)
                value = cell.value

                if value is not None:
                    file.write(
                        f"{cell.coordinate} = {value!r} "
                        f"[style_id={cell.style_id}]\n"
                    )

print("Continuation-row inspection completed.")
print(f"Output: {output_path}")
