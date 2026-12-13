
from pathlib import Path
from openpyxl import load_workbook

# Original workbook
FILE = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")

SHEET_A = "JANUARY 2025"
SHEET_B = "JANUARY 2025 (2)"

OUTPUT = Path(
    "data/interim/january_2025_sheet_comparison.txt"
)

if not FILE.exists():
    raise FileNotFoundError(f"Workbook not found: {FILE}")

# Read formulas and values without modifying the workbook.
wb = load_workbook(FILE, data_only=False, read_only=False)

if SHEET_A not in wb.sheetnames or SHEET_B not in wb.sheetnames:
    raise ValueError(
        f"Required worksheets not found. Available: {wb.sheetnames}"
    )

ws1 = wb[SHEET_A]
ws2 = wb[SHEET_B]

OUTPUT.parent.mkdir(parents=True, exist_ok=True)

differences = []
summary = []

summary.append("=" * 90)
summary.append("JANUARY 2025 WORKSHEET COMPARISON")
summary.append("=" * 90)

summary.append(f"Workbook: {FILE}")
summary.append(f"Worksheet A: {SHEET_A}")
summary.append(f"Worksheet B: {SHEET_B}")

summary.append("\nWORKSHEET DIMENSIONS")
summary.append(f"{SHEET_A}: {ws1.max_row} rows x {ws1.max_column} columns")
summary.append(f"{SHEET_B}: {ws2.max_row} rows x {ws2.max_column} columns")

summary.append("\nMERGED CELL COMPARISON")

merged1 = set(str(r) for r in ws1.merged_cells.ranges)
merged2 = set(str(r) for r in ws2.merged_cells.ranges)

summary.append(f"Sheet A merged ranges: {len(merged1)}")
summary.append(f"Sheet B merged ranges: {len(merged2)}")

summary.append(f"Only in A: {sorted(merged1 - merged2)}")
summary.append(f"Only in B: {sorted(merged2 - merged1)}")

# Compare every cell, including formulas and blank cells.
max_row = max(ws1.max_row, ws2.max_row)
max_col = max(ws1.max_column, ws2.max_column)

for row in range(1, max_row + 1):
    for col in range(1, max_col + 1):

        cell1 = ws1.cell(row, col)
        cell2 = ws2.cell(row, col)

        value1 = cell1.value
        value2 = cell2.value

        if value1 != value2:
            differences.append({
                "cell": cell1.coordinate,
                "sheet_a": value1,
                "sheet_b": value2,
            })

summary.append("\nCELL VALUE COMPARISON")
summary.append(f"Total differing cells: {len(differences)}")

if differences:
    for item in differences:
        summary.append("-" * 80)
        summary.append(f"CELL: {item['cell']}")
        summary.append(f"  {SHEET_A}: {item['sheet_a']!r}")
        summary.append(f"  {SHEET_B}: {item['sheet_b']!r}")
else:
    summary.append("All cell values and formulas are identical.")

# Compare row-by-row content.
summary.append("\nROW-BY-ROW COMPARISON")

for row in range(1, max_row + 1):
    row_a = tuple(
        ws1.cell(row, col).value
        for col in range(1, max_col + 1)
    )
    row_b = tuple(
        ws2.cell(row, col).value
        for col in range(1, max_col + 1)
    )

    if row_a != row_b:
        summary.append(
            f"Row {row}: DIFFERENT"
        )

# Final assessment
summary.append("\nFINAL ASSESSMENT")

if not differences and merged1 == merged2:
    summary.append(
        "RESULT: Worksheets are identical in cell values, "
        "formulas, and merged-cell ranges."
    )
else:
    summary.append(
        "RESULT: Worksheets contain differences. "
        "Review all reported cells before selecting an authoritative sheet."
    )

with OUTPUT.open("w", encoding="utf-8") as f:
    f.write("\n".join(summary))

print("\n".join(summary[:20]))
print("\nComparison completed.")
print(f"Full report: {OUTPUT}")

wb.close()
