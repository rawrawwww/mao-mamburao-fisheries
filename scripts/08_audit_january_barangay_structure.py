
import csv
from pathlib import Path
from openpyxl import load_workbook

# --------------------------------------------------
# SOURCE WORKBOOK
# --------------------------------------------------

file_path = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")
sheet_name = "JANUARY 2025 (2)"

output_dir = Path("data/interim")
output_dir.mkdir(parents=True, exist_ok=True)

output_file = output_dir / "january_2025_barangay_audit.csv"

# Load original workbook without changing it
wb = load_workbook(file_path, data_only=False)
ws = wb[sheet_name]

# --------------------------------------------------
# TRACK BARANGAY INFORMATION
# --------------------------------------------------

previous_barangay = None
previous_barangay_row = None

audit_rows = []

counts = {
    "rows_with_data": 0,
    "explicit_barangay": 0,
    "blank_barangay_with_operator": 0,
    "blank_barangay_without_operator": 0,
    "possible_continuation_rows": 0,
}

for row_num in range(7, ws.max_row + 1):

    values = {
        ws.cell(row=row_num, column=col).column_letter:
        ws.cell(row=row_num, column=col).value
        for col in range(1, 16)
    }

    # Skip completely empty rows
    if all(value is None for value in values.values()):
        continue

    counts["rows_with_data"] += 1

    operator = values["B"]
    barangay = values["C"]

    # Identify whether the row contains species/production data.
    # J, K, L, and M are retained separately because the
    # worksheet uses grouped production/species columns.
    has_production_data = any(
        values[col] is not None
        for col in ["J", "K", "L", "M"]
    )

    # Record the preceding explicit barangay BEFORE updating it.
    preceding_barangay = previous_barangay
    preceding_barangay_row = previous_barangay_row

    if barangay is not None and str(barangay).strip():
        barangay_status = "EXPLICIT BARANGAY"
        counts["explicit_barangay"] += 1

        # Update the last explicitly recorded barangay.
        previous_barangay = barangay
        previous_barangay_row = row_num

    elif operator is not None and str(operator).strip():
        barangay_status = "BLANK BARANGAY - OPERATOR PRESENT"
        counts["blank_barangay_with_operator"] += 1

    elif has_production_data:
        barangay_status = "POSSIBLE CONTINUATION ROW"
        counts["blank_barangay_without_operator"] += 1
        counts["possible_continuation_rows"] += 1

    else:
        barangay_status = "OTHER / INCOMPLETE ROW"

    audit_rows.append({
        "excel_row": row_num,
        "barangay_status": barangay_status,
        "explicit_barangay": barangay,
        "preceding_explicit_barangay": preceding_barangay,
        "preceding_barangay_excel_row": preceding_barangay_row,
        "operator": operator,
        "record_number": values["A"],
        "shipment_date": values["F"],
        "production_J": values["J"],
        "tuna_K": values["K"],
        "other_species_L": values["L"],
        "other_production_M": values["M"],
        "fee_required_N": values["N"],
        "market_destination_O": values["O"],
        **{
            f"raw_{col}": value
            for col, value in values.items()
        }
    })

# --------------------------------------------------
# SAVE AUDIT CSV
# --------------------------------------------------

if audit_rows:
    fieldnames = list(audit_rows[0].keys())

    with open(output_file, "w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(audit_rows)

# --------------------------------------------------
# INSPECT MERGED CELLS IN COLUMN C
# --------------------------------------------------

print("\n" + "=" * 85)
print("MERGED CELLS INVOLVING BARANGAY COLUMN C")
print("=" * 85)

merged_found = False

for merged_range in ws.merged_cells.ranges:
    if any(
        ws.cell(row=row, column=3).coordinate in merged_range
        for row in range(1, ws.max_row + 1)
    ):
        print(merged_range)
        merged_found = True

if not merged_found:
    print("No merged ranges involving column C were found.")

# --------------------------------------------------
# SUMMARY
# --------------------------------------------------

print("\n" + "=" * 85)
print("JANUARY 2025 BARANGAY STRUCTURE AUDIT")
print("=" * 85)

for label, count in counts.items():
    print(f"{label.replace('_', ' ').title()}: {count}")

print("\nOUTPUT FILE:")
print(output_file)

print("\nAUDIT COMPLETED.")
print("No original worksheet values were modified.")
