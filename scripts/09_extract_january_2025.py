
from pathlib import Path
from openpyxl import load_workbook
import pandas as pd

# =========================================================
# CONFIGURATION
# =========================================================

FILE_PATH = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")
SHEET_NAME = "JANUARY 2025 (2)"

OUTPUT_DIR = Path("data/interim")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# =========================================================
# LOAD SOURCE WORKSHEET
# =========================================================

wb = load_workbook(FILE_PATH, data_only=True)
ws = wb[SHEET_NAME]

fishing_trips = []
catch_items = []

current_trip_id = None
current_parent_row = None

# =========================================================
# EXTRACT ROWS
# =========================================================

for row in range(7, 198):

    record_no = ws[f"A{row}"].value
    operator = ws[f"B{row}"].value

    # Skip the worksheet's total row.
    if str(operator).strip().upper() == "TOTAL":
        continue

    # A populated operator identifies a new fishing-trip record.
    if operator is not None and str(operator).strip():

        current_trip_id = f"JAN2025-ROW-{row}"
        current_parent_row = row

        fishing_trips.append({
            "trip_id": current_trip_id,
            "source_file": FILE_PATH.name,
            "source_sheet": SHEET_NAME,
            "source_excel_row": row,
            "record_no": record_no,
            "operator_name_raw": operator,
            "barangay_raw": ws[f"C{row}"].value,
            "home_port_raw": ws[f"D{row}"].value,
            "motorized_raw": ws[f"E{row}"].value,
            "shipment_date_raw": ws[f"F{row}"].value,
            "fisherman_count_raw": ws[f"G{row}"].value,
            "fishing_gear_raw": ws[f"H{row}"].value,
            "fishing_days_raw": ws[f"I{row}"].value,
            "market_destination_raw": ws[f"O{row}"].value,
        })

    # Identify species and production values.
    species_entries = [
        {
            "species": ws[f"J{row}"].value,
            "production": ws[f"K{row}"].value,
            "species_group": "TUNA"
        },
        {
            "species": ws[f"L{row}"].value,
            "production": ws[f"M{row}"].value,
            "species_group": "OTHER_SPECIES"
        }
    ]

    for entry in species_entries:

        species = entry["species"]
        production = entry["production"]

        # Ignore completely empty species entries.
        if species is None and production is None:
            continue

        # Determine whether this is a parent-row entry
        # or a continuation-row entry.
        if current_trip_id is None:
            trip_id = None
            parent_row = None
            entry_type = "UNASSIGNED"
        elif current_parent_row == row:
            trip_id = current_trip_id
            parent_row = row
            entry_type = "SAME_ROW"
        else:
            trip_id = current_trip_id
            parent_row = current_parent_row
            entry_type = "CONTINUATION_ROW"

        catch_items.append({
            "trip_id": trip_id,
            "source_file": FILE_PATH.name,
            "source_sheet": SHEET_NAME,
            "source_excel_row": row,
            "parent_excel_row": parent_row,
            "entry_type": entry_type,
            "species_group": entry["species_group"],
            "species_name_raw": species,
            "production_kg_raw": production,
            "fee_required_raw": ws[f"N{row}"].value,
            "validation_status": (
                "UNASSIGNED" if trip_id is None
                else "FOR_REVIEW"
            )
        })

# =========================================================
# CREATE DATAFRAMES
# =========================================================

trips_df = pd.DataFrame(fishing_trips)
catch_df = pd.DataFrame(catch_items)

# =========================================================
# EXPORT CSV FILES
# =========================================================

trips_file = OUTPUT_DIR / "january_2025_fishing_trips.csv"
catch_file = OUTPUT_DIR / "january_2025_catch_items.csv"

trips_df.to_csv(
    trips_file,
    index=False,
    encoding="utf-8-sig"
)

catch_df.to_csv(
    catch_file,
    index=False,
    encoding="utf-8-sig"
)

# =========================================================
# EXTRACTION SUMMARY
# =========================================================

print("\n" + "=" * 60)
print("JANUARY 2025 NORMALIZED EXTRACTION")
print("=" * 60)

print(f"Source worksheet: {SHEET_NAME}")
print(f"Fishing-trip records: {len(trips_df)}")
print(f"Catch-item records: {len(catch_df)}")

print("\nENTRY TYPE SUMMARY")
print(catch_df["entry_type"].value_counts(dropna=False))

print("\nSPECIES GROUP SUMMARY")
print(catch_df["species_group"].value_counts(dropna=False))

print("\nPRODUCTION TOTALS BY SPECIES GROUP")

for group in ["TUNA", "OTHER_SPECIES"]:

    values = pd.to_numeric(
        catch_df.loc[
            catch_df["species_group"] == group,
            "production_kg_raw"
        ],
        errors="coerce"
    )

    print(f"{group}: {values.sum():,.2f} kg")

print("\nUNASSIGNED CATCH ITEMS")
print(
    catch_df[
        catch_df["validation_status"] == "UNASSIGNED"
    ].to_string(index=False)
)

print("\nOUTPUT FILES")
print(trips_file)
print(catch_file)

print("\nExtraction completed.")
