
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook

BASE = Path("data/interim")
RAW_FILE = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")
SHEET = "JANUARY 2025 (2)"

trips = pd.read_csv(
    BASE / "january_2025_fishing_trips.csv",
    dtype=str,
    keep_default_na=False
)

# Parse the extracted date values.
dates = pd.to_datetime(
    trips["shipment_date_raw"].replace("", pd.NA),
    format="mixed",
    errors="coerce"
)

trips["parsed_date"] = dates

# Exclude suspicious year 0024 from the monthly distribution.
valid_dates = trips[
    trips["parsed_date"].notna() &
    (trips["parsed_date"].dt.year >= 1900)
].copy()

valid_dates["year_month"] = (
    valid_dates["parsed_date"].dt.to_period("M").astype(str)
)

monthly_summary = (
    valid_dates.groupby("year_month")
    .agg(
        fishing_trip_count=("source_excel_row", "count")
    )
    .reset_index()
)

# Identify suspicious dates.
suspicious = trips[
    trips["parsed_date"].notna() &
    (trips["parsed_date"].dt.year < 1900)
].copy()

# Inspect original Excel cells.
workbook = load_workbook(
    RAW_FILE,
    data_only=False
)

worksheet = workbook[SHEET]

source_checks = []

for _, row in suspicious.iterrows():

    excel_row = int(row["source_excel_row"])
    date_cell = worksheet[f"F{excel_row}"]
    operator_cell = worksheet[f"B{excel_row}"]

    source_checks.append({
        "excel_row": excel_row,
        "operator": operator_cell.value,
        "original_excel_value": date_cell.value,
        "excel_data_type": date_cell.data_type,
        "excel_number_format": date_cell.number_format,
        "extracted_raw_value": row["shipment_date_raw"]
    })

source_checks_df = pd.DataFrame(source_checks)

# Export reports.
monthly_summary.to_csv(
    BASE / "january_2025_monthly_date_distribution.csv",
    index=False,
    encoding="utf-8-sig"
)

source_checks_df.to_csv(
    BASE / "january_2025_suspicious_source_dates.csv",
    index=False,
    encoding="utf-8-sig"
)

print("\n" + "=" * 65)
print("SOURCE DATE VERIFICATION")
print("=" * 65)

print(f"Total extracted trips: {len(trips)}")
print(f"January 2025 records: {len(valid_dates[valid_dates['year_month'] == '2025-01'])}")
print(f"Suspicious year records: {len(suspicious)}")

print("\n--- Monthly date distribution ---")
print(monthly_summary.to_string(index=False))

print("\n--- Suspicious dates in original workbook ---")
print(source_checks_df.to_string(index=False))

print("\nOUTPUT FILES")
print(BASE / "january_2025_monthly_date_distribution.csv")
print(BASE / "january_2025_suspicious_source_dates.csv")
