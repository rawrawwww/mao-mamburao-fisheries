
from pathlib import Path
import pandas as pd

BASE = Path("data/interim")

trips = pd.read_csv(
    BASE / "january_2025_fishing_trips.csv",
    dtype=str,
    keep_default_na=False
)

date_col = "shipment_date_raw"

# Preserve the exact raw values and count their occurrences.
date_counts = (
    trips[date_col]
    .value_counts(dropna=False)
    .rename_axis("raw_date_value")
    .reset_index(name="record_count")
)

# Try mixed-format parsing without changing the original values.
try:
    parsed_dates = pd.to_datetime(
        trips[date_col].replace("", pd.NA),
        format="mixed",
        errors="coerce"
    )
except (TypeError, ValueError):
    parsed_dates = trips[date_col].replace(
        "", pd.NA
    ).apply(
        lambda value: pd.to_datetime(value, errors="coerce")
    )

date_counts["parsed_date"] = date_counts["raw_date_value"].apply(
    lambda value: (
        pd.to_datetime(value, format="mixed", errors="coerce")
        if value.strip() else pd.NaT
    )
)

# Export every raw value and its frequency.
date_counts.to_csv(
    BASE / "january_2025_date_value_inventory.csv",
    index=False,
    encoding="utf-8-sig"
)

# Export records that still cannot be interpreted.
invalid_records = trips.loc[
    parsed_dates.isna(),
    ["source_excel_row", "shipment_date_raw", "operator_name_raw"]
].copy()

invalid_records.to_csv(
    BASE / "january_2025_unparsed_dates.csv",
    index=False,
    encoding="utf-8-sig"
)

print("\n" + "=" * 65)
print("JANUARY 2025 RAW DATE INSPECTION")
print("=" * 65)

print(f"Total trip records: {len(trips)}")
print(f"Recognized dates: {parsed_dates.notna().sum()}")
print(f"Unrecognized dates: {parsed_dates.isna().sum()}")

print("\n--- Raw date values and frequencies ---")
print(date_counts.to_string(index=False))

print("\n--- Records still unrecognized ---")
print(invalid_records.to_string(index=False))

print("\nOUTPUT FILES")
print(BASE / "january_2025_date_value_inventory.csv")
print(BASE / "january_2025_unparsed_dates.csv")
