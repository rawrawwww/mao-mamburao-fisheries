
from pathlib import Path
import pandas as pd

BASE = Path("data/interim")

trips = pd.read_csv(
    BASE / "january_2025_fishing_trips.csv",
    dtype=str,
    keep_default_na=False
)

catch = pd.read_csv(
    BASE / "january_2025_catch_items.csv",
    dtype=str,
    keep_default_na=False
)

# Parse shipment dates while preserving the original raw values.
trips["shipment_date_parsed"] = pd.to_datetime(
    trips["shipment_date_raw"].replace("", pd.NA),
    format="mixed",
    errors="coerce"
)

# Flag suspicious years rather than correcting them.
trips["date_status"] = "VALID_DATE"

trips.loc[
    trips["shipment_date_parsed"].isna(),
    "date_status"
] = "UNPARSED_DATE"

trips.loc[
    trips["shipment_date_parsed"].notna() &
    (trips["shipment_date_parsed"].dt.year < 1900),
    "date_status"
] = "SUSPICIOUS_YEAR"

# Create a monthly key only for plausible dates.
trips["year_month"] = pd.NA

valid_mask = trips["date_status"] == "VALID_DATE"

trips.loc[valid_mask, "year_month"] = (
    trips.loc[valid_mask, "shipment_date_parsed"]
    .dt.to_period("M")
    .astype(str)
)

# Convert catch production to numeric.
catch["production_numeric"] = pd.to_numeric(
    catch["production_kg_raw"],
    errors="coerce"
)

# Link catch items to their fishing trips.
merged = catch.merge(
    trips[
        [
            "trip_id",
            "source_excel_row",
            "operator_name_raw",
            "shipment_date_raw",
            "shipment_date_parsed",
            "date_status",
            "year_month"
        ]
    ],
    on="trip_id",
    how="left",
    suffixes=("_catch", "_trip"),
    validate="many_to_one"
)

# Separate records with usable shipment dates.
dated = merged[merged["date_status"] == "VALID_DATE"].copy()

# Summarize production by month and species group.
monthly = (
    dated.groupby(
        ["year_month", "species_group"],
        dropna=False
    )
    .agg(
        catch_item_count=("production_numeric", "count"),
        production_kg=("production_numeric", "sum"),
        fishing_trip_count=("trip_id", "nunique")
    )
    .reset_index()
)

monthly.to_csv(
    BASE / "january_2025_monthly_production.csv",
    index=False,
    encoding="utf-8-sig"
)

# Create a separate summary with one row per month.
monthly_pivot = monthly.pivot_table(
    index="year_month",
    columns="species_group",
    values="production_kg",
    aggfunc="sum",
    fill_value=0
).reset_index()

monthly_pivot["combined_production_kg"] = (
    monthly_pivot.get("TUNA", 0) +
    monthly_pivot.get("OTHER_SPECIES", 0)
)

monthly_pivot.to_csv(
    BASE / "january_2025_monthly_production_summary.csv",
    index=False,
    encoding="utf-8-sig"
)

# Keep suspicious-date catch items for separate review.
suspicious = merged[
    merged["date_status"] == "SUSPICIOUS_YEAR"
].copy()

suspicious.to_csv(
    BASE / "january_2025_suspicious_date_catch_items.csv",
    index=False,
    encoding="utf-8-sig"
)

print("\n" + "=" * 65)
print("MONTHLY PRODUCTION ANALYSIS")
print("=" * 65)

print("\n--- Monthly production by species group ---")
print(monthly.to_string(index=False))

print("\n--- Combined monthly production ---")
print(monthly_pivot.to_string(index=False))

print("\n--- Suspicious-date catch items ---")
print(
    suspicious[
        [
            "source_excel_row_catch",
            "operator_name_raw",
            "shipment_date_raw",
            "species_group",
            "species_name_raw",
            "production_numeric"
        ]
    ].to_string(index=False)
)

print("\nOUTPUT FILES")
print(BASE / "january_2025_monthly_production.csv")
print(BASE / "january_2025_monthly_production_summary.csv")
print(BASE / "january_2025_suspicious_date_catch_items.csv")

print("\nMonthly production analysis completed.")
