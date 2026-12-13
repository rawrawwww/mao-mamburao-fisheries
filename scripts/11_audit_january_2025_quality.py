
from pathlib import Path
import pandas as pd

BASE = Path("data/interim")

trips = pd.read_csv(BASE / "january_2025_fishing_trips.csv")
catch = pd.read_csv(BASE / "january_2025_catch_items.csv")

exceptions = []

def add_issue(record_type, source_row, field, value, issue):
    exceptions.append({
        "record_type": record_type,
        "source_excel_row": source_row,
        "field": field,
        "raw_value": value,
        "issue": issue
    })

# =========================================================
# 1. DATE AUDIT
# =========================================================

trips["shipment_date_parsed"] = pd.to_datetime(
    trips["shipment_date_raw"],
    errors="coerce"
)

for _, row in trips.iterrows():

    raw_date = row["shipment_date_raw"]
    parsed_date = row["shipment_date_parsed"]

    if pd.isna(raw_date):
        add_issue(
            "FISHING_TRIP",
            row["source_excel_row"],
            "shipment_date_raw",
            raw_date,
            "MISSING_SHIPMENT_DATE"
        )

    elif pd.isna(parsed_date):
        add_issue(
            "FISHING_TRIP",
            row["source_excel_row"],
            "shipment_date_raw",
            raw_date,
            "INVALID_OR_UNRECOGNIZED_DATE"
        )

    elif parsed_date.month != 1 or parsed_date.year != 2025:
        add_issue(
            "FISHING_TRIP",
            row["source_excel_row"],
            "shipment_date_raw",
            raw_date,
            "OUTSIDE_JANUARY_2025"
        )

# =========================================================
# 2. MISSING TRIP METADATA
# =========================================================

metadata_fields = [
    "operator_name_raw",
    "barangay_raw",
    "home_port_raw",
    "motorized_raw",
    "shipment_date_raw",
    "fisherman_count_raw",
    "fishing_gear_raw",
    "fishing_days_raw",
    "market_destination_raw"
]

for field in metadata_fields:

    for _, row in trips.iterrows():

        value = row[field]

        if pd.isna(value) or str(value).strip() == "":
            add_issue(
                "FISHING_TRIP",
                row["source_excel_row"],
                field,
                value,
                "MISSING_METADATA"
            )

# =========================================================
# 3. SPECIES AND PRODUCTION AUDIT
# =========================================================

catch["production_numeric"] = pd.to_numeric(
    catch["production_kg_raw"],
    errors="coerce"
)

for _, row in catch.iterrows():

    species = row["species_name_raw"]
    production = row["production_kg_raw"]

    if pd.isna(species) or str(species).strip() == "":
        add_issue(
            "CATCH_ITEM",
            row["source_excel_row"],
            "species_name_raw",
            species,
            "MISSING_SPECIES_NAME"
        )

    if pd.isna(production):
        add_issue(
            "CATCH_ITEM",
            row["source_excel_row"],
            "production_kg_raw",
            production,
            "MISSING_PRODUCTION_VALUE"
        )

    elif pd.isna(row["production_numeric"]):
        add_issue(
            "CATCH_ITEM",
            row["source_excel_row"],
            "production_kg_raw",
            production,
            "NON_NUMERIC_PRODUCTION_VALUE"
        )

    elif row["production_numeric"] < 0:
        add_issue(
            "CATCH_ITEM",
            row["source_excel_row"],
            "production_kg_raw",
            production,
            "NEGATIVE_PRODUCTION_VALUE"
        )

# =========================================================
# 4. FEE AUDIT
# =========================================================

for _, row in catch.iterrows():

    fee = row["fee_required_raw"]

    if pd.isna(fee):
        add_issue(
            "CATCH_ITEM",
            row["source_excel_row"],
            "fee_required_raw",
            fee,
            "MISSING_FEE_VALUE"
        )

    elif "/" in str(fee):
        add_issue(
            "CATCH_ITEM",
            row["source_excel_row"],
            "fee_required_raw",
            fee,
            "COMBINED_FEE_VALUE_REQUIRES_INTERPRETATION"
        )

    elif pd.isna(pd.to_numeric(fee, errors="coerce")):
        add_issue(
            "CATCH_ITEM",
            row["source_excel_row"],
            "fee_required_raw",
            fee,
            "NON_NUMERIC_FEE_VALUE"
        )

# =========================================================
# 5. SPECIES FREQUENCY
# =========================================================

species_frequency = (
    catch.groupby(
        ["species_group", "species_name_raw"],
        dropna=False
    )
    .agg(
        catch_item_count=("species_name_raw", "size"),
        total_production_kg=("production_numeric", "sum")
    )
    .reset_index()
    .sort_values(
        ["species_group", "catch_item_count"],
        ascending=[True, False]
    )
)

# =========================================================
# 6. DATE SUMMARY
# =========================================================

valid_dates = trips["shipment_date_parsed"].dropna()

date_summary = {
    "valid_date_count": len(valid_dates),
    "invalid_date_count": trips["shipment_date_parsed"].isna().sum(),
    "earliest_shipment_date": (
        valid_dates.min() if len(valid_dates) else None
    ),
    "latest_shipment_date": (
        valid_dates.max() if len(valid_dates) else None
    ),
    "january_2025_count": (
        (valid_dates.dt.year == 2025) &
        (valid_dates.dt.month == 1)
    ).sum()
}

# =========================================================
# 7. EXPORT AUDIT FILES
# =========================================================

exceptions_df = pd.DataFrame(exceptions)

exceptions_file = BASE / "january_2025_quality_exceptions.csv"
species_file = BASE / "january_2025_species_frequency.csv"
summary_file = BASE / "january_2025_quality_summary.txt"

exceptions_df.to_csv(
    exceptions_file,
    index=False,
    encoding="utf-8-sig"
)

species_frequency.to_csv(
    species_file,
    index=False,
    encoding="utf-8-sig"
)

with open(summary_file, "w", encoding="utf-8") as file:

    file.write("JANUARY 2025 DATA QUALITY AUDIT\n")
    file.write("=" * 55 + "\n\n")

    file.write(f"Fishing trips: {len(trips)}\n")
    file.write(f"Catch items: {len(catch)}\n")
    file.write(f"Total flagged issues: {len(exceptions_df)}\n\n")

    file.write("DATE SUMMARY\n")
    file.write("-" * 55 + "\n")

    for key, value in date_summary.items():
        file.write(f"{key}: {value}\n")

    file.write("\nISSUES BY CATEGORY\n")
    file.write("-" * 55 + "\n")

    if not exceptions_df.empty:
        file.write(
            exceptions_df["issue"]
            .value_counts()
            .to_string()
        )
    else:
        file.write("No issues detected.\n")

    file.write("\n\nSPECIES FREQUENCY\n")
    file.write("-" * 55 + "\n")
    file.write(species_frequency.to_string(index=False))

# =========================================================
# 8. TERMINAL SUMMARY
# =========================================================

print("\n" + "=" * 60)
print("JANUARY 2025 DATA QUALITY AUDIT")
print("=" * 60)

print(f"Fishing trips: {len(trips)}")
print(f"Catch items: {len(catch)}")
print(f"Total flagged issues: {len(exceptions_df)}")

print("\nDATE SUMMARY")

for key, value in date_summary.items():
    print(f"{key}: {value}")

print("\nISSUES BY CATEGORY")

if not exceptions_df.empty:
    print(exceptions_df["issue"].value_counts().to_string())
else:
    print("No issues detected.")

print("\nSPECIES FREQUENCY")
print(species_frequency.to_string(index=False))

print("\nOUTPUT FILES")
print(exceptions_file)
print(species_file)
print(summary_file)

print("\nQuality audit completed.")
