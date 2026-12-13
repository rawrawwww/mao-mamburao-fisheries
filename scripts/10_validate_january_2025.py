
from pathlib import Path
import pandas as pd

BASE = Path("data/interim")

trips = pd.read_csv(
    BASE / "january_2025_fishing_trips.csv"
)

catch = pd.read_csv(
    BASE / "january_2025_catch_items.csv"
)

print("\n" + "=" * 65)
print("JANUARY 2025 EXTRACTION VALIDATION")
print("=" * 65)

print(f"\nFishing trips: {len(trips)}")
print(f"Catch items:   {len(catch)}")

print("\n--- Catch entry types ---")
print(catch["entry_type"].value_counts(dropna=False))

print("\n--- Species groups ---")
print(catch["species_group"].value_counts(dropna=False))

print("\n--- Production totals ---")

catch["production_numeric"] = pd.to_numeric(
    catch["production_kg_raw"],
    errors="coerce"
)

for group in ["TUNA", "OTHER_SPECIES"]:
    total = catch.loc[
        catch["species_group"] == group,
        "production_numeric"
    ].sum()

    print(f"{group}: {total:,.2f} kg")

print("\n--- Continuation entries ---")

continuations = catch[
    catch["entry_type"] == "CONTINUATION_ROW"
]

print(
    continuations[
        [
            "source_excel_row",
            "parent_excel_row",
            "species_name_raw",
            "production_kg_raw"
        ]
    ].to_string(index=False)
)

print("\n--- Unassigned entries ---")

unassigned = catch[
    catch["validation_status"] == "UNASSIGNED"
]

print(unassigned.to_string(index=False))

print("\n--- Missing trip references ---")
print(catch["trip_id"].isna().sum())

print("\n--- Duplicate source species entries ---")

duplicates = catch.duplicated(
    subset=[
        "source_excel_row",
        "species_group"
    ],
    keep=False
)

print(catch.loc[duplicates].to_string(index=False))

print("\n--- Worksheet reconciliation targets ---")
print("Tuna target:         38,930 kg")
print("Other species target: 79,565 kg")
print("Combined target:    118,495 kg")

print("\nValidation report completed.")
