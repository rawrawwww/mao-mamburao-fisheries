
from pathlib import Path
import pandas as pd

RAW = Path("data/raw")
INTERIM = Path("data/interim")

INTERIM.mkdir(parents=True, exist_ok=True)

KEYWORDS = [
    "operator", "name", "barangay", "homeport", "home port",
    "motorized", "shipment", "date", "fisherman",
    "gear", "fishing", "days", "species", "production",
    "volume", "quantity", "market", "destination",
    "fee", "tuna", "catch"
]

candidate_rows = []
preview_lines = []

workbooks = sorted(
    file for file in RAW.glob("*.xlsx")
    if not file.name.startswith("~$")
)

print("\n" + "=" * 75)
print("FISHERIES WORKBOOK SCHEMA INSPECTION")
print("=" * 75)

for workbook_path in workbooks:

    print(f"\nWORKBOOK: {workbook_path.name}")

    preview_lines.append("\n" + "=" * 85)
    preview_lines.append(f"WORKBOOK: {workbook_path.name}")
    preview_lines.append("=" * 85)

    try:
        excel = pd.ExcelFile(workbook_path)

    except Exception as error:
        print(f"Could not open workbook: {error}")
        continue

    for sheet_name in excel.sheet_names:

        try:
            # Read the complete sheet to obtain its dimensions.
            full_df = pd.read_excel(
                workbook_path,
                sheet_name=sheet_name,
                header=None,
                dtype=object
            )

            # Read only the first 15 rows for layout inspection.
            preview_df = full_df.head(15)

            print(
                f"\n  SHEET: {sheet_name} "
                f"({full_df.shape[0]} rows x {full_df.shape[1]} columns)"
            )

            preview_lines.append(
                f"\nSHEET: {sheet_name} | "
                f"{full_df.shape[0]} rows x {full_df.shape[1]} columns"
            )

            # Score each row based on recognizable header keywords.
            for row_index, row in preview_df.iterrows():

                values = [
                    str(value).strip()
                    for value in row.tolist()
                    if pd.notna(value) and str(value).strip()
                ]

                row_text = " | ".join(values).lower()

                matched = [
                    keyword for keyword in KEYWORDS
                    if keyword in row_text
                ]

                if len(matched) >= 2:
                    candidate_rows.append({
                        "source_file": workbook_path.name,
                        "source_sheet": sheet_name,
                        "row_number_excel": row_index + 1,
                        "matched_keywords": ", ".join(matched),
                        "row_content": " | ".join(values)
                    })

            # Preserve a readable preview of the first 15 rows.
            for row_index, row in preview_df.iterrows():

                values = []

                for value in row.tolist():
                    if pd.isna(value):
                        values.append("")
                    else:
                        values.append(str(value).replace("\n", " "))

                preview_lines.append(
                    f"Excel row {row_index + 1}: "
                    + " | ".join(values)
                )

        except Exception as error:

            preview_lines.append(
                f"ERROR reading sheet {sheet_name}: {error}"
            )

            print(f"  Error reading sheet: {error}")

# Export candidate header rows.
candidates_df = pd.DataFrame(candidate_rows)

candidates_file = (
    INTERIM / "workbook_header_candidates.csv"
)

candidates_df.to_csv(
    candidates_file,
    index=False,
    encoding="utf-8-sig"
)

# Export worksheet previews.
preview_file = (
    INTERIM / "workbook_schema_previews.txt"
)

with open(preview_file, "w", encoding="utf-8") as file:
    file.write("\n".join(preview_lines))

print("\n" + "=" * 75)
print("INSPECTION COMPLETED")
print("=" * 75)

print(f"Workbooks inspected: {len(workbooks)}")
print(f"Header candidate rows: {len(candidates_df)}")

print("\nOUTPUT FILES")
print(candidates_file)
print(preview_file)

print("\nNo original workbook was modified.")
