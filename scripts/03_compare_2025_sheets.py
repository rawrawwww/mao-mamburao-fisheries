
from pathlib import Path
import pandas as pd

file_path = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")
output_dir = Path("data/interim")
output_dir.mkdir(parents=True, exist_ok=True)

sheet_a = "JANUARY 2025"
sheet_b = "JANUARY 2025 (2)"

# Read both worksheets without assuming headers
df_a = pd.read_excel(
    file_path,
    sheet_name=sheet_a,
    header=None
)

df_b = pd.read_excel(
    file_path,
    sheet_name=sheet_b,
    header=None
)

# Make both worksheets have the same dimensions
max_rows = max(len(df_a), len(df_b))
max_cols = max(df_a.shape[1], df_b.shape[1])

df_a = df_a.reindex(
    index=range(max_rows),
    columns=range(max_cols)
)

df_b = df_b.reindex(
    index=range(max_rows),
    columns=range(max_cols)
)

# Normalize blank cells for comparison
df_a = df_a.fillna("")
df_b = df_b.fillna("")

differences = []

for row in range(max_rows):
    for col in range(max_cols):

        value_a = df_a.iat[row, col]
        value_b = df_b.iat[row, col]

        if str(value_a).strip() != str(value_b).strip():

            differences.append({
                "excel_row": row + 1,
                "column_index": col + 1,
                "original_sheet_value": value_a,
                "second_sheet_value": value_b
            })

diff_df = pd.DataFrame(differences)

# Save comparison report
output_file = output_dir / "january_2025_comparison.csv"

diff_df.to_csv(output_file, index=False)

print("\n========== WORKSHEET COMPARISON ==========")

print(f"Original rows: {len(df_a)}")
print(f"Second rows: {len(df_b)}")

print(f"Original columns: {df_a.shape[1]}")
print(f"Second columns: {df_b.shape[1]}")

print(f"Total differing cells: {len(diff_df)}")

if not diff_df.empty:
    print("\nFirst 30 differences:")
    print(diff_df.head(30).to_string(index=False))
else:
    print("\nBoth worksheets are identical.")

print(f"\nComparison saved to: {output_file}")
