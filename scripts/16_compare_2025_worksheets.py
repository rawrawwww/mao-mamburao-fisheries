
from pathlib import Path
from collections import Counter
import pandas as pd
import numpy as np

RAW_FILE = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")
OUT = Path("data/interim")
OUT.mkdir(parents=True, exist_ok=True)

PAIRS = [
    ("JANUARY 2025", "JANUARY 2025 (2)"),
    ("FEBRUARY 2025", "FEBRUARY 2025 (2)"),
    ("MARCH 2025", "MARCH 2025 (2)"),
    ("APRIL 2025 (2)", "APRIL BPLO"),
    ("MAY 2025", "MAY BPLO"),
    ("june 2025", "JUNE BPLO 2"),
    ("june 2025", "JUNE BPLO"),
    ("JULY 2025", "JULY BPLO"),
    ("AUGUST 2025", "AUG BPLO"),
    ("SEPTEMBER 2025", "SEP BPLO"),
    ("OCTOBER 2025", "OCTOBER BPLO"),
    ("NOVEMBER 2025", "NOVEMBER BPLO"),
    ("NOVEMBER 2025", "NOVEMBER 2025 (2)"),
    ("DECEMBER", "DECEMBER BPLO"),
]

def clean_value(value):
    if pd.isna(value):
        return ""
    if isinstance(value, pd.Timestamp):
        return value.isoformat()
    return str(value).strip()

def load_sheet(sheet_name):
    return pd.read_excel(
        RAW_FILE,
        sheet_name=sheet_name,
        header=None,
        dtype=object
    )

def row_signatures(df, start_row=6, max_columns=16):
    signatures = []

    for _, row in df.iloc[start_row:, :max_columns].iterrows():

        values = [clean_value(v) for v in row.tolist()]

        # Ignore column A (sequence number) for content comparison.
        values = values[1:]

        if not any(values):
            continue

        signatures.append(tuple(values))

    return Counter(signatures)

results = []

print("\n" + "=" * 75)
print("2025 WORKSHEET CONTENT COMPARISON")
print("=" * 75)

for sheet_a, sheet_b in PAIRS:

    try:
        a = load_sheet(sheet_a)
        b = load_sheet(sheet_b)

    except Exception as error:
        print(f"\nERROR: {sheet_a} / {sheet_b}: {error}")
        continue

    sig_a = row_signatures(a)
    sig_b = row_signatures(b)

    common = sig_a & sig_b
    only_a = sig_a - sig_b
    only_b = sig_b - sig_a

    total_a = sum(sig_a.values())
    total_b = sum(sig_b.values())
    matched = sum(common.values())

    denominator = max(total_a, total_b, 1)
    similarity = matched / denominator * 100

    if total_a == total_b and sig_a == sig_b:
        status = "IDENTICAL_CONTENT"
    elif matched > 0:
        status = "PARTIAL_OVERLAP"
    else:
        status = "NO_MATCHING_RECORDS"

    result = {
        "sheet_a": sheet_a,
        "sheet_b": sheet_b,
        "rows_a": len(a),
        "rows_b": len(b),
        "records_a": total_a,
        "records_b": total_b,
        "matching_records": matched,
        "only_in_a": sum(only_a.values()),
        "only_in_b": sum(only_b.values()),
        "similarity_percent": round(similarity, 2),
        "comparison_status": status
    }

    results.append(result)

    print(f"\n{sheet_a}  VS  {sheet_b}")
    print("-" * 75)
    print(f"Records in A:       {total_a}")
    print(f"Records in B:       {total_b}")
    print(f"Matching records:   {matched}")
    print(f"Only in A:          {sum(only_a.values())}")
    print(f"Only in B:          {sum(only_b.values())}")
    print(f"Similarity:         {similarity:.2f}%")
    print(f"Status:             {status}")

results_df = pd.DataFrame(results)

output = OUT / "2025_worksheet_comparison_summary.csv"

results_df.to_csv(
    output,
    index=False,
    encoding="utf-8-sig"
)

print("\n" + "=" * 75)
print("COMPARISON COMPLETED")
print("=" * 75)

print("\nOUTPUT FILE")
print(output)

print("\nNo original workbook was modified.")
