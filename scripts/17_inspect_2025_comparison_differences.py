
from pathlib import Path
from collections import defaultdict, deque
import csv
from openpyxl import load_workbook

BASE_DIR = Path(__file__).resolve().parents[1]

WORKBOOK = (
    BASE_DIR / "data" / "raw" /
    "2025 MUNICIPAL FISHERIES.xlsx"
)

OUTPUT_DIR = BASE_DIR / "data" / "interim"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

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

DATA_START_ROW = 7
FIRST_DATA_COLUMN = 2  # B: ignore sequence number in A
LAST_DATA_COLUMN = 16  # P


def normalize_value(value):
    if value is None:
        return ""
    return str(value).strip()


def get_records(ws):
    records = []

    for excel_row in range(DATA_START_ROW, ws.max_row + 1):
        values = tuple(
            normalize_value(ws.cell(excel_row, col).value)
            for col in range(FIRST_DATA_COLUMN, LAST_DATA_COLUMN + 1)
        )

        if any(values):
            records.append({
                "excel_row": excel_row,
                "signature": values,
                "values": [
                    ws.cell(excel_row, col).value
                    for col in range(1, LAST_DATA_COLUMN + 1)
                ]
            })

    return records


def compare_records(records_a, records_b):
    # Keep original row positions for repeated records.
    available_b = defaultdict(deque)

    for record in records_b:
        available_b[record["signature"]].append(record)

    unmatched_a = []
    matched_count = 0

    for record in records_a:
        matches = available_b[record["signature"]]

        if matches:
            matches.popleft()
            matched_count += 1
        else:
            unmatched_a.append(record)

    unmatched_b = [
        record
        for queue in available_b.values()
        for record in queue
    ]

    return matched_count, unmatched_a, unmatched_b


wb = load_workbook(WORKBOOK, data_only=True, read_only=True)

unmatched_output = OUTPUT_DIR / "2025_unmatched_worksheet_records.csv"
preview_output = OUTPUT_DIR / "2025_zero_match_worksheet_previews.txt"

zero_match_sheets = set()
unmatched_rows = []

with open(preview_output, "w", encoding="utf-8") as preview:

    preview.write("=" * 90 + "\n")
    preview.write("2025 ZERO-MATCH WORKSHEET STRUCTURE INSPECTION\n")
    preview.write("=" * 90 + "\n")

    for sheet_a, sheet_b in PAIRS:
        ws_a = wb[sheet_a]
        ws_b = wb[sheet_b]

        records_a = get_records(ws_a)
        records_b = get_records(ws_b)

        matched, only_a, only_b = compare_records(
            records_a, records_b
        )

        if matched == 0:
            zero_match_sheets.update([sheet_a, sheet_b])

        print(
            f"{sheet_a} vs {sheet_b}: "
            f"{matched} matches, "
            f"{len(only_a)} only A, "
            f"{len(only_b)} only B"
        )

        for sheet_name, unmatched in [
            (sheet_a, only_a),
            (sheet_b, only_b)
        ]:
            for record in unmatched:
                unmatched_rows.append({
                    "comparison": f"{sheet_a} VS {sheet_b}",
                    "worksheet": sheet_name,
                    "excel_row": record["excel_row"],
                    "values": record["values"]
                })

    # Inspect worksheet dimensions and first 12 rows.
    for sheet_name in sorted(zero_match_sheets):
        ws = wb[sheet_name]

        preview.write("\n\n" + "=" * 90 + "\n")
        preview.write(f"WORKSHEET: {sheet_name}\n")
        preview.write(
            f"Dimensions: {ws.max_row} rows x {ws.max_column} columns\n"
        )
        preview.write("-" * 90 + "\n")

        for row_num in range(1, min(12, ws.max_row) + 1):
            values = []

            for col in range(1, min(16, ws.max_column) + 1):
                value = ws.cell(row_num, col).value
                values.append(f"{ws.cell(row_num, col).coordinate}={value!r}")

            preview.write(" | ".join(values) + "\n")


with open(unmatched_output, "w", newline="", encoding="utf-8-sig") as file:
    writer = csv.writer(file)

    writer.writerow([
        "comparison",
        "worksheet",
        "excel_row",
        *[f"column_{letter}" for letter in
          "ABCDEFGHIJKLMNOP"]
    ])

    for record in unmatched_rows:
        writer.writerow([
            record["comparison"],
            record["worksheet"],
            record["excel_row"],
            *record["values"]
        ])

wb.close()

print("\n" + "=" * 75)
print("DIAGNOSTIC COMPLETED")
print("=" * 75)
print(f"Zero-match previews: {preview_output}")
print(f"Unmatched records:   {unmatched_output}")
print("Original workbook was not modified.")
