
from pathlib import Path
import pandas as pd

raw_dir = Path("data/raw")
out_dir = Path("data/interim")
out_dir.mkdir(parents=True, exist_ok=True)

audit_rows = []

for xlsx_path in sorted(raw_dir.glob("*.xlsx")):
    print(f"\nAuditing: {xlsx_path.name}")

    xl = pd.ExcelFile(xlsx_path)

    for sheet in xl.sheet_names:
        df = xl.parse(sheet, header=None)

        audit_rows.append({
            "file_name": xlsx_path.name,
            "sheet_name": sheet,
            "rows": df.shape[0],
            "cols": df.shape[1],
            "non_empty_cells": int(df.notna().sum().sum())
        })

audit_df = pd.DataFrame(audit_rows)

audit_df.to_csv(
    out_dir / "sheet_audit.csv",
    index=False
)

print("\n========== AUDIT RESULTS ==========")
print(audit_df.to_string(index=False))

print("\nAudit completed successfully!")
print(f"Report saved to: {out_dir / 'sheet_audit.csv'}")
