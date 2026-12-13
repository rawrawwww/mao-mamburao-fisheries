
from pathlib import Path
import re
from openpyxl import load_workbook

file_path = Path("data/raw/2025 MUNICIPAL FISHERIES.xlsx")

# Load formulas and cached Excel values separately.
wb_formula = load_workbook(file_path, data_only=False)
wb_values = load_workbook(file_path, data_only=True)

ws_formula = wb_formula["JANUARY 2025 (2)"]
ws_values = wb_values["JANUARY 2025 (2)"]

formula_cells = ["P7", "P8", "P10", "P12", "P26", "P51"]

for formula_cell in formula_cells:
    formula = ws_formula[formula_cell].value
    cached_result = ws_values[formula_cell].value

    references = re.findall(r"(?<![A-Z0-9_])([A-Z]+[0-9]+)", formula)

    print("\n" + "=" * 110)
    print(f"FORMULA CELL: {formula_cell}")
    print(f"FORMULA: {formula}")
    print(f"CACHED RESULT: {cached_result}")
    print(f"REFERENCED CELLS: {len(references)}")
    print("=" * 110)

    print(
        f"{'CELL':<8} {'OPERATOR':<25} {'DATE':<14} "
        f"{'SPECIES (K/L)':<25} {'K VALUE':>12} {'M VALUE':>12}"
    )
    print("-" * 110)

    for ref in references:
        cell = ws_values[ref]
        row = cell.row

        operator = ws_values[f"B{row}"].value
        date = ws_values[f"F{row}"].value
        tuna_species = ws_values[f"K{row}"].value
        other_species = ws_values[f"L{row}"].value
        k_value = ws_values[f"K{row}"].value
        m_value = ws_values[f"M{row}"].value

        species = tuna_species or other_species or ""

        print(
            f"{ref:<8} {str(operator or '')[:24]:<25} "
            f"{str(date or '')[:13]:<14} "
            f"{str(species)[:24]:<25} "
            f"{str(k_value or ''):>12} "
            f"{str(m_value or ''):>12}"
        )

print("\nFormula tracing completed.")
