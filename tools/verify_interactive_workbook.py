from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "outputs" / "grille_tarifaire" / "grille_tarifaire_edf_reunion_2020_2026_interactif.xlsx"


def main() -> None:
    wb = load_workbook(WORKBOOK, data_only=False, read_only=False, keep_links=False)
    ws = wb["Taitements"]
    formulas = 0
    values = 0
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            values += 1
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formulas += 1
    print(
        {
            "rows": ws.max_row,
            "cols": ws.max_column,
            "values": values,
            "formulas": formulas,
            "site": ws["A4"].value,
            "d8": str(ws["D8"].value)[:60],
            "i8": str(ws["I8"].value)[:60],
            "validations": len(ws.data_validations.dataValidation),
        }
    )


if __name__ == "__main__":
    main()
