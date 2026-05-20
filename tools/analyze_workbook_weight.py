from __future__ import annotations

import zipfile
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
WORKBOOKS = [
    ROOT / "outputs" / "grille_tarifaire" / "grille_tarifaire_edf_reunion_2020_2026.xlsx",
    ROOT / "outputs" / "grille_tarifaire" / "grille_tarifaire_edf_reunion_2020_2026_rapide.xlsx",
]


def analyze(workbook: Path) -> None:
    if not workbook.exists():
        return
    print(f"file={workbook}")
    print(f"size_mb={workbook.stat().st_size / 1024 / 1024:.2f}")

    wb = load_workbook(workbook, data_only=False, read_only=True, keep_links=False)
    for ws in wb.worksheets:
        formulas = 0
        values = 0
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                values += 1
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formulas += 1
        print(f"sheet={ws.title} rows={ws.max_row} cols={ws.max_column} values={values} formulas={formulas}")

    print("zip_parts:")
    with zipfile.ZipFile(workbook) as zf:
        parts = sorted(((info.file_size, info.filename) for info in zf.infolist()), reverse=True)
        for size, name in parts[:15]:
            print(f"{size / 1024 / 1024:7.2f} MB  {name}")


def main() -> None:
    for workbook in WORKBOOKS:
        analyze(workbook)
        print()


if __name__ == "__main__":
    main()
