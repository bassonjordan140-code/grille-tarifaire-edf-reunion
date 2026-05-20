from __future__ import annotations

import re
from bisect import bisect_right
from datetime import datetime, time
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "outputs" / "grille_tarifaire" / "grille_tarifaire_edf_reunion_2020_2026.xlsx"
OUTPUT = ROOT / "outputs" / "grille_tarifaire" / "grille_tarifaire_edf_reunion_2020_2026_rapide.xlsx"

BLUE = "1F4E78"
GREEN = "70AD47"
LIGHT_BLUE = "D9EAF7"
WHITE = "FFFFFF"


POWER_CODES = ["BASE", "HP", "HC", "PO", "HPE", "HCE", "HPH", "HCH", "HPSH", "HCSH", "HPSB", "HCSB"]


def parse_power_text(value) -> dict[str, float | None]:
    if value is None:
        return {}
    text = str(value).strip()
    pairs = re.findall(r"([A-Z]+)\s*:\s*(\d+(?:[,.]\d+)?)", text, flags=re.I)
    if pairs:
        return {code.upper(): float(num.replace(",", ".")) for code, num in pairs}
    match = re.search(r"\d+(?:[,.]\d+)?", text)
    if not match:
        return {}
    power = float(match.group(0).replace(",", "."))
    return {code: power for code in POWER_CODES}


def parse_date(value):
    if isinstance(value, datetime):
        return value
    if value is None:
        return None
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(text[:19], fmt)
        except ValueError:
            pass
    return None


def parse_timeseries_date(value):
    if isinstance(value, datetime):
        return value
    if value is None:
        return None
    text = str(value).strip()
    match = re.match(r"(\d{2})/(\d{2})/(\d{4})\s+(\d{2}):(\d{2})", text)
    if match:
        day, month, year, hour, minute = map(int, match.groups())
        return datetime(year, month, day, hour, minute)
    return None


def normalize_tarif(value, powers: dict[str, float | None]) -> str:
    text = str(value or "").strip().lower()
    if "vert" in text and ("te" in text or "transition" in text):
        return "Vert TE"
    if "vert" in text:
        return "Vert"
    if "bleu plus" in text or "bleu+" in text:
        return "Bleu Plus"
    if "bleu" in text:
        return "Bleu"
    numeric = next((p for p in powers.values() if isinstance(p, (int, float))), None)
    if numeric is None:
        return str(value or "").strip()
    if numeric >= 250:
        return "Vert"
    if numeric > 36:
        return "Bleu Plus"
    return "Bleu"


def code_for(dt: datetime, tarif: str) -> str:
    tod = dt.time()
    weekday = dt.weekday() + 1
    month = dt.month
    if tarif == "Vert TE":
        if month >= 10 or month <= 3:
            if weekday >= 6:
                return "HCSH" if tod < time(16, 0) else "HPSH"
            if tod < time(8, 0):
                return "HCSH"
            if tod < time(18, 0):
                return "HPSH"
            if tod < time(22, 0):
                return "PO"
            return "HPSH"
        if weekday >= 6:
            return "HCSB"
        return "HPSB" if time(18, 0) <= tod < time(22, 0) else "HCSB"
    if tarif == "Vert":
        winter = 5 <= month <= 9
        if tod >= time(22, 30) or tod < time(6, 30):
            return "HCH" if winter else "HCE"
        if weekday >= 6:
            return "HPH" if winter else "HPE"
        if time(9, 0) <= tod < time(12, 30) or time(19, 0) <= tod < time(20, 30):
            return "PO"
        return "HPH" if winter else "HPE"
    return "HC" if tod >= time(22, 0) or tod < time(6, 0) else "HP"


def label_for(code: str) -> str:
    labels = {
        "PO": "Pointe",
        "HPSH": "Saison Haute - Heures Pleines",
        "HCSH": "Saison Haute - Heures Creuses",
        "HPSB": "Saison Basse - Heures Pleines",
        "HCSB": "Saison Basse - Heures Creuses",
        "HPE": "Eté - Heures Pleines",
        "HCE": "Eté - Heures Creuses",
        "HPH": "Hiver - Heures Pleines",
        "HCH": "Hiver - Heures Creuses",
        "HP": "Heures Pleines",
        "HC": "Heures Creuses",
        "BASE": "Base",
    }
    return labels.get(code, "")


def season_for(dt: datetime, tarif: str) -> str:
    if tarif == "Vert TE":
        return "Saison Haute" if dt.month >= 10 or dt.month <= 3 else "Saison Basse"
    if tarif == "Vert":
        return "Hiver austral" if 5 <= dt.month <= 9 else "Eté austral"
    return "Toute l'année"


def load_site_history(ws):
    history: dict[str, list[dict]] = {}
    for row in range(2, ws.max_row + 1):
        site = ws.cell(row, 1).value
        if not site:
            continue
        ref_date = parse_date(ws.cell(row, 3).value)
        if ref_date is None:
            continue
        powers = parse_power_text(ws.cell(row, 2).value)
        tariff = normalize_tarif(ws.cell(row, 4).value, powers)
        history.setdefault(str(site), []).append({"date": ref_date, "tarif": tariff, "powers": powers})
    for rows in history.values():
        rows.sort(key=lambda item: item["date"])
    return history


def find_contract(rows: list[dict], dt: datetime):
    dates = [item["date"] for item in rows]
    index = bisect_right(dates, dt) - 1
    if index < 0:
        return None
    return rows[index]


def main() -> None:
    wb = load_workbook(SOURCE, data_only=False, keep_links=False)
    ws = wb["Taitements"]
    sites = wb["Sites"]
    site = ws["A4"].value
    history = load_site_history(sites)
    if site not in history:
        raise ValueError(f"Site introuvable dans Sites: {site!r}")

    headers = {
        "A3": "Site sélectionné",
        "B3": "Puissance souscrite 1er pas [kVA]",
        "C3": "Tarif 1er pas",
        "D7": "Date/heure calculée",
        "E7": "Code horotarifaire",
        "F7": "Plage horaire",
        "G7": "Saison",
        "H7": "Tarif retenu",
        "I7": "Puissance souscrite [kVA]",
        "J7": "Dépassement puissance",
        "K7": "Ecart vs puissance souscrite [kW]",
        "L7": "Date référence contrat",
    }
    for ref, value in headers.items():
        ws[ref] = value
        ws[ref].font = Font(bold=True, color=WHITE)
        ws[ref].fill = PatternFill("solid", fgColor=BLUE if ref[1:] == "3" else GREEN)
        ws[ref].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws["A4"] = site
    ws["A4"].fill = PatternFill("solid", fgColor=LIGHT_BLUE)

    first_power = None
    first_tarif = None
    for row in range(8, ws.max_row + 1):
        dt = parse_timeseries_date(ws.cell(row, 1).value)
        called_power = ws.cell(row, 2).value
        if dt is None:
            for col in range(4, 13):
                ws.cell(row, col).value = None
            continue
        contract = find_contract(history[site], dt)
        if contract is None:
            values = [dt, "", "", "", "", "", "", "", ""]
        else:
            tarif = contract["tarif"]
            code = code_for(dt, tarif)
            subscribed_power = contract["powers"].get(code) or contract["powers"].get("BASE")
            exceeded = "" if subscribed_power is None or called_power in (None, "") else ("Oui" if called_power > subscribed_power else "Non")
            diff = "" if subscribed_power is None or called_power in (None, "") else called_power - subscribed_power
            values = [dt, code, label_for(code), season_for(dt, tarif), tarif, subscribed_power, exceeded, diff, contract["date"]]
            if first_power is None and subscribed_power is not None:
                first_power = subscribed_power
            if first_tarif is None and tarif:
                first_tarif = tarif
        for offset, value in enumerate(values, start=4):
            ws.cell(row, offset).value = value
        ws.cell(row, 4).number_format = "dd/mm/yyyy hh:mm"
        ws.cell(row, 9).number_format = "0.0"
        ws.cell(row, 11).number_format = "0.0"
        ws.cell(row, 12).number_format = "yyyy-mm-dd"

    ws["B4"] = first_power
    ws["C4"] = first_tarif
    for ref in ("B4", "C4"):
        ws[ref].fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        ws[ref].alignment = Alignment(horizontal="center")

    for col, width in {
        "A": 24, "B": 24, "C": 16, "D": 20, "E": 18, "F": 34,
        "G": 18, "H": 16, "I": 22, "J": 20, "K": 28, "L": 18,
    }.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A8"
    ws.sheet_view.showGridLines = False
    thin = Side(style="hair", color="DDDDDD")
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 250), max_col=12):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin)

    wb.calculation.calcMode = "manual"
    wb.calculation.fullCalcOnLoad = False
    wb.calculation.forceFullCalc = False
    wb.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    main()
