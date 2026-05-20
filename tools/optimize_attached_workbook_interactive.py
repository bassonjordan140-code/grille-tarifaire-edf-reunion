from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation


SOURCE = Path(r"C:/Users/Jordan BASSON/OneDrive - Green Tech/Bureau/Codex/outputs/grille_tarifaire/grille_tarifaire_edf_reunion_2020_2026.xlsx")
OUTPUT = SOURCE.with_name("grille_tarifaire_edf_reunion_2020_2026_optimise_interactif.xlsx")

BLUE = "1F4E78"
GREEN = "70AD47"
LIGHT_BLUE = "D9EAF7"
WHITE = "FFFFFF"


def ensure_site_list(sites_ws) -> int:
    seen = set()
    sites: list[str] = []
    for row in range(2, sites_ws.max_row + 1):
        site = sites_ws.cell(row, 1).value
        if site and site not in seen:
            seen.add(site)
            sites.append(str(site))

    sites_ws["R1"] = "liste_sites"
    sites_ws["R1"].font = Font(bold=True, color=WHITE)
    sites_ws["R1"].fill = PatternFill("solid", fgColor=BLUE)
    for row in range(2, sites_ws.max_row + 1):
        sites_ws.cell(row, 18).value = None
    for row, site in enumerate(sites, start=2):
        sites_ws.cell(row, 18).value = site
    sites_ws.column_dimensions["R"].width = 30
    return len(sites)


def style_header(cell, fill: str) -> None:
    cell.font = Font(bold=True, color=WHITE)
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def set_formulae(ws, site_count: int) -> None:
    max_row = ws.max_row

    # Clear the old repeated formulas. Keep raw dates and called powers in A:B.
    for row in range(8, max_row + 1):
        for col in range(4, 13):
            ws.cell(row, col).value = None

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
        style_header(ws[ref], BLUE if ref[1:] == "3" else GREEN)

    ws["A4"].fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    ws["A4"].alignment = Alignment(horizontal="center")
    ws["B4"] = '=IFERROR(INDEX(I8#,1),"")'
    ws["C4"] = '=IFERROR(INDEX(H8#,1),"")'
    for ref in ("B4", "C4"):
        ws[ref].fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        ws[ref].alignment = Alignment(horizontal="center")

    ws.data_validations.dataValidation = []
    validation = DataValidation(type="list", formula1=f"=Sites!$R$2:$R${site_count + 1}", allow_blank=False)
    validation.error = "Choisis un site présent dans l'onglet Sites."
    validation.errorTitle = "Site non disponible"
    validation.prompt = "Choisis le site à analyser."
    validation.promptTitle = "Sélecteur de site"
    ws.add_data_validation(validation)
    validation.add(ws["A4"])

    raw_dates = f"A8:A{max_row}"
    called = f"B8:B{max_row}"

    ws["D8"] = (
        f'=MAP({raw_dates},LAMBDA(x,IF(x="","",'
        f'DATE(VALUE(MID(x,7,4)),VALUE(MID(x,4,2)),VALUE(LEFT(x,2)))+'
        f'TIME(VALUE(MID(x,12,2)),VALUE(MID(x,15,2)),0))))'
    )
    ws["H8"] = (
        '=MAP(D8#,LAMBDA(dt,IF(dt="","",IFERROR('
        'LOOKUP(2,1/(($A$4=Sites!$A$2:$A$5000)*(Sites!$C$2:$C$5000<=dt)),Sites!$D$2:$D$5000),""))))'
    )
    ws["E8"] = (
        '=MAP(D8#,H8#,LAMBDA(dt,tarif,IF(dt="","",'
        'IF(tarif="Vert TE",'
        'IF(OR(MONTH(dt)>=10,MONTH(dt)<=3),'
        'IF(WEEKDAY(dt,2)>=6,IF(MOD(dt,1)<TIME(16,0,0),"HCSH","HPSH"),'
        'IF(MOD(dt,1)<TIME(8,0,0),"HCSH",IF(MOD(dt,1)<TIME(18,0,0),"HPSH",IF(MOD(dt,1)<TIME(22,0,0),"PO","HPSH")))),'
        'IF(WEEKDAY(dt,2)>=6,"HCSB",IF(AND(MOD(dt,1)>=TIME(18,0,0),MOD(dt,1)<TIME(22,0,0)),"HPSB","HCSB"))),'
        'IF(tarif="Vert",'
        'IF(OR(MOD(dt,1)>=TIME(22,30,0),MOD(dt,1)<TIME(6,30,0)),IF(AND(MONTH(dt)>=5,MONTH(dt)<=9),"HCH","HCE"),'
        'IF(WEEKDAY(dt,2)>=6,IF(AND(MONTH(dt)>=5,MONTH(dt)<=9),"HPH","HPE"),'
        'IF(OR(AND(MOD(dt,1)>=TIME(9,0,0),MOD(dt,1)<TIME(12,30,0)),AND(MOD(dt,1)>=TIME(19,0,0),MOD(dt,1)<TIME(20,30,0))),"PO",IF(AND(MONTH(dt)>=5,MONTH(dt)<=9),"HPH","HPE")))),'
        'IF(OR(MOD(dt,1)>=TIME(22,0,0),MOD(dt,1)<TIME(6,0,0)),"HC","HP"))))))'
    )
    ws["F8"] = (
        '=MAP(E8#,LAMBDA(code,IF(code="PO","Pointe",IF(code="HPSH","Saison Haute - Heures Pleines",'
        'IF(code="HCSH","Saison Haute - Heures Creuses",IF(code="HPSB","Saison Basse - Heures Pleines",'
        'IF(code="HCSB","Saison Basse - Heures Creuses",IF(code="HPE","Eté - Heures Pleines",'
        'IF(code="HCE","Eté - Heures Creuses",IF(code="HPH","Hiver - Heures Pleines",'
        'IF(code="HCH","Hiver - Heures Creuses",IF(code="HP","Heures Pleines",'
        'IF(code="HC","Heures Creuses",IF(code="BASE","Base",""))))))))))))))'
    )
    ws["G8"] = (
        '=MAP(D8#,H8#,LAMBDA(dt,tarif,IF(dt="","",IF(tarif="Vert TE",'
        'IF(OR(MONTH(dt)>=10,MONTH(dt)<=3),"Saison Haute","Saison Basse"),'
        'IF(tarif="Vert",IF(AND(MONTH(dt)>=5,MONTH(dt)<=9),"Hiver austral","Eté austral"),"Toute l\'année")))))'
    )
    ws["I8"] = (
        '=MAP(D8#,E8#,LAMBDA(dt,code,IF(dt="","",IFERROR('
        'INDEX(Sites!$E$2:$P$5000,'
        'LOOKUP(2,1/(($A$4=Sites!$A$2:$A$5000)*(Sites!$C$2:$C$5000<=dt)),ROW(Sites!$C$2:$C$5000)-ROW(Sites!$C$2)+1),'
        'MATCH("P_"&code,Sites!$E$1:$P$1,0)),""))))'
    )
    ws["J8"] = f'=MAP({called},I8#,LAMBDA(p,ps,IF(OR(p="",ps=""),"",IF(p>ps,"Oui","Non"))))'
    ws["K8"] = f'=MAP({called},I8#,LAMBDA(p,ps,IF(OR(p="",ps=""),"",p-ps)))'
    ws["L8"] = (
        '=MAP(D8#,LAMBDA(dt,IF(dt="","",IFERROR('
        'LOOKUP(2,1/(($A$4=Sites!$A$2:$A$5000)*(Sites!$C$2:$C$5000<=dt)),Sites!$C$2:$C$5000),""))))'
    )

    ws["D8"].number_format = "dd/mm/yyyy hh:mm"
    ws["L8"].number_format = "yyyy-mm-dd"

    for col, width in {
        "A": 24, "B": 24, "C": 16, "D": 20, "E": 18, "F": 34,
        "G": 18, "H": 16, "I": 22, "J": 20, "K": 28, "L": 18,
    }.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A8"
    ws.sheet_view.showGridLines = False

    thin = Side(style="hair", color="DDDDDD")
    for row in ws.iter_rows(min_row=1, max_row=min(max_row, 250), max_col=12):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin)


def main() -> None:
    wb = load_workbook(SOURCE, keep_links=False)
    site_count = ensure_site_list(wb["Sites"])
    set_formulae(wb["Taitements"], site_count)
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(OUTPUT)

    check = load_workbook(OUTPUT, data_only=False, read_only=False, keep_links=False)
    ws = check["Taitements"]
    assert ws["A4"].value
    assert str(ws["D8"].value).startswith("=MAP(")
    assert str(ws["I8"].value).startswith("=MAP(")
    assert len(ws.data_validations.dataValidation) >= 1
    print(OUTPUT)
    print({"site_count": site_count, "last_row": ws.max_row, "site": ws["A4"].value})


if __name__ == "__main__":
    main()
