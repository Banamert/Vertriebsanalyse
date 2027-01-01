"""Erstellt ein Excel-Dashboard mit Regionsfilter. Alle Kennzahlen sind Formeln."""
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

ROOT = Path(__file__).resolve().parents[1]
BLAU, ORANGE = "257DE0", "F47230"
EURO, PROZENT = '#,##0 "€"', "0.0%"


def kopf(ws, zeile, titel):
    for i, text in enumerate(titel, 1):
        z = ws.cell(zeile, i, text)
        z.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        z.fill = PatternFill("solid", fgColor="1757AC")


def datenblatt(wb, name, df):
    ws = wb.create_sheet(name)
    kopf(ws, 1, df.columns)
    for zeile in df.itertuples(index=False):
        ws.append([w.to_pydatetime() if isinstance(w, pd.Timestamp) else w for w in zeile])
    for z in ws["A"][1:]:
        z.number_format = "DD.MM.YYYY"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws.max_row


def diagramm(ws, d, titel, blatt, spalten, zeilen, farben, anker):
    d.title, d.height, d.width, d.roundedCorners = titel, 7.5, 17, False
    d.title.overlay = False
    for spalte in spalten:
        d.add_data(Reference(blatt, min_col=spalte, min_row=zeilen[0], max_row=zeilen[1]),
                   titles_from_data=True)
    d.set_categories(Reference(blatt, min_col=1, min_row=zeilen[0] + 1, max_row=zeilen[1]))
    d.x_axis.delete = d.y_axis.delete = False
    d.y_axis.number_format, d.y_axis.scaling.min = "#,##0", 0
    for serie, farbe in zip(d.series, farben):
        if isinstance(d, LineChart):
            serie.graphicalProperties.line.solidFill = farbe
            serie.smooth = False
        else:
            serie.graphicalProperties.solidFill = farbe
    d.legend.position, d.legend.overlay = "b", False
    ws.add_chart(d, anker)


def main():
    daten = ROOT / "data"
    v = (pd.read_csv(daten / "fakt_verkaeufe.csv", parse_dates=["datum"])
         .merge(pd.read_csv(daten / "dim_kunde.csv"), on="kunde_id", validate="m:1")
         .merge(pd.read_csv(daten / "dim_produkt.csv"), on="produkt_id", validate="m:1"))
    v = v[["datum", "region", "kunde", "kategorie", "produkt", "menge", "rabatt", "umsatz", "kosten"]]
    plan = pd.read_csv(daten / "fakt_plan.csv", parse_dates=["monat"])

    wb = Workbook()
    da = wb.active
    da.title = "Dashboard"
    be = wb.create_sheet("Berechnung")
    n, p = datenblatt(wb, "Daten", v), datenblatt(wb, "Plan", plan)

    def d(s): return f"Daten!${s}$2:${s}${n}"
    filt = 'IF(Dashboard!$B$3="Alle","*",Dashboard!$B$3)'

    def summe(spalte, von, bis, extra=""):
        return (f'SUMIFS({d(spalte)},{d("B")},{filt},{d("A")},">="&{von},'
                f'{d("A")},"<"&{bis}{extra})')

    kopf(be, 1, ["Monat", "Umsatz 2026", "Umsatz 2025", "Plan 2026"])
    for m in range(1, 13):
        r = m + 1
        be.cell(r, 1, date(2026, m, 1)).number_format = "MM/YYYY"
        be.cell(r, 2, "=" + summe("H", f"$A{r}", f"EDATE($A{r},1)"))
        be.cell(r, 3, "=" + summe("H", f"EDATE($A{r},-12)", f"EDATE($A{r},-11)"))
        be.cell(r, 4, f"=SUMIFS(Plan!$C$2:$C${p},Plan!$B$2:$B${p},{filt},Plan!$A$2:$A${p},$A{r})")
    kopf(be, 16, ["Kategorie", "Umsatz 2026", "Deckungsbeitrag 2026", "Marge"])
    for r, kategorie in enumerate(["Möbel", "Technik", "Zubehör", "Papier"], 17):
        be.cell(r, 1, kategorie)
        jahr = ("DATE(2026,1,1)", "DATE(2027,1,1)", f',{d("D")},$A{r}')
        be.cell(r, 2, "=" + summe("H", *jahr))
        be.cell(r, 3, f'=B{r}-{summe("I", *jahr)}')
        be.cell(r, 4, f"=IF(B{r}=0,0,C{r}/B{r})")

    da["A1"] = "Vertriebs-Dashboard 2026"
    da["A2"] = "Alle Daten sind frei erfunden (simuliert)."
    da["A3"], da["B3"] = "Region wählen (gelbes Feld):", "Alle"
    auswahl = DataValidation(type="list", formula1='"Alle,Nord,Ost,Süd,West"', allow_blank=False)
    da.add_data_validation(auswahl)
    auswahl.add("B3")
    kopf(da, 5, ["Kennzahl", "Wert"])
    for r, (text, formel, fmt) in enumerate([
        ("Umsatz 2026", "=SUM(Berechnung!B2:B13)", EURO),
        ("Umsatz 2025", "=SUM(Berechnung!C2:C13)", EURO),
        ("Veränderung zum Vorjahr", "=B6/B7-1", PROZENT),
        ("Plan 2026", "=SUM(Berechnung!D2:D13)", EURO),
        ("Abweichung vom Plan", "=B6/B9-1", PROZENT),
        ("Deckungsbeitrag 2026", "=SUM(Berechnung!C17:C20)", EURO),
        ("Marge 2026", "=B11/B6", PROZENT),
    ], 6):
        da.cell(r, 1, text)
        da.cell(r, 2, formel).number_format = fmt
    diagramm(da, LineChart(), "Monatsumsatz in Euro", be, [2, 3], (1, 13), [BLAU, ORANGE], "D3")
    diagramm(da, BarChart(), "Umsatz und Deckungsbeitrag nach Kategorie in Euro",
             be, [2, 3], (16, 20), [BLAU, ORANGE], "D19")

    for ws in wb:
        for zeile in ws.iter_rows():
            for z in zeile:
                if z.fill.fill_type is None:
                    z.font = Font(name="Arial", size=10)
        for s in range(1, 10):
            ws.column_dimensions[get_column_letter(s)].width = 16
    for zeile in be["B2:D13"] + be["B17:C20"]:
        for z in zeile:
            z.number_format = EURO
    for r in range(17, 21):
        be.cell(r, 4).number_format = PROZENT
    for s in "GHI":
        for z in wb["Daten"][s][1:]:
            z.number_format = "0%" if s == "G" else '#,##0.00 "€"'
    for z in wb["Plan"]["C"][1:]:
        z.number_format = EURO
    be.column_dimensions["C"].width = 24
    da["A1"].font = Font(name="Arial", size=16, bold=True)
    da["B3"].fill = PatternFill("solid", fgColor="FFFF00")
    da["B3"].font = Font(name="Arial", size=10, bold=True, color="0000FF")
    da.column_dimensions["A"].width = 30
    da.sheet_view.showGridLines = False
    da.page_setup.orientation = "landscape"
    da.page_setup.fitToHeight = 1
    da.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    (ROOT / "excel").mkdir(exist_ok=True)
    wb.save(ROOT / "excel/vertriebs_dashboard.xlsx")


if __name__ == "__main__":
    main()
