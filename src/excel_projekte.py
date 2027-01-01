"""Erstellt neun Excel-Projekte von leicht bis komplex. Alle Daten sind fiktiv."""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as sp
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

ROOT = Path(__file__).resolve().parents[1]
ZIEL = ROOT / "excel" / "projekte"
EURO, EURO2, PROZ, DATUM, ZAHL = '#,##0 "€"', '#,##0.00 "€"', "0.0%", "DD.MM.YYYY", "#,##0"
ROT, GELB, GRUEN = (PatternFill("solid", bgColor=f) for f in ("F9BEBE", "F9DCA4", "CAECC8"))
FARBEN = ["257DE0", "F47230", "00B894"]


def schrift(**k):
    return Font(name="Arial", size=k.pop("size", 10), **k)


def schreibe(ws, ort, wert, fmt=None, eingabe=False, fett=False):
    """Schreibt eine Zelle. Eingaben sind blau auf gelbem Grund."""
    z = ws[ort]
    z.value = wert
    z.font = schrift(bold=fett, color="0000FF" if eingabe else "000000")
    if eingabe:
        z.fill = PatternFill("solid", fgColor="FFFF99")
    if fmt:
        z.number_format = fmt
    return z


def kopf(ws, zeile, titel, spalte=1):
    for i, text in enumerate(titel, spalte):
        z = ws.cell(zeile, i, text)
        z.font = schrift(bold=True, color="FFFFFF")
        z.fill = PatternFill("solid", fgColor="1757AC")
        z.alignment = Alignment(wrap_text=True, vertical="center")


def zeilen(ws, start, daten, formate=()):
    """Schreibt Zeilen ab Spalte A und gibt die letzte Zeile zurück."""
    for r, zeile in enumerate(daten, start):
        for s, wert in enumerate(zeile, 1):
            fmt = formate[s - 1] if s <= len(formate) else None
            schreibe(ws, f"{sp(s)}{r}", wert, fmt)
    return start + len(daten) - 1


def titel(ws, text):
    ws["A1"] = text
    ws["A1"].font = schrift(bold=True, size=15)


def auswahl(ws, ort, liste):
    dv = DataValidation(type="list", formula1=liste, allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(ort)


def regel(ws, bereich, formel, farbe):
    ws.conditional_formatting.add(bereich, FormulaRule(formula=[formel], fill=farbe))


def diagramm(ws, art, text, blatt, spalten, erste, letzte, anker, fmt="#,##0", kat=1, legende=True, null=True):
    d = art()
    d.title, d.height, d.width, d.roundedCorners = text, 7.5, 16, False
    d.title.overlay = False
    for s in spalten:
        d.add_data(Reference(blatt, min_col=s, min_row=erste, max_row=letzte), titles_from_data=True)
    d.set_categories(Reference(blatt, min_col=kat, min_row=erste + 1, max_row=letzte))
    d.x_axis.delete = d.y_axis.delete = False
    d.x_axis.tickLblPos = "low"
    d.y_axis.number_format = fmt
    if null:
        d.y_axis.scaling.min = 0
    for serie, farbe in zip(d.series, FARBEN):
        if art is LineChart:
            serie.graphicalProperties.line.solidFill = farbe
            serie.smooth = False
        else:
            serie.graphicalProperties.solidFill = farbe
    if legende:
        d.legend.position, d.legend.overlay = "b", False
    else:
        d.legend = None
    ws.add_chart(d, anker)


def neu(name, niveau, frage, funktionen, annahmen):
    wb = Workbook()
    ws = wb.active
    ws.title = "Info"
    titel(ws, name)
    for r, (a, b) in enumerate([("Niveau", niveau), ("Fragestellung", frage),
                                ("Funktionen", funktionen), ("Annahmen", annahmen),
                                ("Daten", "Alle Daten sind frei erfunden."),
                                ("Bedienung", "Gelbe Felder mit blauer Schrift können geändert werden.")], 3):
        schreibe(ws, f"A{r}", a, fett=True).alignment = Alignment(vertical="top")
        schreibe(ws, f"B{r}", b).alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 18, 90
    return wb


def sichern(wb, datei, breiten):
    for ws in wb:
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        for i, b in enumerate(breiten.get(ws.title, []), 1):
            ws.column_dimensions[sp(i)].width = b
    wb.active = 1
    for ws in wb:
        ws.sheet_view.tabSelected = ws is wb.worksheets[1]
    wb.save(ZIEL / datei)


def verkaufsdaten():
    d = ROOT / "data"
    v = pd.read_csv(d / "fakt_verkaeufe.csv", parse_dates=["datum"])
    return v.merge(pd.read_csv(d / "dim_kunde.csv"), on="kunde_id", validate="m:1")


def p1_reisekosten():
    rng = random.Random(1)
    wb = neu("Reisekostenabrechnung", "1 von 9, leicht", "Was kosten die Dienstreisen pro Person und insgesamt?",
             "SUMME, MITTELWERT, MAX, ANZAHL, SUMMEWENN, absolute Bezüge ($)",
             "Kilometersatz 0,30 € (Eingabefeld, bitte vor echter Nutzung prüfen).")
    ws = wb.create_sheet("Reisekosten")
    titel(ws, "Reisekosten 2026")
    schreibe(ws, "A3", "Kilometersatz")
    schreibe(ws, "B3", 0.30, EURO2, eingabe=True)
    kopf(ws, 5, ["Datum", "Person", "Ziel", "Kilometer", "Bahn", "Hotel", "Verpflegung", "Kilometergeld", "Gesamt"])
    personen = ["Person A", "Person B", "Person C"]
    daten = []
    for i in range(15):
        auto = rng.random() < .5
        daten.append([date(2026, 1, 12) + timedelta(days=23 * i), rng.choice(personen),
                      rng.choice(["Berlin", "Hamburg", "München", "Köln", "Leipzig"]),
                      rng.randint(80, 600) if auto else 0, 0 if auto else rng.randint(45, 160),
                      rng.choice([0, 95, 120, 190]), rng.choice([14, 28, 42]),
                      f"=D{i + 6}*$B$3", f"=SUM(E{i + 6}:H{i + 6})"])
    e = zeilen(ws, 6, daten, [DATUM, None, None, ZAHL] + [EURO2] * 5)
    schreibe(ws, f"A{e + 1}", "Summe", fett=True)
    for s in "DEFGHI":
        schreibe(ws, f"{s}{e + 1}", f"=SUM({s}6:{s}{e})", ZAHL if s == "D" else EURO2, fett=True)
    kopf(ws, 5, ["Kennzahl", "Wert"], 11)
    for r, (t, f, fm) in enumerate([("Anzahl Reisen", f"=COUNT(A6:A{e})", "0"),
                                    ("Durchschnitt pro Reise", f"=AVERAGE(I6:I{e})", EURO2),
                                    ("Teuerste Reise", f"=MAX(I6:I{e})", EURO2)], 6):
        schreibe(ws, f"K{r}", t)
        schreibe(ws, f"L{r}", f, fm)
    kopf(ws, 11, ["Person", "Gesamt"], 11)
    for r, p in enumerate(personen, 12):
        schreibe(ws, f"K{r}", p)
        schreibe(ws, f"L{r}", f"=SUMIF($B$6:$B${e},K{r},$I$6:$I${e})", EURO2)
    sichern(wb, "01_reisekosten.xlsx", {"Reisekosten": [14, 12, 12, 11, 11, 11, 13, 14, 13, 3, 24, 13]})


def p2_angebot():
    wb = neu("Angebotskalkulation", "2 von 9, leicht", "Was kostet ein Angebot mit Mengenrabatt und Umsatzsteuer?",
             "SVERWEIS (genau und ungefähr), WENN, RUNDEN, Auswahlliste",
             "Rabattstaffel ist erfunden. Umsatzsteuer 19 % als Eingabefeld.")
    ws, pr = wb.create_sheet("Angebot"), wb.create_sheet("Preisliste")
    produkte = pd.read_csv(ROOT / "data/dim_produkt.csv")
    kopf(pr, 1, ["Artikel-Nr.", "Produkt", "Kategorie", "Preis netto"])
    pe = zeilen(pr, 2, produkte[["produkt_id", "produkt", "kategorie", "listenpreis"]].values.tolist(),
                [None, None, None, EURO2])
    kopf(pr, 1, ["Ab Nettowert", "Rabatt"], 6)
    for r, (ab, rab) in enumerate([(0, 0), (1000, .03), (5000, .05), (10000, .08)], 2):
        schreibe(pr, f"F{r}", ab, EURO, eingabe=True)
        schreibe(pr, f"G{r}", rab, PROZ, eingabe=True)
    titel(ws, "Angebot")
    schreibe(ws, "A3", "Kunde")
    schreibe(ws, "B3", "Musterfirma (erfunden)", eingabe=True)
    schreibe(ws, "A4", "Umsatzsteuersatz")
    schreibe(ws, "B4", 0.19, PROZ, eingabe=True)
    kopf(ws, 6, ["Artikel-Nr.", "Produkt", "Menge", "Einzelpreis", "Gesamt"])
    positionen = [("P01", 6), ("P02", 6), ("P05", 12), ("P09", 40), ("P16", 2)]
    for r in range(7, 17):
        art, menge = positionen[r - 7] if r - 7 < len(positionen) else (None, None)
        schreibe(ws, f"A{r}", art, eingabe=True)
        schreibe(ws, f"B{r}", f'=IF(A{r}="","",VLOOKUP(A{r},Preisliste!$A$2:$D${pe},2,FALSE))')
        schreibe(ws, f"C{r}", menge, ZAHL, eingabe=True)
        schreibe(ws, f"D{r}", f'=IF(A{r}="","",VLOOKUP(A{r},Preisliste!$A$2:$D${pe},4,FALSE))', EURO2)
        schreibe(ws, f"E{r}", f'=IF(A{r}="","",C{r}*D{r})', EURO2)
    auswahl(ws, "A7:A16", f"Preisliste!$A$2:$A${pe}")
    for r, (t, f, fm) in enumerate([
            ("Summe netto", "=SUM(E7:E16)", EURO2), ("Rabattsatz", "=VLOOKUP(E18,Preisliste!$F$2:$G$5,2,TRUE)", PROZ),
            ("Rabatt", "=-ROUND(E18*E19,2)", EURO2), ("Netto nach Rabatt", "=E18+E20", EURO2),
            ("Umsatzsteuer", "=ROUND(E21*B4,2)", EURO2), ("Gesamtbetrag", "=E21+E22", EURO2)], 18):
        schreibe(ws, f"D{r}", t, fett=r == 23)
        schreibe(ws, f"E{r}", f, fm, fett=r == 23)
    sichern(wb, "02_angebotskalkulation.xlsx",
            {"Angebot": [18, 26, 10, 20, 16], "Preisliste": [12, 20, 14, 13, 3, 15, 10]})


def p3_offene_posten():
    rng = random.Random(3)
    wb = neu("Offene Posten", "3 von 9, mittel", "Welche Rechnungen sind überfällig und wie alt sind sie?",
             "WENN (verschachtelt), ZÄHLENWENNS, SUMMEWENNS, Datumsrechnung, bedingte Formatierung, Diagramm",
             "Fester Stichtag 31.12.2026, damit die Ergebnisse gleich bleiben.")
    ue, ws = wb.create_sheet("Auswertung"), wb.create_sheet("Rechnungen")
    kopf(ws, 1, ["Rechnung", "Kunde", "Rechnungsdatum", "Zahlungsziel (Tage)", "Betrag", "Bezahlt am",
                 "Fällig am", "Tage überfällig", "Status"])
    daten = []
    for i in range(80):
        r, tag, ziel = i + 2, date(2026, 7, 1) + timedelta(days=int(i * 2.2)), rng.choice([14, 30])
        bezahlt = tag + timedelta(days=rng.randint(5, 60))
        offen = bezahlt > date(2026, 12, 31) or rng.random() < .22
        daten.append([f"R-{1001 + i}", f"Kunde {rng.randint(1, 20):03d}", tag, ziel,
                      round(rng.uniform(150, 6000), 2), None if offen else bezahlt, f"=C{r}+D{r}",
                      f'=IF(F{r}<>"",0,MAX(0,Auswertung!$B$3-G{r}))',
                      f'=IF(F{r}<>"","Bezahlt",IF(H{r}>0,"Überfällig","Offen"))'])
    e = zeilen(ws, 2, daten, [None, None, DATUM, "0", EURO2, DATUM, DATUM, "0", None])
    ws.freeze_panes, ws.auto_filter.ref = "A2", f"A1:I{e}"
    regel(ws, f"I2:I{e}", '$I2="Überfällig"', ROT)
    regel(ws, f"I2:I{e}", '$I2="Offen"', GELB)
    regel(ws, f"I2:I{e}", '$I2="Bezahlt"', GRUEN)
    b = {s: f"Rechnungen!${s}$2:${s}${e}" for s in "EHI"}
    titel(ue, "Offene Posten")
    schreibe(ue, "A3", "Stichtag")
    schreibe(ue, "B3", date(2026, 12, 31), DATUM, eingabe=True)
    kopf(ue, 5, ["Status", "Anzahl", "Betrag"])
    for r, s in enumerate(["Bezahlt", "Offen", "Überfällig"], 6):
        schreibe(ue, f"A{r}", s)
        schreibe(ue, f"B{r}", f'=COUNTIFS({b["I"]},A{r})', "0")
        schreibe(ue, f"C{r}", f'=SUMIFS({b["E"]},{b["I"]},A{r})', EURO)
    schreibe(ue, "A9", "Anteil überfällig an allen offenen Beträgen")
    schreibe(ue, "C9", "=IF(C7+C8=0,0,C8/(C7+C8))", PROZ, fett=True)
    kopf(ue, 11, ["Alter der Überfälligkeit", "Anzahl", "Betrag"])
    for r, (t, von, bis) in enumerate([("1 bis 30 Tage", 1, 30), ("31 bis 60 Tage", 31, 60),
                                       ("61 bis 90 Tage", 61, 90), ("Über 90 Tage", 91, 9999)], 12):
        k = f'{b["H"]},">={von}",{b["H"]},"<={bis}"'
        schreibe(ue, f"A{r}", t)
        schreibe(ue, f"B{r}", f"=COUNTIFS({k})", "0")
        schreibe(ue, f"C{r}", f'=SUMIFS({b["E"]},{k})', EURO)
    diagramm(ue, BarChart, "Überfälliger Betrag nach Alter in Euro", ue, [3], 11, 15, "E3", legende=False)
    sichern(wb, "03_offene_posten.xlsx", {"Auswertung": [42, 12, 14], "Rechnungen": [12, 13, 16, 14, 13, 13, 13, 12, 13]})


def p4_lager():
    rng = random.Random(4)
    wb = neu("Lagerbestand und Bestellvorschlag", "4 von 9, mittel", "Was muss wann nachbestellt werden?",
             "INDEX und VERGLEICH, AUFRUNDEN, RANG, SUMMEWENNS, ABC-Analyse, bedingte Formatierung",
             "Sicherheitsbestand und Zielreichweite in Tagen sind Eingabefelder. ABC-Grenzen: 80 % und 95 % des Lagerwerts.")
    ws, su = wb.create_sheet("Lager"), wb.create_sheet("Artikelsuche")
    titel(ws, "Lagerbestand")
    schreibe(ws, "A2", "Sicherheitsbestand (Tage)")
    schreibe(ws, "C2", 7, "0", eingabe=True)
    schreibe(ws, "A3", "Zielreichweite (Tage)")
    schreibe(ws, "C3", 30, "0", eingabe=True)
    kopf(ws, 5, ["Artikel-Nr.", "Produkt", "Kategorie", "Stückkosten", "Bestand", "Verbrauch pro Tag",
                 "Lieferzeit (Tage)", "Packungsgröße", "Reichweite (Tage)", "Meldebestand", "Bestellen?",
                 "Bestellmenge", "Bestellwert", "Lagerwert", "Rang", "Anteil kumuliert", "ABC"])
    daten, e = [], 21
    for i, p in enumerate(pd.read_csv(ROOT / "data/dim_produkt.csv").itertuples(index=False)):
        r, klein = i + 6, p.kategorie in ("Papier", "Zubehör")
        verbrauch = rng.randint(8, 40) if klein else rng.randint(1, 4)
        daten.append([p.produkt_id, p.produkt, p.kategorie, p.stueckkosten, verbrauch * rng.randint(5, 45) + i % 3,
                      verbrauch, rng.choice([5, 10, 14, 21]), 20 if klein else 2,
                      f"=E{r}/F{r}", f"=F{r}*(G{r}+$C$2)", f'=IF(E{r}<=J{r},"Ja","Nein")',
                      f'=IF(K{r}="Ja",ROUNDUP((J{r}+F{r}*$C$3-E{r})/H{r},0)*H{r},0)', f"=L{r}*D{r}",
                      f"=D{r}*E{r}", f"=RANK(N{r},$N$6:$N${e})",
                      f'=SUMIFS($N$6:$N${e},$N$6:$N${e},">="&N{r})/SUM($N$6:$N${e})',
                      f'=IF(P{r}-N{r}/SUM($N$6:$N${e})<0.8,"A",IF(P{r}-N{r}/SUM($N$6:$N${e})<0.95,"B","C"))'])
    assert zeilen(ws, 6, daten, [None, None, None, EURO2, ZAHL, ZAHL, "0", "0", "0.0", ZAHL, None, ZAHL,
                                 EURO, EURO, "0", PROZ, None]) == e
    schreibe(ws, f"A{e + 1}", "Summe", fett=True)
    for s in "MN":
        schreibe(ws, f"{s}{e + 1}", f"=SUM({s}6:{s}{e})", EURO, fett=True)
    regel(ws, f"K6:K{e}", '$K6="Ja"', ROT)
    regel(ws, f"K6:K{e}", '$K6="Nein"', GRUEN)
    ws.freeze_panes = "C6"
    titel(su, "Artikelsuche")
    schreibe(su, "A3", "Produkt wählen")
    schreibe(su, "B3", "Monitor", eingabe=True)
    auswahl(su, "B3", f"Lager!$B$6:$B${e}")
    for r, (t, s, f) in enumerate([("Artikel-Nr.", "A", None), ("Bestand", "E", ZAHL), ("Reichweite (Tage)", "I", "0.0"),
                                   ("Bestellen?", "K", None), ("Bestellmenge", "L", ZAHL), ("ABC-Klasse", "Q", None)], 4):
        schreibe(su, f"A{r}", t)
        schreibe(su, f"B{r}", f"=INDEX(Lager!${s}$6:${s}${e},MATCH($B$3,Lager!$B$6:$B${e},0))", f)
    kopf(su, 12, ["Kategorie", "Lagerwert", "Bestellwert"])
    for r, k in enumerate(["Möbel", "Technik", "Papier", "Zubehör"], 13):
        schreibe(su, f"A{r}", k)
        for s, q in (("B", "N"), ("C", "M")):
            schreibe(su, f"{s}{r}", f"=SUMIFS(Lager!${q}$6:${q}${e},Lager!$C$6:$C${e},$A{r})", EURO)
    diagramm(su, BarChart, "Lagerwert und Bestellwert in Euro", su, [2, 3], 12, 16, "E3")
    sichern(wb, "04_lager_bestellvorschlag.xlsx",
            {"Lager": [12, 19, 12] + [13] * 14, "Artikelsuche": [20, 16, 16]})


def p5_budget():
    rng = random.Random(5)
    wb = neu("Budgetkontrolle nach Kostenstellen", "5 von 9, fortgeschritten",
             "Wo weichen die Kosten vom Budget ab, im Monat und seit Jahresbeginn?",
             "SUMMEWENNS mit Platzhalter, EDATUM, DATUM, zwei Filter, Ampel, kumulierte Werte, Diagramm",
             "Budget pro Monat gleich verteilt. Ampel: grün bis 0 %, gelb bis 5 %, rot über 5 % Überschreitung.")
    be, ve = wb.create_sheet("Bericht"), wb.create_sheet("Verlauf")
    bu, da = wb.create_sheet("Budget"), wb.create_sheet("Buchungen")
    stellen = ["Vertrieb", "Marketing", "IT", "Verwaltung"]
    arten = {"Personal": 42000, "Reisen": 3500, "Software": 5200, "Material": 2600, "Beratung": 6000}
    plan, buch = [], []
    for st in stellen:
        for art, basis in arten.items():
            betrag = round(basis * rng.uniform(.6, 1.4), -2)
            plan.append([st, art, betrag])
            tendenz = rng.uniform(.88, 1.14)
            for m in range(1, 13):
                teile = 1 if art == "Personal" else 3
                for _ in range(teile):
                    streu = rng.uniform(.98, 1.02) if teile == 1 else rng.uniform(.7, 1.3)
                    buch.append([date(2026, m, rng.randint(1, 28)), st, art, round(betrag * tendenz * streu / teile, 2)])
    buch.sort(key=lambda z: z[0])
    kopf(bu, 1, ["Kostenstelle", "Kostenart", "Budget pro Monat"])
    pe = zeilen(bu, 2, plan, [None, None, EURO])
    kopf(da, 1, ["Datum", "Kostenstelle", "Kostenart", "Betrag"])
    de = zeilen(da, 2, buch, [DATUM, None, None, EURO2])
    da.freeze_panes, da.auto_filter.ref = "A2", f"A1:D{de}"
    d = {s: f"Buchungen!${s}$2:${s}${de}" for s in "ABCD"}
    filt = 'IF(Bericht!$B$4="Alle","*",Bericht!$B$4)'
    ist = lambda von, bis, mehr="": (f'SUMIFS({d["D"]},{d["B"]},{filt},{d["A"]},">="&{von},{d["A"]},"<"&{bis}{mehr})')
    budget = lambda mehr="": f"SUMIFS(Budget!$C$2:$C${pe},Budget!$A$2:$A${pe},{filt}{mehr})"
    titel(be, "Budgetbericht 2026")
    schreibe(be, "A3", "Monat (1 bis 12)")
    schreibe(be, "B3", 9, "0", eingabe=True)
    schreibe(be, "A4", "Kostenstelle")
    schreibe(be, "B4", "Alle", eingabe=True)
    auswahl(be, "B3", '"1,2,3,4,5,6,7,8,9,10,11,12"')
    auswahl(be, "B4", f'"Alle,{",".join(stellen)}"')
    kopf(be, 6, ["Kostenart", "Ist Monat", "Budget Monat", "Abweichung", "Ist seit Januar",
                 "Budget seit Januar", "Abweichung", "Abweichung in %", "Ampel"])
    for r, art in enumerate([*arten, "Summe"], 7):
        f = art == "Summe"
        schreibe(be, f"A{r}", art, fett=f)
        k = f",{d['C']},$A{r}"
        formeln = ([f"=SUM({s}7:{s}11)" for s in "BC"] + [None] + [f"=SUM({s}7:{s}11)" for s in "EF"]) if f else [
            "=" + ist("DATE(2026,$B$3,1)", "DATE(2026,$B$3+1,1)", k), "=" + budget(f",Budget!$B$2:$B${pe},$A{r}"), None,
            "=" + ist("DATE(2026,1,1)", "DATE(2026,$B$3+1,1)", k), f"=C{r}*$B$3"]
        for s, formel in zip("BCDEF", formeln):
            schreibe(be, f"{s}{r}", formel or f"=B{r}-C{r}", EURO, fett=f)
        schreibe(be, f"G{r}", f"=E{r}-F{r}", EURO, fett=f)
        schreibe(be, f"H{r}", f"=IF(F{r}=0,0,G{r}/F{r})", PROZ, fett=f)
        schreibe(be, f"I{r}", f'=IF(H{r}>0.05,"Rot",IF(H{r}>0,"Gelb","Grün"))', fett=f)
    for t, farbe in (("Rot", ROT), ("Gelb", GELB), ("Grün", GRUEN)):
        regel(be, "I7:I12", f'$I7="{t}"', farbe)
    kopf(ve, 1, ["Monat", "Ist", "Budget", "Ist kumuliert", "Budget kumuliert"])
    for m in range(1, 13):
        r = m + 1
        schreibe(ve, f"A{r}", date(2026, m, 1), "MM/YYYY")
        schreibe(ve, f"B{r}", "=" + ist(f"$A{r}", f"EDATE($A{r},1)"), EURO)
        schreibe(ve, f"C{r}", "=" + budget(), EURO)
        schreibe(ve, f"D{r}", f"=SUM(B$2:B{r})", EURO)
        schreibe(ve, f"E{r}", f"=SUM(C$2:C{r})", EURO)
    diagramm(be, LineChart, "Ist und Budget pro Monat in Euro", ve, [2, 3], 1, 13, "A15")
    sichern(wb, "05_budgetkontrolle.xlsx", {"Bericht": [18] + [15] * 8, "Verlauf": [12] + [17] * 4,
                                            "Budget": [15, 14, 18], "Buchungen": [13, 15, 14, 14]})


def p6_kunden():
    wb = neu("Kundensegmentierung (RFM)", "6 von 9, fortgeschritten",
             "Welche Kunden sind besonders wertvoll und welche drohen abzuwandern?",
             "MAXWENNS, ZÄHLENWENNS, SUMMEWENNS, QUANTILSRANG, MIN, GANZZAHL, verschachtelte WENN-Logik",
             "RFM = letzter Kauf, Häufigkeit, Umsatz im Jahr 2026. Punkte von 1 bis 5 nach Rang. Segmentgrenzen sind selbst gewählt.")
    ue, ku, da = (wb.create_sheet(n) for n in ("Segmente", "Kunden", "Verkäufe"))
    v = verkaufsdaten()
    v = v[v["datum"] >= "2026-01-01"]
    kopf(da, 1, ["Datum", "Kunde", "Umsatz"])
    de = zeilen(da, 2, [[a.to_pydatetime(), b, c] for a, b, c in v[["datum", "kunde", "umsatz"]].values.tolist()],
                [DATUM, None, EURO2])
    da.freeze_panes = "A2"
    d = {s: f"Verkäufe!${s}$2:${s}${de}" for s in "ABC"}
    kunden = pd.read_csv(ROOT / "data/dim_kunde.csv")
    kopf(ku, 1, ["Kunde", "Region", "Letzter Kauf", "Tage seit Kauf", "Anzahl Käufe", "Umsatz", "R", "F", "M", "Punkte", "Segment"])
    e = len(kunden) + 1
    punkt = lambda s, r: f"MIN(5,INT(PERCENTRANK(${s}$2:${s}${e},{s}{r})*5)+1)"
    zeilen(ku, 2, [[k.kunde, k.region, f'=_xlfn.MAXIFS({d["A"]},{d["B"]},$A{r})', f"=Segmente!$B$3-C{r}",
                    f'=COUNTIFS({d["B"]},$A{r})', f'=SUMIFS({d["C"]},{d["B"]},$A{r})',
                    "=" + punkt("C", r), "=" + punkt("E", r), "=" + punkt("F", r), f"=G{r}+H{r}+I{r}",
                    f'=IF(AND(H{r}>=4,I{r}>=4),IF(G{r}>=3,"Top-Kunde","Gefährdet"),IF(G{r}>=3,"Aktiv","Inaktiv"))']
                   for r, k in enumerate(kunden.itertuples(index=False), 2)],
           [None, None, DATUM, "0", "0", EURO, "0", "0", "0", "0", None])
    ku.freeze_panes, ku.auto_filter.ref = "B2", f"A1:K{e}"
    titel(ue, "Kundensegmente 2026")
    schreibe(ue, "A3", "Stichtag")
    schreibe(ue, "B3", date(2026, 12, 31), DATUM, eingabe=True)
    kopf(ue, 5, ["Segment", "Kunden", "Umsatz", "Anteil am Umsatz", "Umsatz pro Kunde", "Vorschlag"])
    for r, (s, t) in enumerate([("Top-Kunde", "Persönlich betreuen"), ("Gefährdet", "Zeitnah anrufen"),
                                ("Aktiv", "Weitere Produkte anbieten"), ("Inaktiv", "Nur per E-Mail ansprechen")], 6):
        schreibe(ue, f"A{r}", s)
        schreibe(ue, f"B{r}", f"=COUNTIFS(Kunden!$K$2:$K${e},A{r})", "0")
        schreibe(ue, f"C{r}", f"=SUMIFS(Kunden!$F$2:$F${e},Kunden!$K$2:$K${e},A{r})", EURO)
        schreibe(ue, f"D{r}", f"=C{r}/$C$10", PROZ)
        schreibe(ue, f"E{r}", f"=IF(B{r}=0,0,C{r}/B{r})", EURO)
        schreibe(ue, f"F{r}", t)
    schreibe(ue, "A10", "Summe", fett=True)
    schreibe(ue, "B10", "=SUM(B6:B9)", "0", fett=True)
    schreibe(ue, "C10", "=SUM(C6:C9)", EURO, fett=True)
    diagramm(ue, BarChart, "Umsatz nach Segment in Euro", ue, [3], 5, 9, "A13", legende=False)
    sichern(wb, "06_kundensegmentierung.xlsx", {"Segmente": [16, 13, 15, 18, 18, 30],
                                                "Kunden": [13, 10, 14, 11, 11, 14, 6, 6, 6, 9, 14], "Verkäufe": [13, 13, 14]})


def p7_prognose():
    wb = neu("Umsatzprognose 2027", "7 von 9, schwer", "Wie viel Umsatz ist 2027 zu erwarten?",
             "STEIGUNG, ACHSENABSCHNITT, STFEHLERYX, Saisonindex, SUMMENPRODUKT, mittlerer prozentualer Fehler",
             "Linearer Trend mit Saisonindex aus nur zwei Jahren. Der Fehler gilt für bekannte Monate und ist "
             "daher eher zu günstig. Die Spanne (plus/minus 2 Standardfehler) ist eine grobe Orientierung.")
    ue, ws = wb.create_sheet("Ergebnis"), wb.create_sheet("Modell")
    v = verkaufsdaten()
    monat = v.groupby([v["datum"].dt.year, v["datum"].dt.month])["umsatz"].sum().round(2).tolist()
    kopf(ws, 1, ["Nr.", "Monat", "Ist", "Saisonindex", "Saisonbereinigt", "Modell", "Fehler in %", "Untergrenze", "Obergrenze"])
    for i in range(36):
        r, m = i + 2, i % 12
        schreibe(ws, f"A{r}", i + 1, "0")
        schreibe(ws, f"B{r}", date(2025 + i // 12, m + 1, 1), "MM/YYYY")
        if i < 24:
            schreibe(ws, f"C{r}", monat[i], EURO)
            schreibe(ws, f"E{r}", f"=C{r}/D{r}", EURO)
            schreibe(ws, f"G{r}", f"=ABS(C{r}-F{r})/C{r}", PROZ)
        else:
            schreibe(ws, f"H{r}", f"=F{r}-2*Ergebnis!$B$9*D{r}", EURO)
            schreibe(ws, f"I{r}", f"=F{r}+2*Ergebnis!$B$9*D{r}", EURO)
        schreibe(ws, f"D{r}", f"=AVERAGE($C${m + 2}/AVERAGE($C$2:$C$13),$C${m + 14}/AVERAGE($C$14:$C$25))"
                 if i < 12 else f"=D{r - 12}", "0.000")
        schreibe(ws, f"F{r}", f"=(Ergebnis!$B$8+Ergebnis!$B$7*A{r})*D{r}", EURO)
    ws.freeze_panes = "C2"
    titel(ue, "Umsatzprognose 2027")
    for r, (t, f, fm) in enumerate([
            ("Umsatz 2026 (Ist)", "=SUM(Modell!C14:C25)", EURO), ("Umsatz 2027 (Prognose)", "=SUM(Modell!F26:F37)", EURO),
            ("Erwartete Veränderung", "=B4/B3-1", PROZ), ("Mittlerer Fehler 2025 und 2026", "=AVERAGE(Modell!G2:G25)", PROZ),
            ("Trend pro Monat (Steigung)", "=SLOPE(Modell!E2:E25,Modell!A2:A25)", EURO),
            ("Startwert (Achsenabschnitt)", "=INTERCEPT(Modell!E2:E25,Modell!A2:A25)", EURO),
            ("Standardfehler", "=STEYX(Modell!E2:E25,Modell!A2:A25)", EURO)], 3):
        schreibe(ue, f"A{r}", t)
        schreibe(ue, f"B{r}", f, fm, fett=r == 4)
    diagramm(ue, LineChart, "Ist und Modell in Euro", ws, [3, 6], 1, 37, "D3", kat=2)
    sichern(wb, "07_umsatzprognose.xlsx", {"Ergebnis": [34, 16], "Modell": [6, 11, 14, 13, 16, 14, 12, 14, 14]})


def p8_investition():
    wb = neu("Investitionsrechnung mit Szenarien", "8 von 9, komplex", "Lohnt sich die Einführung eines neuen Produkts?",
             "NBW, IKV, INDEX und VERGLEICH, SUMMENPRODUKT, Szenarien, Sensitivitätsanalyse, Kontrollrechnung",
             "Laufzeit 5 Jahre, lineare Abschreibung auf null, Restwert voll versteuert, Verluste sofort verrechenbar. "
             "Alle Werte und Wahrscheinlichkeiten sind erfunden.")
    er, an = wb.create_sheet("Ergebnis"), wb.create_sheet("Annahmen")
    namen = ["Pessimistisch", "Basis", "Optimistisch"]
    titel(an, "Annahmen pro Szenario")
    kopf(an, 3, ["Größe", *namen])
    werte = [("Investition", [250000] * 3, EURO), ("Absatz im 1. Jahr (Stück)", [3200, 4000, 4600], ZAHL),
             ("Wachstum pro Jahr", [.01, .05, .08], PROZ), ("Preis pro Stück", [72, 75, 78], EURO2),
             ("Variable Kosten pro Stück", [44, 42, 41], EURO2), ("Fixkosten pro Jahr", [55000, 50000, 50000], EURO),
             ("Restwert am Ende", [10000, 20000, 30000], EURO), ("Kalkulationszins", [.08] * 3, PROZ),
             ("Steuersatz", [.30] * 3, PROZ), ("Wahrscheinlichkeit", [.25, .50, .25], PROZ)]
    for r, (t, w, f) in enumerate(werte, 4):
        schreibe(an, f"A{r}", t)
        for s, x in zip("BCD", w):
            schreibe(an, f"{s}{r}", x, f, eingabe=True)
    schreibe(an, "A15", "Kontrolle: Summe der Wahrscheinlichkeiten")
    schreibe(an, "B15", '=IF(ROUND(SUM(B13:D13),6)=1,"OK","Prüfen")')
    posten = ["Jahr", "Absatz (Stück)", "Umsatz", "Variable Kosten", "Fixkosten", "Abschreibung", "Gewinn vor Steuern",
              "Steuern", "Investition und Restwert", "Cashflow", "Abzinsungsfaktor", "Barwert", "Barwert kumuliert"]
    for name, q in zip(namen, "BCD"):
        ws = wb.create_sheet(name)
        a = lambda z: f"Annahmen!${q}${z}"
        kopf(ws, 1, ["Posten"] + [f"Jahr {j}" for j in range(6)])
        for r, t in enumerate(posten, 2):
            schreibe(ws, f"A{r}", t, fett=t == "Cashflow")
        for j in range(6):
            s, vor = sp(j + 2), sp(j + 1)
            f = {2: j, 3: f"={a(5)}*(1+{a(6)})^({s}2-1)" if j else 0, 4: f"={s}3*{a(7)}", 5: f"=-{s}3*{a(8)}",
                 6: f"=-{a(9)}" if j else 0, 7: f"=-{a(4)}/5" if j else 0,
                 8: f"=SUM({s}4:{s}7)" + (f"+{s}10" if j == 5 else ""), 9: f"=-{s}8*{a(12)}",
                 10: f"=-{a(4)}" if j == 0 else f"={a(10)}" if j == 5 else 0,
                 11: f"={s}8+{s}9-{s}7" + ("" if j == 5 else f"+{s}10"), 12: f"=1/(1+{a(11)})^{s}2",
                 13: f"={s}11*{s}12", 14: f"={vor}14+{s}13" if j else f"={s}13"}
            for r, x in f.items():
                schreibe(ws, f"{s}{r}", x, "0" if r == 2 else ZAHL if r == 3 else "0.000" if r == 12 else
                         '#,##0 "€";[Red]-#,##0 "€"', fett=r == 11)
    titel(er, "Lohnt sich die Investition?")
    kopf(er, 3, ["Kennzahl", *namen])
    for r, t in enumerate(["Kapitalwert", "Interner Zinsfuß", "Amortisation (abgezinst, Jahre)", "Empfehlung",
                           "Kontrolle Kapitalwert"], 4):
        schreibe(er, f"A{r}", t)
    for name, s in zip(namen, "BCD"):
        schreibe(er, f"{s}4", f"=NPV(Annahmen!{s}11,{name}!C11:G11)+{name}!B11", '#,##0 "€";[Red]-#,##0 "€"', fett=True)
        schreibe(er, f"{s}5", f"=IRR({name}!B11:G11)", PROZ)
        schreibe(er, f"{s}6", f'=IF({name}!G14<0,"Nicht in 5 Jahren",COUNTIF({name}!B14:G14,"<0"))')
        schreibe(er, f"{s}7", f'=IF({s}4>0,"Ja","Nein")')
        schreibe(er, f"{s}8", f'=IF(ABS({s}4-{name}!G14)<0.01,"OK","Prüfen")')
    regel(er, "B7:D7", 'B$7="Ja"', GRUEN)
    regel(er, "B7:D7", 'B$7="Nein"', ROT)
    schreibe(er, "A10", "Erwarteter Kapitalwert (gewichtet)", fett=True)
    schreibe(er, "B10", "=SUMPRODUCT(B4:D4,Annahmen!B13:D13)", '#,##0 "€";[Red]-#,##0 "€"', fett=True)
    schreibe(er, "A12", "Sensitivität: Kapitalwert im gewählten Szenario, wenn Preis und Absatz abweichen", fett=True)
    schreibe(er, "A13", "Szenario wählen")
    schreibe(er, "B13", "Basis", eingabe=True)
    auswahl(er, "B13", f'"{",".join(namen)}"')
    kopf(er, 15, ["Absatz (unten) / Preis (rechts)"])
    stufen = [-.10, -.05, 0, .05, .10]
    for s, x in zip("BCDEF", stufen):
        schreibe(er, f"{s}15", x, '+0%;-0%;0%', fett=True)
    w = lambda z: f"INDEX(Annahmen!$B${z}:$D${z},MATCH($B$13,Annahmen!$B$3:$D$3,0))"
    for r, x in enumerate(stufen, 16):
        schreibe(er, f"A{r}", x, '+0%;-0%;0%', fett=True).alignment = Alignment(horizontal="right")
        for s in "BCDEF":
            schreibe(er, f"{s}{r}",
                     f"=SUMPRODUCT((({w(5)}*(1+$A{r})*(1+{w(6)})^(Basis!$C$2:$G$2-1)*({w(7)}*(1+{s}$15)-{w(8)})-{w(9)})"
                     f"*(1-{w(12)})+{w(4)}/5*{w(12)})/(1+{w(11)})^Basis!$C$2:$G$2)"
                     f"+{w(10)}*(1-{w(12)})/(1+{w(11)})^5-{w(4)}", '#,##0 "€";[Red]-#,##0 "€"')
    regel(er, "B16:F20", "B16>0", GRUEN)
    regel(er, "B16:F20", "B16<=0", ROT)
    schreibe(er, "A21", "Kontrolle: Mitte = Kapitalwert des Szenarios")
    schreibe(er, "B21", '=IF(ABS(D18-INDEX(B4:D4,MATCH(B13,B3:D3,0)))<0.01,"OK","Prüfen")')
    sichern(wb, "08_investitionsrechnung.xlsx", {"Ergebnis": [44] + [17] * 5, "Annahmen": [42, 16, 16, 16],
                                                 **{n: [26] + [14] * 6 for n in namen}})


def p9_finanzmodell():
    wb = neu("Integriertes Finanzmodell", "9 von 9, sehr komplex",
             "Reicht das Geld, und passen Gewinn, Bilanz und Kasse zusammen?",
             "INDEX und VERGLEICH, MAX, MIN, verknüpfte Blätter, Szenarien, Bilanzkontrolle",
             "Forderungen, Vorräte und Verbindlichkeiten werden aus Tagen berechnet (30 Tage pro Monat). Steuern "
             "werden im selben Monat bezahlt, Verluste nicht verrechnet. Keine Umsatzsteuer, keine Ausschüttung.")
    ue, an, gu, bi, cf = (wb.create_sheet(n) for n in ("Übersicht", "Annahmen", "GuV", "Bilanz", "Cashflow"))
    namen, geld = ["Basis", "Umsatzrückgang", "Kunden zahlen später"], '#,##0;[Red]-#,##0;"-"'
    titel(an, "Annahmen")
    kopf(an, 3, ["Größe", *namen, "Aktiv"])
    for r, (t, w, f) in enumerate([
            ("Umsatz im Januar", [240000] * 3, ZAHL), ("Wachstum pro Monat", [.01, -.02, .01], PROZ),
            ("Wareneinsatz (Anteil am Umsatz)", [.58, .60, .58], PROZ), ("Personalkosten pro Monat", [52000] * 3, ZAHL),
            ("Sonstige Kosten pro Monat", [21000] * 3, ZAHL), ("Zahlungsziel Kunden (Tage)", [35, 35, 60], "0"),
            ("Lagerdauer (Tage)", [40, 45, 40], "0"), ("Zahlungsziel Lieferanten (Tage)", [30] * 3, "0"),
            ("Investition im April", [90000] * 3, ZAHL), ("Nutzungsdauer (Monate)", [60] * 3, "0"),
            ("Kreditzins pro Jahr", [.06] * 3, PROZ), ("Tilgung pro Monat", [5000] * 3, ZAHL),
            ("Steuersatz", [.30] * 3, PROZ), ("Mindestbestand Kasse", [25000] * 3, ZAHL)], 4):
        schreibe(an, f"A{r}", t)
        for s, x in zip("BCD", w):
            schreibe(an, f"{s}{r}", x, f, eingabe=True)
        schreibe(an, f"E{r}", f"=INDEX(B{r}:D{r},MATCH(Übersicht!$B$3,$B$3:$D$3,0))", f, fett=True)
    schreibe(an, "A19", "Saisonfaktor", fett=True)
    kopf(an, 20, ["Monat"] + [date(2027, m, 1).strftime("%m/%Y") for m in range(1, 13)])
    schreibe(an, "A21", "Faktor")
    for m, x in enumerate([1, .92, 1.02, .98, .96, .92, .82, .80, 1.08, 1.12, 1.22, 1.16]):
        schreibe(an, f"{sp(m + 2)}21", x, "0.00", eingabe=True)
    a = lambda z: f"Annahmen!$E${z}"
    monate = [date(2027, m, 1).strftime("%m/%Y") for m in range(1, 13)]

    def blatt(ws, text, posten, start):
        """posten: (Name, Formel mit {s} = Spalte und {v} = Vorspalte, Startwert, fett)"""
        titel(ws, text)
        kopf(ws, 3, ["Euro", *(["Start"] if start else []), *monate])
        for r, (name, formel, anfang, fett) in enumerate(posten, 4):
            schreibe(ws, f"A{r}", name, fett=fett)
            if start and anfang is not None:
                eingabe = not isinstance(anfang, str)
                schreibe(ws, f"B{r}", anfang, geld, eingabe=eingabe, fett=fett)
            for m in range(12):
                schreibe(ws, f"{sp(m + 3)}{r}" if start else f"{sp(m + 2)}{r}",
                         formel.format(s=sp(m + 3), v=sp(m + 2), g=sp(m + 2), gv=sp(m + 1), n=m), geld, fett=fett)
        ws.freeze_panes = "B4"

    # GuV und Cashflow beginnen in Spalte B, die Bilanz hat in B den Startwert und ist um eine Spalte versetzt
    blatt(gu, "Gewinn- und Verlustrechnung 2027", [
        ("Umsatz", f"={a(4)}*(1+{a(5)})^{{n}}*Annahmen!{{g}}21", None, False),
        ("Wareneinsatz", f"=-{{g}}4*{a(6)}", None, False), ("Rohertrag", "={g}4+{g}5", None, True),
        ("Personalkosten", f"=-{a(7)}", None, False), ("Sonstige Kosten", f"=-{a(8)}", None, False),
        ("Abschreibung", f"=-MIN(Bilanz!{{g}}4,Bilanz!$B$4/36+IF({{n}}>=3,{a(12)}/{a(13)},0))", None, False),
        ("Betriebsergebnis", "=SUM({g}6:{g}9)", None, True), ("Zinsen", f"=-Bilanz!{{g}}10*{a(14)}/12", None, False),
        ("Gewinn vor Steuern", "={g}10+{g}11", None, True), ("Steuern", f"=-MAX(0,{{g}}12)*{a(16)}", None, False),
        ("Gewinn nach Steuern", "={g}12+{g}13", None, True)], False)
    blatt(bi, "Bilanz 2027", [
        ("Anlagevermögen", "={v}4+GuV!{g}9-Cashflow!{g}9", 72000, False),
        ("Vorräte", f"=-GuV!{{g}}5*{a(10)}/30", 180000, False), ("Forderungen", f"=GuV!{{g}}4*{a(9)}/30", 270000, False),
        ("Kasse", "=Cashflow!{g}14", 90000, False), ("Summe Vermögen", "=SUM({s}4:{s}7)", "=SUM(B4:B7)", True),
        ("Eigenkapital", "={v}9+GuV!{g}14", "=B8-B10-B11", False), ("Darlehen", "={v}10+Cashflow!{g}11", 180000, False),
        ("Verbindlichkeiten", f"=-GuV!{{g}}5*{a(11)}/30", 140000, False),
        ("Summe Kapital", "=SUM({s}9:{s}11)", "=SUM(B9:B11)", True),
        ("Kontrolle (muss 0 sein)", "=ROUND({s}8-{s}12,2)", "=ROUND(B8-B12,2)", False)], True)
    blatt(cf, "Cashflow 2027", [
        ("Gewinn nach Steuern", "=GuV!{g}14", None, False), ("Abschreibung", "=-GuV!{g}9", None, False),
        ("Veränderung Vorräte und Forderungen", "=SUM(Bilanz!{v}5:{v}6)-SUM(Bilanz!{s}5:{s}6)", None, False),
        ("Veränderung Verbindlichkeiten", "=Bilanz!{s}11-Bilanz!{v}11", None, False),
        ("Cashflow aus dem Geschäft", "=SUM({g}4:{g}7)", None, True),
        ("Investition", f"=IF({{n}}=3,-{a(12)},0)", None, False), ("Cashflow nach Investition", "={g}8+{g}9", None, True),
        ("Tilgung", f"=-MIN({a(15)},Bilanz!{{v}}10)", None, False), ("Veränderung der Kasse", "={g}10+{g}11", None, True),
        ("Kasse am Monatsanfang", "=Bilanz!{v}7", None, False), ("Kasse am Monatsende", "={g}13+{g}12", None, True)], False)
    titel(ue, "Finanzplan 2027")
    schreibe(ue, "A3", "Szenario wählen")
    schreibe(ue, "B3", "Basis", eingabe=True)
    auswahl(ue, "B3", "Annahmen!$B$3:$D$3")
    kopf(ue, 5, ["Kennzahl", "Wert"])
    for r, (t, f, fm) in enumerate([
            ("Umsatz im Jahr", "=SUM(GuV!B4:M4)", EURO), ("Gewinn nach Steuern", "=SUM(GuV!B14:M14)", EURO),
            ("Cashflow aus dem Geschäft", "=SUM(Cashflow!B8:M8)", EURO), ("Kasse am Jahresende", "=Cashflow!M14", EURO),
            ("Tiefster Kassenstand", "=MIN(Cashflow!B14:M14)", EURO),
            ("Monat des Tiefststands", "=INDEX(Cashflow!B3:M3,MATCH(B10,Cashflow!B14:M14,0))", None),
            ("Zusätzlicher Finanzbedarf", f"=MAX(0,{a(17)}-B10)", EURO),
            ("Eigenkapitalquote am Jahresende", "=Bilanz!N9/Bilanz!N8", PROZ),
            ("Bilanzkontrolle", '=IF(SUMPRODUCT(ABS(Bilanz!B13:N13))=0,"OK","Prüfen")', None)], 6):
        schreibe(ue, f"A{r}", t)
        schreibe(ue, f"B{r}", f, fm).alignment = Alignment(horizontal="right")
    regel(ue, "B14", '$B$14="OK"', GRUEN)
    regel(ue, "B12", "$B$12>0", ROT)
    # Hilfstabelle für das Diagramm
    kopf(ue, 20, ["Monat", "Kasse", "Mindestbestand"])
    for m in range(12):
        schreibe(ue, f"A{21 + m}", f"=Cashflow!{sp(m + 2)}3")
        schreibe(ue, f"B{21 + m}", f"=Cashflow!{sp(m + 2)}14", EURO)
        schreibe(ue, f"C{21 + m}", f"={a(17)}", EURO)
    diagramm(ue, LineChart, "Kasse am Monatsende in Euro", ue, [2, 3], 20, 32, "E3", null=False)
    sichern(wb, "09_finanzmodell.xlsx", {"Übersicht": [34, 22, 16], "Annahmen": [34, 16, 16, 21] + [13] * 9,
                                         **{n: [36] + [11] * 13 for n in ("GuV", "Bilanz", "Cashflow")}})


if __name__ == "__main__":
    ZIEL.mkdir(parents=True, exist_ok=True)
    for bauen in (p1_reisekosten, p2_angebot, p3_offene_posten, p4_lager,
                  p5_budget, p6_kunden, p7_prognose, p8_investition, p9_finanzmodell):
        bauen()
        print(bauen.__name__, "fertig")
