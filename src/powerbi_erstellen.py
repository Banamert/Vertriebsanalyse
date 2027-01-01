"""Erstellt das Power-BI-Projekt (PBIP) als Textdateien: Datenmodell in TMDL, Bericht in PBIR."""
import json
import shutil
import uuid
from pathlib import Path

ZIEL = Path(__file__).resolve().parents[1] / "powerbi"
MODELL = ZIEL / "Vertrieb.SemanticModel"
BERICHT = ZIEL / "Vertrieb.Report"
SCHEMA = "https://developer.microsoft.com/json-schemas/fabric/item/"
EURO, PROZ, ZAHL = '#,0\\ "€"', "0.0%", "#,0"

# Tabelle: {Spalte: Typ}
TABELLEN = {
    "fakt_verkaeufe": {"verkauf_id": "int64", "datum": "date", "kunde_id": "string", "produkt_id": "string",
                       "menge": "int64", "rabatt": "double", "umsatz_betrag": "double", "kosten": "double"},
    "fakt_plan": {"monat": "date", "region": "string", "plan_umsatz": "double"},
    "dim_datum": {"datum": "date", "jahr": "int64", "quartal": "string", "monat_nr": "int64", "monat": "string"},
    "dim_kunde": {"kunde_id": "string", "kunde": "string", "branche": "string", "region": "string"},
    "dim_produkt": {"produkt_id": "string", "produkt": "string", "kategorie": "string",
                    "listenpreis": "double", "stueckkosten": "double"},
    "dim_region": {"region": "string"},
}
# Ein Measure darf nicht so heißen wie eine Spalte derselben Tabelle, deshalb wird umsatz umbenannt
QUELLSPALTE = {"umsatz_betrag": "umsatz"}
SCHLUESSEL = {("dim_datum", "datum"), ("dim_kunde", "kunde_id"), ("dim_produkt", "produkt_id"), ("dim_region", "region")}
BEZIEHUNGEN = [("fakt_verkaeufe", "datum", "dim_datum", "datum"), ("fakt_verkaeufe", "kunde_id", "dim_kunde", "kunde_id"),
               ("fakt_verkaeufe", "produkt_id", "dim_produkt", "produkt_id"), ("dim_kunde", "region", "dim_region", "region"),
               ("fakt_plan", "region", "dim_region", "region"), ("fakt_plan", "monat", "dim_datum", "datum")]
MEASURES = [
    ("Umsatz", "SUM(fakt_verkaeufe[umsatz_betrag])", EURO, "Umsatz nach Rabatt"),
    ("Deckungsbeitrag", "[Umsatz] - SUM(fakt_verkaeufe[kosten])", EURO, "Umsatz minus Stückkosten"),
    ("Marge", "DIVIDE([Deckungsbeitrag], [Umsatz])", PROZ, "Deckungsbeitrag geteilt durch Umsatz"),
    ("Umsatz Vorjahr", "CALCULATE([Umsatz], SAMEPERIODLASTYEAR(dim_datum[datum]))", EURO, "Gleicher Zeitraum im Vorjahr"),
    ("Wachstum", "DIVIDE([Umsatz] - [Umsatz Vorjahr], [Umsatz Vorjahr])", PROZ, "Veränderung zum Vorjahr"),
    ("Plan", "IF(ISFILTERED(dim_produkt) || ISFILTERED(dim_kunde), BLANK(), SUM(fakt_plan[plan_umsatz]))", EURO,
     "Den Plan gibt es nur pro Region und Monat, deshalb leer bei Filter auf Produkt oder Kunde"),
    ("Planabweichung", "DIVIDE([Umsatz] - [Plan], [Plan])", PROZ, "Abweichung des Umsatzes vom Plan"),
    ("Umsatz kumuliert", "TOTALYTD([Umsatz], dim_datum[datum])", EURO, "Umsatz seit Jahresbeginn"),
    ("Plan kumuliert", "TOTALYTD([Plan], dim_datum[datum])", EURO, "Plan seit Jahresbeginn"),
    ("Umsatz Top 10 Kunden", "CALCULATE([Umsatz], TOPN(10, ALLSELECTED(dim_kunde), [Umsatz]))", EURO,
     "Umsatz der zehn größten Kunden in der aktuellen Auswahl"),
    ("Anteil Top 10 Kunden", "DIVIDE([Umsatz Top 10 Kunden], [Umsatz])", PROZ, "Abhängigkeit von Großkunden"),
    ("Rabattquote", "DIVIDE(SUMX(fakt_verkaeufe, fakt_verkaeufe[menge] * RELATED(dim_produkt[listenpreis])) - [Umsatz], "
     "SUMX(fakt_verkaeufe, fakt_verkaeufe[menge] * RELATED(dim_produkt[listenpreis])))", PROZ,
     "Nachlass im Verhältnis zum Umsatz nach Listenpreis"),
]


def kennung(*teile):
    return uuid.uuid5(uuid.NAMESPACE_URL, "vertriebsanalyse/" + "/".join(teile))


def text(pfad, inhalt):
    pfad.parent.mkdir(parents=True, exist_ok=True)
    pfad.write_text(inhalt, encoding="utf-8")


def js(pfad, inhalt):
    text(pfad, json.dumps(inhalt, ensure_ascii=False, indent=2))


# ---------- Datenmodell ----------
def tabelle(name, spalten):
    z = [f"table {name}", f"\tlineageTag: {kennung(name)}"]
    if name == "dim_datum":
        z.append("\tdataCategory: Time")
    if name == "fakt_verkaeufe":
        for m, dax, fmt, info in MEASURES:
            z += ["", f"\t/// {info}", f"\tmeasure '{m}' = {dax}", f"\t\tformatString: {fmt}",
                  f"\t\tlineageTag: {kennung('measure', m)}"]
    for s, typ in spalten.items():
        z += ["", f"\tcolumn {s}", f"\t\tdataType: {'dateTime' if typ == 'date' else typ}"]
        if (name, s) in SCHLUESSEL:
            z.append("\t\tisKey")
        if typ == "date":
            z.append("\t\tformatString: dd.mm.yyyy")
        z += [f"\t\tlineageTag: {kennung(name, s)}", "\t\tsummarizeBy: none", f"\t\tsourceColumn: {QUELLSPALTE.get(s, s)}"]
        if s == "monat" and name == "dim_datum":
            z.append("\t\tsortByColumn: monat_nr")
    m_typ = {"date": "type date", "int64": "Int64.Type", "double": "type number", "string": "type text"}
    quelle = {s: t for s, t in spalten.items() if not (name == "dim_datum" and s == "monat")}
    typen = ", ".join(f'{{"{QUELLSPALTE.get(s, s)}", {m_typ[t]}}}' for s, t in quelle.items())
    m = ["let",
         f'    Quelle = Csv.Document(File.Contents(Datenordner & "{name}.csv"), '
         f'[Delimiter = ",", Columns = {len(quelle)}, Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),',
         "    Kopfzeile = Table.PromoteHeaders(Quelle, [PromoteAllScalars = true]),",
         f'    Typen = Table.TransformColumnTypes(Kopfzeile, {{{typen}}}, "en-US")']
    ende = "Typen"
    if name == "dim_datum":
        monate = ", ".join(f'"{x}"' for x in "Jan Feb Mär Apr Mai Jun Jul Aug Sep Okt Nov Dez".split())
        m[-1] += ","
        m.append(f'    Monatsname = Table.AddColumn(Typen, "monat", each {{{monate}}}{{[monat_nr] - 1}}, type text)')
        ende = "Monatsname"
    m += ["in", f"    {ende}"]
    z += ["", f"\tpartition {name} = m", "\t\tmode: import", "\t\tsource ="] + ["\t\t\t\t" + x for x in m]
    return "\n".join(z) + "\n"


def modell():
    d = MODELL / "definition"
    js(MODELL / "definition.pbism", {"$schema": SCHEMA + "semanticModel/definitionProperties/1.0.0/schema.json",
                                     "version": "4.0", "settings": {}})
    text(d / "database.tmdl", "database\n\tcompatibilityLevel: 1601\n")
    text(d / "model.tmdl", "model Model\n\tculture: de-DE\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n"
         "\tdiscourageImplicitMeasures\n\tsourceQueryCulture: de-DE\n\tdataAccessOptions\n\t\tlegacyRedirects\n"
         "\t\treturnErrorValuesAsNull\n\nannotation __PBI_TimeIntelligenceEnabled = 0\n\n"
         + "\n".join(f"ref table {t}" for t in TABELLEN) + "\n")
    text(d / "expressions.tmdl", '/// Ordner mit den CSV-Dateien, mit Backslash am Ende\n'
         'expression Datenordner = "C:\\Projekte\\Vertriebsanalyse\\data\\" '
         'meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n'
         f"\tlineageTag: {kennung('Datenordner')}\n\n\tannotation PBI_ResultType = Text\n")
    text(d / "relationships.tmdl", "\n".join(
        f"relationship {kennung(a, b, c, e)}\n\tfromColumn: {a}.{b}\n\ttoColumn: {c}.{e}\n" for a, b, c, e in BEZIEHUNGEN))
    for name, spalten in TABELLEN.items():
        text(d / "tables" / f"{name}.tmdl", tabelle(name, spalten))


# ---------- Bericht ----------
def feld(name):
    """'Umsatz' ist ein Measure, 'dim_region.region' eine Spalte."""
    if "." in name:
        t, s = name.split(".")
        return {"field": {"Column": {"Expression": {"SourceRef": {"Entity": t}}, "Property": s}},
                "queryRef": name, "nativeQueryRef": s}
    return {"field": {"Measure": {"Expression": {"SourceRef": {"Entity": "fakt_verkaeufe"}}, "Property": name}},
            "queryRef": f"fakt_verkaeufe.{name}", "nativeQueryRef": name}


def wert(x):
    return {"expr": {"Literal": {"Value": x}}}


def visual(seite, nr, typ, ort, rollen=None, titel=None, sortierung=None, objekte=None):
    x, y, b, h = ort
    name = kennung(seite, str(nr)).hex[:20]
    v = {"visualType": typ}
    if rollen:
        zustand = {}
        for rolle, felder in rollen.items():
            zustand[rolle] = {"projections": [
                {**feld(f), "active": True} if "." in f and typ not in ("tableEx",) and i == 0 else feld(f)
                for i, f in enumerate(felder)]}
        v["query"] = {"queryState": zustand}
        if sortierung:
            v["query"]["sortDefinition"] = {"sort": [{"field": feld(sortierung[0])["field"], "direction": sortierung[1]}]}
    if objekte:
        v["objects"] = objekte
    if titel:
        v["visualContainerObjects"] = {"title": [{"properties": {"show": wert("true"), "text": wert(f"'{titel}'")}}]}
    v["drillFilterOtherVisuals"] = True
    js(BERICHT / "definition/pages" / seite / "visuals" / name / "visual.json", {
        "$schema": SCHEMA + "report/definition/visualContainer/2.0.0/schema.json", "name": name,
        "position": {"x": x, "y": y, "z": nr * 1000, "height": h, "width": b, "tabOrder": nr * 1000}, "visual": v})


def ueberschrift(seite, inhalt):
    visual(seite, 0, "textbox", (24, 12, 900, 52), objekte={"general": [{"properties": {"paragraphs": [
        {"textRuns": [{"value": inhalt, "textStyle": {"fontWeight": "bold", "fontSize": "20pt"}}]}]}}]})


def karten(seite, namen, y=76):
    breite = (1232 - 12 * (len(namen) - 1)) / len(namen)
    for i, n in enumerate(namen):
        visual(seite, i + 1, "card", (24 + i * (breite + 12), y, breite, 104), {"Values": [n]})


def seite(name, titel):
    spalte = {"Expression": {"SourceRef": {"Entity": "dim_datum"}}, "Property": "jahr"}
    js(BERICHT / "definition/pages" / name / "page.json", {
        "$schema": SCHEMA + "report/definition/page/2.0.0/schema.json", "name": name, "displayName": titel,
        "displayOption": "FitToPage", "height": 720, "width": 1280,
        "filterConfig": {"filters": [{
            "name": kennung(name, "filter").hex[:20], "field": {"Column": spalte}, "type": "Categorical",
            "filter": {"Version": 2, "From": [{"Name": "d", "Entity": "dim_datum", "Type": 0}], "Where": [
                {"Condition": {"In": {"Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "d"}},
                                                                 "Property": "jahr"}}],
                                      "Values": [[{"Literal": {"Value": "2026L"}}]]}}}]},
            "howCreated": "User"}]}})


def bericht():
    d = BERICHT / "definition"
    js(BERICHT / "definition.pbir", {"$schema": SCHEMA + "report/definitionProperties/2.0.0/schema.json",
                                     "version": "4.0", "datasetReference": {"byPath": {"path": "../Vertrieb.SemanticModel"}}})
    js(d / "version.json", {"$schema": SCHEMA + "report/definition/versionMetadata/1.0.0/schema.json", "version": "2.0.0"})
    js(d / "report.json", {"$schema": SCHEMA + "report/definition/report/3.0.0/schema.json", "themeCollection": {}})
    a, b = (kennung(x).hex[:20] for x in ("Übersicht", "Details"))
    js(d / "pages/pages.json", {"$schema": SCHEMA + "report/definition/pagesMetadata/1.0.0/schema.json",
                                "pageOrder": [a, b], "activePageName": a})
    seite(a, "Übersicht")
    ueberschrift(a, "Vertrieb 2026: Übersicht (fiktive Daten)")
    karten(a, ["Umsatz", "Wachstum", "Planabweichung", "Deckungsbeitrag", "Marge"])
    visual(a, 7, "slicer", (24, 196, 200, 250), {"Values": ["dim_region.region"]}, "Region")
    visual(a, 8, "slicer", (24, 458, 200, 250), {"Values": ["dim_produkt.kategorie"]}, "Kategorie")
    visual(a, 9, "lineChart", (236, 196, 1020, 250), {"Category": ["dim_datum.monat"], "Y": ["Umsatz", "Umsatz Vorjahr"]},
           "Umsatz pro Monat im Vergleich zum Vorjahr", ("dim_datum.monat", "Ascending"))
    visual(a, 10, "clusteredBarChart", (236, 458, 504, 250), {"Category": ["dim_region.region"], "Y": ["Planabweichung"]},
           "Abweichung vom Plan nach Region", ("Planabweichung", "Descending"))
    visual(a, 11, "clusteredBarChart", (752, 458, 504, 250), {"Category": ["dim_produkt.kategorie"], "Y": ["Deckungsbeitrag"]},
           "Deckungsbeitrag nach Kategorie", ("Deckungsbeitrag", "Descending"))
    seite(b, "Details")
    ueberschrift(b, "Vertrieb 2026: Details (fiktive Daten)")
    karten(b, ["Anteil Top 10 Kunden", "Rabattquote", "Umsatz Top 10 Kunden"])
    visual(b, 7, "lineChart", (24, 196, 610, 250), {"Category": ["dim_datum.monat"], "Y": ["Umsatz kumuliert", "Plan kumuliert"]},
           "Umsatz und Plan seit Jahresbeginn", ("dim_datum.monat", "Ascending"))
    visual(b, 8, "pivotTable", (24, 458, 610, 250), {"Rows": ["dim_produkt.kategorie", "dim_produkt.produkt"],
                                                     "Values": ["Umsatz", "Deckungsbeitrag", "Marge", "Wachstum"]},
           "Produkte")
    visual(b, 9, "tableEx", (646, 196, 610, 512), {"Values": ["dim_kunde.kunde", "dim_kunde.region", "dim_kunde.branche",
                                                              "Umsatz", "Marge", "Wachstum"]},
           "Kunden nach Umsatz", ("Umsatz", "Descending"))


if __name__ == "__main__":
    for ordner in (MODELL, BERICHT):  # nur selbst erzeugte Ordner neu aufbauen
        shutil.rmtree(ordner / "definition", ignore_errors=True)
    modell()
    bericht()
    js(ZIEL / "Vertrieb.pbip", {"$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
                               "version": "1.0", "artifacts": [{"report": {"path": "Vertrieb.Report"}}],
                               "settings": {"enableAutoRecovery": True}})
