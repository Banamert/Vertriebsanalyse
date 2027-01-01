"""Erzeugt fiktive Verkaufsdaten eines erfundenen B2B-Händlers für Bürobedarf.

Ergebnis ist ein Sternschema für SQL, Power BI und Tableau (2025 und 2026).
"""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

DATEN = Path(__file__).resolve().parents[1] / "data"
# Annahmen der Simulation
WACHSTUM = {"Nord": 1.02, "Ost": 0.93, "Süd": 1.14, "West": 1.07}
KUNDEN_JE_REGION = {"Nord": 28, "Ost": 22, "Süd": 36, "West": 34}
SAISON = [1.05, .95, 1.05, .98, .95, .90, .80, .78, 1.10, 1.12, 1.20, 1.12]
PLANWACHSTUM = 1.06
BRANCHEN = ["Industrie", "Handel", "IT", "Beratung", "Bildung"]
# Kategorie: (Kostenanteil am Listenpreis, Mengenbereich, {Produkt: Listenpreis})
SORTIMENT = {
    "Möbel": (.66, (1, 8), {"Schreibtisch": 420, "Bürostuhl": 310,
                            "Regal": 180, "Konferenztisch": 890}),
    "Technik": (.76, (1, 10), {"Monitor": 260, "Drucker": 340,
                               "Dockingstation": 170, "Headset": 95}),
    "Papier": (.58, (10, 80), {"Kopierpapier": 24, "Notizblöcke": 9,
                               "Umschläge": 14, "Etiketten": 12}),
    "Zubehör": (.45, (5, 40), {"Ordner": 6, "Stifte-Set": 11,
                               "Schreibtischlampe": 48, "Whiteboard": 75}),
}


def main():
    rng = random.Random(7)  # fester Startwert: immer dieselben Daten
    DATEN.mkdir(exist_ok=True)

    produkte = [
        {"produkt_id": f"P{i:02d}", "produkt": name, "kategorie": kat,
         "listenpreis": preis, "stueckkosten": round(preis * SORTIMENT[kat][0], 2)}
        for i, (kat, name, preis) in enumerate(
            ((k, n, p) for k, (_, _, art) in SORTIMENT.items() for n, p in art.items()), 1)]

    kunden, gewichte = [], []
    for region, anzahl in KUNDEN_JE_REGION.items():
        for _ in range(anzahl):
            kunden.append({"kunde_id": f"K{len(kunden) + 1:03d}",
                           "kunde": f"Kunde {len(kunden) + 1:03d}",
                           "branche": rng.choice(BRANCHEN), "region": region})
            gewichte.append(min(rng.paretovariate(1.1), 25))  # wenige große Kunden

    zeilen = []
    for jahr in (2025, 2026):
        for monat in range(1, 13):
            tage = ((date(jahr, monat, 28) + timedelta(days=4)).replace(day=1)
                    - timedelta(days=1)).day
            faktor = [g * (WACHSTUM[k["region"]] if jahr == 2026 else 1)
                      for g, k in zip(gewichte, kunden)]
            n = round(240 * SAISON[monat - 1] * sum(faktor) / sum(gewichte))
            for _ in range(n):
                kunde = rng.choices(kunden, faktor)[0]
                produkt = rng.choice(produkte)
                menge = rng.randint(*SORTIMENT[produkt["kategorie"]][1])
                rabatt = rng.choices([0, .05, .10, .20], [50, 25, 17, 8])[0]
                zeilen.append({
                    "datum": date(jahr, monat, rng.randint(1, tage)),
                    "kunde_id": kunde["kunde_id"], "produkt_id": produkt["produkt_id"],
                    "menge": menge, "rabatt": rabatt,
                    "umsatz": round(menge * produkt["listenpreis"] * (1 - rabatt), 2),
                    "kosten": round(menge * produkt["stueckkosten"], 2)})
    verkaeufe = pd.DataFrame(zeilen).sort_values("datum", kind="stable")
    verkaeufe.insert(0, "verkauf_id", range(1, len(verkaeufe) + 1))

    # Plan 2026: Vorjahresumsatz der Region plus 6 %, verteilt nach Saison
    region = verkaeufe["kunde_id"].map({k["kunde_id"]: k["region"] for k in kunden})
    vorjahr = verkaeufe[[d.year == 2025 for d in verkaeufe["datum"]]].groupby(region)["umsatz"].sum()
    plan = [{"monat": date(2026, m, 1), "region": r,
             "plan_umsatz": round(vorjahr[r] * PLANWACHSTUM * SAISON[m - 1] / sum(SAISON), -2)}
            for m in range(1, 13) for r in WACHSTUM]

    tag = pd.date_range("2025-01-01", "2026-12-31")
    tabellen = {
        "fakt_verkaeufe": verkaeufe,
        "fakt_plan": pd.DataFrame(plan),
        "dim_datum": pd.DataFrame({"datum": tag.date, "jahr": tag.year,
                                   "quartal": [f"Q{q}" for q in tag.quarter],
                                   "monat_nr": tag.month}),
        "dim_kunde": pd.DataFrame(kunden),
        "dim_produkt": pd.DataFrame(produkte),
        "dim_region": pd.DataFrame({"region": list(WACHSTUM)}),
    }
    # Eine Excel-Datei mit allen Tabellen erleichtert den Import in Power BI und Tableau
    with pd.ExcelWriter(DATEN / "datenmodell.xlsx", date_format="DD.MM.YYYY") as xl:
        for name, df in tabellen.items():
            df.to_csv(DATEN / f"{name}.csv", index=False)
            df.to_excel(xl, sheet_name=name, index=False)
            print(f"{name}: {len(df)} Zeilen")


if __name__ == "__main__":
    main()
