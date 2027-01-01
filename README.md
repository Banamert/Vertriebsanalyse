# Vertriebsanalyse

Umsatz, Marge und Planerfüllung eines erfundenen B2B-Händlers für Bürobedarf, ausgewertet mit SQL, Python und Excel.

> **Alle Daten sind frei erfunden** und mit einem Python-Skript simuliert.

## Ergebnisse 2026

- Der Umsatz stieg um 5,3 % auf 3,34 Mio. €, blieb aber 0,7 % unter dem Plan.
- Süd lag 20,1 % über dem Plan, Nord 16,8 % darunter.
- Möbel bringen den meisten Umsatz, Zubehör hat die höchste Marge (52,9 %).
- 51 von 120 Kunden sorgen für rund 80 % des Umsatzes.
- Ohne Rabatt liegt die Marge bei 36,0 %, bei 20 % Rabatt nur bei 20,4 %.

![Monatsumsatz](bilder/umsatz.png)

![Abweichung vom Plan](bilder/plan_ist.png)

![Marge nach Rabattstufe](bilder/rabatt_marge.png)

## Was würde ich empfehlen?

1. In Nord zuerst klären, ob der Plan zu hoch war oder Kunden weniger kaufen.
2. Rabatte von 20 % nur noch mit Freigabe vergeben.
3. Zubehör gezielt zu Möbeln und Technik mit anbieten.

## Datenmodell

Sternschema mit zwei Faktentabellen (`fakt_verkaeufe`, `fakt_plan`) und den Dimensionen Datum, Kunde, Produkt und Region.

| Ordner | Inhalt |
|---|---|
| `data/` | Tabellen als CSV und gesammelt in `datenmodell.xlsx` |
| `sql/` | Vorjahresvergleich, Marge, Plan-Ist, ABC-Analyse, Rabatte (SQLite) |
| `src/` | Python-Skripte |
| `excel/` | Dashboard mit Regionsfilter |
| `bilder/` | Diagramme |

## Ausführen

```bash
pip install -r requirements.txt
python src/daten_erzeugen.py
python src/analyse.py
python src/excel_erstellen.py
```

## Grenzen

Wachstum je Region, Saison, Preise und Rabatte sind Annahmen der Simulation. Die Ergebnisse zeigen die Methode und beschreiben kein echtes Unternehmen.
