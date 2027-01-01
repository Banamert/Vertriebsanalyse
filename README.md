# Vertriebsanalyse

Umsatz, Marge und Planerfüllung eines erfundenen B2B-Händlers für Bürobedarf, ausgewertet mit SQL, Python und Excel.

> **Alle Daten sind frei erfunden** und mit einem Python-Skript simuliert.

**[Interaktives Web-Dashboard öffnen](https://banamert.github.io/Vertriebsanalyse/)**

[![Web-Dashboard](docs/vorschau.png)](https://banamert.github.io/Vertriebsanalyse/)

## Projekt auf einen Blick

| Geschäftsfrage | Analyse |
|---|---|
| Wie entwickelt sich der Umsatz? | Vorjahresvergleich, Plan-Ist und Umsatzbrücke |
| Welche Produkte sind rentabel? | Deckungsbeitrag und Marge nach Kategorie |
| Wie konzentriert ist der Umsatz? | ABC-Analyse und Kaufserien |
| Welche Auswirkungen haben Rabatte? | Umsatz und Marge nach Rabattstufe |

**Werkzeuge:** Python (pandas, matplotlib), SQLite (SQL), Excel (openpyxl). Die simulierten Daten sind reproduzierbar (fester Zufallsstartwert 7).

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
| `excel/` | Dashboard mit Regionsfilter und neun Excel-Projekte |
| `docs/` | Web-Dashboard für GitHub Pages (HTML und JavaScript) |
| `powerbi/` | [Power-BI-Bericht](powerbi) als PBIP-Projekt |
| `bilder/` | Diagramme |
| `fortgeschritten/` | [Umsatzbrücke, Kaufserien, kumulierter Plan](fortgeschritten) |

## Excel-Projekte von leicht bis komplex

Neun eigenständige Dateien in `excel/projekte/`. Jede enthält ein Info-Blatt mit Fragestellung, Funktionen und Annahmen.

| Nr. | Projekt | Niveau | Schwerpunkt |
|---|---|---|---|
| 1 | [Reisekostenabrechnung](excel/projekte/01_reisekosten.xlsx) | leicht | SUMME, SUMMEWENN, absolute Bezüge |
| 2 | [Angebotskalkulation](excel/projekte/02_angebotskalkulation.xlsx) | leicht | SVERWEIS, Rabattstaffel, Auswahlliste |
| 3 | [Offene Posten](excel/projekte/03_offene_posten.xlsx) | mittel | Fälligkeiten, ZÄHLENWENNS, bedingte Formatierung |
| 4 | [Lager und Bestellvorschlag](excel/projekte/04_lager_bestellvorschlag.xlsx) | mittel | INDEX/VERGLEICH, Meldebestand, ABC-Analyse |
| 5 | [Budgetkontrolle](excel/projekte/05_budgetkontrolle.xlsx) | fortgeschritten | Plan-Ist mit zwei Filtern und Ampel |
| 6 | [Kundensegmentierung](excel/projekte/06_kundensegmentierung.xlsx) | fortgeschritten | RFM-Analyse, MAXWENNS, QUANTILSRANG |
| 7 | [Umsatzprognose 2027](excel/projekte/07_umsatzprognose.xlsx) | schwer | Trend, Saisonindex, Prognosefehler |
| 8 | [Investitionsrechnung](excel/projekte/08_investitionsrechnung.xlsx) | komplex | Kapitalwert, IKV, Szenarien, Sensitivität |
| 9 | [Integriertes Finanzmodell](excel/projekte/09_finanzmodell.xlsx) | sehr komplex | GuV, Bilanz und Cashflow verknüpft, drei Szenarien |

## Ausführen

```bash
pip install -r requirements.txt
python src/daten_erzeugen.py
python src/analyse.py
python src/excel_erstellen.py
python src/excel_projekte.py
python fortgeschritten/analyse.py
python src/powerbi_erstellen.py
python src/dashboard_erstellen.py
```

## Qualitätsprüfung

Nach den obigen fünf Python-Befehlen lässt sich das Projekt mit folgendem Befehl prüfen:

```bash
python -m unittest discover -s tests -v
```

Die fünf Tests prüfen Schlüssel und Datenbeziehungen, Umsatz- und Kostenberechnung, alle acht SQL-Abfragen, Excel-Dateien (Struktur/Formeln) und vier PNG-Diagramme. Die Umsatzbrücke darf wegen separater Rundung auf volle Euro geringfügig abweichen. Excel-Formelergebnisse müssen in Excel berechnet werden; der Strukturtest ersetzt diese Berechnung nicht.

## Grenzen

Wachstum je Region, Saison, Preise und Rabatte sind Annahmen der Simulation. Die Ergebnisse zeigen die Methode und beschreiben kein echtes Unternehmen.
