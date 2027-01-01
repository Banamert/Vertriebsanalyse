# Power-BI-Bericht

Bericht mit zwei Seiten zum Vertrieb 2026, gespeichert als Power-BI-Projekt (PBIP). Alle Daten sind erfunden.

- **Übersicht:** Umsatz, Wachstum, Planabweichung, Deckungsbeitrag und Marge, mit Filtern für Region und Kategorie
- **Details:** Umsatz und Plan seit Jahresbeginn, Produkte, Kunden, Anteil der zehn größten Kunden, Rabattquote

**Modell:** Sternschema mit 6 Tabellen, 6 Beziehungen und 12 Measures.

> Stand: Die Dateien sind gegen die JSON-Schemas von Microsoft geprüft. Der erste Test in Power BI Desktop steht noch aus.

## Öffnen

1. Repository als ZIP herunterladen und nach `C:\Projekte\Vertriebsanalyse` entpacken.
2. `powerbi/Vertrieb.pbip` in Power BI Desktop öffnen und **Aktualisieren** wählen.
3. Bei einem anderen Ordner: **Daten transformieren → Parameter bearbeiten** und `Datenordner` anpassen, mit `\` am Ende.

## Kontrollwerte für 2026 ohne Filter

| Kennzahl | Wert |
|---|---|
| Umsatz | 3.339.420 € |
| Wachstum | 5,3 % |
| Planabweichung | -0,7 % |
| Deckungsbeitrag | 1.103.786 € |
| Marge | 33,1 % |
| Anteil Top 10 Kunden | 40,5 % |
| Rabattquote | 4,4 % |

Bei einem Filter auf die Kategorie bleibt die Planabweichung leer, weil der Plan nur pro Region und Monat vorliegt.
