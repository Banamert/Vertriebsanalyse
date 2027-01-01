# Fortgeschrittene SQL-Analysen

Alle Daten sind erfunden. Ausführen mit `python fortgeschritten/analyse.py`.

## 1. Umsatzbrücke: Warum ist der Umsatz gestiegen?

Der Umsatz stieg um rund 168.000 €. Davon kommen 99.000 € aus dem Produktmix (mehr teure Produkte) und 69.000 € aus der Menge. Rabatte haben praktisch nichts verändert.

![Umsatzbrücke](umsatzbruecke.png)

Die drei Effekte ergeben zusammen genau die Umsatzveränderung, das Skript prüft das. Menge bedeutet hier Stück über alle Produkte, ein Ordner zählt also so viel wie ein Schreibtisch.

## 2. Kaufserien (Gaps and Islands)

Alle zehn größten Kunden haben in jedem der 24 Monate gekauft. Die Abfrage zeigt auch, wann der letzte Kauf war, und eignet sich als Frühwarnung, wenn eine Serie abreißt.

## 3. Kumulierter Plan-Ist-Vergleich

West, Ost und Nord liegen seit Januar durchgehend unter dem kumulierten Plan. West holte im zweiten Halbjahr auf (von -5,0 % auf -2,1 %), Nord fiel weiter zurück (von -7,7 % auf -16,8 %).

**Techniken:** CTEs, bedingte Aggregation, ROW_NUMBER, RANK, benannte Fenster, LEFT JOIN mit COALESCE.
