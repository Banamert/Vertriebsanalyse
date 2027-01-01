-- ABC-Analyse 2026: A = erste 80 % des Umsatzes, B = bis 95 %, C = Rest
WITH kunden AS (
    SELECT kunde_id, SUM(umsatz) AS umsatz
    FROM fakt_verkaeufe
    WHERE datum >= '2026-01-01'
    GROUP BY kunde_id
),
kumuliert AS (
    SELECT kunde_id, umsatz,
           -- Anteil aller größeren Kunden, ohne den aktuellen
           (SUM(umsatz) OVER (ORDER BY umsatz DESC, kunde_id) - umsatz)
               / SUM(umsatz) OVER () AS anteil_davor
    FROM kunden
),
klassen AS (
    SELECT *, CASE WHEN anteil_davor < 0.80 THEN 'A'
                   WHEN anteil_davor < 0.95 THEN 'B'
                   ELSE 'C' END AS klasse
    FROM kumuliert
)
SELECT klasse,
       COUNT(*) AS kunden,
       ROUND(SUM(umsatz)) AS umsatz,
       ROUND(100.0 * SUM(umsatz) / SUM(SUM(umsatz)) OVER (), 1) AS umsatz_prozent
FROM klassen
GROUP BY klasse
ORDER BY klasse;
