-- Monatsumsatz 2026 im Vergleich zum Vorjahresmonat
WITH monatlich AS (
    SELECT strftime('%Y-%m', datum) AS monat, SUM(umsatz) AS umsatz
    FROM fakt_verkaeufe
    GROUP BY monat
),
vergleich AS (
    SELECT monat, umsatz, LAG(umsatz, 12) OVER (ORDER BY monat) AS vorjahr
    FROM monatlich
)
SELECT monat,
       ROUND(umsatz) AS umsatz,
       ROUND(vorjahr) AS vorjahr,
       ROUND(100.0 * (umsatz - vorjahr) / vorjahr, 1) AS veraenderung_prozent
FROM vergleich
WHERE vorjahr IS NOT NULL
ORDER BY monat;
