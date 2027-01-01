-- Wie stark drücken Rabatte die Marge? (2026)
SELECT CAST(ROUND(rabatt * 100) AS INTEGER) AS rabatt_prozent,
       COUNT(*) AS verkaeufe,
       ROUND(SUM(umsatz)) AS umsatz,
       ROUND(100.0 * SUM(umsatz - kosten) / SUM(umsatz), 1) AS marge_prozent
FROM fakt_verkaeufe
WHERE datum >= '2026-01-01'
GROUP BY rabatt
ORDER BY rabatt;
