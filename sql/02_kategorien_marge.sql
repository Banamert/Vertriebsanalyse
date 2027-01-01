-- Umsatz, Deckungsbeitrag und Marge 2026 pro Kategorie
SELECT p.kategorie,
       ROUND(SUM(v.umsatz)) AS umsatz,
       ROUND(SUM(v.umsatz - v.kosten)) AS deckungsbeitrag,
       ROUND(100.0 * SUM(v.umsatz - v.kosten) / SUM(v.umsatz), 1) AS marge_prozent
FROM fakt_verkaeufe v
JOIN dim_produkt p ON p.produkt_id = v.produkt_id
WHERE v.datum >= '2026-01-01'
GROUP BY p.kategorie
ORDER BY umsatz DESC;
