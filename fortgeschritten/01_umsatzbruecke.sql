-- Umsatzbrücke 2025 zu 2026: Warum hat sich der Umsatz verändert?
-- Menge: mehr oder weniger Stück zum alten Durchschnittspreis
-- Mix:   Verschiebung zwischen teuren und günstigen Produkten
-- Preis: veränderter Preis pro Stück, hier nur durch Rabatte
WITH produkt AS (
    SELECT produkt_id,
           SUM(CASE WHEN datum <  '2026-01-01' THEN menge ELSE 0 END) * 1.0 AS m25,
           SUM(CASE WHEN datum >= '2026-01-01' THEN menge ELSE 0 END) * 1.0 AS m26,
           SUM(CASE WHEN datum <  '2026-01-01' THEN umsatz ELSE 0 END) AS u25,
           SUM(CASE WHEN datum >= '2026-01-01' THEN umsatz ELSE 0 END) AS u26
    FROM fakt_verkaeufe
    GROUP BY produkt_id
),
gesamt AS (
    SELECT SUM(m25) AS m25, SUM(m26) AS m26, SUM(u25) AS u25, SUM(u26) AS u26,
           SUM(m26 * u25 / m25) AS u26_alte_preise
    FROM produkt
)
SELECT ROUND(u25) AS umsatz_2025,
       ROUND((m26 - m25) * u25 / m25) AS menge,
       ROUND(u26_alte_preise - m26 * u25 / m25) AS mix,
       ROUND(u26 - u26_alte_preise) AS preis,
       ROUND(u26) AS umsatz_2026
FROM gesamt;
