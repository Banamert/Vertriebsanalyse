-- Plan-Ist-Vergleich 2026 pro Region
WITH ist AS (
    SELECT k.region, SUM(v.umsatz) AS ist_umsatz
    FROM fakt_verkaeufe v
    JOIN dim_kunde k ON k.kunde_id = v.kunde_id
    WHERE v.datum >= '2026-01-01'
    GROUP BY k.region
),
plan AS (
    SELECT region, SUM(plan_umsatz) AS plan_umsatz
    FROM fakt_plan
    GROUP BY region
)
SELECT p.region,
       ROUND(p.plan_umsatz) AS plan_umsatz,
       ROUND(i.ist_umsatz) AS ist_umsatz,
       ROUND(100.0 * (i.ist_umsatz - p.plan_umsatz) / p.plan_umsatz, 1) AS abweichung_prozent
FROM plan p
JOIN ist i ON i.region = p.region
ORDER BY abweichung_prozent DESC;
