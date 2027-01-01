-- Ab welchem Monat liegt eine Region 2026 dauerhaft unter dem kumulierten Plan?
WITH ist AS (
    SELECT k.region, strftime('%Y-%m-01', v.datum) AS monat, SUM(v.umsatz) AS ist
    FROM fakt_verkaeufe v
    JOIN dim_kunde k ON k.kunde_id = v.kunde_id
    WHERE v.datum >= '2026-01-01'
    GROUP BY k.region, monat
),
kumuliert AS (
    SELECT p.region, p.monat,
           SUM(COALESCE(i.ist, 0)) OVER w AS ist_kum,
           SUM(p.plan_umsatz) OVER w AS plan_kum
    FROM fakt_plan p
    LEFT JOIN ist i ON i.region = p.region AND i.monat = p.monat
    WINDOW w AS (PARTITION BY p.region ORDER BY p.monat)
),
letzter_gut AS (
    SELECT region, MAX(CASE WHEN ist_kum >= plan_kum THEN monat END) AS monat
    FROM kumuliert
    GROUP BY region
)
SELECT k.region,
       ROUND(100.0 * (MAX(CASE WHEN k.monat = '2026-06-01' THEN ist_kum / plan_kum END) - 1), 1) AS abweichung_juni,
       ROUND(100.0 * (MAX(CASE WHEN k.monat = '2026-12-01' THEN ist_kum / plan_kum END) - 1), 1) AS abweichung_dezember,
       COALESCE(MIN(CASE WHEN k.monat > COALESCE(g.monat, '') THEN substr(k.monat, 1, 7) END),
                'nie') AS dauerhaft_unter_plan_seit
FROM kumuliert k
JOIN letzter_gut g ON g.region = k.region
GROUP BY k.region
ORDER BY abweichung_dezember DESC;
