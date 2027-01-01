-- Gaps and Islands: Wie viele Monate in Folge hat ein Kunde gekauft?
-- Zusätzlich: Wie lange ist der letzte Kauf her? Nur Top 10 nach Umsatz.
WITH monate AS (
    SELECT DISTINCT kunde_id,
           CAST(strftime('%Y', datum) AS INTEGER) * 12 + CAST(strftime('%m', datum) AS INTEGER) AS monat
    FROM fakt_verkaeufe
),
gruppen AS (
    -- Bei aufeinanderfolgenden Monaten bleibt diese Differenz gleich
    SELECT kunde_id, monat,
           monat - ROW_NUMBER() OVER (PARTITION BY kunde_id ORDER BY monat) AS gruppe
    FROM monate
),
serien AS (
    SELECT kunde_id, COUNT(*) AS laenge
    FROM gruppen
    GROUP BY kunde_id, gruppe
),
umsatz AS (
    SELECT kunde_id, SUM(umsatz) AS umsatz, MAX(datum) AS letzter_kauf
    FROM fakt_verkaeufe
    GROUP BY kunde_id
)
SELECT RANK() OVER (ORDER BY u.umsatz DESC) AS rang,
       k.kunde, k.region,
       ROUND(u.umsatz) AS umsatz,
       MAX(s.laenge) AS laengste_serie_monate,
       CAST(julianday('2026-12-31') - julianday(u.letzter_kauf) AS INTEGER) AS tage_seit_kauf
FROM umsatz u
JOIN serien s ON s.kunde_id = u.kunde_id
JOIN dim_kunde k ON k.kunde_id = u.kunde_id
GROUP BY u.kunde_id, k.kunde, k.region, u.umsatz, u.letzter_kauf
ORDER BY rang
LIMIT 10;
