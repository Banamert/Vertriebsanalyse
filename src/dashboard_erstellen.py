"""Erstellt das Web-Dashboard für GitHub Pages: eine HTML-Datei mit eingebetteten Daten."""
import json
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]


def main():
    d = ROOT / "data"
    kunden = pd.read_csv(d / "dim_kunde.csv")
    produkte = pd.read_csv(d / "dim_produkt.csv")
    plan = pd.read_csv(d / "fakt_plan.csv", parse_dates=["monat"])
    regionen = pd.read_csv(d / "dim_region.csv")["region"].tolist()
    kategorien = ["Möbel", "Technik", "Zubehör", "Papier"]
    v = (pd.read_csv(d / "fakt_verkaeufe.csv", parse_dates=["datum"])
         .merge(produkte[["produkt_id", "kategorie"]], on="produkt_id", validate="m:1"))
    v["j"] = v["datum"].dt.year - 2025
    v["m"] = v["datum"].dt.month
    v["k"] = v["kunde_id"].map({x: i for i, x in enumerate(kunden["kunde_id"])})
    v["c"] = v["kategorie"].map(kategorien.index)
    z = v.groupby(["j", "m", "k", "c"], as_index=False)[["umsatz", "kosten"]].sum().round(2)
    daten = {
        "regionen": regionen, "kategorien": kategorien,
        "kunden": [[k.kunde, regionen.index(k.region)] for k in kunden.itertuples()],
        "plan": [[regionen.index(p.region), p.monat.month, p.plan_umsatz] for p in plan.itertuples()],
        "z": [[int(a) for a in r[:4]] + list(r[4:]) for r in z.itertuples(index=False, name=None)],
    }
    vorlage = (ROOT / "src" / "dashboard_vorlage.html").read_text(encoding="utf-8")
    html = vorlage.replace("/*DATEN*/", json.dumps(daten, ensure_ascii=False, separators=(",", ":")))
    (ROOT / "docs").mkdir(exist_ok=True)
    (ROOT / "docs" / "index.html").write_text(html, encoding="utf-8")
    print(f"docs/index.html: {len(html) / 1024:.0f} KB, {len(z)} Datenzeilen")


if __name__ == "__main__":
    main()
