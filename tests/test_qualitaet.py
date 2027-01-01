"""Reproduzierbare Qualitätsprüfung der fiktiven Vertriebsdaten und Ausgaben.

Nach den fünf Befehlen aus der README aus dem Projektordner starten:
    python -m unittest discover -s tests -v
"""
import sqlite3
import unittest
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]


class VertriebsanalyseTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tabellen = {
            p.stem: pd.read_csv(p) for p in (ROOT / "data").glob("*.csv")
        }

    def test_schluessel_und_referenzen(self):
        t = self.tabellen
        v = t["fakt_verkaeufe"]
        self.assertEqual(len(v), 5942)
        self.assertEqual(len(t["fakt_plan"]), 48)
        self.assertEqual(len(t["dim_kunde"]), 120)
        self.assertEqual(len(t["dim_produkt"]), 16)
        self.assertEqual(len(t["dim_datum"]), 730)
        self.assertTrue(v["verkauf_id"].is_unique)
        for tab, key in [("dim_kunde", "kunde_id"), ("dim_produkt", "produkt_id"), ("dim_datum", "datum")]:
            self.assertTrue(t[tab][key].is_unique)
            self.assertTrue(v[key].isin(t[tab][key]).all())
        self.assertFalse(t["fakt_plan"].duplicated(["monat", "region"]).any())
        self.assertTrue(t["fakt_plan"]["region"].isin(t["dim_region"]["region"]).all())

    def test_umsatz_und_kosten(self):
        v = self.tabellen["fakt_verkaeufe"].merge(
            self.tabellen["dim_produkt"], on="produkt_id", validate="many_to_one"
        )
        self.assertTrue((v["menge"] > 0).all())
        self.assertTrue(v["rabatt"].isin([0, .05, .1, .2]).all())
        self.assertTrue((v["umsatz"] - (v["menge"] * v["listenpreis"] * (1 - v["rabatt"])).round(2)).abs().lt(.01).all())
        self.assertTrue((v["kosten"] - (v["menge"] * v["stueckkosten"]).round(2)).abs().lt(.01).all())
        jahre = v.groupby(v["datum"].str[:4])["umsatz"].sum()
        self.assertAlmostEqual(jahre.loc["2025"], 3171520, places=0)
        self.assertAlmostEqual(jahre.loc["2026"], 3339420, places=0)

    def test_sql_abfragen(self):
        with sqlite3.connect(":memory:") as con:
            for name, df in self.tabellen.items():
                df.to_sql(name, con, index=False)
            for ordner in ["sql", "fortgeschritten"]:
                for datei in sorted((ROOT / ordner).glob("*.sql")):
                    with self.subTest(sql=datei.name):
                        self.assertFalse(pd.read_sql(datei.read_text(encoding="utf-8"), con).empty)
            bruecke = pd.read_sql((ROOT / "fortgeschritten/01_umsatzbruecke.sql").read_text(encoding="utf-8"), con).iloc[0]
            # Die SQL-Ausgabe rundet jede der fünf Größen separat auf volle Euro.
            self.assertLessEqual(abs(bruecke["umsatz_2025"] + bruecke["menge"] + bruecke["mix"] + bruecke["preis"] - bruecke["umsatz_2026"]), 2.5)

    def test_excel_struktur(self):
        dateien = sorted((ROOT / "excel/projekte").glob("*.xlsx"))
        self.assertEqual(len(dateien), 9)
        dateien.append(ROOT / "excel/vertriebs_dashboard.xlsx")
        for datei in dateien:
            with self.subTest(datei=datei.name):
                wb = load_workbook(datei, read_only=True, data_only=False)
                try:
                    self.assertTrue(any(c.data_type == "f" for s in wb for row in s.iter_rows() for c in row))
                finally:
                    wb.close()

    def test_diagramme(self):
        for datei in ["bilder/umsatz.png", "bilder/plan_ist.png", "bilder/rabatt_marge.png", "fortgeschritten/umsatzbruecke.png"]:
            with self.subTest(datei=datei):
                self.assertEqual((ROOT / datei).read_bytes()[:8], b"\x89PNG\r\n\x1a\n")


if __name__ == "__main__":
    unittest.main()
