"""Lädt das Sternschema in SQLite, führt die SQL-Abfragen aus und zeichnet Diagramme."""
import sqlite3
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
BLAU, ORANGE, TEXT, GRAU, GITTER = "#257de0", "#f47230", "#191919", "#666666", "#e6e6e6"
MONATE = ["Jan", "Feb", "Mär", "Apr", "Mai", "Jun",
          "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]
plt.rcParams.update({
    "font.size": 10, "text.color": TEXT, "axes.edgecolor": GITTER,
    "xtick.color": GRAU, "ytick.color": GRAU, "axes.spines.top": False,
    "axes.spines.right": False, "axes.spines.left": False,
    "xtick.major.size": 0, "ytick.major.size": 0, "axes.axisbelow": True,
})


def prozent(wert, vorzeichen=False):
    return f"{wert:{'+' if vorzeichen else ''}.1f} %".replace(".", ",")


def datenbank_laden():
    con = sqlite3.connect(":memory:")
    for datei in (ROOT / "data").glob("*.csv"):
        pd.read_csv(datei).to_sql(datei.stem, con, index=False)
    return con


def abfrage(con, datei):
    return pd.read_sql((ROOT / "sql" / datei).read_text(encoding="utf-8"), con)


def speichern(fig, ax, titel, name):
    ax.set_title(titel, loc="left", fontsize=12, fontweight="bold", pad=16)
    (ROOT / "bilder").mkdir(exist_ok=True)
    fig.savefig(ROOT / "bilder" / name, dpi=150, facecolor="white", bbox_inches="tight")
    plt.close(fig)


def diagramm_umsatz(df):
    fig, ax = plt.subplots(figsize=(8.5, 3.8))
    for spalte, farbe, name in [("vorjahr", ORANGE, "2025"), ("umsatz", BLAU, "2026")]:
        ax.plot(MONATE, df[spalte] / 1000, color=farbe, linewidth=2, label=name)
        ax.annotate(name, (11, df[spalte].iloc[-1] / 1000), xytext=(8, 0),
                    textcoords="offset points", va="center")
    ax.set_ylim(0)
    ax.grid(axis="y", color=GITTER, linewidth=0.8)
    ax.legend(frameon=False, loc="lower right", ncols=2)
    speichern(fig, ax, "Monatsumsatz in Tausend Euro (fiktive Daten)", "umsatz.png")


def diagramm_plan(df):
    df = df.iloc[::-1]
    fig, ax = plt.subplots(figsize=(8.5, 2.8))
    ax.barh(df["region"], df["abweichung_prozent"], height=0.55,
            color=[BLAU if w >= 0 else "#dc3c3d" for w in df["abweichung_prozent"]])
    for i, wert in enumerate(df["abweichung_prozent"]):
        ax.text(wert + (0.5 if wert >= 0 else -0.5), i, prozent(wert, True),
                va="center", ha="left" if wert >= 0 else "right")
    ax.axvline(0, color=GRAU, linewidth=1)
    ax.set_xlim(-24, 26)
    ax.set_xticks([])
    ax.spines["bottom"].set_visible(False)
    speichern(fig, ax, "Umsatz 2026: Abweichung vom Plan (fiktive Daten)", "plan_ist.png")


def diagramm_rabatt(df):
    fig, ax = plt.subplots(figsize=(8.5, 3.2))
    namen = ["Kein Rabatt"] + [f"{r} % Rabatt" for r in df["rabatt_prozent"][1:]]
    ax.bar(namen, df["marge_prozent"], color=BLAU, width=0.55)
    for i, wert in enumerate(df["marge_prozent"]):
        ax.text(i, wert + 0.8, prozent(wert), ha="center")
    ax.set_yticks([])
    speichern(fig, ax, "Marge nach Rabattstufe 2026 (fiktive Daten)", "rabatt_marge.png")


def main():
    con = datenbank_laden()
    ergebnisse = {d.name: abfrage(con, d.name) for d in sorted((ROOT / "sql").glob("*.sql"))}
    for name, df in ergebnisse.items():
        print(f"\n{name}\n{df.to_string(index=False)}")
    diagramm_umsatz(ergebnisse["01_umsatz_vorjahr.sql"])
    diagramm_plan(ergebnisse["03_plan_ist.sql"])
    diagramm_rabatt(ergebnisse["05_rabatte.sql"])


if __name__ == "__main__":
    main()
