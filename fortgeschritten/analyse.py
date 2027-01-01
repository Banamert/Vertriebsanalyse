"""Führt die fortgeschrittenen Abfragen aus und zeichnet die Umsatzbrücke."""
import sys
from pathlib import Path

ORDNER = Path(__file__).resolve().parent
sys.path.insert(0, str(ORDNER.parent / "src"))
import pandas as pd  # noqa: E402

from analyse import BLAU, GRAU, datenbank_laden, plt  # noqa: E402

con = datenbank_laden()
erg = {}
for datei in sorted(ORDNER.glob("*.sql")):
    erg[datei.stem] = pd.read_sql(datei.read_text(encoding="utf-8"), con)
    print(f"\n{datei.name}\n{erg[datei.stem].to_string(index=False)}")

b = erg["01_umsatzbruecke"].iloc[0] / 1000
schritte = [("Umsatz 2025", 0, b["umsatz_2025"])]
stand = b["umsatz_2025"]
for name, spalte in [("Menge", "menge"), ("Produktmix", "mix"), ("Rabatte", "preis")]:
    schritte.append((name, stand, b[spalte]))
    stand += b[spalte]
assert abs(stand - b["umsatz_2026"]) < .01  # Brücke muss aufgehen
schritte.append(("Umsatz 2026", 0, b["umsatz_2026"]))
fig, ax = plt.subplots(figsize=(8.5, 4))
unten = min(b["umsatz_2025"], b["umsatz_2026"]) * .9
for i, (name, start, wert) in enumerate(schritte):
    ganz = start == 0
    ax.bar(i, wert - unten if ganz else wert, bottom=unten if ganz else start, width=.6,
           color=GRAU if ganz else BLAU if wert >= 0 else "#dc3c3d")
    text = f"{wert:,.0f}" if ganz else f"{wert:+,.0f}"
    ax.text(i, max(start, start + wert) + 6, text.replace(",", "."), ha="center")
ax.set_xticks(range(len(schritte)), [s[0] for s in schritte])
ax.set_yticks([])
ax.set_title("Umsatzbrücke in Tausend Euro (Achse gekürzt, fiktive Daten)", loc="left", fontweight="bold", pad=14)
fig.savefig(ORDNER / "umsatzbruecke.png", dpi=150, facecolor="white", bbox_inches="tight")
