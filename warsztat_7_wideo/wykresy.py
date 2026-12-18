"""Wykresy do Worda: ER i udostępnienia w seriach oraz progi oglądania."""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

KAT = Path(__file__).resolve().parent
plt.rcParams.update({"font.family": "Carlito", "font.size": 11, "text.color": "#0b0b0b",
                     "axes.labelcolor": "#52514e", "xtick.color": "#0b0b0b", "ytick.color": "#52514e"})

SERIE = ["Video", "Tutorial", "Reels"]
# starty, ≥3 s, ≥50%, ≥95%, interakcje, udostępnienia (sumy serii)
SUMY = {"Video": (55500, 44400, 27750, 11100, 1650, 540),
        "Tutorial": (27700, 22800, 16320, 9500, 2550, 1260),
        "Reels": (105000, 94500, 52500, 21000, 4800, 2040)}


def proc(licznik, mianownik):
    return round(licznik / mianownik * 100, 2)


def pl(v):
    return f"{v:.2f}%".replace(".", ",")


def kolumny(nazwa, tytul, serie, kolory, ymax):
    fig, ax = plt.subplots(figsize=(6.6, 3.4))
    n = len(serie)
    szer = 0.8 / n
    for j, ((opis, wartosci), kolor) in enumerate(zip(serie, kolory)):
        xs = [k + (j - (n - 1) / 2) * szer for k in range(len(SERIE))]
        ax.bar(xs, wartosci, width=szer * 0.92, color=kolor, label=opis)
        for x, v in zip(xs, wartosci):
            ax.text(x, v + ymax * 0.015, pl(v), ha="center", va="bottom", fontsize=9.5, color="#52514e")
    ax.set_xticks(range(len(SERIE)))
    ax.set_xticklabels(SERIE)
    ax.set_ylim(0, ymax)
    ax.set_ylabel("% startów")
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:.0f}%"))
    ax.grid(axis="y", color="#e1e0d9", lw=0.8)
    ax.set_axisbelow(True)
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)
    ax.spines["bottom"].set_color("#c3c2b7")
    ax.tick_params(length=0)
    ax.legend(loc="lower left", bbox_to_anchor=(0, 1.0), ncol=n, frameon=False, fontsize=10)
    fig.savefig(KAT / nazwa, dpi=200, facecolor="white", bbox_inches="tight")
    plt.close(fig)


er = [proc(SUMY[s][4], SUMY[s][0]) for s in SERIE]
ud = [proc(SUMY[s][5], SUMY[s][0]) for s in SERIE]
kolumny("wykres_er_udostepnienia.png", "ER i udostępnienia względem startów w seriach (%)",
        [("ER względem startów (%)", er), ("Udostępnienia względem startów (%)", ud)], ["#4472C4", "#ED7D31"], 11)

p3 = [proc(SUMY[s][1], SUMY[s][0]) for s in SERIE]
p50 = [proc(SUMY[s][2], SUMY[s][0]) for s in SERIE]
p95 = [proc(SUMY[s][3], SUMY[s][0]) for s in SERIE]
kolumny("wykres_progi.png", "Jaka część startów dochodzi do progu (%)",
        [("≥3 s (%)", p3), ("≥50% długości (%)", p50), ("≥95% długości (%)", p95)], ["#A9D18E", "#548235", "#375623"], 105)
print("ER", er, "Udost", ud, "progi", p3, p50, p95)
