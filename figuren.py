"""Grafieken voor het ketel-dashboard (matplotlib). Gebruikt door app.py en
door het exportscript voor het advies."""
from __future__ import annotations

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker

from ketel_model import HOUTSOORT, VAK_RIJ_KETEL, CAP_TAFELS

TEKST = "#191919"
TEKST2 = "#666666"
GRID = "#e6e6e6"
ACCENT = "#257de0"     # gekozen scenario
GRIJS = "#b9b9b9"      # vergelijking
HOUT_KLEUR = {"EI": "#257de0", "NO": "#f47230", "TE": "#00b894"}

plt.rcParams.update({
    "font.size": 10, "axes.edgecolor": GRID, "axes.labelcolor": TEKST2,
    "xtick.color": TEKST2, "ytick.color": TEKST2, "axes.titlecolor": TEKST,
    "axes.titlesize": 12, "axes.titleweight": "bold", "axes.titlelocation": "left",
    "axes.spines.top": False, "axes.spines.right": False,
    "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.8,
    "axes.axisbelow": True, "legend.frameon": False, "figure.dpi": 140,
})


def _grens(ax, y, tekst, horizontaal=True):
    if horizontaal:
        ax.axhline(y, color=TEKST2, lw=1, ls="--")
        ax.text(ax.get_xlim()[1], y, f" {tekst}", va="center", ha="left",
                color=TEKST2, fontsize=9, clip_on=False)


def fig_scenarios(tabel, kolom, titel, eenheid="", fmt="{:.0f}", gekozen=None, grens=None):
    """horizontale balken: één waarde per scenario"""
    namen = [r["naam"] for r in tabel]
    waarden = [r[kolom] for r in tabel]
    fig, ax = plt.subplots(figsize=(7.2, 0.5 * len(tabel) + 1.1))
    kleuren = [ACCENT if n == gekozen else GRIJS for n in namen]
    y = range(len(tabel))[::-1]
    ax.barh(list(y), waarden, color=kleuren, height=0.6, edgecolor="white", linewidth=2)
    for yi, v in zip(y, waarden):
        ax.text(v, yi, "  " + fmt.format(v) + eenheid, va="center", color=TEKST, fontsize=9)
    ax.set_yticks(list(y), namen)
    ax.grid(axis="y", visible=False)
    ax.set_xlim(0, max(waarden + [grens or 0]) * 1.25 or 1)
    if grens:
        ax.axvline(grens, color=TEKST2, lw=1, ls="--")
        ax.text(grens, len(tabel) - 0.4, f"vak {grens:.0f} m²", color=TEKST2, fontsize=9, ha="center")
    if fmt == "{:.0%}":
        ax.xaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0))
    ax.set_title(titel)
    fig.tight_layout()
    return fig


def fig_ladingen(uitkomst, titel="Elke lading: wanneer, welke houtsoort en hoe vol", figsize=(9, 3.4)):
    fig, ax = plt.subplots(figsize=figsize)
    for h, naam in HOUTSOORT.items():
        L = [l for l in uitkomst.ladingen if l["hout"] == h]
        ax.bar([l["start"] for l in L], [l["tafels"] for l in L], width=0.16,
               color=HOUT_KLEUR[h], label=naam, linewidth=0)
    ax.axhline(CAP_TAFELS, color=TEKST2, lw=1, ls="--")
    ax.text(ax.get_xlim()[1], CAP_TAFELS, " vol: 24", va="center", color=TEKST2, fontsize=9)
    ax.axhline(3, color=TEKST2, lw=1, ls=":")
    ax.text(ax.get_xlim()[1], 3, " minimum 3", va="center", color=TEKST2, fontsize=9)
    ax.set_ylim(0, 27)
    ax.set_ylabel("tafels in de lading")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%d-%m"))
    ax.legend(loc="upper left", ncol=3, bbox_to_anchor=(0, 1.02))
    if titel:
        ax.set_title(titel, pad=22)
    fig.tight_layout()
    return fig


def fig_rij(uitkomsten, titel="Rij ketel aan het eind van de dag (m²)", vak=VAK_RIJ_KETEL, figsize=(9, 3.2)):
    """uitkomsten: lijst (naam, Uitkomst, kleur)"""
    fig, ax = plt.subplots(figsize=figsize)
    for naam, u, kleur in uitkomsten:
        ax.plot([r[0] for r in u.rij_per_dag], [r[1] for r in u.rij_per_dag],
                color=kleur, lw=2, label=naam)
    ax.axhline(vak, color=TEKST2, lw=1, ls="--")
    ax.text(ax.get_xlim()[1], vak, f" vak {vak:.0f} m²", va="center", color=TEKST2, fontsize=9)
    ax.set_ylim(0, max(vak * 1.1, max((r[1] for _, u, _ in uitkomsten for r in u.rij_per_dag), default=0) * 1.1))
    ax.set_ylabel("m²")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%d-%m"))
    if len(uitkomsten) > 1:
        ax.legend(loc="upper left", bbox_to_anchor=(0, 0.88))
    ax.set_title(titel)
    fig.tight_layout()
    return fig


def fig_jaar(rijen_ketel_nu, rijen, titel="Bezetting per maand", figsize=(9, 3.6), markeer=None):
    """lijnen: ketel nu, ketel scenario, ploeg scenario"""
    fig, ax = plt.subplots(figsize=figsize)
    x = [r["label"] for r in rijen]
    ax.plot(x, [r["rho_ploeg"] * 100 for r in rijen], color="#f47230", lw=2, marker="o", ms=5,
            label="Ketelploeg (mensen)")
    ax.plot(x, [r["rho_ketel"] * 100 for r in rijen_ketel_nu], color=GRIJS, lw=2, marker="o", ms=5,
            label="Ketel als machine, zoals nu")
    ax.plot(x, [r["rho_ketel"] * 100 for r in rijen], color=ACCENT, lw=2, marker="o", ms=5,
            label="Ketel als machine, scenario")
    top = max(120, max(r["rho_ploeg"] for r in rijen) * 110)
    ax.set_ylim(0, top)
    ax.set_xlim(-0.4, len(x) - 0.4)
    for y, t in ((85, "85% norm"), (100, "100% vast")):
        ax.axhline(y, color=TEKST2, lw=1, ls="--")
        ax.text(len(x) - 3.6, y + 1.5, t, va="bottom", ha="left", color=TEKST2, fontsize=9)
    if markeer is not None:
        ax.axvspan(markeer - 0.45, markeer + 0.45, color="#f47230", alpha=0.10, lw=0)
    ax.set_ylabel("bezetting ρ (%)")
    ax.legend(loc="upper center", ncol=3, bbox_to_anchor=(0.5, 1.13))
    if titel:
        ax.set_title(titel, pad=26)
    fig.tight_layout()
    return fig


def fig_optimalisatie(rooster, beste=None, titel="Ladingen per startregel (sep-okt)"):
    doelen = sorted({r["doel"] for r in rooster})
    mws = sorted({r["max_wacht"] for r in rooster})
    import numpy as np
    Z = np.full((len(mws), len(doelen)), np.nan)
    OK = np.zeros_like(Z, dtype=bool)
    for r in rooster:
        i, j = mws.index(r["max_wacht"]), doelen.index(r["doel"])
        Z[i, j] = r["ladingen"]
        OK[i, j] = r["ok"]
    fig, ax = plt.subplots(figsize=(9, 3.6))
    im = ax.imshow(Z, cmap="Blues_r", aspect="auto", origin="lower")
    for i in range(len(mws)):
        for j in range(len(doelen)):
            if np.isnan(Z[i, j]):
                continue
            donker = (Z[i, j] - np.nanmin(Z)) < 0.5 * (np.nanmax(Z) - np.nanmin(Z))
            if not OK[i, j]:
                ax.add_patch(plt.Rectangle((j - .5, i - .5), 1, 1, color="white", alpha=0.75, lw=0))
            ax.text(j, i, f"{Z[i, j]:.0f}", ha="center", va="center", fontsize=8,
                    color=("white" if donker else TEKST) if OK[i, j] else "#9c9c9c",
                    fontweight="bold" if OK[i, j] else "normal")
    if beste:
        j, i = doelen.index(beste["doel"]), mws.index(beste["max_wacht"])
        ax.add_patch(plt.Rectangle((j - .5, i - .5), 1, 1, fill=False, edgecolor="#f47230", lw=2.5))
    ax.set_xticks(range(len(doelen)), doelen)
    ax.set_yticks(range(len(mws)), [f"{m:g}" for m in mws])
    ax.set_xlabel("doelvulling: start als een houtsoort zoveel tafels heeft")
    ax.set_ylabel("max wachten oudste (werk-u)")
    ax.grid(False)
    ax.set_title(titel)
    fig.colorbar(im, ax=ax, label="ladingen", shrink=0.8)
    fig.tight_layout()
    return fig


def fig_groei(rijen, titel="Wat doet groei met de ketel?"):
    """rijen: dicts met groei, en per regel 'nu' en 'scenario' ladingen/wachten"""
    fig, axs = plt.subplots(1, 2, figsize=(9, 3.2))
    g = [r["groei"] * 100 for r in rijen]
    for ax, kol, lab in ((axs[0], "ladingen", "ladingen sep-okt"), (axs[1], "wachten", "gem. wachten (werk-u)")):
        ax.plot(g, [r[f"nu_{kol}"] for r in rijen], color=GRIJS, lw=2, marker="o", ms=5, label="zoals nu")
        ax.plot(g, [r[f"sc_{kol}"] for r in rijen], color=ACCENT, lw=2, marker="o", ms=5, label="scenario")
        ax.set_xlabel("groei (%)")
        ax.set_title(lab, fontsize=10)
        ax.set_ylim(0, None)
    axs[0].legend(loc="lower right")
    fig.suptitle(titel, x=0.01, ha="left", fontweight="bold", color=TEKST)
    fig.tight_layout()
    return fig
