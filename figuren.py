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


# ---------------------------------------------------------------- nieuw (versie 2)
def fig_validatie(rijen, titel="Simulatie tegenover de echte data (sep-okt 2026)"):
    """afwijking per maat, met een band van ±10%"""
    fig, ax = plt.subplots(figsize=(9, 0.48 * len(rijen) + 1.2))
    y = list(range(len(rijen)))[::-1]
    afw = [r["afwijking"] * 100 for r in rijen]
    ax.axvspan(-10, 10, color="#00b894", alpha=0.10, lw=0)
    ax.axvline(0, color=TEKST2, lw=1)
    kleuren = [ACCENT if abs(a) <= 10 else "#f47230" for a in afw]
    ax.barh(y, afw, color=kleuren, height=0.55)
    for yi, r, a in zip(y, rijen, afw):
        lab = f'  data {r["fmt"].format(r["data"])} · sim {r["fmt"].format(r["simulatie"])}  ({a:+.0f}%)'
        ax.text(max(a, 0) + 0.5, yi, lab, va="center", fontsize=8.5, color=TEKST)
    ax.set_yticks(y, [r["maat"] for r in rijen])
    lim = max(30, max(abs(a) for a in afw) * 1.2)
    ax.set_xlim(-lim, lim * 2.2)
    ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:+.0f}%"))
    ax.grid(axis="y", visible=False)
    ax.text(0, len(rijen) - 0.35, "groen vlak = binnen ±10%", color="#0b7a55", fontsize=8.5, ha="center")
    ax.set_title(titel)
    fig.tight_layout()
    return fig


def fig_klopt_stations(klopt, titel="Excel-twin: wachten per station (formule tegenover eventlog)"):
    fig, ax = plt.subplots(figsize=(9, 3.2))
    st_ = [k["station"] for k in klopt]
    x = range(len(st_))
    ax.bar([i - 0.2 for i in x], [k["twin"] for k in klopt], width=0.38, color=GRIJS, label="Excel-twin (formule)")
    ax.bar([i + 0.2 for i in x], [k["eventlog"] for k in klopt], width=0.38, color=ACCENT, label="Eventlog (gemeten)")
    for i, k in zip(x, klopt):
        ax.text(i - 0.2, k["twin"], f"{k['twin']:.1f}", ha="center", va="bottom", fontsize=8)
        ax.text(i + 0.2, k["eventlog"], f"{k['eventlog']:.1f}", ha="center", va="bottom", fontsize=8)
    ax.set_xticks(list(x), st_)
    ax.set_ylabel("wachten (werk-uren)")
    ax.legend(loc="upper right")
    ax.grid(axis="x", visible=False)
    ax.set_title(titel)
    fig.tight_layout()
    return fig


def fig_kosten_groei(rijen, titel="Wat kost het om de ketelploeg rond te krijgen?"):
    """doorgetrokken = haalbaar, stippel = meer overwerk nodig dan de grens"""
    fig, ax = plt.subplots(figsize=(9, 3.6))
    g = [r["groei"] * 100 for r in rijen]
    reeksen = [("Alleen overwerk", "overwerk", "#f47230"),
               ("½ extra operator + overwerk", "half", "#00b894"),
               ("1 extra operator + overwerk", "heel", ACCENT)]
    for naam, kol, kl in reeksen:
        y = [r[kol] / 1000 for r in rijen]
        ok = [r[f"{kol}_ok"] for r in rijen]
        ax.plot(g, y, color=kl, lw=1.4, ls=":", alpha=0.7)
        ys = [v if o else None for v, o in zip(y, ok)]
        ax.plot(g, [v if v is not None else float("nan") for v in ys], color=kl, lw=2.4, marker="o", ms=4,
                label=naam)
    om = next((r for r in rijen if not r["overwerk_ok"]), None)
    ax.set_ylim(0, max(r["heel"] for r in rijen) / 1000 * 1.25)
    if om:
        ax.axvline(om["groei"] * 100, color=TEKST2, lw=1, ls="--")
        ax.text(om["groei"] * 100, ax.get_ylim()[1] * 0.97, f"  vanaf +{om['groei'] * 100:.0f}%: overwerk alleen\n  niet meer vol te houden",
                color=TEKST, fontsize=8.5, va="top")
    ax.set_xlabel("groei van de vraag (%)")
    ax.set_ylabel("kosten per jaar (k€)")
    ax.legend(loc="lower right")
    if titel:
        ax.set_title(titel)
    fig.tight_layout()
    return fig


def fig_tornado(rijen, basis, eenheid, titel):
    """rijen: (parameter, waarde_laag, waarde_hoog, label_laag, label_hoog)"""
    rijen = sorted(rijen, key=lambda r: abs(r[2] - r[1]))
    fig, ax = plt.subplots(figsize=(9, 0.55 * len(rijen) + 1.3))
    for i, (naam, lo, hi, llo, lhi) in enumerate(rijen):
        ax.barh(i, lo - basis, left=basis, color="#00b894" if lo < basis else "#f47230", height=0.55)
        ax.barh(i, hi - basis, left=basis, color="#00b894" if hi < basis else "#f47230", height=0.55)
        if (lo - basis) * (hi - basis) >= 0:     # beide kanten dezelfde kant op (of één gelijk)
            v = lo if abs(lo - basis) > abs(hi - basis) else hi
            ha = "right" if v < basis else "left"
            ax.text(v, i, f" laag: {llo} · hoog: {lhi} ", va="center", ha=ha, fontsize=8, color=TEKST2)
        else:
            for v, lab in ((lo, llo), (hi, lhi)):
                ha = "right" if v < basis else "left"
                ax.text(v, i, f" {lab} ", va="center", ha=ha, fontsize=8, color=TEKST2)
    ax.axvline(basis, color=TEKST, lw=1.2)
    ax.set_yticks(range(len(rijen)), [r[0] for r in rijen])
    ax.grid(axis="y", visible=False)
    lo_all = min(min(r[1], r[2]) for r in rijen + [(0, basis, basis, 0, 0)])
    hi_all = max(max(r[1], r[2]) for r in rijen + [(0, basis, basis, 0, 0)])
    pad = (hi_all - lo_all) * 0.35 or 1
    ax.set_xlim(lo_all - pad, hi_all + pad)
    bt = f"{basis:,.0f}" if abs(basis) >= 100 else f"{basis:,.1f}"
    ax.set_xlabel(f"{eenheid} (lijn = huidige instelling: {bt})".replace(",", "X").replace(".", ",").replace("X", "."))
    ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(
        lambda v, _: (f"{v:,.0f}" if abs(basis) >= 100 else f"{v:g}").replace(",", ".")))
    ax.set_title(titel)
    fig.tight_layout()
    return fig


def fig_bandbreedte(rijen, kol, ylabel, titel):
    """rijen: per groei dicts met nu_/sc_ + _min/_gem/_max"""
    fig, ax = plt.subplots(figsize=(4.6, 3.2))
    g = [r["groei"] * 100 for r in rijen]
    for pre, kleur, naam in (("nu", GRIJS, "zoals nu"), ("sc", ACCENT, "scenario")):
        ax.fill_between(g, [r[f"{pre}_{kol}_min"] for r in rijen], [r[f"{pre}_{kol}_max"] for r in rijen],
                        color=kleur, alpha=0.18, lw=0)
        ax.plot(g, [r[f"{pre}_{kol}_gem"] for r in rijen], color=kleur, lw=2, marker="o", ms=4, label=naam)
    ax.set_xlabel("groei (%)")
    ax.set_ylabel(ylabel)
    ax.set_ylim(0, None)
    ax.legend(loc="upper left")
    ax.set_title(titel, fontsize=10)
    fig.tight_layout()
    return fig


def fig_dag(uitkomst, i, sc, vak=VAK_RIJ_KETEL):
    """dag i: links de rij per houtsoort, rechts het verloop van Rij ketel met een cursor"""
    r = uitkomst.rij_per_dag[i]
    fig, (a, b) = plt.subplots(1, 2, figsize=(10, 3.4), gridspec_kw={"width_ratios": [1, 1.6]})
    hs = list(HOUTSOORT)
    a.bar([HOUTSOORT[h] for h in hs], [r[3][h] for h in hs], color=[HOUT_KLEUR[h] for h in hs], width=0.6)
    for j, h in enumerate(hs):
        a.text(j, r[3][h], f"{r[3][h]}", ha="center", va="bottom", fontsize=9, color=TEKST)
    a.axhline(sc.min_tafels, color=TEKST2, ls=":", lw=1)
    a.axhline(sc.doel_tafels, color=TEKST2, ls="--", lw=1)
    a.text(2.45, sc.min_tafels, f" min {sc.min_tafels}", va="center", fontsize=8, color=TEKST2)
    a.text(2.45, sc.doel_tafels, f" start {sc.doel_tafels}", va="center", fontsize=8, color=TEKST2)
    a.set_ylim(0, max(26, max(r[3].values()) + 3))
    a.set_ylabel("tafels in Rij ketel (15:30)")
    a.grid(axis="x", visible=False)
    a.set_title(f"{r[0]:%a %d-%m}".replace("Mon", "ma").replace("Tue", "di").replace("Wed", "wo")
                .replace("Thu", "do").replace("Fri", "vr"), fontsize=11)
    d = [x[0] for x in uitkomst.rij_per_dag]
    b.plot(d, [x[1] for x in uitkomst.rij_per_dag], color=GRIJS, lw=1.5)
    b.plot(d[: i + 1], [x[1] for x in uitkomst.rij_per_dag[: i + 1]], color=ACCENT, lw=2)
    b.scatter([r[0]], [r[1]], color="#f47230", s=50, zorder=5)
    b.axhline(vak, color=TEKST2, ls="--", lw=1)
    b.set_ylim(0, max(vak * 1.1, max(x[1] for x in uitkomst.rij_per_dag) * 1.1))
    b.set_ylabel("Rij ketel (m²)")
    b.xaxis.set_major_formatter(mdates.DateFormatter("%d-%m"))
    lad = r[4]
    tekst = "ladingen vandaag: " + (", ".join(f"{l['start']:%H:%M} {HOUTSOORT[l['hout']]} {l['tafels']}"
                                              for l in lad) if lad else "geen")
    b.set_title(tekst, fontsize=9.5, loc="left")
    fig.tight_layout()
    return fig
