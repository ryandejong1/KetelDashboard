"""Grafieken voor het ketel-dashboard (Plotly: met hover en zoom).
Gebruikt door app.py. Alle getallen met decimale komma."""
from __future__ import annotations

import math

import plotly.graph_objects as go
from plotly.subplots import make_subplots

from ketel_model import HOUTSOORT, VAK_RIJ_KETEL, CAP_TAFELS

# ---------------------------------------------------------------- kleuren (één betekenis per kleur)
TEKST = "#191919"
TEKST2 = "#191919"   # ook hulplijnen en hun tekst zwart
GRID = "#ececec"
ACCENT = "#257de0"      # ketel / gekozen scenario
GRIJS = "#b9b9b9"       # vergelijking: zoals nu
PLOEG = "#7c4dbd"       # ketelploeg (mensen)
GOED = "#00a37a"        # beter
SLECHT = "#f47230"      # slechter / boven de norm
HOUT_KLEUR = {"EI": "#257de0", "NO": "#c98a2b", "TE": "#00a37a"}
STATION_KLEUR = {"L2": PLOEG, "L1": ACCENT, "L3": GOED, "L4": GRIJS}
MN = {1: "jan", 2: "feb", 3: "mrt", 4: "apr", 5: "mei", 6: "jun", 7: "jul", 8: "aug",
      9: "sep", 10: "okt", 11: "nov", 12: "dec"}
DAG = {0: "ma", 1: "di", 2: "wo", 3: "do", 4: "vr", 5: "za", 6: "zo"}


def nl(x, d=0):
    """getal met decimale komma en duizendtal-punt"""
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return "–"
    return f"{x:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _dm(d):
    return f"{d.day:02d}-{d.month:02d}"


def _opmaak(fig, titel="", hoogte=340, legenda=True, marge_r=20):
    fig.update_layout(
        template="plotly_white", height=hoogte, separators=",.",
        font=dict(family="Inter, Segoe UI, system-ui, sans-serif", size=12, color=TEKST),
        title=dict(text=f"<b>{titel}</b>" if titel else None, x=0, xanchor="left", y=0.985, yanchor="top",
                   yref="container", font=dict(size=14)),
        margin=dict(l=10, r=marge_r, t=(82 if legenda else 50) if titel else 34, b=10),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0, font=dict(size=11, color=TEKST)),
        showlegend=legenda, hoverlabel=dict(bgcolor="white", font_size=12),
        plot_bgcolor="white", paper_bgcolor="white",
    )
    zwart = dict(color=TEKST)
    fig.update_xaxes(gridcolor=GRID, zeroline=False, linecolor="#bbbbbb", tickfont=zwart, title_font=zwart)
    fig.update_yaxes(gridcolor=GRID, zeroline=False, linecolor="#bbbbbb", tickfont=zwart, title_font=zwart)
    fig.update_annotations(font_color=TEKST)
    fig.update_coloraxes(colorbar_tickfont=zwart)
    return fig


def _hlijn(fig, y, tekst, kleur=TEKST2, stip="dash", pos="top left", **kw):
    fig.add_hline(y=y, line=dict(color=kleur, width=1, dash=stip), annotation_text=tekst,
                  annotation_position=pos, annotation_font=dict(size=10, color=kleur), **kw)


# ---------------------------------------------------------------- scenario's
def fig_scenarios(tabel, kolom, titel, eenheid="", fmt="{:.0f}", gekozen=None, grens=None):
    namen = [r["naam"] for r in tabel][::-1]
    waarden = [r[kolom] for r in tabel][::-1]
    procent = fmt == "{:.0%}"
    d = 0 if fmt in ("{:.0f}", "{:.0%}") else 1
    tekst = [(nl(v * 100, 0) + "%") if procent else nl(v, d) + eenheid for v in waarden]
    fig = go.Figure(go.Bar(
        x=[v * 100 if procent else v for v in waarden], y=namen, orientation="h", text=tekst,
        textposition="outside", cliponaxis=False,
        marker_color=[ACCENT if n == gekozen else GRIJS for n in namen],
        hovertemplate="%{y}: %{text}<extra></extra>"))
    if grens:
        fig.add_vline(x=grens, line=dict(color=TEKST2, dash="dash", width=1),
                      annotation_text=f"vak {nl(grens)} m²", annotation_font_size=10)
    _opmaak(fig, titel, hoogte=60 + 42 * len(tabel), legenda=False, marge_r=60)
    fig.update_xaxes(ticksuffix="%" if procent else "", showgrid=True)
    return fig


def fig_ladingen(uitkomst, titel="Elke lading: wanneer, welke houtsoort en hoe vol", figsize=None):
    fig = go.Figure()
    for h, naam in HOUTSOORT.items():
        L = [l for l in uitkomst.ladingen if l["hout"] == h]
        fig.add_bar(x=[l["start"] for l in L], y=[l["tafels"] for l in L], name=naam,
                    marker_color=HOUT_KLEUR[h], width=3.6e6 * 5,
                    customdata=[[l["start"].strftime("%d-%m %H:%M"), l["partijen"]] for l in L],
                    hovertemplate=f"<b>{naam}</b><br>%{{customdata[0]}}<br>%{{y}} van de 24 tafels"
                                  "<br>%{customdata[1]} partij(en)<extra></extra>")
    _hlijn(fig, CAP_TAFELS, "vol: 24")
    _hlijn(fig, 3, "minimum 3", stip="dot", pos="bottom left")
    _opmaak(fig, titel, hoogte=340)
    fig.update_yaxes(range=[0, 26.5], title="tafels in de lading")
    fig.update_xaxes(tickformat="%d-%m")
    fig.update_layout(barmode="overlay", bargap=0)
    return fig


def fig_rij(uitkomsten, titel="Rij ketel aan het eind van de dag (m²)", vak=VAK_RIJ_KETEL, figsize=None):
    fig = go.Figure()
    for naam, u, kleur in uitkomsten:
        fig.add_scatter(x=[r[0] for r in u.rij_per_dag], y=[r[1] for r in u.rij_per_dag], name=naam,
                        mode="lines", line=dict(color=kleur, width=2.4 if kleur != GRIJS else 2),
                        hovertemplate=f"{naam}<br>%{{x|%d-%m}}: %{{y:.0f}} m²<extra></extra>")
    _hlijn(fig, vak, f"vak {nl(vak)} m²")
    top = max([vak * 1.1] + [r[1] * 1.15 for _, u, _ in uitkomsten for r in u.rij_per_dag])
    _opmaak(fig, titel, hoogte=320, legenda=len(uitkomsten) > 1)
    fig.update_yaxes(range=[0, top], title="m²")
    fig.update_xaxes(tickformat="%d-%m")
    return fig


def fig_jaar(rijen_ketel_nu, rijen, titel="Bezetting per maand", figsize=None, markeer=None):
    x = [r["label"] for r in rijen]
    fig = go.Figure()
    if markeer is not None:
        fig.add_vrect(x0=markeer - 0.45, x1=markeer + 0.45, fillcolor=SLECHT, opacity=0.08, line_width=0)
    if any(abs(a["rho_ploeg"] - b["rho_ploeg"]) > 0.005 for a, b in zip(rijen_ketel_nu, rijen)):
        fig.add_scatter(x=x, y=[r["rho_ploeg"] * 100 for r in rijen_ketel_nu], name="Ploeg zonder maatregelen",
                        mode="lines", line=dict(color=PLOEG, width=1.5, dash="dash"), opacity=0.5,
                        hovertemplate="%{x}: %{y:.0f}%<extra>ploeg zonder maatregelen</extra>")
    fig.add_scatter(x=x, y=[r["rho_ploeg"] * 100 for r in rijen], name="Ketelploeg",
                    mode="lines+markers", line=dict(color=PLOEG, width=2.6), marker_size=7,
                    hovertemplate="%{x}: %{y:.0f}%<extra>ketelploeg</extra>")
    fig.add_scatter(x=x, y=[r["rho_ketel"] * 100 for r in rijen_ketel_nu], name="Ketel zoals nu",
                    mode="lines+markers", line=dict(color=GRIJS, width=2), marker_size=6,
                    hovertemplate="%{x}: %{y:.0f}%<extra>ketel zoals nu</extra>")
    fig.add_scatter(x=x, y=[r["rho_ketel"] * 100 for r in rijen], name="Ketel scenario",
                    mode="lines+markers", line=dict(color=ACCENT, width=2.4), marker_size=6,
                    hovertemplate="%{x}: %{y:.0f}%<extra>ketel scenario</extra>")
    _hlijn(fig, 100, "100% = vast", pos="top right")
    _hlijn(fig, 85, "85% norm", pos="bottom right")
    _opmaak(fig, titel, hoogte=360)
    top = max(120, max(r["rho_ploeg"] for r in rijen_ketel_nu) * 110)
    fig.update_yaxes(range=[0, top], title="bezetting ρ (%)", ticksuffix="%")
    fig.update_layout(hovermode="x unified")
    return fig


def fig_optimalisatie(rooster, beste=None, titel="Ladingen per startregel (sep-okt)"):
    doelen = sorted({r["doel"] for r in rooster})
    mws = sorted({r["max_wacht"] for r in rooster})
    Zok = [[None] * len(doelen) for _ in mws]
    Zniet = [[None] * len(doelen) for _ in mws]
    H = [[""] * len(doelen) for _ in mws]
    for r in rooster:
        i, j = mws.index(r["max_wacht"]), doelen.index(r["doel"])
        (Zok if r["ok"] else Zniet)[i][j] = r["ladingen"]
        H[i][j] = (f"start bij {r['doel']} tafels of na {r['max_wacht']} u<br>{r['ladingen']} ladingen · "
                   f"vulgraad {nl(r['vulgraad'] * 100)}%<br>wachten {nl(r['wachten_gem'], 1)} u · "
                   f"rij max {nl(r['m2_max'])} m²<br>{'haalt de eisen' if r['ok'] else 'haalt de eisen niet'}")
    x = [str(d) for d in doelen]
    y = [f"{m:g} u" for m in mws]
    alle = [r["ladingen"] for r in rooster]
    fig = go.Figure()
    fig.add_heatmap(z=Zniet, x=x, y=y, customdata=H, texttemplate="%{z}", textfont=dict(color="#555555", size=10),
                    colorscale=[[0, "#f3f3f3"], [1, "#f3f3f3"]], showscale=False, xgap=1, ygap=1,
                    hovertemplate="%{customdata}<extra></extra>")
    fig.add_heatmap(z=Zok, x=x, y=y, customdata=H, texttemplate="<b>%{z}</b>", textfont=dict(size=11),
                    colorscale="Blues", reversescale=True, zmin=min(alle), zmax=max(alle), xgap=1, ygap=1,
                    colorbar=dict(title="ladingen", thickness=12), hovertemplate="%{customdata}<extra></extra>")
    if beste:
        j, i = doelen.index(beste["doel"]), mws.index(beste["max_wacht"])
        fig.add_shape(type="rect", x0=j - .5, x1=j + .5, y0=i - .5, y1=i + .5, line=dict(color=SLECHT, width=3))
    _opmaak(fig, titel, hoogte=400, legenda=False)
    fig.update_xaxes(title="doelvulling: start als een houtsoort zoveel tafels heeft", showgrid=False)
    fig.update_yaxes(title="max wachten oudste (werk-u)", showgrid=False)
    return fig


def fig_groei(rijen, titel="Wat doet groei met de ketel?"):
    fig = make_subplots(rows=1, cols=2, subplot_titles=("ladingen sep-okt", "gem. wachten (werk-u)"))
    g = [r["groei"] * 100 for r in rijen]
    for c, kol in ((1, "ladingen"), (2, "wachten")):
        for pre, kl, naam in (("nu", GRIJS, "zoals nu"), ("sc", ACCENT, "scenario")):
            fig.add_scatter(x=g, y=[r[f"{pre}_{kol}"] for r in rijen], name=naam, showlegend=c == 1,
                            mode="lines+markers", line=dict(color=kl, width=2.4), row=1, col=c,
                            hovertemplate=f"+%{{x:.0f}}%: %{{y:.1f}}<extra>{naam}</extra>")
    _opmaak(fig, titel, hoogte=330)
    fig.update_xaxes(title="groei (%)")
    fig.update_yaxes(rangemode="tozero")
    return fig


# ---------------------------------------------------------------- versie 2
def fig_validatie(rijen, titel="Simulatie tegenover de echte data (sep-okt 2026)"):
    namen = [r["maat"] for r in rijen][::-1]
    afw = [r["afwijking"] * 100 for r in rijen][::-1]
    lab = [f"data {_fmt(r['fmt'], r['data'])} · sim {_fmt(r['fmt'], r['simulatie'])}  ({nl(r['afwijking'] * 100)}%)"
           for r in rijen][::-1]
    fig = go.Figure(go.Bar(x=afw, y=namen, orientation="h", text=lab, textposition="outside", cliponaxis=False,
                           marker_color=[ACCENT if abs(a) <= 10 else SLECHT for a in afw],
                           hovertemplate="%{y}<br>%{text}<extra></extra>"))
    fig.add_vrect(x0=-10, x1=10, fillcolor=GOED, opacity=0.08, line_width=0,
                  annotation_text="binnen ±10%", annotation_position="top", annotation_font_size=10)
    lim = max(30, max(abs(a) for a in afw) * 1.2)
    _opmaak(fig, titel, hoogte=70 + 40 * len(rijen), legenda=False)
    fig.update_xaxes(range=[-lim, lim * 2.6], ticksuffix="%", zeroline=True, zerolinecolor=TEKST2)
    return fig


def _fmt(f, v):
    if f == "{:.0%}":
        return nl(v * 100) + "%"
    if f == "{:.2f}":
        return nl(v, 2)
    if f == "{:.1f}":
        return nl(v, 1)
    return nl(v)


def fig_klopt_stations(klopt, titel="Excel-twin: wachten per station (formule tegenover eventlog)"):
    st_ = [k["station"] for k in klopt]
    fig = go.Figure()
    fig.add_bar(x=st_, y=[k["twin"] for k in klopt], name="Excel-twin (formule)", marker_color=GRIJS,
                text=[nl(k["twin"], 1) for k in klopt], textposition="outside")
    fig.add_bar(x=st_, y=[k["eventlog"] for k in klopt], name="Eventlog (gemeten)", marker_color=ACCENT,
                text=[nl(k["eventlog"], 1) for k in klopt], textposition="outside")
    _opmaak(fig, titel, hoogte=330)
    fig.update_yaxes(title="wachten (werk-uren)")
    fig.update_traces(hovertemplate="%{x}: %{y:.1f} werk-uur<extra>%{fullData.name}</extra>", cliponaxis=False)
    return fig


def fig_kosten_groei(rijen, titel="Wat kost het om de ketelploeg rond te krijgen?"):
    """doorgetrokken = haalbaar, stippel = meer overwerk nodig dan de grens"""
    fig = go.Figure()
    g = [r["groei"] * 100 for r in rijen]
    for naam, kol, kl in (("Alleen overwerk", "overwerk", SLECHT),
                          ("½ extra operator + overwerk", "half", GOED),
                          ("1 extra operator + overwerk", "heel", ACCENT)):
        y = [r[kol] / 1000 for r in rijen]
        ok = [r[f"{kol}_ok"] for r in rijen]
        piek = [r[f"{kol}_piek"] for r in rijen]
        fig.add_scatter(x=g, y=y, mode="lines", line=dict(color=kl, width=1.4, dash="dot"), opacity=0.6,
                        showlegend=False, hoverinfo="skip")
        fig.add_scatter(x=g, y=[v if o else None for v, o in zip(y, ok)], name=naam, mode="lines+markers",
                        line=dict(color=kl, width=2.6), customdata=piek,
                        hovertemplate=f"<b>{naam}</b><br>+%{{x:.0f}}%: € %{{y:.1f}}k per jaar"
                                      "<br>overwerk in de drukste maand: %{customdata:.0f} u<extra></extra>")
    om = next((r for r in rijen if not r["overwerk_ok"]), None)
    if om:
        fig.add_vline(x=om["groei"] * 100, line=dict(color=TEKST2, dash="dash", width=1),
                      annotation_text=f"vanaf +{om['groei'] * 100:.0f}%: overwerk alleen niet vol te houden",
                      annotation_position="top right", annotation_font_size=10)
    _opmaak(fig, titel, hoogte=360)
    fig.update_xaxes(title="groei van de vraag (%)")
    fig.update_yaxes(title="kosten per jaar (k€)", rangemode="tozero")
    return fig


def fig_tornado(rijen, basis, eenheid, titel):
    """rijen: (parameter, waarde_laag, waarde_hoog, label_laag, label_hoog)"""
    rijen = sorted(rijen, key=lambda r: abs(r[2] - r[1]))
    d = 0 if abs(basis) >= 100 else 1
    fig = go.Figure()
    span = max([abs(r[2] - r[1]) for r in rijen] + [abs(basis) * 0.01, 1e-9])
    for naam, lo, hi, llo, lhi in rijen:
        dezelfde_kant = (lo - basis) * (hi - basis) >= 0
        verder = lo if abs(lo - basis) >= abs(hi - basis) else hi
        for v, lab, kant in ((lo, llo, "-20%"), (hi, lhi, "+20%")):
            if max(abs(lo - basis), abs(hi - basis)) < span * 0.01:
                tekst = "geen effect" if v is lo else ""
            elif dezelfde_kant:
                tekst = f"laag: {llo} · hoog: {lhi}" if v is verder else ""
            else:
                tekst = lab
            fig.add_bar(y=[naam], x=[v - basis], base=basis, orientation="h", showlegend=False,
                        marker_color=GOED if v < basis else SLECHT, width=0.55,
                        text=[tekst], textposition="outside", cliponaxis=False,
                        hovertemplate=f"{naam} {kant} ({lab}): {nl(v, d)}<extra></extra>")
    fig.add_vline(x=basis, line=dict(color=TEKST, width=1.5),
                  annotation_text=f"nu: {nl(basis, d)}", annotation_font_size=10)
    _opmaak(fig, titel, hoogte=70 + 50 * len(rijen), legenda=False, marge_r=30)
    fig.update_layout(barmode="overlay")
    lo_all = min([basis] + [min(r[1], r[2]) for r in rijen])
    hi_all = max([basis] + [max(r[1], r[2]) for r in rijen])
    w = (hi_all - lo_all) or abs(basis) * 0.1 or 1
    fig.update_xaxes(title=eenheid, range=[lo_all - w * 0.35, hi_all + w * 0.6])
    return fig


def fig_bandbreedte(rijen, kol, ylabel, titel):
    fig = go.Figure()
    g = [r["groei"] * 100 for r in rijen]
    for pre, kleur, naam, rgba in (("nu", GRIJS, "zoals nu", "rgba(185,185,185,0.25)"),
                                   ("sc", ACCENT, "scenario", "rgba(37,125,224,0.18)")):
        fig.add_scatter(x=g + g[::-1], y=[r[f"{pre}_{kol}_max"] for r in rijen] + [r[f"{pre}_{kol}_min"] for r in rijen][::-1],
                        fill="toself", fillcolor=rgba, line=dict(width=0), hoverinfo="skip", showlegend=False)
        fig.add_scatter(x=g, y=[r[f"{pre}_{kol}_gem"] for r in rijen], name=naam, mode="lines+markers",
                        line=dict(color=kleur, width=2.4),
                        customdata=[[r[f"{pre}_{kol}_min"], r[f"{pre}_{kol}_max"]] for r in rijen],
                        hovertemplate=f"{naam} +%{{x:.0f}}%: gem. %{{y:.1f}}<br>van %{{customdata[0]:.1f}} "
                                      "tot %{customdata[1]:.1f}<extra></extra>")
    _opmaak(fig, titel, hoogte=320)
    fig.update_xaxes(title="groei (%)")
    fig.update_yaxes(title=ylabel, rangemode="tozero")
    return fig


def fig_dag(uitkomst, i, sc, vak=VAK_RIJ_KETEL):
    """dag i: links de rij per houtsoort, rechts het verloop van Rij ketel met een cursor"""
    r = uitkomst.rij_per_dag[i]
    lad = r[4]
    tekst = "ladingen vandaag: " + (", ".join(f"{l['start']:%H:%M} {HOUTSOORT[l['hout']]} {l['tafels']}"
                                              for l in lad) if lad else "geen")
    fig = make_subplots(rows=1, cols=2, column_widths=[0.38, 0.62],
                        subplot_titles=(f"{DAG[r[0].weekday()]} {_dm(r[0])}: tafels in Rij ketel (15:30)", tekst))
    hs = list(HOUTSOORT)
    fig.add_bar(x=[HOUTSOORT[h] for h in hs], y=[r[3][h] for h in hs], marker_color=[HOUT_KLEUR[h] for h in hs],
                text=[r[3][h] for h in hs], textposition="outside", showlegend=False, row=1, col=1,
                hovertemplate="%{x}: %{y} tafels<extra></extra>")
    fig.add_hline(y=sc.min_tafels, line=dict(color=TEKST2, dash="dot", width=1), row=1, col=1,
                  annotation_text=f"min {sc.min_tafels}", annotation_font_size=10)
    fig.add_hline(y=sc.doel_tafels, line=dict(color=TEKST2, dash="dash", width=1), row=1, col=1,
                  annotation_text=f"start {sc.doel_tafels}", annotation_font_size=10)
    d = [x[0] for x in uitkomst.rij_per_dag]
    fig.add_scatter(x=d, y=[x[1] for x in uitkomst.rij_per_dag], mode="lines", line=dict(color=GRIJS, width=1.5),
                    showlegend=False, row=1, col=2, hovertemplate="%{x|%d-%m}: %{y:.0f} m²<extra></extra>")
    fig.add_scatter(x=d[: i + 1], y=[x[1] for x in uitkomst.rij_per_dag[: i + 1]], mode="lines",
                    line=dict(color=ACCENT, width=2.4), showlegend=False, row=1, col=2, hoverinfo="skip")
    fig.add_scatter(x=[r[0]], y=[r[1]], mode="markers", marker=dict(color=SLECHT, size=12), showlegend=False,
                    row=1, col=2, hovertemplate="%{x|%d-%m}: %{y:.0f} m²<extra>gekozen dag</extra>")
    fig.add_hline(y=vak, line=dict(color=TEKST2, dash="dash", width=1), row=1, col=2,
                  annotation_text=f"vak {nl(vak)} m²", annotation_font_size=10)
    _opmaak(fig, "", hoogte=340, legenda=False)
    fig.update_yaxes(range=[0, max(26, max(r[3].values()) + 3)], row=1, col=1)
    fig.update_yaxes(range=[0, max(vak * 1.1, max(x[1] for x in uitkomst.rij_per_dag) * 1.1)], title="m²", row=1, col=2)
    fig.update_xaxes(tickformat="%d-%m", row=1, col=2)
    fig.update_annotations(font_size=12)
    return fig


# ---------------------------------------------------------------- versie 3: ploeg ontlasten, hele fabriek
def fig_waterval(stappen, titel=""):
    """stappen: (naam, waarde). Eerste = beginstand (tekort in uren), daarna verschillen.
    Negatief = minder tekort. De eindstand wordt er automatisch bij gezet."""
    x = [s[0].replace("\n", " ") for s in stappen] + ["Wat overblijft"]
    v = [s[1] for s in stappen]
    eind = sum(v)
    tekst = [f"{nl(v[0])} u"] + [("uit" if abs(a) < 0.5 else f"{'+' if a > 0 else ''}{nl(a)} u") for a in v[1:]] + [f"{nl(eind)} u"]
    fig = go.Figure(go.Waterfall(
        x=x, y=v + [None], measure=["relative"] * len(v) + ["total"],
        text=tekst, textposition="outside", cliponaxis=False,
        increasing=dict(marker_color=SLECHT), decreasing=dict(marker_color=GOED),
        totals=dict(marker_color=PLOEG if eind > 0 else ACCENT),
        connector=dict(line=dict(color="#cccccc", width=1)),
        hovertemplate="%{x}: %{text}<extra></extra>"))
    fig.add_hline(y=0, line=dict(color=TEKST, width=1), annotation_text="0 = ploeg precies op 100%",
                  annotation_position="top right", annotation_font_size=10)
    _opmaak(fig, titel, hoogte=400, legenda=False)
    fig.update_yaxes(title="uren tekort in de maand")
    return fig


def fig_stations(rijen, titel=""):
    """rijen: (station, rho_nu, rho_na). Gepaarde balken."""
    namen = [r[0] for r in rijen][::-1]
    fig = go.Figure()
    fig.add_bar(y=namen, x=[r[1] * 100 for r in rijen][::-1], orientation="h", name="nu", marker_color=GRIJS,
                text=[f"{nl(r[1] * 100)}%" for r in rijen][::-1], textposition="outside")
    fig.add_bar(y=namen, x=[r[2] * 100 for r in rijen][::-1], orientation="h", name="met de maatregelen",
                marker_color=[ACCENT if r[2] <= 0.85 else SLECHT for r in rijen][::-1],
                text=[f"{nl(r[2] * 100)}%" for r in rijen][::-1], textposition="outside")
    fig.add_vline(x=85, line=dict(color=TEKST2, dash="dash", width=1), annotation_text="85%", annotation_font_size=10)
    _opmaak(fig, titel, hoogte=330, marge_r=40)
    fig.update_layout(barmode="group")
    fig.update_traces(cliponaxis=False, hovertemplate="%{y}: %{x:.0f}%<extra>%{fullData.name}</extra>")
    fig.update_xaxes(ticksuffix="%", range=[0, max(130, max(max(r[1], r[2]) for r in rijen) * 115)])
    return fig


def fig_stations_jaar(stations, titel=""):
    fig = go.Figure()
    for L in ("L2", "L1", "L3", "L4"):
        s_ = stations.get(L)
        if not s_:
            continue
        x = [f"{MN[int(m[5:])]} {m[2:4]}" for m in s_["m"]]
        fig.add_scatter(x=x, y=[r * 100 for r in s_["rho"]], name=s_["naam"], mode="lines+markers",
                        line=dict(color=STATION_KLEUR[L], width=2.8 if L == "L2" else 2),
                        hovertemplate="%{x}: %{y:.0f}%<extra>" + s_["naam"] + "</extra>")
    _hlijn(fig, 85, "85% norm", pos="top left")
    _opmaak(fig, titel, hoogte=340)
    fig.update_yaxes(range=[0, 130], title="bezetting (%)", ticksuffix="%")
    fig.update_layout(hovermode="x unified")
    return fig


def fig_klant(nu, nieuw, titel=""):
    """nu / nieuw: dict met gemiddelde dagen per deel (stil, voorraad, rest) voor orders die op een partij wachten"""
    rijen = [("Met de maatregelen", nieuw), ("Nu", nu)]
    delen = [("stil", "Stilstand: order wacht tot de partij start", SLECHT),
             ("rest", "Partij onderweg + vrachtwagen naar de klant", GRIJS),
             ("voorraad", "Vooruitgewerkt: direct uit voorraad", GOED)]
    fig = go.Figure()
    for k, naam, kleur in delen:
        fig.add_bar(y=[r[0] for r in rijen], x=[r[1].get(k, 0) for r in rijen], orientation="h", name=naam,
                    marker_color=kleur, marker_line=dict(color="white", width=2),
                    text=[nl(r[1].get(k, 0), 1) if r[1].get(k, 0) >= 0.6 else "" for r in rijen],
                    textposition="inside", insidetextanchor="middle", textfont=dict(color="white"),
                    hovertemplate="%{y}: %{x:.1f} dagen<extra>" + naam + "</extra>")
    for y, r in rijen:
        tot = sum(r.values())
        fig.add_annotation(x=tot, y=y, text=f"<b>{nl(tot, 1)} dagen</b>", showarrow=False, xanchor="left",
                           xshift=6, font=dict(size=12, color=TEKST))
    fig.add_vline(x=7, line=dict(color=TEKST2, dash="dash", width=1), annotation_text="belofte 7 dagen",
                  annotation_position="bottom right", annotation_font_size=10)
    _opmaak(fig, titel, hoogte=270, marge_r=90)
    fig.update_layout(barmode="stack")
    fig.update_xaxes(title="gemiddelde levertijd (kalenderdagen)", range=[0, max(sum(r[1].values()) for r in rijen) * 1.18])
    return fig


def fig_stappen(stappen, titel="", eenheid="dagen", d=1):
    """waterval: eerste = beginstand, daarna verschillen (negatief = beter), eindstand erbij"""
    x = [s[0] for s in stappen] + ["Nieuw"]
    v = [s[1] for s in stappen]
    eind = sum(v)
    tekst = [f"{nl(v[0], d)} {eenheid}"] + [("uit" if abs(a) < 0.005 else f"{'+' if a > 0 else '−'}{nl(abs(a), d)}")
                                             for a in v[1:]] + [f"{nl(eind, d)} {eenheid}"]
    fig = go.Figure(go.Waterfall(
        x=x, y=v + [None], measure=["absolute"] + ["relative"] * (len(v) - 1) + ["total"],
        text=tekst, textposition="outside", cliponaxis=False,
        increasing=dict(marker_color=SLECHT), decreasing=dict(marker_color=GOED),
        totals=dict(marker_color=ACCENT), connector=dict(line=dict(color="#cccccc", width=1)),
        hovertemplate="%{x}: %{text}<extra></extra>"))
    _opmaak(fig, titel, hoogte=360, legenda=False)
    lo = min(v[0], eind) * 0.8
    fig.update_yaxes(title=eenheid, range=[lo, max(v[0], eind, max(sum(v[:i + 1]) for i in range(len(v)))) * 1.06])
    return fig


def fig_golf(klaar_uur, begin=8, eind=16):
    """Wanneer komen partijen klaar voor afwerking en meetbank? Klaar buiten de dienst = klaar bij begin dienst."""
    fig = make_subplots(rows=1, cols=2, subplot_titles=("Afwerking (na de droogkamer)", "Meetbank (na het droogvak)"),
                        horizontal_spacing=0.08)
    uren = list(range(begin, eind + 1))
    for i, st in enumerate(("Afwerking", "Meetbank"), start=1):
        tel = {u: 0 for u in uren}
        for h in klaar_uur.get(st, []):
            u = int(h)
            tel[u if begin <= u <= eind else begin] += 1
        n = sum(tel.values())
        fig.add_bar(x=[f"{u:02d}:00" for u in uren], y=[tel[u] for u in uren], name="nu: klaar in dit uur",
                    marker_color=[SLECHT if tel[u] > n / len(uren) * 1.5 else GRIJS for u in uren],
                    showlegend=i == 1, row=1, col=i,
                    hovertemplate="%{x}: %{y} partijen<extra>nu</extra>")
        fig.add_scatter(x=[f"{u:02d}:00" for u in uren], y=[n / len(uren)] * len(uren), mode="lines",
                        line=dict(color=GOED, width=3, dash="dash"), name="gelijkmatig vrijgegeven",
                        showlegend=i == 1, row=1, col=i,
                        hovertemplate="gelijkmatig: %{y:.1f} per uur<extra></extra>")
    _opmaak(fig, "Partijen komen in golven: aantal partijen dat klaar komt per uur van de dienst (sep-okt)", hoogte=340)
    fig.update_yaxes(title="partijen", col=1)
    fig.update_annotations(font=dict(size=12, color=TEKST))
    fig.update_layout(legend=dict(y=-0.18, yanchor="top"), margin=dict(t=60, b=40))
    return fig
