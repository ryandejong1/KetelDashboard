"""
Ketel-dashboard Tafelfabriek · groep 11 · week 6 (versie 1)

Starten:
    pip install streamlit pandas openpyxl matplotlib
    streamlit run app.py

Het Excel-bestand Groep11_Twin_Tafelfabriek.xlsx moet in dezelfde map staan
(of geef het pad op in de zijbalk).
"""
from __future__ import annotations

import io
import os
import time
from dataclasses import replace, astuple

import pandas as pd
import streamlit as st

import ketel_model as km
import figuren as fg

st.set_page_config(page_title="Ketel-dashboard Tafelfabriek", layout="wide")

# ------------------------------------------------------------------ data
STANDAARD_PAD = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "Groep11_Twin_Tafelfabriek.xlsx")


@st.cache_resource(show_spinner="Data uit de Excel-twin inlezen…")
def laad(pad):
    return km.lees_data(pad)


@st.cache_resource(show_spinner=False, max_entries=200)
def sim(_data, sleutel):
    sc = km.Scenario(*sleutel)
    return km.simuleer_ketel(_data, sc)


def eur(x):
    """bedrag in euro, Nederlandse notatie"""
    return "€ " + f"{x:,.0f}".replace(",", ".")


def run(data, sc):
    return sim(data, astuple(sc))


@st.cache_resource(show_spinner="Alle startregels doorrekenen…", max_entries=20)
def optimaliseer(_data, groei, max_wacht, vak, min_tafels, starttijden):
    beste, rooster = km.optimaliseer(_data, groei=groei, max_gem_wacht=max_wacht, vak_m2=vak,
                                     min_tafels=min_tafels, doelen=range(3, 25, 1),
                                     max_wachten=(0, 2, 4, 6, 8, 12, 16, 24),
                                     starttijden=starttijden)
    for r in rooster:
        r.pop("scenario", None)
    if beste:
        beste = {k: v for k, v in beste.items() if k != "scenario"}
    return beste, rooster


# ------------------------------------------------------------------ opmaak
BLAUW, ORANJE, GROEN, GRIJS = "#257de0", "#f47230", "#00a37a", "#6b7280"
st.markdown("""
<style>
#MainMenu, footer, [data-testid="stToolbar"] {visibility: hidden;}
.block-container {padding-top: 1.6rem; padding-bottom: 2rem; max-width: 1350px;}
h1, h2, h3 {letter-spacing: -0.01em;}
.hero {background: linear-gradient(120deg, #123a6b 0%, #257de0 100%); color: #fff;
       border-radius: 16px; padding: 22px 28px; margin-bottom: 18px;}
.hero .kicker {font-size: 0.78rem; text-transform: uppercase; letter-spacing: .12em; opacity: .8;}
.hero h1 {color: #fff; font-size: 1.9rem; margin: 4px 0 6px 0; padding: 0;}
.hero .sub {font-size: 0.98rem; opacity: .92;}
.hero .chips {margin-top: 12px;}
.chip {display: inline-block; background: rgba(255,255,255,.16); border: 1px solid rgba(255,255,255,.3);
       border-radius: 999px; padding: 3px 12px; margin: 0 6px 4px 0; font-size: .82rem;}
.kpis {display: grid; grid-template-columns: repeat(5, 1fr); gap: 14px; margin: 6px 0 18px 0;}
.kpi {background: #fff; border: 1px solid #e6e8ec; border-radius: 14px; padding: 14px 16px;
      box-shadow: 0 1px 3px rgba(16,24,40,.06);}
.kpi .lab {font-size: .78rem; color: #6b7280; text-transform: uppercase; letter-spacing: .05em;}
.kpi .val {font-size: 1.75rem; font-weight: 700; color: #191919; line-height: 1.2; margin-top: 4px;}
.kpi .was {font-size: .82rem; color: #6b7280;}
.kpi .d {font-weight: 600; font-size: .85rem; border-radius: 6px; padding: 1px 6px; margin-left: 4px;}
.d.goed {background: #e3f6ee; color: #0b7a55;} .d.slecht {background: #fde8e1; color: #b4441c;}
.d.gelijk {background: #f1f2f4; color: #6b7280;}
.kaart {background: #fff; border: 1px solid #e6e8ec; border-left: 5px solid #257de0; border-radius: 12px;
        padding: 14px 18px; height: 100%; box-shadow: 0 1px 3px rgba(16,24,40,.05);}
.kaart.oranje {border-left-color: #f47230;} .kaart.groen {border-left-color: #00a37a;}
.kaart h4 {margin: 0 0 6px 0; font-size: 1.02rem;}
.kaart p {margin: 0; font-size: .93rem; color: #333; line-height: 1.5;}
.sectie {font-size: 1.15rem; font-weight: 700; margin: 26px 0 4px 0;}
.stTabs [data-baseweb="tab-list"] {gap: 6px; border-bottom: 1px solid #e6e8ec;}
.stTabs [data-baseweb="tab"] {height: 44px; padding: 0 16px; border-radius: 10px 10px 0 0;
       font-weight: 600;}
.stTabs [aria-selected="true"] {background: #eef5fd;}
/* altijd licht, ook als de computer in donkere modus staat */
.stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {background: #ffffff !important;}
[data-testid="stAppViewContainer"] .main p, [data-testid="stAppViewContainer"] .main li,
[data-testid="stAppViewContainer"] .main h2, [data-testid="stAppViewContainer"] .main h3,
[data-testid="stMarkdownContainer"] {color: #191919;}
.stTabs [data-baseweb="tab"] p {color: #191919;}
.stTabs [aria-selected="true"] p {color: #f47230;}
.stTabs [data-baseweb="tab-highlight"] {background-color: #f47230;}
/* zijbalk: donkerblauw met witte tekst */
[data-testid="stSidebar"], [data-testid="stSidebar"] > div {background: #123a6b !important;}
[data-testid="stSidebar"] h1, [data-testid="stSidebar"] p, [data-testid="stSidebar"] label,
[data-testid="stSidebar"] span, [data-testid="stSidebar"] summary,
[data-testid="stSidebar"] [data-testid="stCaptionContainer"] {color: #ffffff !important;}
[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p {color: #cfe0f5 !important;}
[data-testid="stSidebar"] [data-testid="stExpander"] {border: 1px solid rgba(255,255,255,.25);
       border-radius: 10px; background: rgba(255,255,255,.06);}
[data-testid="stSidebar"] [data-testid="stExpander"] details {background: transparent !important;}
[data-testid="stSidebar"] svg {fill: #ffffff;}
/* invulvelden in de zijbalk: wit met donkere tekst */
[data-testid="stSidebar"] [data-baseweb="select"] > div,
[data-testid="stSidebar"] [data-baseweb="input"] > div,
[data-testid="stSidebar"] input {background: #ffffff !important; color: #191919 !important;}
[data-testid="stSidebar"] [data-baseweb="select"] span,
[data-testid="stSidebar"] [data-baseweb="select"] div,
[data-testid="stSidebar"] input {color: #191919 !important;}
[data-testid="stSidebar"] [data-baseweb="select"] svg {fill: #191919;}
[data-testid="stSidebar"] [data-baseweb="tag"] {background: #f47230 !important;}
[data-testid="stSidebar"] [data-baseweb="tag"] span {color: #ffffff !important;}
/* gekozen knoppen: oranje */
[data-testid="stSidebar"] [role="slider"] {background: #f47230 !important; border-color: #ffffff !important;
       box-shadow: 0 0 0 3px rgba(244,114,48,.35) !important;}
[data-testid="stSidebar"] [data-testid="stSliderThumbValue"],
[data-testid="stSidebar"] [data-testid="stThumbValue"] {color: #ffd2b8 !important; font-weight: 700;}
[data-testid="stSidebar"] [data-testid="stTickBarMin"],
[data-testid="stSidebar"] [data-testid="stTickBarMax"] {color: #cfe0f5 !important;}
[data-testid="stSidebar"] [data-testid="stCheckbox"] label span:first-child {border-color: #ffffff;}
[data-testid="stSidebar"] button {color: #191919 !important;}
/* meldingen: lichte kleur met donkere tekst */
[data-testid="stAlert"] > div, [data-testid="stAlertContainer"] {border-radius: 12px !important;
       border: 1px solid transparent; color: #191919 !important;}
[data-testid="stAlert"] p, [data-testid="stAlert"] li {color: #191919 !important;}
[data-testid="stAlert"]:has([data-testid="stAlertContentSuccess"]) > div,
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"])
       {background: #e3f6ee !important; border-color: #9fdcc4 !important;}
[data-testid="stAlert"]:has([data-testid="stAlertContentInfo"]) > div,
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"])
       {background: #eaf3fd !important; border-color: #b5d3f5 !important;}
[data-testid="stAlert"]:has([data-testid="stAlertContentWarning"]) > div,
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentWarning"])
       {background: #fff3e8 !important; border-color: #f8c49f !important;}
[data-testid="stAlert"]:has([data-testid="stAlertContentError"]) > div,
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentError"])
       {background: #fdecea !important; border-color: #f3b4ab !important;}
/* uitklapmenu's en pop-ups: wit, gekozen regel licht oranje */
[data-baseweb="popover"] > div, [data-baseweb="popover"] ul, [data-baseweb="menu"],
[role="listbox"] {background: #ffffff !important; border-radius: 10px;}
[data-baseweb="popover"] li, [role="option"], [role="option"] * {color: #191919 !important;
       background: #ffffff;}
[data-baseweb="popover"] li:hover, [role="option"]:hover, [role="option"][aria-selected="true"]
       {background: #ffe9dc !important;}
[data-testid="stTooltipContent"], [data-baseweb="tooltip"] > div {background: #123a6b !important;
       color: #ffffff !important; border-radius: 8px;}
[data-testid="stTooltipContent"] * {color: #ffffff !important;}
[data-testid="stExpander"] details {border-radius: 10px;}
.main [data-testid="stExpander"] summary p {color: #191919 !important; font-weight: 600;}
@media (max-width: 1100px) {.kpis {grid-template-columns: repeat(2, 1fr);}}
</style>
""", unsafe_allow_html=True)


def kpi(label, waarde, was, delta, lager_is_beter=True, eenheid="", voor="nu "):
    if delta is None:
        return (f'<div class="kpi"><div class="lab">{label}</div><div class="val">{waarde}</div>'
                f'<div class="was">{voor}{was}</div></div>')
    if abs(delta) < 1e-9:
        cls, teken = "gelijk", "±0"
    else:
        goed = (delta < 0) == lager_is_beter
        cls, teken = ("goed" if goed else "slecht"), f"{delta:+.{0 if abs(delta) >= 10 or float(delta).is_integer() else 1}f}"
    teken = teken.replace(".", ",")
    return (f'<div class="kpi"><div class="lab">{label}</div><div class="val">{waarde}</div>'
            f'<div class="was">nu {was}<span class="d {cls}">{teken}{eenheid}</span></div></div>')


def kaart(titel, tekst, kleur=""):
    return f'<div class="kaart {kleur}"><h4>{titel}</h4><p>{tekst}</p></div>'


# ------------------------------------------------------------------ zijbalk: knoppen
st.sidebar.title("Knoppen")
presentatie = st.sidebar.toggle("Presentatiemodus", False,
                                help="Toont het advies stap voor stap, als dia's. Zet uit om alle tabbladen te zien.")
st.sidebar.caption("Kies een scenario of zet 'Eigen instelling' en draai zelf aan de startregel.")
with st.sidebar.expander("Databestand", expanded=False):
    pad = st.text_input("Excel-twin", STANDAARD_PAD)
if not os.path.exists(pad):
    st.error(f"Bestand niet gevonden: {pad}. Zet Groep11_Twin_Tafelfabriek.xlsx naast app.py "
             "of vul het pad in de zijbalk in.")
    st.stop()
data = laad(pad)

keuze = st.sidebar.selectbox("Scenario", list(km.PRESETS) + ["Eigen instelling"], index=2,
                             help="0 = de huidige werkwijze, nagebootst en gecontroleerd op de data. "
                                  "1-4 = met de harde voorwaarde van minimaal 3 tafels. "
                                  "Kies 'Eigen instelling' om de startregel zelf te zetten.")
basis = km.PRESETS.get(keuze, km.PRESETS["2 · Min 3 + balans (17 tafels / 8 u)"])
eigen = keuze == "Eigen instelling"
groei = st.sidebar.slider("Groei van de vraag (%)", 0, 50, 0, step=5,
                          help="Meer tafels bij dezelfde fabriek. In de simulatie komen er extra partijen bij "
                               "(kopie van een bestaande partij, 1-2 werkdagen verschoven).") / 100
MAANDEN = [m["maand"] for m in data.maanden]
MAAND_LABEL = {m: f"{km.MAANDNAAM[m.month]} {m.year}" for m in MAANDEN}
maand_keuze = st.sidebar.selectbox(
    "Maand", ["Hele jaar"] + MAANDEN, index=0,
    format_func=lambda m: m if isinstance(m, str) else MAAND_LABEL[m],
    help="Sep en okt 2026: de simulatie per lading. Andere maanden: de twin per maand "
         "(de simulatiecijfers blijven dan sep-okt).")

with st.sidebar.expander("1 · Startregel van de ketel", expanded=eigen):
    min_t = st.slider("Minimum tafels van één houtsoort (harde voorwaarde)", 1, 12,
                      basis.min_tafels, disabled=not eigen,
                      help="Harde voorwaarde: de ketel start nooit met minder tafels van één houtsoort.")
    doel_t = st.slider("Doelvulling: meteen starten vanaf … tafels", 1, 24,
                       basis.doel_tafels, disabled=not eigen,
                       help="Heeft een houtsoort zoveel tafels, dan start de ketel meteen. Capaciteit: 24 tafels "
                            "(ketelladingen.csv).")
    max_w = st.slider("…of als de oudste partij … werk-uren wacht (0 = nooit)", 0, 40,
                      int(basis.max_wacht), disabled=not eigen,
                      help="Vangnet: wacht de oudste partij langer dan dit, dan start de ketel toch "
                           "(mits het minimum er ligt). 8 werk-uur = 1 werkdag.")
    tijden = st.multiselect("Startmomenten binnen de dienst", ["07:00", "11:00"],
                            [f"{int(t):02d}:00" for t in basis.starttijden], disabled=not eigen,
                            help="Momenten waarop de ketel-voorman beslist. Een lading duurt 4 uur "
                                 "(dienst L2: 07:00-15:30).")
    overwerk = st.checkbox("Overwerklading om 15:00 toestaan", bool(basis.overwerk_start),
                           disabled=not eigen, help="Een derde lading na de dienst, met overwerk van de ploeg.")
    ow_drempel = st.slider("…alleen als er minstens … tafels wachten", 3, 24,
                           basis.overwerk_alleen_bij, disabled=not (eigen and overwerk),
                           help="De overwerklading gaat alleen door als er zoveel tafels wachten.")

with st.sidebar.expander("2 · Ketelploeg (mensen)", expanded=False):
    extra_fte = st.slider("Extra operator (fte)", 0.0, 1.0, 0.0, step=0.2,
                          help="1 fte = 8 uur per werkdag extra voor de ketelploeg. Kosten: bruto € 2.755 × 12,96 × 1,3 "
                               "(MW06, hoorcollege week 5).")
    inval = st.slider("Invaller opgeleid voor de ketel (uur/maand)", 0, 80, 0, step=8,
                      help="Nu kan geen enkele invaller de ketel bedienen (inval L2 = 0 uur, blad Beschikbaar). "
                           "Uren van een invaller uit de zagerij, die in nov op 53% zit.")
    overwerk_u = st.slider("Overwerk ketelploeg (uur/maand)", 0, 80, 0, step=8,
                           help="Extra uren van de eigen ploeg, tegen uurloon plus overwerktoeslag.")

with st.sidebar.expander("3 · Kosten en ruimte", expanded=False):
    toeslag = st.slider("Overwerktoeslag (aanname)", 0, 100, 50, step=25,
                        help="Aanname: niet in de data. Werkgeverslasten 30% zitten er al in.") / 100
    ow_cap = st.slider("Max overwerk ketelploeg (uur/maand, aanname)", 0, 120, 60, step=10,
                       help="De ploeg is 3 mensen (MW05-MW07). 60 uur = 20 uur overwerk per persoon per maand. "
                            "Meer overwerk is niet vol te houden: dan is een extra operator nodig.")
    vak = st.number_input("Vak Rij ketel (m²)", 20, 200, int(km.VAK_RIJ_KETEL), step=10,
                          help="Grootte van het wachtvak voor de ketel op onze plattegrond (opzet 3): 80 m².")

if eigen:
    sc = km.Scenario("Eigen instelling", min_tafels=min_t, doel_tafels=max(doel_t, min_t),
                     max_wacht=max_w,
                     starttijden=tuple(sorted(float(t[:2]) for t in tijden)) or (7.0,),
                     overwerk_start=(15.0,) if overwerk else (), overwerk_alleen_bij=ow_drempel,
                     groei=groei)
else:
    sc = replace(basis, groei=groei)

nu_sc = replace(km.PRESETS["0 · Zoals nu"], groei=groei)
u = run(data, sc)
u_nu = run(data, nu_sc)
k_vol, k_nu_vol = u.kpi(), u_nu.kpi()          # hele simulatie (sep-okt): voor de jaar-twin
gekozen = None if isinstance(maand_keuze, str) else maand_keuze
sim_maand = gekozen.month if gekozen is not None and gekozen.month in (9, 10) and gekozen.year == 2026 else None
k, k_nu = u.kpi(sim_maand), u_nu.kpi(sim_maand)
periode = {9: "sep 2026", 10: "okt 2026"}.get(sim_maand, "sep-okt")


def alleen_maand(uit, m):
    """kopie van een simulatie-uitkomst met alleen maand m (None = alles)"""
    if m is None:
        return uit
    return km.Uitkomst(uit.scenario,
                       ladingen=[l for l in uit.ladingen if l["start"].month == m],
                       partijen=[p for p in uit.partijen if p["start"].month == m],
                       rij_per_dag=[r for r in uit.rij_per_dag if r[0].month == m])


u_toon, u_nu_toon = alleen_maand(u, sim_maand), alleen_maand(u_nu, sim_maand)

uurloon = data.salaris_operator / (40 * 52 / 12) * 1.3
kosten_ow_uur = uurloon * (1 + toeslag)
kosten_extra = km.kosten_fte(data.salaris_operator, extra_fte) + inval * 12 * uurloon \
    + overwerk_u * 12 * kosten_ow_uur
jaar = km.jaar_twin(data, k_vol["vulgraad"], groei, extra_fte=extra_fte,
                    overwerk_uren=overwerk_u, inval_uren=inval)
jaar_nu = km.jaar_twin(data, k_nu_vol["vulgraad"], groei)
jaar_nu_ploeg = km.jaar_twin(data, k_nu_vol["vulgraad"], groei)  # zonder maatregelen voor mensen

besparing = k_nu["ladingen"] - k["ladingen"]
jaar_lad_nu = sum(r["ladingen"] for r in jaar_nu)
jaar_lad = sum(r["ladingen"] for r in jaar)
energie_jaar = (jaar_lad_nu - jaar_lad) * km.ENERGIE_PER_LADING
piek = max(jaar, key=lambda r: r["rho_ploeg"])
piek_k = max(jaar, key=lambda r: r["rho_ketel"])
piek_k_nu = max(jaar_nu, key=lambda r: r["rho_ketel"])
vast_bij = (1 / piek_k["rho_ketel"] - 1) * 100 + groei * 100
vast_bij_nu = (1 / piek_k_nu["rho_ketel"] - 1) * 100 + groei * 100

# ------------------------------------------------------------------ extra berekeningen (versie 2)
def ploeg_tekort(rijen):
    return sum(max(0.0, r["ploeg_werk"] - r["ploeg_beschikbaar"]) for r in rijen)


@st.cache_data(show_spinner=False)
def kosten_per_groei(_data, vulgraad, kosten_ow_uur, cap, sleutel):
    """per groei: jaarkosten om de ploeg op <=100% te krijgen (overwerk vult het rest-tekort),
    en of dat haalbaar is (geen maand met meer overwerk dan cap)"""
    rij = []
    fte_k = km.kosten_fte(_data.salaris_operator)
    for g in [x / 100 for x in range(0, 55, 5)]:
        uit = {"groei": g}
        for kol, fte in (("overwerk", 0.0), ("half", 0.5), ("heel", 1.0)):
            jj = km.jaar_twin(_data, vulgraad, g, extra_fte=fte)
            tek = [max(0.0, r["ploeg_werk"] - r["ploeg_beschikbaar"]) for r in jj]
            uit[kol] = fte_k * fte + sum(tek) * kosten_ow_uur
            uit[f"{kol}_ok"] = max(tek) <= cap
            uit[f"{kol}_piek"] = max(tek)
        uit["tekort"] = sum(max(0.0, r["ploeg_werk"] - r["ploeg_beschikbaar"]) for r in km.jaar_twin(_data, vulgraad, g))
        rij.append(uit)
    return rij


def bandbreedte(data, sc_basis, nu_basis, maand, seeds=10):
    rijen = []
    for g in [0, .1, .2, .3, .4, .5]:
        rij = {"groei": g}
        for pre, b in (("nu", nu_basis), ("sc", sc_basis)):
            ks = [run(data, replace(b, groei=g, seed=s_)).kpi(maand) for s_ in range(1, seeds + 1)]
            for kol, sleutel in (("ladingen", "ladingen"), ("wachten", "wachten_gem"), ("m2", "m2_max")):
                v = [x[sleutel] for x in ks]
                rij[f"{pre}_{kol}_min"], rij[f"{pre}_{kol}_max"] = min(v), max(v)
                rij[f"{pre}_{kol}_gem"] = sum(v) / len(v)
        rijen.append(rij)
    return rijen


def evalueer(data, scen, min_per_tafel=km.MIN_PLOEG_PER_TAFEL, energie=km.ENERGIE_PER_LADING,
             ziek_factor=1.0, ow_uur=None):
    uu = run(data, scen)
    kk = uu.kpi()
    jj = km.jaar_twin(data, kk["vulgraad"], scen.groei, min_per_tafel=min_per_tafel, energie=energie,
                      ziek_factor=ziek_factor, extra_fte=extra_fte, overwerk_uren=overwerk_u, inval_uren=inval)
    tek = ploeg_tekort(jj)
    return {"Ladingen sep-okt": kk["ladingen"], "Gem. wachten ketel (werk-u)": kk["wachten_gem"],
            "Bezetting ploeg drukste maand (%)": max(r["rho_ploeg"] for r in jj) * 100,
            "Kosten per jaar: energie + overwerk (€)": sum(r["energie_eur"] for r in jj)
            + tek * (ow_uur or kosten_ow_uur)}


def excel_export():
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        pd.DataFrame([{"Knop": a, "Waarde": b} for a, b in [
            ("Scenario", sc.naam), ("Minimum tafels", sc.min_tafels), ("Doelvulling", sc.doel_tafels),
            ("Max wachten (werk-u)", sc.max_wacht), ("Groei", groei), ("Extra operator (fte)", extra_fte),
            ("Invaller (u/maand)", inval), ("Overwerk (u/maand)", overwerk_u), ("Overwerktoeslag", toeslag)]]
        ).to_excel(xw, sheet_name="Instellingen", index=False)
        pd.DataFrame([{"Maat": m, "Zoals nu": k_nu_vol[m], "Scenario": k_vol[m]} for m in k_vol]
                     ).to_excel(xw, sheet_name="Kengetallen sep-okt", index=False)
        pd.DataFrame([{"Start": l["start"], "Houtsoort": km.HOUTSOORT[l["hout"]], "Tafels": l["tafels"],
                       "Partijen": l["partijen"], "Overwerk": l["overwerk"]} for l in u.ladingen]
                     ).to_excel(xw, sheet_name="Ladingen", index=False)
        pd.DataFrame([{"Partij": p["nr"], "Houtsoort": km.HOUTSOORT[p["hout"]], "Tafels": p["tafels"],
                       "Klaar voor ketel": p["aankomst"], "In de ketel": p["start"],
                       "Wachten (werk-u)": round(p["wachten"], 2)} for p in u.partijen]
                     ).to_excel(xw, sheet_name="Partijen", index=False)
        pd.DataFrame([{"Maand": r["label"], "Tafels": r["tafels"], "Ladingen": r["ladingen"],
                       "Energie (€)": r["energie_eur"], "ρ ketel": r["rho_ketel"],
                       "Ploeg werk (u)": r["ploeg_werk"], "Ploeg beschikbaar (u)": r["ploeg_beschikbaar"],
                       "ρ ploeg": r["rho_ploeg"]} for r in jaar]).to_excel(xw, sheet_name="Jaar per maand", index=False)
    return buf.getvalue()


st.sidebar.divider()
st.sidebar.download_button("⬇ Resultaten als Excel", excel_export(),
                           file_name=f"Ketel_scenario_{sc.naam.split(' ')[0]}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           help="Instellingen, kengetallen, alle ladingen, wachttijd per partij en het jaar per maand.",
                           use_container_width=True)

kg = kosten_per_groei(data, k_vol["vulgraad"], kosten_ow_uur, ow_cap, (k_vol["vulgraad"], kosten_ow_uur, ow_cap))
omslag = next((r for r in kg if not r["overwerk_ok"]), None)   # vanaf hier is alleen overwerk niet vol te houden

# ------------------------------------------------------------------ presentatiemodus
if presentatie:
    if "dia" not in st.session_state:
        st.session_state.dia = 0
    dias = ["Het probleem", "De oplossing", "Het effect", "De mensen en de kosten", "Ons advies"]
    n = st.session_state.dia
    st.markdown(f'<div class="kicker" style="color:#6b7280;letter-spacing:.12em;text-transform:uppercase;'
                f'font-size:.8rem">Dia {n + 1} van {len(dias)} · {dias[n]}</div>', unsafe_allow_html=True)
    st.progress((n + 1) / len(dias))
    if n == 0:
        st.markdown(f"## De ketel draait half leeg, en de ploeg werkt over")
        st.markdown('<div class="kpis">' + "".join([
            kpi("Ladingen sep-okt", f"{len(data.echte_ladingen)}", "ketelladingen.csv", None, voor=""),
            kpi("Vulgraad", f"{k_nu_vol['vulgraad']:.0%}", "van 24 plekken", None, voor=""),
            kpi("Ketelploeg nov 2025", f"{jaar_nu[0]['rho_ploeg']:.0%}", "norm 85%", None, voor=""),
            kpi("Ketel vast bij groei", f"+{vast_bij_nu:.0f}%", "in oktober", None, voor=""),
            kpi("Inval op de ketel", "0 uur", "het hele jaar", None, voor="")]) + "</div>", unsafe_allow_html=True)
        st.pyplot(fg.fig_ladingen(u_nu, titel="Zoals nu: elke lading, gemiddeld 14 van de 24 plekken gevuld",
                                  figsize=(13, 3.6)), use_container_width=True)
    elif n == 1:
        st.markdown("## Een vaste startregel: minimaal 3, start bij 17, of na één werkdag")
        c = st.columns(3)
        c[0].markdown(kaart("1 · Minimum", "Nooit starten met minder dan <b>3 tafels</b> van één houtsoort."),
                      unsafe_allow_html=True)
        c[1].markdown(kaart("2 · Doelvulling", "Meteen starten zodra een houtsoort <b>17 tafels</b> heeft.", "groen"),
                      unsafe_allow_html=True)
        c[2].markdown(kaart("3 · Vangnet", "Wacht de oudste partij <b>8 werk-uur</b>, dan toch starten.", "oranje"),
                      unsafe_allow_html=True)
        st.pyplot(fg.fig_scenarios(
            [{"naam": nm, **run(data, replace(p, groei=groei)).kpi()} for nm, p in km.PRESETS.items()],
            "ladingen", "Ladingen in sep-okt per startregel", gekozen=sc.naam), use_container_width=True)
    elif n == 2:
        st.markdown(f"## {k_nu_vol['ladingen'] - k_vol['ladingen']} ladingen minder, de rij past ruim, partijen wachten "
                    f"{k_vol['wachten_gem'] - k_nu_vol['wachten_gem']:.1f} uur langer".replace(".", ","))
        st.markdown('<div class="kpis">' + "".join([
            kpi("Ladingen sep-okt", f"{k_vol['ladingen']}", f"{k_nu_vol['ladingen']}", k_vol['ladingen'] - k_nu_vol['ladingen']),
            kpi("Vulgraad", f"{k_vol['vulgraad']:.0%}", f"{k_nu_vol['vulgraad']:.0%}",
                round((k_vol['vulgraad'] - k_nu_vol['vulgraad']) * 100), lager_is_beter=False, eenheid=" pt"),
            kpi("Energie per jaar", eur(jaar_lad * km.ENERGIE_PER_LADING), eur(jaar_lad_nu * km.ENERGIE_PER_LADING),
                round(-energie_jaar)),
            kpi("Ketel vast bij groei", f"+{vast_bij:.0f}%", f"+{vast_bij_nu:.0f}%",
                round(vast_bij - vast_bij_nu), lager_is_beter=False, eenheid=" pt"),
            kpi("Rij ketel max", f"{k_vol['m2_max']:.0f} m²", f"{k_nu_vol['m2_max']:.0f} m²",
                k_vol['m2_max'] - k_nu_vol['m2_max'], eenheid=" m²")]) + "</div>", unsafe_allow_html=True)
        st.pyplot(fg.fig_jaar(jaar_nu, jaar, titel="", figsize=(13, 3.8)), use_container_width=True)
    elif n == 3:
        st.markdown("## Voller laden spaart geen mensuren: de ploeg heeft een eigen oplossing nodig")
        st.pyplot(fg.fig_kosten_groei(kg, titel=""), use_container_width=True)
        st.markdown(kaart("Lezen", "Overwerk is per uur het goedkoopst, maar de ploeg (3 mensen) kan niet "
                          f"onbeperkt overwerken (hier max {ow_cap} uur per maand). "
                          + (f"Vanaf <b>+{omslag['groei'] * 100:.0f}% groei</b> is dat niet meer genoeg en is "
                             "(een halve of hele) extra operator nodig." if omslag
                             else "Tot +50% groei blijft overwerk genoeg."), "oranje"),
                    unsafe_allow_html=True)
    else:
        st.markdown("## Ons advies aan de CEO")
        c = st.columns(3)
        c[0].markdown(kaart("1 · Nu invoeren", f"De startregel (scenario 2). Bespaart <b>{eur(energie_jaar)}</b> "
                            f"energie per jaar en geeft de ketel ruimte tot <b>+{vast_bij:.0f}%</b> groei. Kost niets."),
                      unsafe_allow_html=True)
        c[1].markdown(kaart("2 · Ploeg nu", f"Overwerk in nov, jun en okt (<b>{eur(kg[0]['overwerk'])}</b> per jaar) "
                            "en één invaller uit de zagerij opleiden voor de ketel.", "groen"),
                      unsafe_allow_html=True)
        c[2].markdown(kaart("3 · Bij groei", (f"Vanaf <b>+{omslag['groei'] * 100:.0f}%</b> groei" if omslag else "Bij forse groei")
                            + f" is overwerk niet meer vol te houden: neem een extra operator aan "
                            f"({eur(km.kosten_fte(data.salaris_operator) / 2)} voor een halve, "
                            f"{eur(km.kosten_fte(data.salaris_operator))} voor een hele per jaar).",
                            "oranje"), unsafe_allow_html=True)
    st.write("")
    a, _, b = st.columns([1, 4, 1])
    if a.button("◀ Vorige", disabled=n == 0, use_container_width=True):
        st.session_state.dia = max(0, n - 1)
        st.rerun()
    if b.button("Volgende ▶", disabled=n == len(dias) - 1, use_container_width=True):
        st.session_state.dia = min(len(dias) - 1, n + 1)
        st.rerun()
    st.stop()

# ------------------------------------------------------------------ kop
if besparing > 0:
    kop = f"{besparing:.0f} ladingen minder, {eur(energie_jaar)} energie per jaar bespaard"
elif besparing < 0:
    kop = f"{-besparing:.0f} ladingen méér dan nu, {eur(-energie_jaar)} energie per jaar extra"
else:
    kop = "Evenveel ladingen als nu"
st.markdown(f"""
<div class="hero">
  <div class="kicker">Tafelfabriek groep 11 · digital twin · de ketel</div>
  <h1>{kop}</h1>
  <div class="sub">Scenario <b>{sc.naam}</b> tegenover de huidige werkwijze, doorgerekend op alle
  {len(data.partijen)} partijen die in sep-okt 2026 bij de ketel kwamen.</div>
  <div class="chips"><span class="chip">minimaal {sc.min_tafels} tafels per houtsoort</span>
  <span class="chip">start bij {sc.doel_tafels} tafels</span>
  <span class="chip">{'max ' + f'{sc.max_wacht:g}' + ' werk-uur wachten' if sc.max_wacht else 'geen wachtgrens'}</span>
  <span class="chip">groei {groei:.0%}</span>
  <span class="chip">{'hele jaar' if gekozen is None else MAAND_LABEL[gekozen]}</span></div>
</div>
""", unsafe_allow_html=True)

t_adv, t_vgl, t_ab, t_dag, t_jaar, t_klant, t_groei, t_gev, t_opt, t_klopt, t_uitleg = st.tabs(
    ["Advies", "Scenario's", "A tegenover B", "Ketel per dag", "Jaarkaart en kosten", "Klant", "Groei",
     "Gevoeligheid", "Optimaliseren", "Klopt het?", "Uitleg"])

# ------------------------------------------------------------------ advies
with t_adv:
    st.markdown('<div class="kpis">' + "".join([
        kpi(f"Ladingen {periode}", f"{k['ladingen']}", f"{k_nu['ladingen']}", k['ladingen'] - k_nu['ladingen']),
        kpi("Vulgraad", f"{k['vulgraad']:.0%}", f"{k_nu['vulgraad']:.0%}",
            round((k['vulgraad'] - k_nu['vulgraad']) * 100), lager_is_beter=False, eenheid=" pt"),
        kpi("Gem. wachten ketel", f"{k['wachten_gem']:.1f} u".replace(".", ","), f"{k_nu['wachten_gem']:.1f} u".replace(".", ","),
            round(k['wachten_gem'] - k_nu['wachten_gem'], 1), eenheid=" u"),
        kpi("Ketel vast bij groei", f"+{vast_bij:.0f}%", f"+{vast_bij_nu:.0f}%",
            round(vast_bij - vast_bij_nu), lager_is_beter=False, eenheid=" pt"),
        kpi("Rij ketel, drukste avond", f"{k['m2_max']:.0f} m²", f"{k_nu['m2_max']:.0f} m²",
            k['m2_max'] - k_nu['m2_max'], eenheid=" m²"),
    ]) + "</div>", unsafe_allow_html=True)

    if gekozen is not None:
        mi = MAANDEN.index(gekozen)
        r, r0 = jaar[mi], jaar_nu[mi]
        st.markdown(f'<div class="sectie">{MAAND_LABEL[gekozen]} in de twin</div>', unsafe_allow_html=True)
        st.markdown('<div class="kpis">' + "".join([
            kpi("Tafels", f"{r['tafels']:.0f}", f"{r0['tafels']:.0f}", 0),
            kpi("Ladingen", f"{r['ladingen']:.0f}", f"{r0['ladingen']:.0f}", round(r['ladingen'] - r0['ladingen'])),
            kpi("Bezetting ketel", f"{r['rho_ketel']:.0%}", f"{r0['rho_ketel']:.0%}",
                round((r['rho_ketel'] - r0['rho_ketel']) * 100), eenheid=" pt"),
            kpi("Bezetting ploeg", f"{r['rho_ploeg']:.0%}", f"{r0['rho_ploeg']:.0%}",
                round((r['rho_ploeg'] - r0['rho_ploeg']) * 100), eenheid=" pt"),
            kpi("Energie ketel", eur(r['energie_eur']), eur(r0['energie_eur']),
                round(r['energie_eur'] - r0['energie_eur'])),
        ]) + "</div>", unsafe_allow_html=True)
        if sim_maand is None:
            st.info("Voor deze maand is er geen eventlog. De kaartjes hierboven (ladingen, wachten, rij) "
                    "komen uit de simulatie van sep-okt 2026; deze rij komt uit de twin.")

    c1, c2, c3 = st.columns(3)
    regel = (f"Start pas bij minimaal <b>{sc.min_tafels} tafels</b> van één houtsoort, meteen bij "
             f"<b>{sc.doel_tafels} tafels</b>"
             + (f", anders zodra de oudste partij <b>{sc.max_wacht:g} werk-uur</b> wacht." if sc.max_wacht else "."))
    c1.markdown(kaart("De startregel", regel), unsafe_allow_html=True)
    c2.markdown(kaart("Ketel als machine",
                      f"Drukste maand {piek_k['label']}: <b>{piek_k['rho_ketel']:.0%}</b> (nu {piek_k_nu['rho_ketel']:.0%}). "
                      f"Energie per jaar: <b>{eur(jaar_lad * km.ENERGIE_PER_LADING)}</b> (nu {eur(jaar_lad_nu * km.ENERGIE_PER_LADING)}).",
                      "groen"), unsafe_allow_html=True)
    c3.markdown(kaart("Ketelploeg blijft het knelpunt",
                      f"{piek['label']}: <b>{piek['rho_ploeg']:.0%}</b>. De ploeg werkt 55 min per tafel, hoe vol de "
                      f"ketel ook is. " + (f"Gekozen mensen-maatregel: <b>{eur(kosten_extra)}</b> per jaar." if kosten_extra
                      else "Zet bij de knoppen een maatregel voor de ploeg aan."),
                      "oranje"), unsafe_allow_html=True)

    st.markdown('<div class="sectie">Bezetting per maand: de ketel zakt, de ploeg niet</div>', unsafe_allow_html=True)
    st.pyplot(fg.fig_jaar(jaar_nu, jaar, titel="", figsize=(13, 3.8),
                          markeer=None if gekozen is None else MAANDEN.index(gekozen)), use_container_width=True)
    a, b = st.columns(2)
    with a:
        st.markdown('<div class="sectie">Minder, vollere ladingen</div>', unsafe_allow_html=True)
        st.pyplot(fg.fig_ladingen(u_toon, titel="", figsize=(6.4, 3.4)), use_container_width=True)
    with b:
        st.markdown('<div class="sectie">De rij past ruim in het vak</div>', unsafe_allow_html=True)
        st.pyplot(fg.fig_rij([("zoals nu", u_nu_toon, fg.GRIJS), ("scenario", u_toon, fg.ACCENT)], titel="", vak=vak, figsize=(6.4, 3.4)),
                  use_container_width=True)
    if k["niet_gestart"] > 1 or k["wachten_max"] > 40:
        st.warning("Let op: met deze regel blijven kleine partijen lang liggen "
                   f"(langste wachttijd {k['wachten_max']:.0f} werk-uur). Kijk op 'Ketel per dag'.")

# ------------------------------------------------------------------ vergelijken
with t_vgl:
    st.subheader("Alle scenario's bij dezelfde groei")
    tabel = []
    for naam, p in list(km.PRESETS.items()) + ([("Eigen instelling", sc)] if eigen else []):
        uu = run(data, replace(p, groei=groei))
        kk = uu.kpi(sim_maand)
        jj = km.jaar_twin(data, uu.kpi()["vulgraad"], groei)
        tabel.append({"naam": naam, **kk,
                      "energie_jaar": sum(r["ladingen"] for r in jj) * km.ENERGIE_PER_LADING,
                      "rho_ketel_piek": max(r["rho_ketel"] for r in jj)})
    df = pd.DataFrame([{
        "Scenario": r["naam"], f"Ladingen {periode}": r["ladingen"],
        "Vulgraad": f"{r['vulgraad']:.0%}", "Partijen per lading": round(r["partijen_per_lading"], 2),
        "Gem. wachten (werk-u)": round(r["wachten_gem"], 1), "Langste wachten (werk-u)": round(r["wachten_max"], 1),
        "Rij ketel gem. (m²)": round(r["m2_gem"], 1), "Rij ketel max (m²)": round(r["m2_max"], 0),
        "Energie per jaar (€)": round(r["energie_jaar"]), "ρ ketel drukste maand": f"{r['rho_ketel_piek']:.0%}",
    } for r in tabel])
    st.dataframe(df, hide_index=True, use_container_width=True)
    a, b = st.columns(2)
    a.pyplot(fg.fig_scenarios(tabel, "ladingen", f"Ladingen in {periode}", gekozen=sc.naam))
    b.pyplot(fg.fig_scenarios(tabel, "wachten_gem", "Gemiddeld wachten voor de ketel",
                              " werk-u", "{:.1f}", gekozen=sc.naam))
    a, b = st.columns(2)
    a.pyplot(fg.fig_scenarios(tabel, "vulgraad", "Vulgraad", "", "{:.0%}", gekozen=sc.naam))
    b.pyplot(fg.fig_scenarios(tabel, "m2_max", "Rij ketel op de drukste avond", " m²",
                              gekozen=sc.naam, grens=vak))

# ------------------------------------------------------------------ A tegenover B
with t_ab:
    st.subheader("Twee startregels naast elkaar")
    opties = list(km.PRESETS) + (["Eigen instelling"] if eigen else [])
    a, b = st.columns(2)
    na = a.selectbox("Scenario A", opties, index=0, key="sc_a", help="Meestal: de huidige werkwijze.")
    nb = b.selectbox("Scenario B", opties, index=min(2, len(opties) - 1), key="sc_b",
                     help="De regel die je wilt laten zien.")
    pa = sc if na == "Eigen instelling" else replace(km.PRESETS[na], groei=groei)
    pb = sc if nb == "Eigen instelling" else replace(km.PRESETS[nb], groei=groei)
    ua, ub = run(data, pa), run(data, pb)
    ka, kb = ua.kpi(sim_maand), ub.kpi(sim_maand)
    ja = km.jaar_twin(data, ua.kpi()["vulgraad"], groei)
    jb = km.jaar_twin(data, ub.kpi()["vulgraad"], groei)
    ea, eb = sum(r["energie_eur"] for r in ja), sum(r["energie_eur"] for r in jb)
    st.markdown('<div class="kpis">' + "".join([
        kpi(f"Ladingen {periode}", f"{kb['ladingen']}", f"{ka['ladingen']}", kb['ladingen'] - ka['ladingen'], voor="A: "),
        kpi("Vulgraad", f"{kb['vulgraad']:.0%}", f"{ka['vulgraad']:.0%}",
            round((kb['vulgraad'] - ka['vulgraad']) * 100), lager_is_beter=False, eenheid=" pt", voor="A: "),
        kpi("Gem. wachten", f"{kb['wachten_gem']:.1f} u".replace(".", ","), f"{ka['wachten_gem']:.1f} u".replace(".", ","),
            round(kb['wachten_gem'] - ka['wachten_gem'], 1), eenheid=" u", voor="A: "),
        kpi("Langste wachten", f"{kb['wachten_max']:.0f} u", f"{ka['wachten_max']:.0f} u",
            round(kb['wachten_max'] - ka['wachten_max']), eenheid=" u", voor="A: "),
        kpi("Energie per jaar", eur(eb), eur(ea), round(eb - ea), voor="A: "),
    ]) + "</div>", unsafe_allow_html=True)
    st.caption("De grote getallen zijn scenario B; daaronder A en het verschil (groen = B is beter).")
    st.pyplot(fg.fig_rij([(f"A · {na}", alleen_maand(ua, sim_maand), fg.GRIJS),
                          (f"B · {nb}", alleen_maand(ub, sim_maand), fg.ACCENT)], vak=vak, figsize=(13, 3.4)),
              use_container_width=True)
    a, b = st.columns(2)
    a.pyplot(fg.fig_ladingen(alleen_maand(ua, sim_maand), titel=f"A · {na}", figsize=(6.4, 3.4)),
             use_container_width=True)
    b.pyplot(fg.fig_ladingen(alleen_maand(ub, sim_maand), titel=f"B · {nb}", figsize=(6.4, 3.4)),
             use_container_width=True)

# ------------------------------------------------------------------ per dag
with t_dag:
    st.markdown('<div class="sectie">Dag voor dag afspelen</div>', unsafe_allow_html=True)
    dagen = [r[0] for r in u_toon.rij_per_dag]
    if "dag_i" not in st.session_state or st.session_state.dag_i >= len(dagen):
        st.session_state.dag_i = 0
    c1, c2, c3 = st.columns([5, 1, 1])
    dag_i = c1.select_slider("Dag", options=list(range(len(dagen))), value=st.session_state.dag_i,
                             format_func=lambda i: f"{dagen[i]:%d-%m}",
                             help="Schuif door de werkdagen, of druk op Afspelen.")
    st.session_state.dag_i = dag_i
    speel = c2.button("▶ Afspelen", use_container_width=True, help="Loopt vanaf de gekozen dag door tot het eind.")
    if c3.button("⟲ Begin", use_container_width=True):
        st.session_state.dag_i = 0
        st.rerun()
    vak_dag = st.empty()
    if speel:
        for i in range(dag_i, len(dagen)):
            f = fg.fig_dag(u_toon, i, sc, vak=vak)
            vak_dag.pyplot(f, use_container_width=True)
            fg.plt.close(f)
            time.sleep(0.35)
        st.session_state.dag_i = len(dagen) - 1
    else:
        vak_dag.pyplot(fg.fig_dag(u_toon, dag_i, sc, vak=vak), use_container_width=True)
    st.caption("Links: hoeveel tafels per houtsoort om 15:30 in Rij ketel staan, met het minimum en de doelvulling. "
               "Rechts: het verloop van Rij ketel; de oranje stip is de gekozen dag.")
    st.divider()
    st.subheader(f"{k['ladingen']} ladingen, gemiddeld {k['vulgraad'] * 24:.1f} van de 24 plekken gevuld")
    st.pyplot(fg.fig_ladingen(u_toon))
    st.pyplot(fg.fig_rij([("zoals nu", u_nu_toon, fg.GRIJS), (sc.naam, u_toon, fg.ACCENT)], vak=vak))
    with st.expander("Wachttijd per partij"):
        st.dataframe(pd.DataFrame([{
            "Partij": p["nr"], "Houtsoort": km.HOUTSOORT[p["hout"]], "Tafels": p["tafels"],
            "Klaar voor ketel": p["aankomst"].strftime("%d-%m %H:%M"),
            "In de ketel": p["start"].strftime("%d-%m %H:%M"), "Wachten (werk-u)": round(p["wachten"], 1)}
            for p in sorted(u_toon.partijen, key=lambda p: -p["wachten"])]),
            hide_index=True, use_container_width=True)

# ------------------------------------------------------------------ jaar
with t_jaar:
    piek = max(jaar, key=lambda r: r["rho_ploeg"])
    st.subheader(f"De ploeg is het knelpunt: {piek['label']} {piek['rho_ploeg']:.0%}, "
                 f"de ketel zelf hoogstens {max(r['rho_ketel'] for r in jaar):.0%}")
    st.pyplot(fg.fig_jaar(jaar_nu, jaar, markeer=None if gekozen is None else MAANDEN.index(gekozen)))
    rows = []
    for r, r0 in zip(jaar, jaar_nu_ploeg):
        tekort = max(0.0, r0["ploeg_werk"] - r0["ploeg_beschikbaar"])
        rows.append({"Maand": r["label"], "Tafels": round(r["tafels"]),
                     "Ladingen": round(r["ladingen"], 1),
                     "ρ ketel": f"{r['rho_ketel']:.0%}",
                     "Ploeg werk (u)": round(r["ploeg_werk"]),
                     "Ploeg beschikbaar zonder maatregel (u)": round(r0["ploeg_beschikbaar"]),
                     "Ziek L2 (u)": r["ziek"],
                     "Tekort zonder maatregel (u)": round(tekort),
                     "ρ ploeg met maatregel": f"{r['rho_ploeg']:.0%}"})
    st.dataframe(pd.DataFrame(rows), hide_index=True, use_container_width=True)
    tekort_jaar = sum(max(0.0, r["ploeg_werk"] - r["ploeg_beschikbaar"]) for r in jaar_nu_ploeg)
    c = st.columns(3)
    c[0].metric("Tekort ploeg per jaar (zonder maatregel)", f"{tekort_jaar:.0f} uur")
    c[1].metric("Opvangen met overwerk", eur(tekort_jaar * kosten_ow_uur))
    c[2].metric("Opvangen met 1 extra operator", eur(km.kosten_fte(data.salaris_operator)))
    st.markdown('<div class="sectie">Beslismoment: overwerk of een extra operator?</div>', unsafe_allow_html=True)
    st.pyplot(fg.fig_kosten_groei(kg, titel=""), use_container_width=True)
    st.caption("Per groeipercentage de jaarkosten om de ketelploeg op hoogstens 100% te krijgen. "
               "Het tekort dat overblijft, wordt met overwerk opgevangen (met de gekozen toeslag). "
               f"Stippellijn = niet haalbaar: in de drukste maand is dan meer dan {ow_cap} uur overwerk nodig. "
               + (f"Vanaf +{omslag['groei'] * 100:.0f}% groei is alleen overwerk niet meer genoeg."
                  if omslag else "Tot +50% groei blijft alleen overwerk haalbaar."))
    st.caption(f"Uurloon operator ketel (MW06, € {data.salaris_operator:.0f}/maand) incl. 30% werkgeverslasten: "
               f"€ {uurloon:.2f}; met overwerktoeslag {toeslag:.0%}: € {kosten_ow_uur:.2f}. "
               "Fte-kosten: bruto maandsalaris × 12,96 × 1,3 (hoorcollege week 5).")

# ------------------------------------------------------------------ klant
with t_klant:
    extra_u, extra_d, orders = km.klant_effect(data, u_nu, u)
    wacht = [o for o in orders if not o["uit_voorraad"]]
    nu_ok = sum(o["op_tijd"] for o in orders)
    nieuw_ok = sum(o["op_tijd_nieuw"] for o in orders)
    krap = [o for o in wacht if o["op_tijd"] and o["marge_dagen"] < max(extra_d, 0) + 0.5]
    st.subheader(f"Voor de klant: {nieuw_ok} van de {len(orders)} orders op tijd (nu {nu_ok})")
    st.markdown('<div class="kpis">' + "".join([
        kpi("Orders op tijd", f"{nieuw_ok} / {len(orders)}", f"{nu_ok}", nieuw_ok - nu_ok, lager_is_beter=False),
        kpi("Extra wachten voor de ketel", f"{extra_u:+.1f} u".replace(".", ","), "werk-uur per partij", None, voor=""),
        kpi("Doorlooptijd partij", f"{6.5 + extra_u / 8:.1f} d".replace(".", ","), "6,5 d",
            round(extra_u / 8, 1), eenheid=" d"),
        kpi("Orders die op een partij wachten", f"{len(wacht)}", f"van de {len(orders)}", None, voor=""),
        kpi("Krappe orders", f"{len(krap)}", "marge < 0,5 dag extra", None, voor=""),
    ]) + "</div>", unsafe_allow_html=True)
    st.markdown(kaart("Hoe lezen?",
                      f"Orders die direct uit voorraad gaan ({len(orders) - len(wacht)}), merken niets van de ketel. "
                      f"Orders die op een partij wachten ({len(wacht)}), schuiven op met het extra wachten voor de ketel: "
                      f"<b>{extra_d:+.2f} kalenderdag</b>. Dat is klein tegenover de leverbelofte van 7 dagen. "
                      "Dit is een schatting: de vrachtwagen rijdt volgens een vast schema, dus soms valt een order "
                      "net wel of net niet in een eerdere rit."), unsafe_allow_html=True)
    with st.expander("Orders die op een partij wachten"):
        st.dataframe(pd.DataFrame([{
            "Order": o["nr"], "Product": o["code"], "Aantal": o["aantal"],
            "Besteld": o["besteld"].strftime("%d-%m"), "Beloofd": o["beloofd"].strftime("%d-%m"),
            "Geleverd": o["geleverd"].strftime("%d-%m"), "Op tijd nu": "ja" if o["op_tijd"] else "nee",
            "Marge (dagen)": round(o["marge_dagen"], 1),
            "Op tijd met scenario": "ja" if o["op_tijd_nieuw"] else "nee"} for o in
            sorted(wacht, key=lambda o: o["marge_dagen"])]), hide_index=True, use_container_width=True)

# ------------------------------------------------------------------ optimaliseren
with t_opt:
    st.subheader("Welke startregel kost de minste ladingen, zonder dat het wachten uit de hand loopt?")
    a, b = st.columns(2)
    lim = a.slider("Gemiddeld wachten mag hoogstens (werk-uren)", 3.0, 12.0, 6.0, step=0.5)
    min_o = b.slider("Minimum tafels (harde voorwaarde)", 1, 6, 3)
    beste, rooster = optimaliseer(data, groei, lim, vak, min_o, (7.0, 11.0))
    if beste:
        st.success(f"Beste regel bij groei {groei:.0%}: start bij **{beste['doel']} tafels**, of als de oudste "
                   f"partij **{beste['max_wacht']} werk-uur** wacht. Dat geeft **{beste['ladingen']} ladingen** "
                   f"(nu {k_nu['ladingen']}), vulgraad {beste['vulgraad']:.0%}, gemiddeld "
                   f"{beste['wachten_gem']:.1f} werk-uur wachten, Rij ketel hoogstens {beste['m2_max']:.0f} m².")
    else:
        st.error("Geen enkele regel haalt deze grens. Maak de grens ruimer.")
    st.pyplot(fg.fig_optimalisatie(rooster, beste))
    st.caption("Vet = haalt alle eisen (gemiddeld wachten, vak, niets blijft liggen). Lichtgrijs = haalt ze niet. "
               "Oranje kader = beste regel. Startmomenten 07:00 en 11:00, geen overwerkladingen.")

# ------------------------------------------------------------------ groei
with t_groei:
    st.subheader("Bij groei houdt de nieuwe regel de ketel langer uit de rij")
    rijen = []
    for g in [0, .1, .2, .3, .4, .5]:
        a1 = run(data, replace(nu_sc, groei=g)).kpi(sim_maand)
        b1 = run(data, replace(sc, groei=g)).kpi(sim_maand)
        rijen.append({"groei": g, "nu_ladingen": a1["ladingen"], "sc_ladingen": b1["ladingen"],
                      "nu_wachten": a1["wachten_gem"], "sc_wachten": b1["wachten_gem"],
                      "nu_m2": a1["m2_max"], "sc_m2": b1["m2_max"],
                      "nu_vul": a1["vulgraad"], "sc_vul": b1["vulgraad"]})
    st.pyplot(fg.fig_groei(rijen))
    st.dataframe(pd.DataFrame([{
        "Groei": f"{r['groei']:.0%}", "Ladingen nu": r["nu_ladingen"], "Ladingen scenario": r["sc_ladingen"],
        "Vulgraad nu": f"{r['nu_vul']:.0%}", "Vulgraad scenario": f"{r['sc_vul']:.0%}",
        "Wachten nu (werk-u)": round(r["nu_wachten"], 1), "Wachten scenario (werk-u)": round(r["sc_wachten"], 1),
        "Rij max nu (m²)": r["nu_m2"], "Rij max scenario (m²)": r["sc_m2"]} for r in rijen]),
        hide_index=True, use_container_width=True)
    st.markdown('<div class="sectie">Hoe zeker is dit? Tien keer gesimuleerd per groeistap</div>',
                unsafe_allow_html=True)
    bb = bandbreedte(data, replace(sc, groei=0), replace(nu_sc, groei=0), sim_maand)
    a, b, c = st.columns(3)
    a.pyplot(fg.fig_bandbreedte(bb, "ladingen", "ladingen", f"Ladingen {periode}"), use_container_width=True)
    b.pyplot(fg.fig_bandbreedte(bb, "wachten", "werk-uur", "Gem. wachten"), use_container_width=True)
    c.pyplot(fg.fig_bandbreedte(bb, "m2", "m²", "Rij ketel, drukste avond"), use_container_width=True)
    st.caption("Bij groei worden er willekeurig extra partijen bijgemaakt. Elke groeistap is 10 keer gesimuleerd "
               "met een andere loting: de lijn is het gemiddelde, het vlak de laagste tot hoogste uitkomst. "
               "Overlappen de vlakken niet, dan is het verschil geen toeval.")

# ------------------------------------------------------------------ gevoeligheid
with t_gev:
    st.subheader("Welke aanname maakt het meeste verschil?")
    uitkomst = st.radio("Uitkomst", ["Kosten per jaar: energie + overwerk (€)", "Ladingen sep-okt",
                                     "Gem. wachten ketel (werk-u)", "Bezetting ploeg drukste maand (%)"],
                        horizontal=True, help="Elke aanname gaat 20% omlaag en 20% omhoog; de rest blijft gelijk.")
    basis_w = evalueer(data, sc)[uitkomst]
    var = []
    def _sc(**kw):
        return replace(sc, **kw)
    proeven = [
        ("Doelvulling (tafels)", lambda f: evalueer(data, _sc(doel_tafels=max(sc.min_tafels, min(24, round(sc.doel_tafels * f))))),
         lambda f: f"{max(sc.min_tafels, min(24, round(sc.doel_tafels * f)))} tafels"),
        ("Max wachten (werk-u)", lambda f: evalueer(data, _sc(max_wacht=sc.max_wacht * f)),
         lambda f: f"{sc.max_wacht * f:g} u"),
        ("Groei van de vraag", lambda f: evalueer(data, _sc(groei=max(0.0, groei + (f - 1) / 2))),
         lambda f: f"{max(0.0, groei + (f - 1) / 2):.0%}"),
        ("Ploegtijd per tafel (55 min)", lambda f: evalueer(data, sc, min_per_tafel=55 * f),
         lambda f: f"{55 * f:.0f} min"),
        ("Energie per lading (€ 65)", lambda f: evalueer(data, sc, energie=65 * f),
         lambda f: f"€ {65 * f:.0f}"),
        ("Ziekte ketelploeg", lambda f: evalueer(data, sc, ziek_factor=f),
         lambda f: f"{f:.0%} van nu"),
        ("Overwerkkosten per uur", lambda f: evalueer(data, sc, ow_uur=kosten_ow_uur * f),
         lambda f: f"€ {kosten_ow_uur * f:.0f}"),
    ]
    for naam, fn, lab in proeven:
        var.append((naam, fn(0.8)[uitkomst], fn(1.2)[uitkomst], lab(0.8), lab(1.2)))
    st.pyplot(fg.fig_tornado(var, basis_w, uitkomst, titel=""), use_container_width=True)
    top = max(var, key=lambda r: abs(r[2] - r[1]))
    st.caption(f"Bovenaan staat de aanname met de meeste invloed: **{top[0]}**. Groen = de uitkomst wordt lager, "
               "oranje = hoger. Groei is ±10 procentpunt. Ziekte: 80% en 120% van de ziekte-uren uit blad Beschikbaar.")

# ------------------------------------------------------------------ klopt het
with t_klopt:
    st.subheader("De simulatie doet het verleden goed na")
    u0 = run(data, km.PRESETS["0 · Zoals nu"])
    val = km.valideer(data, u0)
    binnen = sum(1 for r in val if abs(r["afwijking"]) <= 0.10)
    st.markdown('<div class="kpis">' + "".join([
        kpi("Binnen ±10%", f"{binnen} van {len(val)}", "maten", None, voor=""),
        kpi("Ladingen", f"{val[0]['simulatie']:.0f}", f"data {val[0]['data']:.0f}", None, voor=""),
        kpi("Vulgraad", f"{val[3]['simulatie']:.0%}", f"data {val[3]['data']:.0%}", None, voor=""),
        kpi("Gem. wachten", f"{val[5]['simulatie']:.1f} u".replace(".", ","), f"data {val[5]['data']:.1f} u".replace(".", ","), None, voor=""),
        kpi("Rij ketel gem.", f"{val[6]['simulatie']:.1f} m²".replace(".", ","), f"data {val[6]['data']:.1f} m²".replace(".", ","), None, voor=""),
    ]) + "</div>", unsafe_allow_html=True)
    st.pyplot(fg.fig_validatie(val, titel=""), use_container_width=True)
    st.caption("Scenario 0 (de huidige werkwijze nagebootst) naast ketelladingen.csv, de eventlog en de vloerdata. "
               "De drukste avond wijkt het meest af (21 tegen 24 m²): de simulatie telt alleen partijen die al "
               "klaar zijn voor de ketel, de vloer ook pallets die er net worden neergezet.")
    if data.klopt_het:
        st.markdown('<div class="sectie">En de Excel-twin zelf?</div>', unsafe_allow_html=True)
        st.pyplot(fg.fig_klopt_stations(data.klopt_het, titel=""), use_container_width=True)
        st.caption("Uit blad KloptHet: de wachtrij-formule tegenover de eventlog. Bij de ketel zat de formule er "
                   "13,1 tegen 4,7 werk-uur naast, omdat de ketel per lading werkt. Daarom rekent dit dashboard de "
                   "ketel lading voor lading na in plaats van met de formule.")

# ------------------------------------------------------------------ uitleg
with t_uitleg:
    echt = data.echte_ladingen
    k0 = run(data, km.PRESETS["0 · Zoals nu"]).kpi()
    st.markdown(f"""
### Hoe rekent dit dashboard?

**1. Simulatie van de ketel (sep-okt 2026).** Elke partij komt bij de ketel aan op het moment dat
de CNC-frees klaar was (eventlog). Op elk startmoment (07:00, 11:00, eventueel 15:00) kijkt de
ketel-voorman per houtsoort hoeveel tafels er wachten, en past de **startregel** toe:

1. Minder dan het **minimum** (standaard 3 tafels van één houtsoort)? Dan nooit starten.
2. Heeft een houtsoort de **doelvulling**? Dan starten met de houtsoort met de meeste tafels.
3. Anders: wacht de oudste partij langer dan **max wachten**? Dan toch starten.
4. De lading wordt gevuld met de oudste partijen eerst, tot 24 tafels. Partijen worden niet gesplitst.
   Een lading duurt 4 uur, de ketel is daarna weer vrij.

**2. Klopt de simulatie?** Scenario 0 bootst de huidige regel na: starten bij 12 tafels, of als de
oudste 4 werk-uur wacht. Dat geeft **{k0['ladingen']} ladingen**
tegen **{len(echt)}** in ketelladingen.csv, een vulgraad van
**{k0['vulgraad']:.0%}** (data: {sum(e[2] for e in echt) / len(echt) / 24:.0%})
en **{k0['wachten_gem']:.1f} werk-uur** wachten (eventlog, zelfde
rekenwijze: 4,0). Rij ketel komt uit op hoogstens {k0['m2_max']:.0f} m²
(vloer einde dag: 24 m²).

**3. Groei.** Bij groei worden er extra partijen bijgemaakt: een kopie van een bestaande partij
(zelfde houtsoort en grootte), 1 of 2 werkdagen verschoven.

**4. Jaarkaart.** Per maand uit blad Twin: tafels × (1 + groei). Ladingen = tafels ÷ (24 × vulgraad
van het scenario). ρ ketel = ladingen × 4 uur ÷ (werkdagen × 2 × 4 uur). ρ ploeg = tafels × 55 min ÷
beschikbare uren (blad Beschikbaar) plus de knoppen voor mensen.

### Wat staat waar?
- **Advies**: de conclusie in één scherm. **Scenario's** en **A tegenover B**: startregels vergelijken.
- **Ketel per dag**: elke lading, en dag voor dag afspelen hoe Rij ketel volloopt.
- **Jaarkaart en kosten**: bezetting per maand en het beslismoment overwerk of extra operator.
- **Klant**: wat de regel doet met de doorlooptijd en de orders die op tijd zijn.
- **Groei**: groei met een bandbreedte (10 simulaties per stap). **Gevoeligheid**: welke aanname het meest uitmaakt.
- **Optimaliseren**: de beste startregel binnen een grens voor het wachten. **Klopt het?**: simulatie tegenover de data.
- **Presentatiemodus** (zijbalk): het advies in 5 dia's. **Excel-knop** (zijbalk): alle resultaten downloaden.

### Aannames
- Energie: € 65 per lading (ketelladingen.csv), vol of niet.
- Ploeg: 55 minuten per tafel (bewerkingstijden.csv, L2). In de productiedata van L2 is het vaste deel
  per dag 0,3 uur: de ploeg werkt per tafel, niet per lading.
- Overwerktoeslag en het maximum aan overwerk per maand zijn aannames (knoppen). Werkgeverslasten 30%.
- Klant: orders die op een partij wachten, schuiven op met het extra wachten voor de ketel (schatting).
- Op de eerste dagen van september staan partijen die al voor 1 september klaarlagen; die komen binnen
  op hun echte starttijd.
- Partijen die eind oktober nog wachten, tellen niet mee in het wachten (rand van de periode).
""")
