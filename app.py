"""
Ketel-dashboard Tafelfabriek · groep 11 · week 6 (versie 4)

Starten:
    pip install -r requirements.txt
    streamlit run app.py

Het Excel-bestand Groep11_Twin_Tafelfabriek.xlsx moet in dezelfde map staan
(of geef het pad op in de zijbalk).
"""
from __future__ import annotations

import io
import re
import os
import time
from dataclasses import replace, astuple

import pandas as pd
import streamlit as st

import ketel_model as km
import figuren as fg
from excel_export import maak_twin_excel

st.set_page_config(page_title="Ketel-dashboard Tafelfabriek", layout="wide")

# ------------------------------------------------------------------ data
STANDAARD_PAD = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "Groep11_Twin_Tafelfabriek.xlsx")


@st.cache_resource(show_spinner="Data uit de Excel-twin inlezen…")
def laad(pad, versie=None):
    # versie = tijdstip van ketel_model.py: na een nieuwe upload wordt de data opnieuw ingelezen
    return km.lees_data(pad)


MODEL_VERSIE = os.path.getmtime(km.__file__)


@st.cache_resource(show_spinner=False, max_entries=200)
def sim(_data, sleutel):
    sc = km.Scenario(*sleutel)
    return km.simuleer_ketel(_data, sc)


def eur(x):
    """bedrag in euro, Nederlandse notatie"""
    return "€ " + f"{x:,.0f}".replace(",", ".")


def nl(x, d=0):
    """getal met decimale komma"""
    return fg.nl(x, d)


_teller = [0]


def toon(fig, plek=None):
    """Plotly-grafiek tonen (met hover), zonder werkbalk"""
    _teller[0] += 1
    (plek or st).plotly_chart(fig, width="stretch", key=f"grafiek_{_teller[0]}",
                              config={"displayModeBar": False, "scrollZoom": False})


def tabel(df, plek=None):
    """tabel met decimale komma's (kommagetallen als tekst, rechts uitgelijnd)"""
    df = df.copy()
    for kol in df.columns:
        if pd.api.types.is_float_dtype(df[kol]):
            heel = (df[kol].dropna() % 1 == 0).all()
            df[kol] = df[kol].map(lambda v: "" if pd.isna(v) else fg.nl(v, 0 if heel else (2 if abs(v) < 10 and
                                  round(v, 1) != round(v, 2) else 1)))
    (plek or st).dataframe(df, hide_index=True, width="stretch")


def onder(tekst):
    """toelichting onder een grafiek (zwart, kleiner)"""
    tekst = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", tekst)
    st.markdown(f'<div class="onder">{tekst}</div>', unsafe_allow_html=True)


def intro(tekst):
    st.markdown(f'<div class="intro">{tekst}</div>', unsafe_allow_html=True)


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
[data-testid="stSidebar"] button, [data-testid="stSidebar"] button p,
[data-testid="stSidebar"] [data-testid="stDownloadButton"] p {color: #191919 !important;}
[data-testid="stSidebar"] button[kind="primary"], [data-testid="stSidebar"] button[kind="primary"] p {color: #ffffff !important;}
[data-testid="stSidebar"] [data-testid="stExpander"] summary p, [data-testid="stSidebar"] [data-testid="stExpander"] summary span
       {color: #ffffff !important;}
.stTabs button[role="tab"] p, .stTabs button[role="tab"] div {font-size: 1.08rem !important; font-weight: 650 !important;}
.stTabs .stTabs button[role="tab"] p, .stTabs .stTabs button[role="tab"] div {font-size: .93rem !important;
       font-weight: 500 !important;}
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
.kaart.paars {border-left-color: #7c4dbd;}
.onder {color: #191919; font-size: .88rem; line-height: 1.45; margin: 2px 0 14px 0;}
.intro {color: #191919; font-size: .95rem; margin: 2px 0 12px 0; padding: 8px 12px; background: #f6f8fb;
        border-radius: 8px; border-left: 3px solid #257de0;}
.voet {margin-top: 36px; padding-top: 10px; border-top: 1px solid #e6e8ec; color: #191919; font-size: .78rem;}
/* tekst rond de grafieken zwart */
[data-testid="stMain"] [data-testid="stCaptionContainer"], [data-testid="stMain"] [data-testid="stCaptionContainer"] p,
[data-testid="stMain"] [data-testid="stWidgetLabel"] p, [data-testid="stMain"] .stRadio label p,
[data-testid="stMain"] [data-testid="stMetricLabel"] p {color: #191919 !important;}
.kpi .lab, .kpi .was, .kaart p {color: #191919 !important;}
.stTabs .stTabs [data-baseweb="tab"] {height: 36px; font-weight: 500; font-size: .92rem;}
.stTabs .stTabs [data-baseweb="tab-list"] {margin-bottom: 6px;}
@media (max-width: 1100px) {.kpis {grid-template-columns: repeat(3, 1fr);}}
@media (max-width: 800px) {.kpis {grid-template-columns: repeat(2, 1fr);} .hero h1 {font-size: 1.35rem;}
  .hero {padding: 16px 18px;} .kpi .val {font-size: 1.35rem;}}
@media (max-width: 480px) {.kpis {grid-template-columns: 1fr;}}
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
        cls = "goed" if goed else "slecht"
        teken = ("+" if delta > 0 else "-") + nl(abs(delta), 0 if abs(delta) >= 10 or float(delta).is_integer() else 1)
    return (f'<div class="kpi"><div class="lab">{label}</div><div class="val">{waarde}</div>'
            f'<div class="was">nu {was}<span class="d {cls}">{teken}{eenheid}</span></div></div>')


def kaart(titel, tekst, kleur=""):
    return f'<div class="kaart {kleur}"><h4>{titel}</h4><p>{tekst}</p></div>'


# ------------------------------------------------------------------ zijbalk: knoppen
# Standaardstand = ons advies. De knop 'Terug naar ons advies' zet alles hierop terug.
ADVIES = {
    "presentatie": False, "scenario": "2 · Min 3 + balans (17 tafels / 8 u)", "groei": 0, "maand": "Hele jaar",
    "min_t": 3, "doel_t": 17, "max_w": 8, "nood_w": 24, "tijden": ["07:00", "11:00"], "overwerk": False, "ow_drempel": 16,
    "extra_fte": 0.0, "inval": 80, "meetbank_u": 0, "droog_min": 0, "vooruit": 0, "stno_stop": False,
    "afkeur_half": False, "overwerk_u": 0, "toeslag": 50, "ow_cap": 60, "vak": int(km.VAK_RIJ_KETEL),
    "k_vooruit": True, "k_aandeel": 75, "k_direct": True, "k_plan": 0.5,
    "teak_l04": 17, "d_maand": None, "d_gelijk": True, "d_spreiding": 1.0, "d_piek": True, "d_piek_doel": 12, "d_piek_mw": 4,
}
for _k, _v in ADVIES.items():
    st.session_state.setdefault(_k, _v)


def terug_naar_advies():
    for k_, v_ in ADVIES.items():
        st.session_state[k_] = v_
    st.session_state["dia"] = 0


st.sidebar.title("Knoppen")
st.sidebar.button("↺ Terug naar ons advies", on_click=terug_naar_advies, width="stretch", type="primary",
                  help="Zet alle knoppen terug op de stand van het advies aan de CEO: scenario 2, geen groei, "
                       "invaller 80 uur per maand, de rest uit.")
presentatie = st.sidebar.toggle("Presentatiemodus", key="presentatie",
                                help="Toont het advies stap voor stap, als dia's. Zet uit om alle tabbladen te zien.")
with st.sidebar.expander("Databestand", expanded=False):
    pad = st.text_input("Excel-twin", STANDAARD_PAD)
if not os.path.exists(pad):
    st.error(f"Bestand niet gevonden: {pad}. Zet Groep11_Twin_Tafelfabriek.xlsx naast app.py "
             "of vul het pad in de zijbalk in.")
    st.stop()
data = laad(pad, MODEL_VERSIE)

keuze = st.sidebar.selectbox("Scenario", list(km.PRESETS) + ["Eigen instelling"], key="scenario",
                             help="0 = de huidige werkwijze, nagebootst en gecontroleerd op de data. "
                                  "1-4 = met de harde voorwaarde van minimaal 3 tafels. "
                                  "Kies 'Eigen instelling' om de startregel zelf te zetten.")
basis = km.PRESETS.get(keuze, km.PRESETS["2 · Min 3 + balans (17 tafels / 8 u)"])
eigen = keuze == "Eigen instelling"
groei = st.sidebar.slider("Groei van de vraag (%)", 0, 50, step=5, key="groei",
                          help="Meer tafels bij dezelfde fabriek. In de simulatie komen er extra partijen bij "
                               "(kopie van een bestaande partij, 1-2 werkdagen verschoven).") / 100
MAANDEN = [m["maand"] for m in data.maanden]
MAAND_LABEL = {m: f"{km.MAANDNAAM[m.month]} {m.year}" for m in MAANDEN}
if st.session_state["maand"] != "Hele jaar" and st.session_state["maand"] not in MAANDEN:
    st.session_state["maand"] = "Hele jaar"
maand_keuze = st.sidebar.selectbox(
    "Maand", ["Hele jaar"] + MAANDEN, key="maand",
    format_func=lambda m: m if isinstance(m, str) else MAAND_LABEL[m],
    help="Sep en okt 2026: de simulatie per lading. Andere maanden: de twin per maand "
         "(de simulatiecijfers blijven dan sep-okt).")

with st.sidebar.expander("1 · Startregel van de ketel", expanded=eigen):
    if not eigen:
        st.markdown(f"**{basis.naam}**  \nminimaal {basis.min_tafels} tafels · start bij {basis.doel_tafels} tafels"
                    + (f" · of na {basis.max_wacht:g} werk-uur" if basis.max_wacht else "")
                    + (f" · vangnet: na {basis.nood_wacht:g} werk-uur gaat die houtsoort voor (minimum blijft 3)" if basis.nood_wacht else "")
                    + f" · startmomenten {', '.join(f'{int(t):02d}:00' for t in basis.starttijden)}")
        st.caption("Kies bij Scenario 'Eigen instelling' om de startregel zelf te zetten.")
    else:
        min_t = st.slider("Minimum tafels van één houtsoort (harde voorwaarde)", 1, 12, key="min_t",
                          help="Harde voorwaarde: de ketel start nooit met minder tafels van één houtsoort.")
        doel_t = st.slider("Doelvulling: meteen starten vanaf … tafels", 1, 24, key="doel_t",
                           help="Heeft een houtsoort zoveel tafels, dan start de ketel meteen. Capaciteit: 24 tafels "
                                "(ketelladingen.csv).")
        max_w = st.slider("…of als de oudste partij … werk-uren wacht (0 = nooit)", 0, 40, key="max_w",
                          help="Vangnet: wacht de oudste partij langer dan dit, dan start de ketel toch "
                               "(mits het minimum er ligt). 8 werk-uur = 1 werkdag.")
        nood_w = st.slider("Vangnet: na … werk-uren gaat die houtsoort voor (0 = uit)", 0, 64,
                           step=8, key="nood_w",
                           help="Wacht de oudste partij van een houtsoort zo lang, dan gaat die houtsoort bij het "
                                "volgende startmoment als eerste de ketel in, vóór een vollere houtsoort. Het minimum "
                                "van 3 tafels blijft gelden: 1 of 2 tafels wachten tot er een derde bij komt. "
                                "24 werk-uur = 3 werkdagen.")
        tijden = st.multiselect("Startmomenten binnen de dienst", ["07:00", "11:00"], key="tijden",
                                help="Momenten waarop de ketel-voorman beslist. Een lading duurt 4 uur "
                                     "(dienst L2: 07:00-15:30).")
        overwerk = st.checkbox("Overwerklading om 15:00 toestaan", key="overwerk",
                               help="Een derde lading na de dienst, met overwerk van de ploeg.")
        if overwerk:
            ow_drempel = st.slider("…alleen als er minstens … tafels wachten", 3, 24, key="ow_drempel",
                                   help="De overwerklading gaat alleen door als er zoveel tafels wachten.")
        else:
            ow_drempel = st.session_state["ow_drempel"]

with st.sidebar.expander("2 · Ketelploeg (mensen)", expanded=False):
    inval = st.slider("Invaller omgeschoold voor de ketel (uur/maand)", 0, 120, step=10, key="inval",
                      help="Nu mag geen invaller op de ketel: MW15 alleen op zagerij en meetbank, MW16 alleen op "
                           "afwerking en meetbank (inval L2 = 0 uur het hele jaar). Maatregel: MW15 (en daarna MW16) "
                           "omscholen tot ketel-operator. MW15 doet nu ongeveer 120 uur per maand inval op de "
                           "zagerij, die in nov op 55% zit; die uren gaan dan naar de ketel.")
    meetbank_u = st.slider("Meetbank helpt op de ketel (uur/maand)", 0, 120, step=10, key="meetbank_u",
                           help="De meetbank zit het hele jaar op 15-31% (week 4). Een opgeleide meetbank-"
                                "medewerker kan uren op de ketel draaien. Geen extra loonkosten.")
    droog_min = st.slider("Droogkamer naar afwerking (min per tafel, aanname)", 0, 20, step=5, key="droog_min",
                          help="De 55 minuten per tafel zijn voor 'ketel en droogkamer'. Laat de afwerking "
                               "(nov 59% bezet) de tafels zelf uit de droogkamer halen. Hoeveel minuten dat "
                               "scheelt, staat niet in de data: meten.")
    vooruit = st.slider("Tafels vooruit per piekmaand (bijzettafels)", 0, 60, step=5, key="vooruit",
                        help="In piekmaanden (ploeg boven 85%) zoveel bijzettafels minder maken; ze worden "
                             "verdeeld over de rustige maanden (ploeg onder 75%) gemaakt en op voorraad gelegd. "
                             "BT-EI stond in week 4 drie maanden op 0, dus die voorraad helpt ook de klant.")
    stno_stop = st.checkbox("Geen ST-NO meer maken boven de verkoop", key="stno_stop",
                            help="Week 4: statafel noten liep op tot 87 stuks (4,7 maanden dekking); "
                                 "80 tafels te veel gemaakt in 12 maanden, die allemaal door de ketel gingen.")
    afkeur_half = st.checkbox("Afkeur bij de ketel halveren (met sensoren)", key="afkeur_half",
                              help="Week 4: 61% van alle afkeur ontstaat bij de ketel (scheuren en kleurverschil, "
                                   "77 tafels in 12 maanden). Elke afgekeurde tafel is werk voor niets. Maatregel: "
                                   "sensoren voor temperatuur, luchtvochtigheid, houtvocht en droogtijd per lading "
                                   "(zie Fabriek en controle → Hele fabriek). Halveren is een doel, geen meting.")
    extra_fte = st.slider("Extra operator (fte)", 0.0, 1.0, step=0.2, key="extra_fte",
                          help="1 fte = 8 uur per werkdag extra voor de ketelploeg. Kosten: bruto € 2.755 × 12,96 × 1,3 "
                               "(MW06, hoorcollege week 5).")
    overwerk_u = st.slider("Overwerk ketelploeg (uur/maand)", 0, 80, step=8, key="overwerk_u",
                           help="Extra uren van de eigen ploeg, tegen uurloon plus overwerktoeslag.")

with st.sidebar.expander("3 · Kosten en ruimte", expanded=False):
    toeslag = st.slider("Overwerktoeslag (aanname)", 0, 100, step=25, key="toeslag",
                        help="Aanname: niet in de data. Werkgeverslasten 30% zitten er al in.") / 100
    ow_cap = st.slider("Max overwerk ketelploeg (uur/maand, aanname)", 0, 120, step=10, key="ow_cap",
                       help="De ploeg is 3 mensen (MW05-MW07). 60 uur = 20 uur overwerk per persoon per maand. "
                            "Meer overwerk is niet vol te houden: dan is een extra operator nodig.")
    vak = st.number_input("Vak Rij ketel (m²)", 20, 200, step=10, key="vak",
                          help="Grootte van het wachtvak voor de ketel op onze plattegrond (opzet 3): 80 m².")
with st.sidebar.expander("4 · Inkoop teak", expanded=False):
    teak_l04 = st.slider("Deel teak bij L04 (British Hardwoods, gerecycled) (%)", 0, 100, step=1, key="teak_l04",
                         help="De rest komt van L05 (De Waal Houtimport). Nu: ongeveer 17% bij L04. Raakt alleen de "
                              "inkoopkosten, niet de ketel of de ploeg. Uitkomst op Fabriek en controle → Hele fabriek.") / 100

if eigen:
    sc = km.Scenario("Eigen instelling", min_tafels=min_t, doel_tafels=max(doel_t, min_t),
                     max_wacht=max_w, nood_wacht=nood_w,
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
kosten_extra = km.kosten_fte(data.salaris_operator, extra_fte) + overwerk_u * 12 * kosten_ow_uur
ONTLAST = dict(inval_uren=inval, meetbank_uren=meetbank_u, droogkamer_min=droog_min, vooruit=vooruit,
               stno_stop=stno_stop, afkeur_halveren=afkeur_half)
jaar = km.jaar_twin(data, k_vol["vulgraad"], groei, extra_fte=extra_fte,
                    overwerk_uren=overwerk_u, **ONTLAST)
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
norm_bij = (0.85 / piek_k["rho_ketel"] - 1) * 100 + groei * 100       # groei waarbij de ketel 85% haalt
piek_nu_ploeg = max(jaar_nu, key=lambda r: r["rho_ploeg"])
actief = [t for t, aan in [
    (f"omgeschoolde invaller {inval} u", inval), (f"meetbank {meetbank_u} u", meetbank_u),
    (f"droogkamer {droog_min} min naar afwerking", droog_min), (f"{vooruit} tafels vooruit", vooruit),
    ("ST-NO-overproductie gestopt", stno_stop), ("ketel-afkeur gehalveerd", afkeur_half),
    (f"{extra_fte:g} fte extra", extra_fte), (f"overwerk {overwerk_u} u", overwerk_u)] if aan]

# klant: levertijd met vooruitwerken op A-artikelen en direct inplannen (knoppen op het tabblad Klant)
A_STD = km.a_artikelen(data)
st.session_state.setdefault("k_a", A_STD)


def klant_uitkomst():
    ss = st.session_state
    _, extra_d_, _ = km.klant_effect(data, u_nu, u)
    rij_, lt_vr_ = km.klant_doorloop(data, extra_d_, ss["k_a"], ss["k_aandeel"] / 100 if ss["k_vooruit"] else 0.0,
                                     ss["k_direct"], ss["k_plan"])
    w_ = [o for o in rij_ if not o["uit_voorraad"]]
    g_ = lambda xs: sum(xs) / len(xs) if xs else 0.0
    return dict(rij=rij_, lt_vr=lt_vr_, extra_d=extra_d_, wacht=w_,
                lt_w_nu=g_([o["lt_nu"] for o in w_]), lt_w_n=g_([o["lt_nieuw"] for o in w_]),
                stil_nu=g_([o["stil"] for o in w_]),
                ok_nu=sum(o["op_tijd"] for o in rij_), ok_n=round(sum(o["op_tijd_nieuw"] for o in rij_)))


# ------------------------------------------------------------------ extra berekeningen (versie 2)
def ploeg_tekort(rijen):
    return sum(max(0.0, r["ploeg_werk"] - r["ploeg_beschikbaar"]) for r in rijen)


@st.cache_data(show_spinner=False)
def kosten_per_groei(_data, vulgraad, kosten_ow_uur, cap, sleutel, ontlast=()):
    """per groei: jaarkosten om de ploeg op <=100% te krijgen (overwerk vult het rest-tekort),
    en of dat haalbaar is (geen maand met meer overwerk dan cap)"""
    rij = []
    fte_k = km.kosten_fte(_data.salaris_operator)
    for g in [x / 100 for x in range(0, 55, 5)]:
        uit = {"groei": g}
        for kol, fte in (("overwerk", 0.0), ("half", 0.5), ("heel", 1.0)):
            jj = km.jaar_twin(_data, vulgraad, g, extra_fte=fte, **dict(ontlast))
            tek = [max(0.0, r["ploeg_werk"] - r["ploeg_beschikbaar"]) for r in jj]
            uit[kol] = fte_k * fte + sum(tek) * kosten_ow_uur
            uit[f"{kol}_ok"] = max(tek) <= cap
            uit[f"{kol}_piek"] = max(tek)
        uit["tekort"] = sum(max(0.0, r["ploeg_werk"] - r["ploeg_beschikbaar"]) for r in km.jaar_twin(_data, vulgraad, g, **dict(ontlast)))
        rij.append(uit)
    return rij


@st.cache_data(show_spinner="Tien simulaties per groeistap…", max_entries=30)
def bandbreedte_cached(_data, sc_t, nu_t, maand, seeds=10):
    return bandbreedte(_data, km.Scenario(*sc_t), km.Scenario(*nu_t), maand, seeds)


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
                      ziek_factor=ziek_factor, extra_fte=extra_fte, overwerk_uren=overwerk_u, **ONTLAST)
    tek = ploeg_tekort(jj)
    return {"Ladingen sep-okt": kk["ladingen"], "Gem. wachten ketel (werk-u)": kk["wachten_gem"],
            "Bezetting ploeg drukste maand (%)": max(r["rho_ploeg"] for r in jj) * 100,
            "Kosten per jaar: energie + overwerk (€)": sum(r["energie_eur"] for r in jj)
            + tek * (ow_uur or kosten_ow_uur)}


@st.cache_data(show_spinner="Excel-twin invullen…", max_entries=10)
def _twin_excel(pad_, inst_t, _jaar, kpi_sc_t, kpi_nu_t, naam, regel_tekst):
    return maak_twin_excel(pad_, dict(inst_t), _jaar, dict(kpi_sc_t), dict(kpi_nu_t), naam, regel_tekst)


def excel_export():
    """de originele Excel-twin (zelfde bladen en opmaak) met de knoppen van het dashboard ingevuld"""
    inst = dict(groei=groei, maand=gekozen, vulgraad=k_vol["vulgraad"], inval=inval, meetbank_u=meetbank_u,
                overwerk_u=overwerk_u, extra_fte=extra_fte, droog_min=droog_min, stno_stop=stno_stop,
                afkeur_half=afkeur_half, vooruit=vooruit)
    regel_tekst = (f"minimaal {sc.min_tafels} tafels van één houtsoort, start bij {sc.doel_tafels} tafels "
                   f"of na {sc.max_wacht:g} werk-uur wachten; vangnet na {sc.nood_wacht:g} werk-uur")
    sleutels = ("ladingen", "vulgraad", "wachten_gem", "wachten_max", "m2_max", "energie_eur")
    return _twin_excel(pad, tuple(inst.items()), jaar, tuple((x, k_vol[x]) for x in sleutels),
                       tuple((x, k_nu_vol[x]) for x in sleutels), sc.naam, regel_tekst)


st.sidebar.divider()
st.sidebar.download_button("⬇ Excel-twin met deze cijfers", excel_export(),
                           file_name=f"Groep11_Twin_Tafelfabriek_scenario_{sc.naam.split(' ')[0]}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           help="Onze Excel-twin, precies zoals het origineel, met de knoppen van het dashboard ingevuld "
                                "(groei, maand, vulgraad, invaller, maatregelen). Open in Excel: alles rekent opnieuw.",
                           width="stretch")

kg = kosten_per_groei(data, k_vol["vulgraad"], kosten_ow_uur, ow_cap, (k_vol["vulgraad"], kosten_ow_uur, ow_cap),
                      tuple(sorted(ONTLAST.items())))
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
        toon(fg.fig_ladingen(u_nu, titel="Zoals nu: elke lading, gemiddeld 14 van de 24 plekken gevuld",
                                  figsize=(13, 3.6)))
    elif n == 1:
        st.markdown("## Een vaste startregel: minimaal 3, start bij 17, of na één werkdag")
        c = st.columns(3)
        c[0].markdown(kaart("1 · Minimum", "Nooit starten met minder dan <b>3 tafels</b> van één houtsoort."),
                      unsafe_allow_html=True)
        c[1].markdown(kaart("2 · Doelvulling", "Meteen starten zodra een houtsoort <b>17 tafels</b> heeft.", "groen"),
                      unsafe_allow_html=True)
        c[2].markdown(kaart("3 · Vangnet", "Wacht de oudste partij <b>8 werk-uur</b>, dan toch starten. "
                            "Na <b>24 werk-uur</b> (3 werkdagen) gaat die houtsoort als eerste. Altijd minimaal 3 tafels."),
                      unsafe_allow_html=True)
        toon(fg.fig_scenarios(
            [{"naam": nm, **run(data, replace(p, groei=groei)).kpi()} for nm, p in km.PRESETS.items()],
            "ladingen", "Ladingen in sep-okt per startregel", gekozen=sc.naam))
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
        toon(fg.fig_jaar(jaar_nu, jaar, titel="", figsize=(13, 3.8)))
    elif n == 3:
        st.markdown("## Voller laden spaart geen mensuren: de ploeg heeft een eigen oplossing nodig")
        toon(fg.fig_kosten_groei(kg, titel=""))
        st.markdown(kaart("Lezen", "Overwerk is per uur het goedkoopst, maar de ploeg (3 mensen) kan niet "
                          f"onbeperkt overwerken (hier max {ow_cap} uur per maand). "
                          + (f"Vanaf <b>+{omslag['groei'] * 100:.0f}% groei</b> is dat niet meer genoeg en is "
                             "(een halve of hele) extra operator nodig." if omslag
                             else "Tot +50% groei blijft overwerk genoeg."), "paars"),
                    unsafe_allow_html=True)
    else:
        st.markdown("## Ons advies aan de CEO")
        c = st.columns(3)
        c[0].markdown(kaart("1 · Nu invoeren", f"De startregel (scenario 2). Bespaart <b>{eur(energie_jaar)}</b> "
                            f"energie per jaar en geeft de ketel ruimte tot <b>+{vast_bij:.0f}%</b> groei. Kost niets."),
                      unsafe_allow_html=True)
        c[1].markdown(kaart("2 · Ploeg ontlasten", f"Drukste maand van <b>{piek_nu_ploeg['rho_ploeg']:.0%}</b> naar "
                            f"<b>{piek['rho_ploeg']:.0%}</b>"
                            + (f" met: {', '.join(actief)}." if actief else ": zet maatregelen aan in de zijbalk.")
                            + " Eerste actie: <b>invallers omscholen</b> zodat ze de ketel kunnen bedienen.", "groen"),
                      unsafe_allow_html=True)
        c[2].markdown(kaart("3 · Bij groei", (f"Vanaf <b>+{omslag['groei'] * 100:.0f}%</b> groei" if omslag else "Bij forse groei")
                            + f" is overwerk niet meer vol te houden: neem een extra operator aan "
                            f"({eur(km.kosten_fte(data.salaris_operator) / 2)} voor een halve, "
                            f"{eur(km.kosten_fte(data.salaris_operator))} voor een hele per jaar).",
                            "paars"), unsafe_allow_html=True)
    st.write("")
    a, _, b = st.columns([1, 4, 1])
    if a.button("◀ Vorige", disabled=n == 0, width="stretch"):
        st.session_state.dia = max(0, n - 1)
        st.rerun()
    if b.button("Volgende ▶", disabled=n == len(dias) - 1, width="stretch"):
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
  <span class="chip">{'vangnet na ' + f'{sc.nood_wacht:g}' + ' werk-uur' if sc.nood_wacht else 'geen vangnet'}</span>
  <span class="chip">groei {groei:.0%}</span>
  <span class="chip">{'hele jaar' if gekozen is None else MAAND_LABEL[gekozen]}</span></div>
</div>
""", unsafe_allow_html=True)

t_hoofd = st.tabs(["Advies", "Ketel", "Ploeg en kosten", "Fabriek en controle"])
t_adv = t_hoofd[0]
with t_hoofd[1]:
    t_vgl, t_ab, t_dag, t_opt = st.tabs(["Scenario's", "A tegenover B", "Ketel per dag", "Optimaliseren"])
with t_hoofd[2]:
    t_ontl, t_jaar, t_groei, t_gev = st.tabs(["Ploeg ontlasten", "Jaarkaart en kosten", "Groei", "Gevoeligheid"])
with t_hoofd[3]:
    t_fabr, t_door, t_klant, t_klopt, t_uitleg = st.tabs(["Hele fabriek", "Doorlooptijd", "Klant", "Klopt het?",
                                                          "Uitleg"])

# ------------------------------------------------------------------ advies
with t_adv:
    intro("Het antwoord in één scherm: wat de gekozen startregel en de maatregelen voor de ploeg opleveren.")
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
             + (f", anders zodra de oudste partij <b>{sc.max_wacht:g} werk-uur</b> wacht." if sc.max_wacht else ".")
             + (f" Vangnet: wacht een partij <b>{sc.nood_wacht:g} werk-uur</b>, dan gaat die houtsoort als eerste. "
                "Het minimum van 3 tafels geldt altijd." if sc.nood_wacht else " <b>Geen vangnet.</b>"))
    c1.markdown(kaart("De startregel", regel), unsafe_allow_html=True)
    c2.markdown(kaart("Ketel als machine",
                      f"Drukste maand {piek_k['label']}: <b>{piek_k['rho_ketel']:.0%}</b> (nu {piek_k_nu['rho_ketel']:.0%}). "
                      f"Boven de norm van 85% vanaf <b>+{max(norm_bij, 0):.0f}% groei</b>, vast pas bij +{vast_bij:.0f}%. "
                      f"Energie per jaar: <b>{eur(jaar_lad * km.ENERGIE_PER_LADING)}</b> (nu {eur(jaar_lad_nu * km.ENERGIE_PER_LADING)}).",
                      "groen"), unsafe_allow_html=True)
    c3.markdown(kaart("Ketelploeg: het echte knelpunt",
                      f"Drukste maand {piek['label']}: <b>{piek['rho_ploeg']:.0%}</b> (zonder maatregelen "
                      f"{piek_nu_ploeg['rho_ploeg']:.0%}). Voller laden scheelt geen mensuren (55 min per tafel). "
                      + (f"Aan: {', '.join(actief)}." if actief else "Zet bij de knoppen een maatregel voor de ploeg aan.")
                      + (f" Extra kosten: <b>{eur(kosten_extra)}</b> per jaar." if kosten_extra else ""),
                      "paars"), unsafe_allow_html=True)

    st.markdown(kaart("Eerste actie voor de ploeg: invallers omscholen voor de ketel",
                      "Geen enkele invaller mag nu op de ketel: MW15 alleen op zagerij en meetbank, MW16 alleen op "
                      "afwerking en meetbank. Daardoor stond er het hele jaar <b>0 uur inval</b> op de ketel, terwijl "
                      "de ploeg in november 80 uur ziek was. School <b>MW15 om tot ketel-operator</b> en zet hem "
                      f"<b>{inval} uur per maand</b> op de ketel (knop in de zijbalk); school daarna ook MW16 om, "
                      "zodat er bij ziekte altijd een tweede is.", "paars"), unsafe_allow_html=True)
    ku = klant_uitkomst()
    kl_aan = [t for t, aan in [("vooruitwerken op A-artikelen", st.session_state["k_vooruit"]),
                               ("een tekort direct inplannen", st.session_state["k_direct"])] if aan]
    st.markdown(kaart("Voor de klant: de echte winst zit vóór de partij",
                      f"Een order die op een partij wacht, is nu gemiddeld <b>{nl(ku['lt_w_nu'], 1)} dagen</b> onderweg, "
                      f"waarvan <b>{nl(ku['stil_nu'], 1)} dagen</b> stilstand voordat de partij start. "
                      + (f"Met {' en '.join(kl_aan)}: <b>{nl(ku['lt_w_n'], 1)} dagen</b>, en "
                         f"<b>{ku['ok_n']} van de {len(ku['rij'])}</b> orders op tijd (nu {ku['ok_nu']}). "
                         if kl_aan else "Zet op het tabblad Klant de maatregelen aan. ")
                      + "Zie Fabriek en controle → Klant.", "groen"), unsafe_allow_html=True)
    st.markdown('<div class="sectie">Bezetting per maand: de ketel zakt door de startregel, de ploeg door de '
                'maatregelen voor mensen</div>', unsafe_allow_html=True)
    toon(fg.fig_jaar(jaar_nu, jaar, titel="", figsize=(13, 3.8),
                          markeer=None if gekozen is None else MAANDEN.index(gekozen)))
    a, b = st.columns(2)
    with a:
        st.markdown('<div class="sectie">Minder, vollere ladingen</div>', unsafe_allow_html=True)
        toon(fg.fig_ladingen(u_toon, titel="", figsize=(6.4, 3.4)))
    with b:
        st.markdown('<div class="sectie">De rij past ruim in het vak</div>', unsafe_allow_html=True)
        toon(fg.fig_rij([("zoals nu", u_nu_toon, fg.GRIJS), ("scenario", u_toon, fg.ACCENT)], titel="", vak=vak, figsize=(6.4, 3.4)))
    if k["niet_gestart"] > 1 or k["wachten_max"] > 40:
        st.warning("Let op: met deze regel blijven kleine partijen lang liggen "
                   f"(langste wachttijd {k['wachten_max']:.0f} werk-uur). Kijk op 'Ketel per dag'.")

# ------------------------------------------------------------------ ploeg ontlasten
with t_ontl:
    intro("Welke vraag: hoe krijgen we de ketelploeg onder de 100% zonder meteen iemand aan te nemen?")
    pi = jaar_nu.index(piek_nu_ploeg)                      # drukste maand voor de ploeg
    stappen_def = [
        ("Invaller omscholen", dict(inval_uren=inval), "MW15 omscholen tot ketel-operator, daarna MW16; "
         "uren gaan van de zagerij af",
         "uurloon invaller (nu al betaald op de zagerij)"),
        ("Meetbank helpt", dict(meetbank_uren=meetbank_u), "meetbank-medewerker opleiden; meetbank zit op 15-31%",
         "geen: uren zijn er al"),
        ("Droogkamer → afwerking", dict(droogkamer_min=droog_min), "afwerking haalt tafels zelf uit de droogkamer (route)",
         "geen; minuten eerst meten"),
        ("Vooruitwerken", dict(vooruit=vooruit), "bijzettafels in rustige maanden op voorraad maken",
         "voorraad: tafels liggen 1-3 maanden"),
        ("ST-NO stoppen", dict(stno_stop=stno_stop), "niet meer maken dan er verkocht wordt (week 4)",
         "bespaart juist hout en voorraad"),
        ("Afkeur ketel ½", dict(afkeur_halveren=afkeur_half), "sensoren: temperatuur, vocht, houtvocht en "
         "droogtijd per lading meten en koppelen aan de afkeur", "sensoren + registratie; eerst meten"),
        ("Extra operator", dict(extra_fte=extra_fte), "aannemen", eur(km.kosten_fte(data.salaris_operator, extra_fte or 1))
         + (" per fte" if not extra_fte else "")),
        ("Overwerk", dict(overwerk_uren=overwerk_u), f"max {ow_cap} u/maand (aanname)", f"€ {kosten_ow_uur:.0f} per uur"),
    ]

    def tekort_maand(kw):
        r = km.jaar_twin(data, k_vol["vulgraad"], groei, **kw)[pi]
        return r["ploeg_werk"] - r["ploeg_beschikbaar"], r

    kw = {}
    t0, r0 = tekort_maand(kw)
    stappen = [(f"{piek_nu_ploeg['label']}\nzonder", t0)]
    vorige = t0
    mtabel = []
    for naam, extra, wat, kost in stappen_def:
        kw.update(extra)
        t, r = tekort_maand(kw)
        stappen.append((naam.replace(" → ", "\n→ ").replace(" ", "\n", 1) if len(naam) > 12 else naam, t - vorige))
        alleen = km.jaar_twin(data, k_vol["vulgraad"], groei, **extra)
        basis_j = km.jaar_twin(data, k_vol["vulgraad"], groei)
        mtabel.append({"Maatregel": naam, "Aan?": "ja" if any(extra.values()) else "nee",
                      f"Effect {piek_nu_ploeg['label']} (u)": round(t - vorige),
                      "Effect per jaar, los (u)": round(ploeg_tekort(alleen) - ploeg_tekort(basis_j)),
                      "Wat is nodig": wat, "Kosten": kost})
        vorige = t
    eind = vorige
    st.subheader(f"{piek_nu_ploeg['label']}: tekort van {t0:.0f} uur "
                 + (f"wordt een overschot van {-eind:.0f} uur" if eind <= 0 else f"wordt {eind:.0f} uur")
                 + f" (ploeg {r['rho_ploeg']:.0%})")
    toon(fg.fig_waterval(stappen))
    onder("Elke balk is wat een maatregel scheelt in de drukste maand, bovenop de vorige. Grijs met 'uit' = "
               "knop staat uit; zet hem aan in de zijbalk onder '2 · Ketelploeg'. Groen = minder tekort.")
    tabel(pd.DataFrame(mtabel))

    st.markdown('<div class="sectie">Kunnen de andere stations het hebben?</div>', unsafe_allow_html=True)
    if data.wk4:
        rr = jaar[pi]
        voor = km.stations_wk4(data, piek_nu_ploeg["maand"])
        na = km.stations_wk4(data, piek_nu_ploeg["maand"],
                             {"L1": -inval, "L3": rr["naar_afwerking_u"], "L4": -meetbank_u})
        rij = [("Zagerij (geeft invaller af)", voor["L1"]["rho"], na["L1"]["rho"]),
               ("Ketelploeg (twin)", piek_nu_ploeg["rho_ploeg"], rr["rho_ploeg"]),
               ("Afwerking (krijgt droogkamer)", voor["L3"]["rho"], na["L3"]["rho"]),
               ("Meetbank (leent uren uit)", voor["L4"]["rho"], na["L4"]["rho"])]
        a, b = st.columns([1.2, 1])
        toon(fg.fig_stations(rij), plek=a)
        b.markdown(kaart("Zo lees je dit",
                         f"Grijs is {piek_nu_ploeg['label']} zoals het was (week 4-logboeken; de ketelploeg uit de twin). "
                         "Gekleurd is met de maatregelen uit de zijbalk. Zolang de andere stations onder de 85% blijven, "
                         "verschuift het werk naar plekken waar ruimte is: de ketelploeg wordt ontlast zonder extra mensen."),
                   unsafe_allow_html=True)
    else:
        st.info("Zet fabriek_week4.json naast app.py om de andere stations te zien.")

# ------------------------------------------------------------------ hele fabriek
with t_fabr:
    intro("Welke vraag: hoe hangen de problemen uit week 4 (teak, afkeur, voorraad) samen met de ketel?")
    fk = km.fabriek_kpis(data)
    if not fk:
        st.info("Zet fabriek_week4.json (de data van het directiedashboard, opdracht 4) naast app.py.")
    else:
        st.subheader("De hele fabriek (week 4): drie problemen raken ook de ketel")
        st.markdown('<div class="kpis">' + "".join([
            kpi("Teak L05 per plank", f"€ {nl(fk['teak_nu'], 2)}",
                f"€ {nl(fk['teak_toen'], 2)} een jaar eerder", None, voor=""),
            kpi("Afkeur 12 maanden", f"{fk['afkeur_pct']:.1%}".replace(".", ","),
                f"{fk['afkeur_n']} tafels · doel ≤ 2%", None, voor=""),
            kpi("Afkeur bij de ketel", f"{fk['afkeur_l2_aandeel']:.0%}",
                f"{fk['afkeur_l2']} tafels: " + ", ".join(f"{k.lower()} {v}" for k, v in fk['redenen_l2'].items()), None, voor=""),
            kpi("ST-NO op voorraad", f"{fk['stno_voorraad']:.0f}",
                f"{fk['stno_dekking']:.1f} mnd dekking · {fk['stno_over']:.0f} te veel gemaakt".replace(".", ","), None, voor=""),
            kpi("BT-EI op 0", f"{fk['bt_nul']} mnd", "van de 12 · A-artikel", None, voor=""),
        ]) + "</div>", unsafe_allow_html=True)
        toon(fg.fig_stations_jaar(fk["stations"], titel=""))
        onder("Bezetting per station uit de productielogboeken (arbeidsuren ÷ ingeroosterd − ziek − vakantie + inval). "
                   "Alleen de ketel komt boven de 85%; de meetbank blijft het hele jaar onder een derde.")
        c = st.columns(3)
        c[0].markdown(kaart("Teak duurder → geen invloed op de ketel",
                            f"De Waal (L05) vroeg € {nl(fk['teak_nu'], 2)} per plank, 39% meer dan een jaar eerder; British "
                            f"Hardwoods (L04) € {nl(fk['teak_alt'], 2)}. Dat raakt de marge, niet de ketel. Advies week 4: "
                            "teak naar de beste offerte-mix."), unsafe_allow_html=True)
        c[1].markdown(kaart("Afkeur → werk voor niets op de ketel",
                            f"{fk['afkeur_l2']} van de {fk['afkeur_n']} afgekeurde tafels vallen af bij de ketel. "
                            "Elke afgekeurde tafel is ketel- en ploegtijd voor niets, plus een nieuwe tafel. "
                            "Oplossing: meten tijdens de stappen (zie hieronder).", "oranje"), unsafe_allow_html=True)
        c[2].markdown(kaart("ST-NO te veel, BT-EI te weinig → slimmer plannen",
                            f"{fk['stno_over']:.0f} statafels noten gingen voor niets door de ketel, terwijl bijzettafels eiken "
                            f"{fk['bt_nul']} maanden op 0 stonden. Plan op ABC en werk bijzettafels vooruit in rustige "
                            "maanden: dat ontlast de ketel in de piek (zie 'Ploeg ontlasten').", "groen"),
                      unsafe_allow_html=True)

        _tk0 = km.teak_mix(data, teak_l04)
        tk = km.teak_mix(data, _tk0["aandeel_nu"] if _tk0 and abs(teak_l04 - _tk0["aandeel_nu"]) < 0.006 else teak_l04)
        if tk:
            st.markdown('<div class="sectie">Inkoop teak: L04 of L05?</div>', unsafe_allow_html=True)
            besp = tk["nu"]["kosten"] - tk["nieuw"]["kosten"]
            st.markdown('<div class="kpis">' + "".join([
                kpi("Teak per jaar", eur(tk["nieuw"]["kosten"]), eur(tk["nu"]["kosten"]),
                    round(tk["nieuw"]["kosten"] - tk["nu"]["kosten"])),
                kpi("Gemiddelde prijs per plank", f"€ {nl(tk['nieuw']['prijs'], 2)}", f"€ {nl(tk['nu']['prijs'], 2)}",
                    round(tk["nieuw"]["prijs"] - tk["nu"]["prijs"], 2)),
                kpi("Deel bij L04", f"{teak_l04:.0%}", f"{tk['aandeel_nu']:.0%}",
                    round((teak_l04 - tk["aandeel_nu"]) * 100), lager_is_beter=False, eenheid=" pt"),
                kpi("Risicoscore (1 = laag)", nl(tk["nieuw"]["risico"], 1), nl(tk["nu"]["risico"], 1),
                    round(tk["nieuw"]["risico"] - tk["nu"]["risico"], 1)),
                kpi("Levertijd (dagen)", nl(tk["nieuw"]["levertijd"], 1), nl(tk["nu"]["levertijd"], 1),
                    round(tk["nieuw"]["levertijd"] - tk["nu"]["levertijd"], 1)),
            ]) + "</div>", unsafe_allow_html=True)
            tabel(pd.DataFrame([
                {"Leverancier": f"L04 · {tk['l04'].get('naam', '')}", "Prijs per plank (€)": round(tk["p4"], 2),
                 "Valuta": tk["l04"].get("valuta", ""), "Risicoscore": tk["l04"].get("risico", ""),
                 "Levertijd (dagen)": tk["l04"].get("levertijd", ""), "Contract tot": tk["l04"].get("contract_tot", ""),
                 "Planken per maand (nu hoogstens)": str(tk["l04_max_maand"])},
                {"Leverancier": f"L05 · {tk['l05'].get('naam', '')}", "Prijs per plank (€)": round(tk["p5"], 2),
                 "Valuta": tk["l05"].get("valuta", ""), "Risicoscore": tk["l05"].get("risico", ""),
                 "Levertijd (dagen)": tk["l05"].get("levertijd", ""), "Contract tot": tk["l05"].get("contract_tot", ""),
                 "Planken per maand (nu hoogstens)": "–"}]))
            te_veel = tk["nieuw"]["l04_per_maand"] > tk["l04_max_maand"] * 1.5
            st.markdown(kaart(
                "Wat de keuze betekent",
                f"Met {teak_l04:.0%} bij L04 kost teak <b>{eur(tk['nieuw']['kosten'])}</b> per jaar "
                f"({'besparing' if besp >= 0 else 'extra'} <b>{eur(abs(besp))}</b> tegenover nu), voor "
                f"{nl(tk['behoefte'])} planken per jaar. "
                + f"L04 is per plank € {nl(tk['p5'] - tk['p4'], 2)} goedkoper, maar heeft risicoscore "
                f"{tk['l04'].get('risico', '?')} tegenover {tk['l05'].get('risico', '?')} en wordt in ponden betaald "
                "(koersrisico). "
                + (f"<b>Let op:</b> dat is {nl(tk['nieuw']['l04_per_maand'])} planken per maand bij L04, terwijl hij "
                   f"nu hoogstens {tk['l04_max_maand']} per maand levert. Of dat kan, staat niet in de data. "
                   if te_veel else "")
                + "Het contract met L05 loopt tot januari 2028. De keuze raakt de marge, niet de ketel of de ploeg.",
                "oranje" if te_veel else "groen"), unsafe_allow_html=True)
            onder(f"Prijzen: inkoop {tk['laatste']} (week 4). Behoefte: aanvraag teak (PL-TE). Risico, valuta, "
                  "levertijd en contract: leveranciersbestand. Knop: zijbalk → 4 · Inkoop teak.")

        st.markdown('<div class="sectie">Meten om minder af te keuren: sensoren per stap</div>',
                    unsafe_allow_html=True)
        onder(f"Scheurvorming en kleurverschil bij de ketel ({fk['afkeur_l2']} tafels in 12 maanden) hangen waarschijnlijk "
              "af van temperatuur, vocht en droogtijd. Die worden nu nergens gemeten. Met sensoren per stap zie je "
              "welke lading misgaat en waarom, en kun je bijsturen vóórdat een tafel wordt afgekeurd.")
        _meet = [
            {"Stap": "Houtopslag / zagerij", "Wat meten": "houtvocht van de planken bij binnenkomst",
             "Hoe": "houtvochtmeter (steekproef per levering)", "Waarom": "te nat hout scheurt later in ketel en droogkamer"},
            {"Stap": "Lijm uitharden (12 u)", "Wat meten": "temperatuur, luchtvochtigheid, uithardtijd",
             "Hoe": "klimaatsensor + timer per partij", "Waarom": "te kort of te koud uitgehard laat los bij het impregneren"},
            {"Stap": "Ketel (4 u)", "Wat meten": "temperatuur, druk, concentratie impregneermiddel, cyclustijd, aantal tafels",
             "Hoe": "sensoren in de ketel, automatisch gelogd per lading", "Waarom": "kleurverschil en scheuren ontstaan hier (61% van de afkeur)"},
            {"Stap": "Droogkamer (48 u)", "Wat meten": "temperatuur, luchtvochtigheid, droogtijd, eindvocht hout",
             "Hoe": "klimaatsensoren + houtvochtmeter bij het uitladen", "Waarom": "te snel of te warm drogen geeft scheuren"},
            {"Stap": "Droogvak lak (6 u)", "Wat meten": "temperatuur, luchtvochtigheid, droogtijd",
             "Hoe": "klimaatsensor + timer", "Waarom": "ongelijke laklaag en krassen"},
            {"Stap": "Meetbank", "Wat meten": "afkeurreden per tafel, met partij- en ladingnummer",
             "Hoe": "registratie in het MES", "Waarom": "koppelt de afkeur aan de meetwaarden van die lading"},
        ]
        _kol = ["Stap", "Wat meten", "Hoe", "Waarom"]
        st.markdown("| " + " | ".join(_kol) + " |\n|" + "---|" * len(_kol) + "\n"
                    + "\n".join("| " + " | ".join(r[k] for k in _kol) + " |" for r in _meet))
        onder("Effect op de ploeg: met de knop 'Afkeur bij de ketel halveren (met sensoren)' in de zijbalk zie je wat de "
              "helft minder afkeur scheelt. In uren is dat weinig, maar het bespaart hout, een nieuwe tafel per afkeur "
              "en wachttijd voor de klant. Kosten van de sensoren zijn niet in de data bekend: offerte opvragen.")

# ------------------------------------------------------------------ vergelijken
with t_vgl:
    intro("Welke vraag: wat doet elke startregel met ladingen, vulgraad, wachten en de rij?")
    st.subheader("Alle scenario's bij dezelfde groei")
    stabel = []
    for naam, p in list(km.PRESETS.items()) + ([("Eigen instelling", sc)] if eigen else []):
        uu = run(data, replace(p, groei=groei))
        kk = uu.kpi(sim_maand)
        jj = km.jaar_twin(data, uu.kpi()["vulgraad"], groei)
        stabel.append({"naam": naam, **kk,
                      "energie_jaar": sum(r["ladingen"] for r in jj) * km.ENERGIE_PER_LADING,
                      "rho_ketel_piek": max(r["rho_ketel"] for r in jj)})
    df = pd.DataFrame([{
        "Scenario": r["naam"], f"Ladingen {periode}": r["ladingen"],
        "Vulgraad": f"{r['vulgraad']:.0%}", "Partijen per lading": round(r["partijen_per_lading"], 2),
        "Gem. wachten (werk-u)": round(r["wachten_gem"], 1), "Langste wachten (werk-u)": round(r["wachten_max"], 1),
        "Rij ketel gem. (m²)": round(r["m2_gem"], 1), "Rij ketel max (m²)": round(r["m2_max"], 0),
        "Energie per jaar (€)": round(r["energie_jaar"]), "ρ ketel drukste maand": f"{r['rho_ketel_piek']:.0%}",
    } for r in stabel])
    tabel(df)
    a, b = st.columns(2)
    toon(fg.fig_scenarios(stabel, "ladingen", f"Ladingen in {periode}", gekozen=sc.naam), plek=a)
    toon(fg.fig_scenarios(stabel, "wachten_gem", "Gemiddeld wachten voor de ketel",
                              " werk-u", "{:.1f}", gekozen=sc.naam), plek=b)
    a, b = st.columns(2)
    toon(fg.fig_scenarios(stabel, "vulgraad", "Vulgraad", "", "{:.0%}", gekozen=sc.naam), plek=a)
    toon(fg.fig_scenarios(stabel, "m2_max", "Rij ketel op de drukste avond", " m²",
                              gekozen=sc.naam, grens=vak), plek=b)

# ------------------------------------------------------------------ A tegenover B
with t_ab:
    intro("Welke vraag: hoe verschillen twee startregels, naast elkaar?")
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
    onder("De grote getallen zijn scenario B; daaronder A en het verschil (groen = B is beter).")
    toon(fg.fig_rij([(f"A · {na}", alleen_maand(ua, sim_maand), fg.GRIJS),
                          (f"B · {nb}", alleen_maand(ub, sim_maand), fg.ACCENT)], vak=vak, figsize=(13, 3.4)))
    a, b = st.columns(2)
    toon(fg.fig_ladingen(alleen_maand(ua, sim_maand), titel=f"A · {na}", figsize=(6.4, 3.4)), plek=a)
    toon(fg.fig_ladingen(alleen_maand(ub, sim_maand), titel=f"B · {nb}", figsize=(6.4, 3.4)), plek=b)

# ------------------------------------------------------------------ per dag
with t_dag:
    intro("Welke vraag: hoe ziet de startregel er dag voor dag uit? Schuif of druk op Afspelen.")
    st.markdown('<div class="sectie">Dag voor dag afspelen</div>', unsafe_allow_html=True)
    dagen = [r[0] for r in u_toon.rij_per_dag]
    if "dag_i" not in st.session_state or st.session_state.dag_i >= len(dagen):
        st.session_state.dag_i = 0
    c1, c2, c3 = st.columns([5, 1, 1])
    dag_i = c1.select_slider("Dag", options=list(range(len(dagen))), value=st.session_state.dag_i,
                             format_func=lambda i: f"{dagen[i]:%d-%m}",
                             help="Schuif door de werkdagen, of druk op Afspelen.")
    st.session_state.dag_i = dag_i
    speel = c2.button("▶ Afspelen", width="stretch", help="Loopt vanaf de gekozen dag door tot het eind.")
    if c3.button("⟲ Begin", width="stretch"):
        st.session_state.dag_i = 0
        st.rerun()
    vak_dag = st.empty()
    if speel:
        for i in range(dag_i, len(dagen)):
            f = fg.fig_dag(u_toon, i, sc, vak=vak)
            toon(f, plek=vak_dag)
            time.sleep(0.35)
        st.session_state.dag_i = len(dagen) - 1
    else:
        toon(fg.fig_dag(u_toon, dag_i, sc, vak=vak), plek=vak_dag)
    onder("Links: hoeveel tafels per houtsoort om 15:30 in Rij ketel staan, met het minimum en de doelvulling. "
               "Rechts: het verloop van Rij ketel; de oranje stip is de gekozen dag.")
    st.divider()
    st.subheader(f"{k['ladingen']} ladingen, gemiddeld {nl(k['vulgraad'] * 24, 1)} van de 24 plekken gevuld")
    toon(fg.fig_ladingen(u_toon))
    toon(fg.fig_rij([("zoals nu", u_nu_toon, fg.GRIJS), (sc.naam, u_toon, fg.ACCENT)], vak=vak))
    with st.expander("Wachttijd per partij"):
        tabel(pd.DataFrame([{
            "Partij": p["nr"], "Houtsoort": km.HOUTSOORT[p["hout"]], "Tafels": p["tafels"],
            "Klaar voor ketel": p["aankomst"].strftime("%d-%m %H:%M"),
            "In de ketel": p["start"].strftime("%d-%m %H:%M"), "Wachten (werk-u)": round(p["wachten"], 1)}
            for p in sorted(u_toon.partijen, key=lambda p: -p["wachten"])]))

# ------------------------------------------------------------------ jaar
with t_jaar:
    intro("Welke vraag: hoe druk zijn de ketel en de ploeg per maand, en wanneer is een extra operator goedkoper?")
    piek = max(jaar, key=lambda r: r["rho_ploeg"])
    st.subheader(f"Ketelploeg in de drukste maand: {piek['label']} {piek['rho_ploeg']:.0%}, "
                 f"de ketel zelf hoogstens {max(r['rho_ketel'] for r in jaar):.0%}")
    toon(fg.fig_jaar(jaar_nu, jaar, markeer=None if gekozen is None else MAANDEN.index(gekozen)))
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
    tabel(pd.DataFrame(rows))
    tekort_jaar = sum(max(0.0, r["ploeg_werk"] - r["ploeg_beschikbaar"]) for r in jaar_nu_ploeg)
    c = st.columns(3)
    c[0].metric("Tekort ploeg per jaar (zonder maatregel)", f"{tekort_jaar:.0f} uur")
    c[1].metric("Opvangen met overwerk", eur(tekort_jaar * kosten_ow_uur))
    c[2].metric("Opvangen met 1 extra operator", eur(km.kosten_fte(data.salaris_operator)))
    st.markdown('<div class="sectie">Beslismoment: overwerk of een extra operator?</div>', unsafe_allow_html=True)
    toon(fg.fig_kosten_groei(kg, titel=""))
    onder("Per groeipercentage de jaarkosten om de ketelploeg op hoogstens 100% te krijgen. "
               "Het tekort dat overblijft, wordt met overwerk opgevangen (met de gekozen toeslag). "
               f"Stippellijn = niet haalbaar: in de drukste maand is dan meer dan {ow_cap} uur overwerk nodig. "
               + (f"Vanaf +{omslag['groei'] * 100:.0f}% groei is alleen overwerk niet meer genoeg."
                  if omslag else "Tot +50% groei blijft alleen overwerk haalbaar."))
    onder(f"Uurloon operator ketel (MW06, € {data.salaris_operator:.0f}/maand) incl. 30% werkgeverslasten: "
               f"€ {nl(uurloon, 2)}; met overwerktoeslag {toeslag:.0%}: € {nl(kosten_ow_uur, 2)}. "
               "Fte-kosten: bruto maandsalaris × 12,96 × 1,3 (hoorcollege week 5).")

# ------------------------------------------------------------------ doorlooptijd partij
def zet_vooruit(n):
    st.session_state["vooruit"] = n


with t_door:
    intro("Welke vraag: hoe komt een partij in de drukste maanden sneller door de fabriek? "
          "Drie maatregelen, doorgerekend met de twin-formule: wachten = spreiding × ρ/(1−ρ) × bewerkingstijd.")
    PIEK_M = [m for m in MAANDEN if m.month in (6, 10, 11)]
    if st.session_state.get("d_maand") not in PIEK_M:
        st.session_state["d_maand"] = max(PIEK_M, key=lambda m: km.doorloop_partij(data, m, groei)["dagen"])
    with st.container(border=True):
        a0, _ = st.columns([1, 2])
        d_maand = a0.selectbox("Piekmaand", PIEK_M, key="d_maand", format_func=lambda m: MAAND_LABEL[m])
        c1, c2, c3 = st.columns(3)
        d_gelijk = c1.toggle("1 · Partijen gelijkmatig vrijgeven", key="d_gelijk",
                             help="De planner geeft partijen verspreid over de dag vrij aan afwerking en meetbank, "
                                  "in plaats van in één golf. Kost niets, alleen een planningsafspraak.")
        d_spr = c1.select_slider("Spreiding bij afwerking en meetbank wordt", [1.0, 1.1, 1.2, 1.3, 1.5],
                                 key="d_spreiding", disabled=not d_gelijk, format_func=lambda v: nl(v, 1),
                                 help="Nu: afwerking 1,5 en meetbank 3,8 (geijkt op de eventlog). 1 = gelijkmatig.")
        d_piek = c2.toggle("2 · Startregel scherper in de piek", key="d_piek",
                           help="Alleen in jun, okt en nov: eerder starten. In rustige maanden blijft de regel "
                                "zoals hij is, voor de energiebesparing.")
        d_pdoel = c2.select_slider("Start in de piek bij (tafels)", [17, 14, 12, 9, 6], key="d_piek_doel",
                                   disabled=not d_piek)
        d_pmw = c2.select_slider("of na (werk-uur wachten)", [8, 6, 5, 4, 2], key="d_piek_mw", disabled=not d_piek)
        c3.markdown("**3 · Vooruitwerken bijzettafels**")
        if vooruit:
            c3.markdown(f"Staat aan: **{vooruit} tafels** per piekmaand vooruit (knop in de zijbalk onder "
                        "'2 · Ketelploeg').")
        else:
            c3.markdown("Staat uit (knop in de zijbalk onder '2 · Ketelploeg').")
            c3.button("Zet 50 tafels vooruit aan", on_click=zet_vooruit, args=(50,),
                      help="Zet de knop in de zijbalk op 50 bijzettafels per piekmaand. Dat telt ook mee voor de ploeg.")

    mi_d = MAANDEN.index(d_maand)
    rho_k_nu = jaar_nu[mi_d]["rho_ketel"]
    w_nu_okt = u_nu.kpi(10)["wachten_gem"]
    extra_regel = u.kpi(10)["wachten_gem"] - w_nu_okt
    sc_piek = replace(sc, piek_doel=d_pdoel, piek_max_wacht=float(d_pmw))
    u_piek = run(data, sc_piek)
    extra_piek = u_piek.kpi(10)["wachten_gem"] - w_nu_okt
    j_v = km.jaar_twin(data, k_nu_vol["vulgraad"], groei, vooruit=vooruit)[mi_d]
    last = j_v["tafels"] / jaar_nu[mi_d]["tafels"] if jaar_nu[mi_d]["tafels"] else 1.0

    def dl(extra=0.0, spr=None, lf=1.0):
        return km.doorloop_partij(data, d_maand, groei, rho_k_nu, lf, spr, extra)
    d0 = dl()
    d1 = dl(extra_regel)
    d2 = dl(extra_piek if d_piek else extra_regel)
    d3 = dl(extra_piek if d_piek else extra_regel, d_spr if d_gelijk else None)
    d4 = dl(extra_piek if d_piek else extra_regel, d_spr if d_gelijk else None, last)
    ws = lambda d_, n: next((x["wachten"] for x in d_["stations"] if x["station"] == n), 0.0)
    lad_extra = u_piek.kpi(10)["ladingen"] - u.kpi(10)["ladingen"] if d_piek else 0
    st.subheader(f"Een partij in {MAAND_LABEL[d_maand]}: {nl(d0['dagen'], 1)} → {nl(d4['dagen'], 1)} dagen")
    st.markdown('<div class="kpis">' + "".join([
        kpi("Doorlooptijd partij", f"{nl(d4['dagen'], 1)} d", f"{nl(d0['dagen'], 1)} d",
            round(d4["dagen"] - d0["dagen"], 1), eenheid=" d"),
        kpi("Wachten afwerking", f"{nl(ws(d4, 'Afwerking'), 1)} u", f"{nl(ws(d0, 'Afwerking'), 1)} u",
            round(ws(d4, "Afwerking") - ws(d0, "Afwerking"), 1), eenheid=" u"),
        kpi("Wachten meetbank", f"{nl(ws(d4, 'Meetbank'), 1)} u", f"{nl(ws(d0, 'Meetbank'), 1)} u",
            round(ws(d4, "Meetbank") - ws(d0, "Meetbank"), 1), eenheid=" u"),
        kpi("Wachten ketel", f"{nl(ws(d4, 'Ketel'), 1)} u", f"{nl(ws(d0, 'Ketel'), 1)} u",
            round(ws(d4, "Ketel") - ws(d0, "Ketel"), 1), eenheid=" u"),
        kpi("Drogen (procestijd)", f"{nl(d0['proces_dagen'], 2)} d", "blijft gelijk", None, voor=""),
    ]) + "</div>", unsafe_allow_html=True)
    toon(fg.fig_stappen([
        ("Nu", d0["dagen"]),
        ("Startregel<br>(scenario)", d1["dagen"] - d0["dagen"]),
        ("Scherper<br>in de piek", d2["dagen"] - d1["dagen"]),
        ("Gelijkmatig<br>vrijgeven", d3["dagen"] - d2["dagen"]),
        ("Vooruitwerken<br>bijzettafels", d4["dagen"] - d3["dagen"]),
    ], f"Doorlooptijd van één partij in {MAAND_LABEL[d_maand]}, stap voor stap", d=2))
    onder("Oranje = langer, groen = korter, 'uit' = maatregel staat uit. Doorlooptijd = (wachten + bewerken bij "
          f"alle stations) / 8 werkuur + {nl(d0['proces_dagen'], 2)} dag drogen (lijm, droogkamer, droogvak). "
          "Het drogen is procestijd en blijft gelijk.")

    toon(fg.fig_golf(getattr(data, "klaar_uur", {})))
    onder("Bij de meetbank komt alles 's avonds uit het droogvak en ligt het om 8:00 tegelijk klaar: één golf. "
          "Bij de afwerking komen de partijen rond 11:00 en 15:00. Oranje = piekuur. De groene lijn = hetzelfde "
          "aantal partijen, gelijk verdeeld over de dag. Gelijkmatig vrijgeven = de planner houdt een deel "
          "van de golf vast en geeft het verspreid vrij.")

    c1, c2, c3 = st.columns(3)
    _spr = {x["station"]: x["spreiding"] for x in d0["stations"]}
    c1.markdown(kaart("1 · Gelijkmatig vrijgeven",
                      f"Afwerking (spreiding {nl(_spr.get('Afwerking', 1), 1)}) en meetbank (spreiding "
                      f"{nl(_spr.get('Meetbank', 1), 1)}) hebben genoeg capaciteit, maar krijgen partijen in golven. "
                      f"Met spreiding {nl(d_spr, 1)}: afwerking <b>{nl(ws(d0, 'Afwerking'), 1)} → "
                      f"{nl(ws(d3, 'Afwerking'), 1)} u</b>, meetbank <b>{nl(ws(d0, 'Meetbank'), 1)} → "
                      f"{nl(ws(d3, 'Meetbank'), 1)} u</b>. Kost niets, alleen een planningsafspraak.",
                      "groen"), unsafe_allow_html=True)
    c2.markdown(kaart("2 · Startregel scherper in de piek",
                      f"De startregel kost in okt {nl(extra_regel, 1)} werk-uur extra wachten voor de ketel. "
                      f"Start je in jun, okt en nov al bij <b>{d_pdoel} tafels of na {d_pmw} u</b>, dan wordt dat "
                      f"{nl(extra_piek, 1)} u. Prijs: <b>{lad_extra:+d} ladingen</b> in okt "
                      f"(± {eur(max(lad_extra, 0) * km.ENERGIE_PER_LADING * 3)} per jaar voor drie piekmaanden). "
                      "Let op: alleen de max wachttijd verlagen helpt nauwelijks; de doelvulling moet ook omlaag.",
                      ""), unsafe_allow_html=True)
    c3.markdown(kaart("3 · Vooruitwerken bijzettafels",
                      (f"{vooruit} bijzettafels in rustige maanden maken: in {MAAND_LABEL[d_maand]} "
                       f"{(1 - last):.0%} minder werk. Wachten ketel <b>{nl(ws(d3, 'Ketel'), 1)} → {nl(ws(d4, 'Ketel'), 1)} u</b>; "
                       "ook afwerking en meetbank krijgen minder."
                       if vooruit else "Staat uit. Zet hem aan om te zien wat het scheelt."), "paars"),
                unsafe_allow_html=True)
    st.markdown(kaart("Wat je erbij zegt",
                      "Gelijkmatig vrijgeven is een schatting met de twin-formule: hoe goed het lukt, hangt af van "
                      "hoe strak de planner kan verdelen. De startregel in de piek is gesimuleerd op oktober 2026 "
                      "(de enige piekmaand met eventlog) en voor jun en nov hetzelfde aangenomen. Voor de klant zit "
                      "de grootste winst ergens anders: in de stilstand vóór de partij (tabblad Klant)."),
                unsafe_allow_html=True)
    with st.expander("Per station: wachten nu en met de maatregelen (werk-uren)"):
        tabel(pd.DataFrame([{
            "Station": a["station"], "Bewerken (u)": round(a["bewerken"], 2),
            "Spreiding nu": round(a["spreiding"], 2), "Wachten nu (u)": round(a["wachten"], 2),
            "Spreiding nieuw": round(b["spreiding"], 2), "Wachten nieuw (u)": round(b["wachten"], 2)}
            for a, b in zip(d0["stations"], d4["stations"])]))

# ------------------------------------------------------------------ klant
with t_klant:
    intro("Welke vraag: hoe krijgt de klant zijn tafels sneller? De echte winst zit niet in de ketel, "
          "maar in de tijd dat een order stilligt voordat de partij start.")
    with st.container(border=True):
        st.markdown("**Maatregelen voor de klant** (staan aan in ons advies)")
        c1, c2 = st.columns(2)
        k_vooruit = c1.toggle("Vooruitwerken op A-artikelen", key="k_vooruit",
                              help="In rustige maanden A-artikelen op voorraad maken, zodat een order uit voorraad gaat "
                                   "in plaats van op een partij te wachten.")
        k_aandeel = c1.slider("Deel van de wachtende A-orders dat dan uit voorraad kan (%)", 0, 100, step=5,
                              key="k_aandeel", disabled=not k_vooruit,
                              help="Aanname. Vooruitwerken vangt niet elke piek op. 75% = driekwart van de A-orders "
                                   "die nu wachten, gaat straks uit voorraad.")
        k_direct = c2.toggle("Een tekort direct inplannen", key="k_direct",
                             help="Kan een order niet uit voorraad? Dan zet de planner de partij voor dat artikel "
                                  "meteen vooraan en wacht hij niet op de volgende planronde.")
        k_plan = c2.select_slider("Tijd van order tot start partij als je direct inplant (dagen)",
                                  [0.0, 0.5, 1.0, 1.5, 2.0], key="k_plan", disabled=not k_direct,
                                  format_func=lambda v: nl(v, 1))
        with st.expander("Welke artikelen zijn A? (ABC op omzet, laatste 12 maanden, samen 80%)"):
            a_codes = st.multiselect("A-artikelen", sorted({o["code"] for o in data.orders} | set(A_STD)),
                                     key="k_a", help="Standaard uit de verkoopdata van week 4. Pas aan als jullie "
                                                     "ABC-analyse andere artikelen als A heeft.")
    ku = klant_uitkomst()
    rij, lt_vr, extra_d, wacht = ku["rij"], ku["lt_vr"], ku["extra_d"], ku["wacht"]
    gem = lambda xs: sum(xs) / len(xs) if xs else 0.0
    nu_ok = sum(o["op_tijd"] for o in rij)
    nieuw_ok = round(sum(o["op_tijd_nieuw"] for o in rij))
    lt_w_nu, lt_w_n = gem([o["lt_nu"] for o in wacht]), gem([o["lt_nieuw"] for o in wacht])
    lt_a_nu, lt_a_n = gem([o["lt_nu"] for o in rij]), gem([o["lt_nieuw"] for o in rij])
    stil_nu = gem([o["stil"] for o in wacht])
    n_a = sum(o["a"] for o in wacht)
    sneller = sum(1 for o in wacht if o["lt_nieuw"] < o["lt_nu"] - 0.5)
    st.subheader(f"Een order die op een partij wacht: {nl(lt_w_nu, 1)} → {nl(lt_w_n, 1)} dagen")
    st.markdown('<div class="kpis">' + "".join([
        kpi("Levertijd wachtende order", f"{nl(lt_w_n, 1)} d", f"{nl(lt_w_nu, 1)} d", round(lt_w_n - lt_w_nu, 1),
            eenheid=" d"),
        kpi("Waarvan stilstand vóór de partij", f"{nl(gem([o['stil_nieuw'] for o in wacht]), 1)} d",
            f"{nl(stil_nu, 1)} d", round(gem([o['stil_nieuw'] for o in wacht]) - stil_nu, 1), eenheid=" d"),
        kpi("Levertijd alle orders", f"{nl(lt_a_n, 1)} d", f"{nl(lt_a_nu, 1)} d", round(lt_a_n - lt_a_nu, 1),
            eenheid=" d"),
        kpi("Orders op tijd", f"{nieuw_ok} / {len(rij)}", f"{nu_ok}", nieuw_ok - nu_ok, lager_is_beter=False),
        kpi("Orders sneller geleverd", f"{sneller}", f"van de {len(wacht)} die wachten", None, voor=""),
    ]) + "</div>", unsafe_allow_html=True)

    def _opbouw(nieuw):
        if not nieuw:
            return {"stil": stil_nu, "rest": lt_w_nu - stil_nu}
        vr = gem([(k_aandeel / 100 if (k_vooruit and o["a"]) else 0.0) * lt_vr for o in wacht])
        st_ = gem([o["stil_nieuw"] for o in wacht])
        return {"stil": st_, "voorraad": vr, "rest": lt_w_n - st_ - vr}
    toon(fg.fig_klant(_opbouw(False), _opbouw(True),
                      f"Waar zit de tijd van een order die op een partij wacht? ({len(wacht)} orders, sep-okt 2026)"))
    onder("Een partij zelf is ongeveer een week onderweg. Wat daarvóór zit (oranje), is tijd dat de order stilligt "
          f"tot de partij start. Een order uit voorraad duurt gemiddeld **{nl(lt_vr, 1)} dagen** (data sep-okt). "
          "De ketelregel telt mee: "
          f"{nl(extra_d, 2)} kalenderdag extra wachten voor de ketel per wachtende order.")

    c1, c2 = st.columns(2)
    c1.markdown(kaart("1 · Vooruitwerken op A-artikelen",
                      f"{n_a} van de {len(wacht)} wachtende orders zijn A-artikelen ({', '.join(a_codes) or 'geen'}). "
                      f"Gaat {k_aandeel if k_vooruit else 0}% daarvan straks uit voorraad, dan krijgt die klant zijn "
                      f"tafel in ongeveer <b>{nl(lt_vr, 1)} dagen</b> in plaats van {nl(gem([o['lt_nu'] for o in wacht if o['a']]), 1)} dagen. "
                      "Dit haalt de meeste orders binnen de belofte van 7 dagen."), unsafe_allow_html=True)
    c2.markdown(kaart("2 · Een tekort direct inplannen (nieuw)",
                      f"Nu ligt een wachtende order gemiddeld <b>{nl(stil_nu, 1)} dagen</b> stil voordat zijn partij "
                      f"start (soms meer dan twee weken). Plant de planner de partij meteen vooraan, dan wordt dat "
                      f"hoogstens {nl(k_plan, 1)} dag. De levertijd daalt flink, maar een partij is zelf al een "
                      "week onderweg: alleen inplannen haalt de 7 dagen meestal nog niet. Samen met vooruitwerken wel."),
                unsafe_allow_html=True)
    st.markdown(kaart("Wat je erbij zegt",
                      "Dit is een schatting op de 97 klantorders van sep-okt 2026. Het deel A-orders dat uit voorraad "
                      "kan, is een aanname (schuif hierboven). Bij direct inplannen rekenen we niet mee dat een partij "
                      "die naar voren gaat, een andere partij naar achteren duwt: met de ketelploeg in de drukste maand "
                      f"op {piek['rho_ploeg']:.0%} "
                      "kan dat alleen als de planner de rest strak verdeelt. De vrachtwagen rijdt een vast schema: de "
                      "tijd van klaar tot geleverd laten we zoals in de data."), unsafe_allow_html=True)
    with st.expander(f"Alle {len(wacht)} orders die op een partij wachten"):
        tabel(pd.DataFrame([{
            "Order": o["nr"], "Product": o["code"], "A?": "ja" if o["a"] else "", "Aantal": o["aantal"],
            "Besteld": o["besteld"].strftime("%d-%m"), "Partij": o["partij"] or "–",
            "Stilstand (d)": round(o["stil"], 1), "Partij + naar klant (d)": round(o["lt_nu"] - o["stil"], 1),
            "Levertijd nu (d)": round(o["lt_nu"], 1), "Levertijd nieuw (d)": round(o["lt_nieuw"], 1),
            "Op tijd nu": "ja" if o["op_tijd"] else "nee",
            "Kans op tijd nieuw": f"{o['op_tijd_nieuw']:.0%}"} for o in
            sorted(wacht, key=lambda o: -o["stil"])]))
        onder("Stilstand = van order binnen tot de start van de partij die deze order levert (eerste partij van "
              "hetzelfde artikel die klaar is als de order uit voorraad gaat). 0 = de partij liep al.")

# ------------------------------------------------------------------ optimaliseren
with t_opt:
    intro("Welke vraag: welke startregel kost de minste ladingen binnen een grens voor het wachten?")
    st.subheader("Welke startregel kost de minste ladingen, zonder dat het wachten uit de hand loopt?")
    a, b = st.columns(2)
    lim = a.select_slider("Gemiddeld wachten mag hoogstens (werk-uren)", [x / 2 for x in range(6, 25)], 6.0,
                          format_func=lambda v: nl(v, 1))
    min_o = b.slider("Minimum tafels (harde voorwaarde)", 1, 6, 3)
    beste, rooster = optimaliseer(data, groei, lim, vak, min_o, (7.0, 11.0))
    if beste:
        st.success(f"Beste regel bij groei {groei:.0%}: start bij **{beste['doel']} tafels**, of als de oudste "
                   f"partij **{beste['max_wacht']} werk-uur** wacht. Dat geeft **{beste['ladingen']} ladingen** "
                   f"(nu {k_nu['ladingen']}), vulgraad {beste['vulgraad']:.0%}, gemiddeld "
                   f"{nl(beste['wachten_gem'], 1)} werk-uur wachten, Rij ketel hoogstens {beste['m2_max']:.0f} m².")
    else:
        st.error("Geen enkele regel haalt deze grens. Maak de grens ruimer.")
    toon(fg.fig_optimalisatie(rooster, beste))
    onder("Vet = haalt alle eisen (gemiddeld wachten, vak, niets blijft liggen). Lichtgrijs = haalt ze niet. "
               "Oranje kader = beste regel. Startmomenten 07:00 en 11:00, geen overwerkladingen.")

# ------------------------------------------------------------------ groei
with t_groei:
    intro("Welke vraag: houdt de regel stand als de vraag groeit, en hoe zeker is dat?")
    st.subheader("Bij groei houdt de nieuwe regel de ketel langer uit de rij")
    rijen = []
    for g in [0, .1, .2, .3, .4, .5]:
        a1 = run(data, replace(nu_sc, groei=g)).kpi(sim_maand)
        b1 = run(data, replace(sc, groei=g)).kpi(sim_maand)
        rijen.append({"groei": g, "nu_ladingen": a1["ladingen"], "sc_ladingen": b1["ladingen"],
                      "nu_wachten": a1["wachten_gem"], "sc_wachten": b1["wachten_gem"],
                      "nu_m2": a1["m2_max"], "sc_m2": b1["m2_max"],
                      "nu_vul": a1["vulgraad"], "sc_vul": b1["vulgraad"]})
    toon(fg.fig_groei(rijen))
    tabel(pd.DataFrame([{
        "Groei": f"{r['groei']:.0%}", "Ladingen nu": r["nu_ladingen"], "Ladingen scenario": r["sc_ladingen"],
        "Vulgraad nu": f"{r['nu_vul']:.0%}", "Vulgraad scenario": f"{r['sc_vul']:.0%}",
        "Wachten nu (werk-u)": round(r["nu_wachten"], 1), "Wachten scenario (werk-u)": round(r["sc_wachten"], 1),
        "Rij max nu (m²)": r["nu_m2"], "Rij max scenario (m²)": r["sc_m2"]} for r in rijen]))
    st.markdown('<div class="sectie">Hoe zeker is dit? Tien keer gesimuleerd per groeistap</div>',
                unsafe_allow_html=True)
    bb = bandbreedte_cached(data, astuple(replace(sc, groei=0)), astuple(replace(nu_sc, groei=0)), sim_maand)
    a, b, c = st.columns(3)
    toon(fg.fig_bandbreedte(bb, "ladingen", "ladingen", f"Ladingen {periode}"), plek=a)
    toon(fg.fig_bandbreedte(bb, "wachten", "werk-uur", "Gem. wachten"), plek=b)
    toon(fg.fig_bandbreedte(bb, "m2", "m²", "Rij ketel, drukste avond"), plek=c)
    onder("Bij groei worden er willekeurig extra partijen bijgemaakt. Elke groeistap is 10 keer gesimuleerd "
               "met een andere loting: de lijn is het gemiddelde, het vlak de laagste tot hoogste uitkomst. "
               "Overlappen de vlakken niet, dan is het verschil geen toeval.")

# ------------------------------------------------------------------ gevoeligheid
with t_gev:
    intro("Welke vraag: welke aanname bepaalt de uitkomst het meest?")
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
         lambda f: f"{nl(sc.max_wacht * f, 1)} u"),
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
    toon(fg.fig_tornado(var, basis_w, uitkomst, titel=""))
    top = max(var, key=lambda r: abs(r[2] - r[1]))
    onder(f"Bovenaan staat de aanname met de meeste invloed: **{top[0]}**. Groen = de uitkomst wordt lager, "
               "oranje = hoger. Groei is ±10 procentpunt. Ziekte: 80% en 120% van de ziekte-uren uit blad Beschikbaar.")

# ------------------------------------------------------------------ klopt het
with t_klopt:
    intro("Welke vraag: kunnen we de simulatie vertrouwen? Ze wordt naast de echte data gelegd.")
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
    toon(fg.fig_validatie(val, titel=""))
    onder("Scenario 0 (de huidige werkwijze nagebootst) naast ketelladingen.csv, de eventlog en de vloerdata. "
               "De drukste avond wijkt het meest af (21 tegen 24 m²): de simulatie telt alleen partijen die al "
               "klaar zijn voor de ketel, de vloer ook pallets die er net worden neergezet.")
    if data.klopt_het:
        st.markdown('<div class="sectie">En de Excel-twin zelf?</div>', unsafe_allow_html=True)
        toon(fg.fig_klopt_stations(data.klopt_het, titel=""))
        onder("Uit blad KloptHet: de wachtrij-formule tegenover de eventlog. Bij de ketel zat de formule er "
                   "13,1 tegen 4,7 werk-uur naast, omdat de ketel per lading werkt. Daarom rekent dit dashboard de "
                   "ketel lading voor lading na in plaats van met de formule.")

# ------------------------------------------------------------------ uitleg
with t_uitleg:
    intro("Hoe het dashboard rekent, en welke aannames erin zitten.")
    echt = data.echte_ladingen
    k0 = run(data, km.PRESETS["0 · Zoals nu"]).kpi()
    st.markdown(f"""
### Hoe rekent dit dashboard?

**1. Simulatie van de ketel (sep-okt 2026).** Elke partij komt bij de ketel aan op het moment dat
de CNC-frees klaar was (eventlog). Op elk startmoment (07:00, 11:00, eventueel 15:00) kijkt de
ketel-voorman per houtsoort hoeveel tafels er wachten, en past de **startregel** toe:

1. Minder dan het **minimum** (standaard 3 tafels van één houtsoort)? Dan nooit starten.
2. Heeft een houtsoort de **doelvulling**? Dan starten met de houtsoort met de meeste tafels.
0. **Vangnet** (gaat voor de andere regels): wacht de oudste partij van een houtsoort langer dan de
   **noodgrens** (standaard 24 werk-uur = 3 werkdagen) én liggen er minstens 3 tafels? Dan gaat die houtsoort
   als eerste, ook als een andere houtsoort voller is. Het minimum van 3 tafels geldt dus altijd.
3. Anders: wacht de oudste partij langer dan **max wachten**? Dan toch starten.
4. De lading wordt gevuld met de oudste partijen eerst, tot 24 tafels. Partijen worden niet gesplitst.
   Een lading duurt 4 uur, de ketel is daarna weer vrij.

**2. Klopt de simulatie?** Scenario 0 bootst de huidige regel na: starten bij 12 tafels, of als de
oudste 4 werk-uur wacht. Dat geeft **{k0['ladingen']} ladingen**
tegen **{len(echt)}** in ketelladingen.csv, een vulgraad van
**{k0['vulgraad']:.0%}** (data: {sum(e[2] for e in echt) / len(echt) / 24:.0%})
en **{nl(k0['wachten_gem'], 1)} werk-uur** wachten (eventlog, zelfde
rekenwijze: 4,0). Rij ketel komt uit op hoogstens {k0['m2_max']:.0f} m²
(vloer einde dag: 24 m²).

**3. Groei.** Bij groei worden er extra partijen bijgemaakt: een kopie van een bestaande partij
(zelfde houtsoort en grootte), 1 of 2 werkdagen verschoven.

**4. Jaarkaart.** Per maand uit blad Twin: tafels × (1 + groei). Ladingen = tafels ÷ (24 × vulgraad
van het scenario). ρ ketel = ladingen × 4 uur ÷ (werkdagen × 2 × 4 uur). ρ ploeg = tafels × 55 min ÷
beschikbare uren (blad Beschikbaar) plus de knoppen voor mensen.

### Wat staat waar?
- **Advies**: de conclusie in één scherm. **Ploeg ontlasten**: wat elke maatregel voor de ploeg scheelt.
- **Hele fabriek**: de getallen uit week 4 (teak, afkeur, ST-NO, BT-EI) en wat ze met de ketel te maken hebben. **Scenario's** en **A tegenover B**: startregels vergelijken.
- **Ketel per dag**: elke lading, en dag voor dag afspelen hoe Rij ketel volloopt.
- **Jaarkaart en kosten**: bezetting per maand en het beslismoment overwerk of extra operator.
- **Doorlooptijd**: hoe een partij in de piek sneller door de fabriek gaat: gelijkmatig vrijgeven, startregel scherper in de piek, vooruitwerken bijzettafels.
- **Klant**: waar de levertijd van een order zit (stilstand vóór de partij) en wat vooruitwerken op A-artikelen en direct inplannen opleveren.
- **Groei**: groei met een bandbreedte (10 simulaties per stap). **Gevoeligheid**: welke aanname het meest uitmaakt.
- **Optimaliseren**: de beste startregel binnen een grens voor het wachten. **Klopt het?**: simulatie tegenover de data.
- **Presentatiemodus** (zijbalk): het advies in 5 dia's. **Excel-knop** (zijbalk): alle resultaten downloaden.

### Beperkingen en vervolg
- **Gericht op de ketel.** Het dashboard kijkt vooral naar de ketel, omdat daar het werk zich ophoopt. Het echte
  knelpunt is de **ketelploeg** (november 116% van de beschikbare uren). De startregel bespaart energie en
  ketel-uren, maar geen mensuren; daarvoor zijn de maatregelen op 'Ploeg ontlasten'.
- **Er zijn waarschijnlijk nog betere oplossingen.** Bijvoorbeeld de droogkamer-route (minuten eerst meten) of de
  planning van de hele fabriek op ABC (week 4). De basis staat; de rest is vervolgwerk.
- **Vangnet, met behoud van het minimum.** Na 24 werk-uur gaat een houtsoort voor, maar alleen met minstens 3
  tafels. Zo verdringt een volle houtsoort een oudere nooit eindeloos. Wat overblijft: 1 of 2 tafels van een
  houtsoort wachten tot er een derde bij komt. In sep-okt duurde dat hoogstens 24 werk-uur (3 werkdagen), maar
  een harde grens is er niet. Vervolg: planning maakt bij zo'n kleine partij er tafels van dezelfde houtsoort bij
  (bijvoorbeeld bijzettafels voor de voorraad), zodat het minimum wordt gehaald.

### Aannames
- Energie: € 65 per lading (ketelladingen.csv), vol of niet.
- Ploeg: 55 minuten per tafel (bewerkingstijden.csv, L2). In de productiedata van L2 is het vaste deel
  per dag 0,3 uur: de ploeg werkt per tafel, niet per lading.
- Overwerktoeslag en het maximum aan overwerk per maand zijn aannames (knoppen). Werkgeverslasten 30%.
- Klant: stilstand = order binnen tot start van de partij die hem levert (eventlog). Vooruitwerken: een deel van de wachtende A-orders gaat uit voorraad (aanname). Direct inplannen: stilstand hoogstens de plantijd; capaciteit niet meegenomen.
- Op de eerste dagen van september staan partijen die al voor 1 september klaarlagen; die komen binnen
  op hun echte starttijd.
- Partijen die eind oktober nog wachten, tellen niet mee in het wachten (rand van de periode).
""")

# ------------------------------------------------------------------ voetregel op elke pagina
for _t in t_hoofd:
    with _t:
        st.markdown(f'<div class="voet">Tafelfabriek · groep 11 (Koen Gutter, Justin Smit, Ryan de Jong) · '
                    f'ketel-dashboard versie 4 · bronnen: Groep11_Twin_Tafelfabriek.xlsx (eventlog sep-okt 2026, '
                    f'{len(data.partijen)} partijen, {len(data.echte_ladingen)} ketelladingen; twin nov 2025-okt 2026)'
                    + (" en het directiedashboard van week 4" if data.wk4 else "") + '</div>',
                    unsafe_allow_html=True)
