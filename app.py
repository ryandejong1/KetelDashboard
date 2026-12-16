"""
Ketel-dashboard Tafelfabriek · groep 11 · week 6 (versie 1)

Starten:
    pip install streamlit pandas openpyxl matplotlib
    streamlit run app.py

Het Excel-bestand Groep11_Twin_Tafelfabriek.xlsx moet in dezelfde map staan
(of geef het pad op in de zijbalk).
"""
from __future__ import annotations

import os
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


def kpi(label, waarde, was, delta, lager_is_beter=True, eenheid=""):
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
st.sidebar.caption("Kies een scenario of zet 'Eigen instelling' en draai zelf aan de startregel.")
with st.sidebar.expander("Databestand", expanded=False):
    pad = st.text_input("Excel-twin", STANDAARD_PAD)
if not os.path.exists(pad):
    st.error(f"Bestand niet gevonden: {pad}. Zet Groep11_Twin_Tafelfabriek.xlsx naast app.py "
             "of vul het pad in de zijbalk in.")
    st.stop()
data = laad(pad)

keuze = st.sidebar.selectbox("Scenario", list(km.PRESETS) + ["Eigen instelling"], index=2)
basis = km.PRESETS.get(keuze, km.PRESETS["2 · Min 3 + balans (17 tafels / 8 u)"])
eigen = keuze == "Eigen instelling"
groei = st.sidebar.slider("Groei van de vraag (%)", 0, 50, 0, step=5) / 100
MAANDEN = [m["maand"] for m in data.maanden]
MAAND_LABEL = {m: f"{km.MAANDNAAM[m.month]} {m.year}" for m in MAANDEN}
maand_keuze = st.sidebar.selectbox(
    "Maand", ["Hele jaar"] + MAANDEN, index=0,
    format_func=lambda m: m if isinstance(m, str) else MAAND_LABEL[m],
    help="Sep en okt 2026: de simulatie per lading. Andere maanden: de twin per maand "
         "(de simulatiecijfers blijven dan sep-okt).")

with st.sidebar.expander("1 · Startregel van de ketel", expanded=eigen):
    min_t = st.slider("Minimum tafels van één houtsoort (harde voorwaarde)", 1, 12,
                      basis.min_tafels, disabled=not eigen)
    doel_t = st.slider("Doelvulling: meteen starten vanaf … tafels", 1, 24,
                       basis.doel_tafels, disabled=not eigen)
    max_w = st.slider("…of als de oudste partij … werk-uren wacht (0 = nooit)", 0, 40,
                      int(basis.max_wacht), disabled=not eigen)
    tijden = st.multiselect("Startmomenten binnen de dienst", ["07:00", "11:00"],
                            [f"{int(t):02d}:00" for t in basis.starttijden], disabled=not eigen)
    overwerk = st.checkbox("Overwerklading om 15:00 toestaan", bool(basis.overwerk_start),
                           disabled=not eigen)
    ow_drempel = st.slider("…alleen als er minstens … tafels wachten", 3, 24,
                           basis.overwerk_alleen_bij, disabled=not (eigen and overwerk))

with st.sidebar.expander("2 · Ketelploeg (mensen)", expanded=False):
    extra_fte = st.slider("Extra operator (fte)", 0.0, 1.0, 0.0, step=0.2)
    inval = st.slider("Invaller opgeleid voor de ketel (uur/maand)", 0, 80, 0, step=8)
    overwerk_u = st.slider("Overwerk ketelploeg (uur/maand)", 0, 80, 0, step=8)

with st.sidebar.expander("3 · Kosten en ruimte", expanded=False):
    toeslag = st.slider("Overwerktoeslag (aanname)", 0, 100, 50, step=25) / 100
    vak = st.number_input("Vak Rij ketel (m²)", 20, 200, int(km.VAK_RIJ_KETEL), step=10)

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

t_adv, t_vgl, t_dag, t_jaar, t_opt, t_groei, t_uitleg = st.tabs(
    ["Advies", "Scenario's", "Ketel per dag", "Jaarkaart", "Optimaliseren", "Groei", "Uitleg"])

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

# ------------------------------------------------------------------ per dag
with t_dag:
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
    st.caption(f"Uurloon operator ketel (MW06, € {data.salaris_operator:.0f}/maand) incl. 30% werkgeverslasten: "
               f"€ {uurloon:.2f}; met overwerktoeslag {toeslag:.0%}: € {kosten_ow_uur:.2f}. "
               "Fte-kosten: bruto maandsalaris × 12,96 × 1,3 (hoorcollege week 5).")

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

### Aannames
- Energie: € 65 per lading (ketelladingen.csv), vol of niet.
- Ploeg: 55 minuten per tafel (bewerkingstijden.csv, L2). In de productiedata van L2 is het vaste deel
  per dag 0,3 uur: de ploeg werkt per tafel, niet per lading.
- Overwerktoeslag is een aanname (knop). Werkgeverslasten 30%.
- Op de eerste dagen van september staan partijen die al voor 1 september klaarlagen; die komen binnen
  op hun echte starttijd.
- Partijen die eind oktober nog wachten, tellen niet mee in het wachten (rand van de periode).
""")
