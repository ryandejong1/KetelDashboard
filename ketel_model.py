"""
Rekenmodel ketel - Tafelfabriek groep 11 (week 6, versie 1)

Twee delen:
1. simuleer_ketel(): speelt de echte aankomsten van sep-okt 2026 (eventlog) na
   met een startregel voor de ketel. Zo zie je per scenario hoeveel ladingen,
   hoe vol, hoe lang wachten en hoeveel m2 in Rij ketel.
2. jaar_twin(): de twin uit Excel (per maand) voor de ketel en de ketelploeg,
   met de vulgraad uit de simulatie en de knoppen voor mensen.

Alle getallen komen uit Groep11_Twin_Tafelfabriek.xlsx (tabbladen D_..., Twin,
Beschikbaar, Parameters). Niets is met de hand overgetypt.
"""
from __future__ import annotations

import json
import math
import os
import random
from dataclasses import dataclass, field, asdict
from datetime import datetime, date, time, timedelta

import openpyxl

# ---------------------------------------------------------------- vaste getallen
CAP_TAFELS = 24            # ketelladingen.csv: Capaciteit_tafels
UREN_PER_LADING = 4.0      # ketelladingen.csv: Einde - Start
ENERGIE_PER_LADING = 65.0  # ketelladingen.csv: Energie_eur
MIN_PLOEG_PER_TAFEL = 55   # bewerkingstijden.csv: L2, alle productgroepen 55 min
DIENST_START = 7.0         # rooster L2 07:00-15:30, pauze 12:00-12:30
DIENST_EIND = 15.5
PAUZE = (12.0, 12.5)
TAFELS_PER_PALLET = {"BT": 8, "ST": 4, "SA": 4, "ET": 2}
M2_PER_PALLET = {"BT": 1, "ST": 1, "SA": 1, "ET": 2}
VAK_RIJ_KETEL = 80.0       # onze plattegrond, opzet 3
HOUTSOORT = {"EI": "Eiken", "NO": "Noten", "TE": "Teak"}
MAANDNAAM = {1: "jan", 2: "feb", 3: "mrt", 4: "apr", 5: "mei", 6: "jun",
             7: "jul", 8: "aug", 9: "sep", 10: "okt", 11: "nov", 12: "dec"}


# ---------------------------------------------------------------- data inlezen
@dataclass
class Partij:
    nr: str
    hout: str           # EI / NO / TE
    groep: str          # BT / ST / SA / ET
    tafels: int
    aankomst: datetime  # einde CNC-frees = klaar voor de ketel
    m2: float


@dataclass
class Data:
    partijen: list
    feestdagen: set
    echte_ladingen: list      # (start, houtsoort, tafels, partijen)
    maanden: list             # per maand: dict met twin-getallen ketel en ploeg
    salaris_operator: float   # bruto maandsalaris operator ketel (MW06)
    echte_start: dict = field(default_factory=dict)   # partij -> echte ketelstart (eventlog)
    vloer_ketel: list = field(default_factory=list)   # (datum, m2) Rij ketel einde dag (D_Vloer)
    orders: list = field(default_factory=list)        # klantorders sep-okt (D_Klantorders)
    klopt_het: list = field(default_factory=list)     # blad KloptHet deel A (twin vs eventlog per station)
    wk4: dict = field(default_factory=dict)           # data van het directiedashboard (opdracht 4)
    partij_tijden: list = field(default_factory=list)  # alle partijen: code, start eerste stap, einde laatste stap
    twin_stations: dict = field(default_factory=dict)  # (jaar, maand) -> station -> rho, L, M, N, K (Twin-blad)
    procestijd_u: float = 66.0                        # lijm + droogkamer + droogvak (klokuren, zonder mensen)
    klaar_uur: dict = field(default_factory=dict)      # station -> uren waarop partijen klaar komen (eventlog)


def _rows(wb, naam):
    ws = wb[naam]
    rows = list(ws.iter_rows(values_only=True))
    return rows[0], rows[1:]


def lees_data(pad: str) -> Data:
    wb = openpyxl.load_workbook(pad, data_only=True, read_only=True)

    # feestdagen (Parameters)
    feest = set()
    for r in wb["Parameters"].iter_rows(values_only=True):
        if r and isinstance(r[0], datetime) and r[1] and "Rooster" in str(r[1]) or \
           (r and isinstance(r[0], datetime) and r[1] is None and r[2] is None):
            feest.add(r[0].date())

    # partijen bij de ketel (eventlog, alleen geldige regels)
    h, rows = _rows(wb, "D_Eventlog")
    I = {c: i for i, c in enumerate(h)}
    per = {}
    for r in rows:
        if r[I["Soort"]] != "Partij" or r[I["Geldig?"]] != 1:
            continue
        per.setdefault(r[I["Ordernr"]], {})[r[I["Stap (schoon)"]]] = r
    partij_tijden = sorted(
        ({"nr": nr, "code": next(iter(st_.values()))[I["StockCode"]],
          "start": min(x[I["Start"]] for x in st_.values()), "einde": max(x[I["Einde"]] for x in st_.values()),
          "compleet": "Afkortzaag" in st_ and "Meetbank" in st_}
         for nr, st_ in per.items()), key=lambda p: p["einde"])
    klaar_uur = {"Afwerking": [], "Meetbank": []}
    for st_ in per.values():
        for stat, vorige in (("Afwerking", "Droogkamer"), ("Meetbank", "Droogvak lak")):
            if stat in st_ and vorige in st_:
                e = st_[vorige][I["Einde"]]
                klaar_uur[stat].append(e.hour + e.minute / 60)
    partijen = []
    echte_start = {}
    for nr, stappen in per.items():
        if "Ketel" not in stappen:
            continue
        k = stappen["Ketel"]
        echte_start[nr] = k[I["Start"]]
        code = k[I["StockCode"]]
        groep, hout = code[:2], code[-2:]
        n = int(k[I["Aantal_in"]])
        cnc = stappen.get("CNC-frees")
        # partijen die al voor 1 sep klaarlagen: aankomst = hun echte ketelstart
        aank = cnc[I["Einde"]] if cnc else k[I["Start"]]
        pallets = math.ceil(n / TAFELS_PER_PALLET[groep])
        partijen.append(Partij(nr, hout, groep, n, aank, pallets * M2_PER_PALLET[groep]))
    partijen.sort(key=lambda p: p.aankomst)

    # echte ladingen (D_Ketel)
    h, rows = _rows(wb, "D_Ketel")
    I = {c: i for i, c in enumerate(h)}
    echt = [(r[I["Start"]], r[I["Houtsoort"]], r[I["Tafels"]], r[I["Partijen"]])
            for r in rows if r[0]]

    # twin per maand: ketel (lading) en ketelploeg (mensen)
    h, rows = _rows(wb, "Twin")
    maanden = {}
    twin_st = {}
    for r in rows:
        if not isinstance(r[0], datetime):
            continue
        if isinstance(r[11], (int, float)):
            twin_st.setdefault((r[0].year, r[0].month), {})[r[1]] = {
                "rho": float(r[8]), "L": float(r[11]), "M": float(r[12] or 1.0),
                "N": float(r[13]) if isinstance(r[13], (int, float)) else None, "K": float(r[10])}
        if r[1] == "Ketel":
            m = maanden.setdefault(r[0], {"maand": r[0]})
            m["tafels"] = r[4]
            m["ketel_beschikbaar"] = r[7]
        elif r[1] == "Ketelploeg (mensen)":
            m = maanden.setdefault(r[0], {"maand": r[0]})
            m["ploeg_beschikbaar"] = r[7]
    h, rows = _rows(wb, "Beschikbaar")
    for r in rows:
        if isinstance(r[0], datetime) and r[1] == "L2" and r[0] in maanden:
            maanden[r[0]].update(werkdagen=r[2], ziek=r[5], vakantie=r[6],
                                 gewerkt_logboek=r[9])

    vloer = []
    for r in wb["D_Vloer"].iter_rows(min_row=2, values_only=True):
        if r[1] == "Rij ketel" and isinstance(r[0], datetime):
            vloer.append((r[0].date(), float(r[2] or 0)))

    h, rows = _rows(wb, "D_Klantorders")
    I = {c: i for i, c in enumerate(h)}
    orders = [{"nr": r[I["Ordernr"]], "code": r[I["StockCode"]], "aantal": r[I["Aantal"]],
               "besteld": r[I["Besteld"]], "beloofd": r[I["Beloofd"]], "geleverd": r[I["Geleverd"]],
               "klaar": r[I["Uit_voorraad"]],
               "uit_voorraad": r[I["Direct uit voorraad?"]] == 1, "op_tijd": r[I["Op tijd?"]] == 1}
              for r in rows if r[0]]

    proces = 0.0
    for r in wb["Parameters"].iter_rows(min_row=14, max_row=16, values_only=True):
        if isinstance(r[1], (int, float)):
            proces += float(r[1])

    klopt = []
    for r in wb["KloptHet"].iter_rows(min_row=6, max_row=11, values_only=True):
        if r[1] and isinstance(r[4], (int, float)) and isinstance(r[7], (int, float)):
            klopt.append({"station": r[1], "twin": float(r[4]), "eventlog": float(r[7])})

    sal = 2755.0
    h, rows = _rows(wb, "D_Medewerkers")
    for r in rows:
        if r[0] == "MW06":
            sal = float(r[7])
    wk4 = {}
    wk4_pad = os.path.join(os.path.dirname(os.path.abspath(pad)), "fabriek_week4.json")
    if os.path.exists(wk4_pad):
        with open(wk4_pad, encoding="utf-8") as f:
            wk4 = json.load(f)
    return Data(partijen, feest, echt, [maanden[k] for k in sorted(maanden)], sal,
                echte_start, vloer, orders, klopt, wk4, partij_tijden, twin_st, proces or 66.0, klaar_uur)


# ---------------------------------------------------------------- werkuren
def is_werkdag(d: date, feest: set) -> bool:
    return d.weekday() < 5 and d not in feest


def _uren_op_dag(t: float) -> float:
    """werkuren van 07:00 tot klokuur t op een werkdag"""
    t = min(max(t, DIENST_START), DIENST_EIND)
    u = t - DIENST_START
    u -= max(0.0, min(t, PAUZE[1]) - PAUZE[0])
    return u


def werkuren(a: datetime, b: datetime, feest: set) -> float:
    """werkuren (binnen de dienst van L2) tussen a en b"""
    if b <= a:
        return 0.0
    tot = 0.0
    d = a.date()
    while d <= b.date():
        if is_werkdag(d, feest):
            s = a.hour + a.minute / 60 if d == a.date() else 0.0
            e = b.hour + b.minute / 60 if d == b.date() else 24.0
            tot += _uren_op_dag(e) - _uren_op_dag(s)
        d += timedelta(days=1)
    return tot


# ---------------------------------------------------------------- scenario
@dataclass
class Scenario:
    naam: str = "Eigen instelling"
    min_tafels: int = 3          # harde voorwaarde: minimaal zoveel tafels van één houtsoort
    doel_tafels: int = 3         # start meteen als een houtsoort dit aantal heeft
    max_wacht: float = 0.0       # werk-uren: oudste partij wacht langer -> starten (mits >= min)
    starttijden: tuple = (7.0, 11.0)        # binnen de dienst
    overwerk_start: tuple = (15.0,)          # extra start na de dienst (overwerk)
    overwerk_alleen_bij: int = 16            # overwerklading alleen als er zoveel tafels wachten
    groei: float = 0.0
    seed: int = 11
    nood_wacht: float = 24.0     # vangnet: oudste partij wacht zo lang (werk-uren) -> die houtsoort gaat
                                 # als eerste, mits het minimum er ligt (0 = uit). 24 werk-uur = 3 werkdagen
    piek_doel: int = -1          # in piekmaanden een andere doelvulling (-1 = zelfde als altijd)
    piek_max_wacht: float = -1.0  # in piekmaanden een andere max wachttijd (-1 = zelfde als altijd)
    piek_maanden: tuple = (6, 10, 11)

    def label(self):
        return self.naam


PRESETS = {
    # 0: nagebootste regel van nu. Geijkt op de data (53 ladingen, vulgraad 60%,
    #    4,0 werk-uur wachten, Rij ketel max 21-24 m2). Geen minimum.
    "0 · Zoals nu": Scenario(
        "0 · Zoals nu", min_tafels=1, doel_tafels=12, max_wacht=4,
        starttijden=(7.0, 11.0), overwerk_start=()),
    # 1: dezelfde regel, met de harde voorwaarde: minimaal 3 tafels van één houtsoort
    "1 · Minimum 3 tafels": Scenario(
        "1 · Minimum 3 tafels", min_tafels=3, doel_tafels=12, max_wacht=4,
        starttijden=(7.0, 11.0), overwerk_start=()),
    # 2: min 3 + voller laden, wachten begrensd op 8 werk-uur (1 werkdag)
    "2 · Min 3 + balans (17 tafels / 8 u)": Scenario(
        "2 · Min 3 + balans (17 tafels / 8 u)", min_tafels=3, doel_tafels=17,
        max_wacht=8, starttijden=(7.0, 11.0), overwerk_start=()),
    # 3: min 3 + zo vol mogelijk, wachten tot max 3 werkdagen
    "3 · Min 3 + zuinig (17 tafels / 24 u)": Scenario(
        "3 · Min 3 + zuinig (17 tafels / 24 u)", min_tafels=3, doel_tafels=17,
        max_wacht=24, starttijden=(7.0, 11.0), overwerk_start=()),
    # 4: min 3 + alleen nog om 07:00 laden (de 11:00-ronde vervalt)
    "4 · Min 3 + één ronde per dag (07:00)": Scenario(
        "4 · Min 3 + één ronde per dag (07:00)", min_tafels=3, doel_tafels=3,
        max_wacht=0, starttijden=(7.0,), overwerk_start=()),
}


@dataclass
class Uitkomst:
    scenario: Scenario
    ladingen: list = field(default_factory=list)   # dicts
    partijen: list = field(default_factory=list)   # dicts (wachten per partij)
    rij_per_dag: list = field(default_factory=list)  # (datum, m2 einde dag, tafels)
    niet_gestart: list = field(default_factory=list)

    # ---- kengetallen
    def kpi(self, maand: int | None = None):
        L = [l for l in self.ladingen if maand is None or l["start"].month == maand]
        P = [p for p in self.partijen if maand is None or p["start"].month == maand]
        R = [r for r in self.rij_per_dag if maand is None or r[0].month == maand]
        n = len(L)
        tafels = sum(l["tafels"] for l in L)
        w = [p["wachten"] for p in P]
        return {
            "ladingen": n,
            "tafels": tafels,
            "vulgraad": tafels / (n * CAP_TAFELS) if n else 0.0,
            "partijen_per_lading": len(P) / n if n else 0.0,
            "energie_eur": n * ENERGIE_PER_LADING,
            "ketel_uren": n * UREN_PER_LADING,
            "overwerk_ladingen": sum(1 for l in L if l["overwerk"]),
            "wachten_gem": sum(w) / len(w) if w else 0.0,
            "wachten_max": max(w) if w else 0.0,
            "wachten_p90": sorted(w)[int(0.9 * (len(w) - 1))] if w else 0.0,
            "m2_gem": sum(r[1] for r in R) / len(R) if R else 0.0,
            "m2_max": max((r[1] for r in R), default=0.0),
            "niet_gestart": len(self.niet_gestart),
        }


def _groei_partijen(partijen, groei, feest, seed):
    """Extra partijen bij groei: kopie van een willekeurige bestaande partij,
    1 tot 3 werkdagen verschoven. Zelfde houtsoort-mix en partijgrootte."""
    if groei <= 0:
        return list(partijen)
    rnd = random.Random(seed)
    extra = []
    aantal = groei * len(partijen)
    n = int(aantal) + (1 if rnd.random() < aantal - int(aantal) else 0)
    bron = list(partijen)
    for i in range(n):
        p = rnd.choice(bron)
        a = p.aankomst
        stap = rnd.choice([-2, -1, 1, 2])
        while True:
            a = a + timedelta(days=1 if stap > 0 else -1)
            if is_werkdag(a.date(), feest):
                stap += -1 if stap > 0 else 1
                if stap == 0:
                    break
        extra.append(Partij(f"{p.nr}+{i}", p.hout, p.groep, p.tafels, a, p.m2))
    return sorted(bron + extra, key=lambda p: p.aankomst)


def simuleer_ketel(data: Data, sc: Scenario,
                   begin: date = date(2026, 9, 1), eind: date = date(2026, 10, 31)) -> Uitkomst:
    feest = data.feestdagen
    partijen = _groei_partijen(data.partijen, sc.groei, feest, sc.seed)
    out = Uitkomst(sc)
    wacht = {h: [] for h in HOUTSOORT}   # rij per houtsoort (FIFO)
    i = 0
    vrij_om = datetime.combine(begin, time(0))
    momenten = [(t, False) for t in sc.starttijden] + [(t, True) for t in sc.overwerk_start]
    momenten.sort()

    def binnen(tot):
        nonlocal i
        while i < len(partijen) and partijen[i].aankomst <= tot:
            wacht[partijen[i].hout].append(partijen[i])
            i += 1

    d = begin
    while d <= eind:
        if is_werkdag(d, feest):
            for uur, overwerk in momenten:
                nu = datetime.combine(d, time(int(uur), int(round((uur % 1) * 60))))
                binnen(nu)
                if nu < vrij_om:
                    continue
                keuze = _kies(wacht, nu, sc, feest, overwerk)
                if keuze is None:
                    continue
                lading = _vul(wacht[keuze])
                for p in lading:
                    wacht[keuze].remove(p)
                    out.partijen.append({"nr": p.nr, "hout": p.hout, "tafels": p.tafels,
                                         "aankomst": p.aankomst, "start": nu,
                                         "wachten": werkuren(p.aankomst, nu, feest)})
                out.ladingen.append({"start": nu, "hout": keuze,
                                     "tafels": sum(p.tafels for p in lading),
                                     "partijen": len(lading), "overwerk": overwerk})
                vrij_om = nu + timedelta(hours=UREN_PER_LADING)
            # rij aan het eind van de dag (zoals vloer_einde_dag)
            binnen(datetime.combine(d, time(15, 30)))
            q = [p for h in wacht.values() for p in h]
            out.rij_per_dag.append((d, sum(p.m2 for p in q), sum(p.tafels for p in q),
                                    {h: sum(p.tafels for p in wacht[h]) for h in HOUTSOORT},
                                    [l for l in out.ladingen if l["start"].date() == d]))
        d += timedelta(days=1)
    out.niet_gestart = [p for h in wacht.values() for p in h]
    return out


def _kies(wacht, nu, sc: Scenario, feest, overwerk):
    kand, alle = [], []
    for h, q in wacht.items():
        if not q:
            continue
        t = sum(p.tafels for p in q)
        oudste = werkuren(min(p.aankomst for p in q), nu, feest)
        alle.append((h, t, oudste))
        if t >= sc.min_tafels:
            kand.append((h, t, oudste))
    # vangnet: een houtsoort waarvan de oudste partij te lang wacht, gaat als eerste mee,
    # maar alleen als het minimum (3 tafels) er ligt
    if not overwerk and sc.nood_wacht and sc.nood_wacht > 0:
        nood = [k for k in kand if k[2] >= sc.nood_wacht]
        if nood:                      # gaat voor alles: niemand wacht langer dan de grens
            return max(nood, key=lambda k: (k[2], k[1]))[0]
    if not kand:
        return None
    if overwerk:
        kand = [k for k in kand if k[1] >= sc.overwerk_alleen_bij]
        return max(kand, key=lambda k: (k[1], k[2]))[0] if kand else None
    piek = nu.month in sc.piek_maanden
    doel = sc.piek_doel if piek and sc.piek_doel >= 0 else sc.doel_tafels
    mw = sc.piek_max_wacht if piek and sc.piek_max_wacht >= 0 else sc.max_wacht
    vol = [k for k in kand if k[1] >= max(doel, sc.min_tafels)]
    if vol:
        return max(vol, key=lambda k: (k[1], k[2]))[0]
    lang = [k for k in kand if k[2] >= mw and mw > 0]
    if lang:
        return max(lang, key=lambda k: (k[2], k[1]))[0]
    return None


def _vul(q):
    """oudste partij eerst; daarna aanvullen tot 24 tafels (partijen worden niet gesplitst)"""
    lading, t = [], 0
    for p in sorted(q, key=lambda p: p.aankomst):
        if t + p.tafels <= CAP_TAFELS:
            lading.append(p)
            t += p.tafels
    return lading


# ---------------------------------------------------------------- jaar-twin
def _mk(d):
    return f"{d.year}-{d.month:02d}"


def maand_extra(data: Data, maand):
    """per maand uit de week 4-data: overproductie ST-NO en afkeur bij de ketel (tafels)"""
    w = data.wk4
    if not w:
        return {"stno_over": 0.0, "afkeur_l2": 0.0, "bt_gemaakt": 0.0}
    k = _mk(maand)
    gem = w.get("gemaakt", {}).get(k, {})
    vk = w.get("verkoop_q", {}).get(k, {})
    return {"stno_over": max(0.0, gem.get("ST-NO", 0) - vk.get("ST-NO", 0)),
            "afkeur_l2": float(sum(u["n"] for u in w.get("uitval", []) if u["m"] == k and u["L"] == "L2")),
            "bt_gemaakt": float(sum(v for sc, v in gem.items() if sc.startswith("BT")))}


def jaar_twin(data: Data, vulgraad: float, groei: float = 0.0,
              ladingen_per_dag: int = 2, extra_fte: float = 0.0,
              overwerk_uren: float = 0.0, inval_uren: float = 0.0,
              min_per_tafel: float = MIN_PLOEG_PER_TAFEL, energie: float = ENERGIE_PER_LADING,
              ziek_factor: float = 1.0, meetbank_uren: float = 0.0, droogkamer_min: float = 0.0,
              vooruit: float = 0.0, stno_stop: bool = False, afkeur_halveren: bool = False,
              piek_grens: float = 0.85, rustig_grens: float = 0.75):
    """Per maand de ketel (machine) en de ketelploeg (mensen), zoals blad Twin,
    maar met de vulgraad van het gekozen scenario en de knoppen voor mensen.

    Maatregelen om de ploeg te ontlasten:
    - inval_uren: invaller (nu op de zagerij) uren per maand op de ketel
    - meetbank_uren: medewerker van de meetbank (L4) helpt uren per maand op de ketel
    - droogkamer_min: minuten per tafel (in- en uitladen droogkamer) gaan naar afwerking (L3)
    - vooruit: tafels per piekmaand (bijzettafels) vooruitwerken in rustige maanden
    - stno_stop: geen ST-NO meer maken boven de verkoop (overproductie uit week 4)
    - afkeur_halveren: de helft minder afkeur bij de ketel (week 4: scheur en kleur)
    """
    basis = []
    for m in data.maanden:
        t = m["tafels"] * (1 + groei)
        ex = maand_extra(data, m["maand"])
        if stno_stop:
            t -= ex["stno_over"] * (1 + groei)
        if afkeur_halveren:
            t -= 0.5 * ex["afkeur_l2"] * (1 + groei)
        basis.append((m, t, ex))
    # vooruitwerken: piekmaanden (ploeg boven piek_grens) leveren 'vooruit' tafels in,
    # rustige maanden (onder rustig_grens) maken ze erbij, gelijk verdeeld
    min_t = min_per_tafel - droogkamer_min
    rho0 = [t * min_t / 60 / (m["ploeg_beschikbaar"] + inval_uren + meetbank_uren) for m, t, ex in basis]
    piek = [r > piek_grens for r in rho0]
    rustig = [r < rustig_grens for r in rho0]
    verschuif = [0.0] * len(basis)
    if vooruit > 0 and any(piek) and any(rustig):
        weg = [min(vooruit, ex["bt_gemaakt"] * (1 + groei)) if p else 0.0 for (m, t, ex), p in zip(basis, piek)]
        erbij = sum(weg) / sum(rustig)
        verschuif = [-w if p else (erbij if r else 0.0) for w, p, r in zip(weg, piek, rustig)]
    res = []
    for (m, t, ex), vs, p in zip(basis, verschuif, piek):
        tafels = t + vs
        ladingen = tafels / (CAP_TAFELS * vulgraad) if vulgraad > 0 else 0
        k_besch = m["werkdagen"] * ladingen_per_dag * UREN_PER_LADING
        ploeg_werk = tafels * min_t / 60
        ploeg_besch = (m["ploeg_beschikbaar"] + (1 - ziek_factor) * (m.get("ziek") or 0)
                       + extra_fte * 8 * m["werkdagen"]
                       + overwerk_uren + inval_uren + meetbank_uren)
        res.append({
            "maand": m["maand"],
            "label": f"{MAANDNAAM[m['maand'].month]} {str(m['maand'].year)[2:]}",
            "tafels": tafels,
            "tafels_delta": tafels - m["tafels"] * (1 + groei),
            "vooruit": vs,
            "piek": p,
            "naar_afwerking_u": tafels * droogkamer_min / 60,
            "ladingen": ladingen,
            "energie_eur": ladingen * energie,
            "rho_ketel": ladingen * UREN_PER_LADING / k_besch,
            "ploeg_werk": ploeg_werk,
            "ploeg_beschikbaar": ploeg_besch,
            "rho_ploeg": ploeg_werk / ploeg_besch,
            "ziek": m.get("ziek", 0),
        })
    return res


def stations_wk4(data: Data, maand, extra=None):
    """bezetting per station uit week 4 (arbeidsuren / beschikbaar), met verschuivingen:
    extra = {"L1": -inval, "L3": +uren droogkamer, "L4": -uren uitgeleend} (uren erbij of eraf)"""
    extra = extra or {}
    k = _mk(maand)
    uit = {}
    for s_ in data.wk4.get("stations", []):
        if s_["m"] != k:
            continue
        besch = s_["ingeroosterd"] - s_["ziek"] - s_["vakantie"] + s_["inval"]
        werk = s_["uren"]
        L = s_["L"]
        if L in ("L1", "L4"):
            besch += extra.get(L, 0.0)        # uren die weggaan naar de ketel
        if L == "L3":
            werk += extra.get(L, 0.0)         # extra werk van de droogkamer
        uit[L] = {"naam": s_["naam"], "werk": werk, "besch": besch, "rho": werk / besch if besch else None}
    return uit


def kosten_fte(salaris_maand: float, fte: float = 1.0) -> float:
    """hoorcollege week 5: bruto maandsalaris x 12,96 x 1,3"""
    return salaris_maand * 12.96 * 1.3 * fte


def optimaliseer(data: Data, groei: float = 0.0, max_gem_wacht: float = 8.0,
                 vak_m2: float = VAK_RIJ_KETEL, min_tafels: int = 3,
                 doelen=range(3, 25, 3), max_wachten=(0, 4, 8, 12, 16, 24),
                 starttijden=(7.0, 11.0)):
    """Zoek de startregel met de minste ladingen (= energie en ketel-uren)
    waarbij het gemiddelde wachten <= max_gem_wacht blijft, de rij in het vak
    past en er niets blijft liggen. Geen overwerk-ladingen."""
    rooster = []
    for doel in doelen:
        for mw in max_wachten:
            if doel <= min_tafels and mw > 0:
                continue
            sc = Scenario(f"doel {doel}, max {mw} u", min_tafels=min_tafels,
                          doel_tafels=max(doel, min_tafels), max_wacht=mw,
                          starttijden=starttijden, overwerk_start=(), groei=groei)
            k = simuleer_ketel(data, sc).kpi()
            ok = (k["wachten_gem"] <= max_gem_wacht and k["m2_max"] <= vak_m2
                  and k["niet_gestart"] <= 3)
            rooster.append({"doel": doel, "max_wacht": mw, **k, "ok": ok, "scenario": sc})
    goed = [r for r in rooster if r["ok"]]
    beste = min(goed, key=lambda r: (r["ladingen"], r["wachten_gem"])) if goed else None
    return beste, rooster


# ---------------------------------------------------------------- validatie
def valideer(data: Data, uit: "Uitkomst"):
    """Simulatie van 'zoals nu' naast de echte data (ketelladingen, eventlog, vloer)."""
    echt = data.echte_ladingen
    w = [werkuren(p.aankomst, data.echte_start[p.nr], data.feestdagen)
         for p in data.partijen if p.nr in data.echte_start]
    vl = [v for d, v in data.vloer_ketel if is_werkdag(d, data.feestdagen)]
    k = uit.kpi()
    rijen = [
        ("Ladingen sep-okt", len(echt), k["ladingen"], "{:.0f}"),
        ("Ladingen september", sum(1 for e in echt if e[0].month == 9), uit.kpi(9)["ladingen"], "{:.0f}"),
        ("Ladingen oktober", sum(1 for e in echt if e[0].month == 10), uit.kpi(10)["ladingen"], "{:.0f}"),
        ("Vulgraad", sum(e[2] for e in echt) / len(echt) / CAP_TAFELS, k["vulgraad"], "{:.0%}"),
        ("Partijen per lading", sum(e[3] for e in echt) / len(echt), k["partijen_per_lading"], "{:.2f}"),
        ("Gem. wachten voor de ketel (werk-u)", sum(w) / len(w), k["wachten_gem"], "{:.1f}"),
        ("Rij ketel gemiddeld (m²)", sum(vl) / len(vl), k["m2_gem"], "{:.1f}"),
        ("Rij ketel drukste avond (m²)", max(vl), k["m2_max"], "{:.0f}"),
    ]
    return [{"maat": m, "data": a, "simulatie": b, "fmt": f,
             "afwijking": (b - a) / a if a else 0.0} for m, a, b, f in rijen]


# ---------------------------------------------------------------- klant
def klant_effect(data: Data, uit_nu: "Uitkomst", uit_sc: "Uitkomst"):
    """Schatting: orders die op een partij wachten, schuiven op met het extra wachten
    voor de ketel (werk-uren -> kalenderdagen: 8 werkuur = 1 werkdag = 1,4 kalenderdag)."""
    extra_u = uit_sc.kpi()["wachten_gem"] - uit_nu.kpi()["wachten_gem"]
    extra_dagen = extra_u / 8 * 7 / 5
    res = []
    for o in data.orders:
        verschuif = 0.0 if o["uit_voorraad"] else extra_dagen
        nieuw = o["geleverd"] + timedelta(days=verschuif)
        marge = (o["beloofd"] + timedelta(days=1) - o["geleverd"]).total_seconds() / 86400
        res.append({**o, "verschuiving": verschuif,
                    "op_tijd_nieuw": nieuw < o["beloofd"] + timedelta(days=1),
                    "marge_dagen": marge})
    return extra_u, extra_dagen, res


def a_artikelen(data: Data, grens: float = 0.80):
    """ABC op omzet van de laatste 12 maanden (week 4): A = artikelen samen tot 80% van de omzet"""
    w = data.wk4 or {}
    oz = w.get("verkoop_omzet", {})
    if not oz:
        return ["BT-EI", "BT-NO", "ET-EI", "ET-NO", "ST-TE"]
    tot = {}
    for m in sorted(oz)[-12:]:
        for c, v in oz[m].items():
            tot[c] = tot.get(c, 0.0) + v
    som, cum, a = sum(tot.values()), 0.0, []
    for c, v in sorted(tot.items(), key=lambda x: -x[1]):
        cum += v
        if cum / som <= grens + 1e-9:
            a.append(c)
    return a


def _dagen(td):
    return td.total_seconds() / 86400


def klant_doorloop(data: Data, extra_ketel_dagen: float = 0.0, a_codes=(), aandeel_a: float = 0.0,
                   direct: bool = False, plantijd: float = 0.5):
    """Levertijd per klantorder (besteld -> geleverd, kalenderdagen), nu en met maatregelen.
    Een order die niet uit voorraad kan, wacht op de partij van dat artikel die als eerste klaar is.
    Die levertijd = stilstand (order binnen -> partij start) + partij onderweg + naar de klant.
    - extra_ketel_dagen: extra wachten voor de ketel door de startregel (alle wachtende orders)
    - vooruitwerken: aandeel_a van de wachtende A-orders gaat uit voorraad (levertijd = gemiddelde voorraad-order)
    - direct inplannen: de stilstand wordt hoogstens 'plantijd' dagen (de partij gaat meteen vooraan)
    Capaciteit is niet meegenomen: een partij die naar voren gaat, duwt een andere partij naar achteren."""
    voorraad_lt = [_dagen(o["geleverd"] - o["besteld"]) for o in data.orders if o["uit_voorraad"]]
    lt_vr = sum(voorraad_lt) / len(voorraad_lt) if voorraad_lt else 3.0
    res = []
    for o in data.orders:
        lt = _dagen(o["geleverd"] - o["besteld"])
        r = {**o, "a": o["code"] in a_codes, "lt_nu": lt, "stil": 0.0, "onderweg": 0.0, "naar_klant": lt,
             "partij": None}
        if o["uit_voorraad"]:
            r.update(lt_nieuw=lt, op_tijd_nieuw=float(o["op_tijd"]), stil_nieuw=0.0)
            res.append(r)
            continue
        kand = [p for p in getattr(data, "partij_tijden", []) if p["code"] == o["code"]
                and p["einde"] <= o["klaar"] + timedelta(hours=1)]
        p = kand[-1] if kand else None
        if p:
            stil = max(0.0, _dagen(p["start"] - o["besteld"]))
            onder = _dagen(p["einde"] - max(p["start"], o["besteld"]))
            r.update(partij=p["nr"], stil=stil, onderweg=onder, naar_klant=max(0.0, lt - stil - onder))
        stil_n = min(r["stil"], plantijd) if direct else r["stil"]
        lt_rest = lt - (r["stil"] - stil_n) + extra_ketel_dagen
        p_a = aandeel_a if r["a"] else 0.0
        lt_n = p_a * lt_vr + (1 - p_a) * lt_rest
        grens = _dagen(o["beloofd"] + timedelta(days=1) - o["besteld"])
        ok_n = p_a * 1.0 + (1 - p_a) * (1.0 if lt_rest < grens else 0.0)
        r.update(lt_nieuw=lt_n, op_tijd_nieuw=ok_n, stil_nieuw=(1 - p_a) * stil_n, lt_rest=lt_rest,
                 lt_voorraad=lt_vr)
        res.append(r)
    return res, lt_vr


def doorloop_partij(data: Data, maand, groei: float = 0.0, rho_ketel=None, last_factor: float = 1.0,
                    spreiding_doel=None, ketel_extra_u: float = 0.0):
    """Doorlooptijd van één partij in een maand met de twin-formule (blad Twin, kolommen N en P):
    per station wachten = spreiding x rho/(1-rho) x bewerkingstijd (ketel + het wachten op een volle lading),
    in dagen: (wachten + bewerken) / 8 werkuur + (lijm + droogkamer + droogvak) / 24.
    - rho_ketel: bezetting ketel (uit de jaar-twin); None = zoals in de Excel-twin
    - last_factor: tafels in deze maand t.o.v. zonder vooruitwerken (minder werk op alle stations)
    - spreiding_doel: gelijkmatig vrijgeven bij afwerking en meetbank (spreiding hoogstens dit getal)
    - ketel_extra_u: extra wachten voor de ketel door de startregel (werk-uren, uit de simulatie)"""
    rijen = (getattr(data, "twin_stations", {}) or {}).get((maand.year, maand.month), {})
    uit, totaal = [], 0.0
    for naam, r in rijen.items():
        L, M = r["L"], r["M"]
        if naam == "Afkortzaag":                         # eerste station: partij start hier, geen rij
            wacht = 0.0
        else:
            rho = r["rho"] * (1 + groei) * last_factor
            if naam == "Ketel" and rho_ketel is not None:
                rho = rho_ketel * last_factor
            if spreiding_doel is not None and naam in ("Afwerking", "Meetbank"):
                M = min(M, spreiding_doel)
            if rho >= 1:
                wacht = float("inf")
            else:
                wacht = M * rho / (1 - rho) * L
                if naam == "Ketel":
                    rho0 = r["rho"]
                    batch = (r["N"] or 0.0) - r["M"] * rho0 / (1 - rho0) * L   # wachten op een volle lading
                    wacht += batch / ((1 + groei) * last_factor) + ketel_extra_u
        uit.append({"station": naam, "wachten": wacht, "bewerken": L, "spreiding": M})
        totaal += wacht + L
    proces = getattr(data, "procestijd_u", 66.0)
    return {"stations": uit, "werkuren": totaal, "dagen": totaal / 8 + proces / 24, "proces_dagen": proces / 24}


def teak_mix(data: Data, aandeel_l04: float):
    """Teak bij L04 (British Hardwoods, gerecycled, GBP) en L05 (De Waal, EUR).
    Prijs = laatste maand (inkoop week 4), behoefte = jaarbehoefte uit de aanvraag (PL-TE).
    aandeel_l04: 0..1 van de planken bij L04. Geeft ook het huidige aandeel (laatste 12 maanden)."""
    w = data.wk4 or {}
    ink = [r for r in w.get("inkoop", []) if r["g"] == "PL-TE"]
    if not ink:
        return None
    maanden = sorted({r["m"] for r in ink})
    laatste = maanden[-1]

    def prijs(lev, m=laatste):
        rr = [r for r in ink if r["lev"] == lev and r["m"] == m]
        a = sum(r["aantal"] for r in rr)
        return sum(r["bedrag"] for r in rr) / a if a else None
    p4 = prijs("L04") or next((prijs("L04", m) for m in reversed(maanden) if prijs("L04", m)), None)
    p5 = prijs("L05")
    jaar = maanden[-12:]
    n4 = sum(r["aantal"] for r in ink if r["lev"] == "L04" and r["m"] in jaar)
    n5 = sum(r["aantal"] for r in ink if r["lev"] == "L05" and r["m"] in jaar)
    nu = n4 / (n4 + n5) if n4 + n5 else 0.0
    behoefte = next((a["Jaarbehoefte_planken"] for a in w.get("aanvraag", []) if a["GrondstofID"] == "PL-TE"),
                    n4 + n5)
    lev = {l["id"]: l for l in w.get("leveranciers", []) if l["g"] == "PL-TE"}
    l4, l5 = lev.get("L04", {}), lev.get("L05", {})

    def mix(a):
        return {"kosten": behoefte * (a * p4 + (1 - a) * p5), "prijs": a * p4 + (1 - a) * p5,
                "risico": a * l4.get("risico", 0) + (1 - a) * l5.get("risico", 0),
                "levertijd": a * l4.get("levertijd", 0) + (1 - a) * l5.get("levertijd", 0),
                "l04_planken": a * behoefte, "l04_per_maand": a * behoefte / 12}
    l04_max = max((sum(r["aantal"] for r in ink if r["lev"] == "L04" and r["m"] == m) for m in jaar), default=0)
    return {"laatste": laatste, "p4": p4, "p5": p5, "p5_jaar_eerder": prijs("L05", maanden[-13]) if len(maanden) >= 13 else None,
            "behoefte": behoefte, "aandeel_nu": nu, "nu": mix(nu), "nieuw": mix(aandeel_l04),
            "l04": l4, "l05": l5, "l04_max_maand": l04_max}


# ---------------------------------------------------------------- hele fabriek (week 4)
def fabriek_kpis(data: Data):
    w = data.wk4
    if not w:
        return None
    ms = sorted(w["gemaakt"])
    laatste = ms[-1]
    jaar_eerder = f"{int(laatste[:4]) - 1}{laatste[4:]}"

    def prijs(m, lev):
        r = [x for x in w["inkoop"] if x["m"] == m and x["lev"] == lev]
        a = sum(x["aantal"] for x in r)
        return sum(x["bedrag"] for x in r) / a if a else None
    uit = [u for u in w["uitval"] if u["m"] in ms]
    af = sum(u["n"] for u in uit)
    af_l2 = sum(u["n"] for u in uit if u["L"] == "L2")
    goed = sum(sum(w["gemaakt"][m].values()) for m in ms)
    redenen = {}
    for u in uit:
        if u["L"] == "L2":
            redenen[u["reden"]] = redenen.get(u["reden"], 0) + u["n"]
    vk = [m for m in sorted(w["verkoop_q"]) if m in ms]
    gem_stno = sum(w["verkoop_q"][m].get("ST-NO", 0) for m in vk) / len(vk)
    stno = w["voorraad"][laatste].get("ST-NO", 0)
    bt_nul = sum(1 for m in ms if w["voorraad"].get(m, {}).get("BT-EI") == 0)
    stno_over = sum(max(0, w["gemaakt"][m].get("ST-NO", 0) - w["verkoop_q"][m].get("ST-NO", 0)) for m in ms)
    stations = {}
    for s_ in w["stations"]:
        besch = s_["ingeroosterd"] - s_["ziek"] - s_["vakantie"] + s_["inval"]
        stations.setdefault(s_["L"], {"naam": s_["naam"], "m": [], "rho": [], "inval": []})
        stations[s_["L"]]["m"].append(s_["m"])
        stations[s_["L"]]["rho"].append(s_["uren"] / besch)
        stations[s_["L"]]["inval"].append(s_["inval"])
    return {
        "laatste": laatste,
        "teak_nu": prijs(laatste, "L05"), "teak_toen": prijs(jaar_eerder, "L05"), "teak_alt": prijs(laatste, "L04"),
        "afkeur_pct": af / (goed + af), "afkeur_n": af, "afkeur_l2": af_l2, "afkeur_l2_aandeel": af_l2 / af,
        "redenen_l2": redenen,
        "stno_voorraad": stno, "stno_dekking": stno / gem_stno, "stno_over": stno_over,
        "bt_nul": bt_nul, "stations": stations,
    }
