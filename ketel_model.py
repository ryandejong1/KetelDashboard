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

import math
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
    for r in rows:
        if not isinstance(r[0], datetime):
            continue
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
               "uit_voorraad": r[I["Direct uit voorraad?"]] == 1, "op_tijd": r[I["Op tijd?"]] == 1}
              for r in rows if r[0]]

    klopt = []
    for r in wb["KloptHet"].iter_rows(min_row=6, max_row=11, values_only=True):
        if r[1] and isinstance(r[4], (int, float)) and isinstance(r[7], (int, float)):
            klopt.append({"station": r[1], "twin": float(r[4]), "eventlog": float(r[7])})

    sal = 2755.0
    h, rows = _rows(wb, "D_Medewerkers")
    for r in rows:
        if r[0] == "MW06":
            sal = float(r[7])
    return Data(partijen, feest, echt, [maanden[k] for k in sorted(maanden)], sal,
                echte_start, vloer, orders, klopt)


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
    kand = []
    for h, q in wacht.items():
        t = sum(p.tafels for p in q)
        if t < sc.min_tafels or not q:
            continue
        oudste = werkuren(min(p.aankomst for p in q), nu, feest)
        kand.append((h, t, oudste))
    if not kand:
        return None
    if overwerk:
        kand = [k for k in kand if k[1] >= sc.overwerk_alleen_bij]
        return max(kand, key=lambda k: (k[1], k[2]))[0] if kand else None
    vol = [k for k in kand if k[1] >= sc.doel_tafels]
    if vol:
        return max(vol, key=lambda k: (k[1], k[2]))[0]
    lang = [k for k in kand if k[2] >= sc.max_wacht and sc.max_wacht > 0]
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
def jaar_twin(data: Data, vulgraad: float, groei: float = 0.0,
              ladingen_per_dag: int = 2, extra_fte: float = 0.0,
              overwerk_uren: float = 0.0, inval_uren: float = 0.0,
              min_per_tafel: float = MIN_PLOEG_PER_TAFEL, energie: float = ENERGIE_PER_LADING,
              ziek_factor: float = 1.0):
    """Per maand de ketel (machine) en de ketelploeg (mensen), zoals blad Twin,
    maar met de vulgraad van het gekozen scenario en de knoppen voor mensen."""
    res = []
    for m in data.maanden:
        tafels = m["tafels"] * (1 + groei)
        ladingen = tafels / (CAP_TAFELS * vulgraad) if vulgraad > 0 else 0
        k_besch = m["werkdagen"] * ladingen_per_dag * UREN_PER_LADING
        ploeg_werk = tafels * min_per_tafel / 60
        ploeg_besch = (m["ploeg_beschikbaar"] + (1 - ziek_factor) * (m.get("ziek") or 0)
                       + extra_fte * 8 * m["werkdagen"]
                       + overwerk_uren + inval_uren)
        res.append({
            "maand": m["maand"],
            "label": f"{MAANDNAAM[m['maand'].month]} {str(m['maand'].year)[2:]}",
            "tafels": tafels,
            "ladingen": ladingen,
            "energie_eur": ladingen * energie,
            "rho_ketel": ladingen * UREN_PER_LADING / k_besch,
            "ploeg_werk": ploeg_werk,
            "ploeg_beschikbaar": ploeg_besch,
            "rho_ploeg": ploeg_werk / ploeg_besch,
            "ziek": m.get("ziek", 0),
        })
    return res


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
