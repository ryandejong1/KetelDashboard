"""Excel-export: de originele Excel-twin, met de knoppen van het dashboard ingevuld.

Het bestand ziet er precies zo uit als Groep11_Twin_Tafelfabriek.xlsx: dezelfde bladen, opmaak en
formules. Alleen de knoppen en een paar formules krijgen de waarden van het dashboard (elk met een
opmerking in de cel). Excel rekent alles opnieuw uit bij het openen. Achteraan komt één extra blad
'Dashboard' met de instelling en de uitkomsten van de simulatie, die Excel zelf niet kan narekenen.
"""
from __future__ import annotations

import io
import re
import zipfile
from datetime import datetime

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import Rule

AUTEUR = "ketel-dashboard"
GEEL = PatternFill("solid", fgColor="FFF2CC")


def _opm(cel, tekst):
    c = Comment(tekst, AUTEUR)
    c.width, c.height = 320, 110
    cel.comment = c


def _formule(oud):
    return oud[1:] if isinstance(oud, str) and oud.startswith("=") else str(oud)


def _herstel_x14_opmaak(pad, wb):
    """openpyxl laat de 'tekst bevat'-kleuren van Excel (x14-uitbreiding) weg, zoals rood bij VAST of VOL.
    Lees ze uit het origineel en zet ze terug als gewone voorwaardelijke opmaak."""
    with zipfile.ZipFile(pad) as z:
        wbx = z.read("xl/workbook.xml").decode("utf-8")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        doel = {m.group(1): m.group(2) for m in re.finditer(r'<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"', rels)}
        doel.update({m.group(2): m.group(1) for m in re.finditer(r'<Relationship[^>]*Target="([^"]+)"[^>]*Id="([^"]+)"', rels)})
        for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx):
            naam, rid = m.group(1).replace("&amp;", "&"), m.group(2)
            bestand = "xl/" + doel.get(rid, "").lstrip("/").replace("xl/", "")
            if naam not in wb.sheetnames or bestand not in z.namelist():
                continue
            xml = z.read(bestand).decode("utf-8")
            for blok in re.finditer(r"<x14:conditionalFormatting[^>]*>(.*?)</x14:conditionalFormatting>", xml, re.S):
                bereik = re.search(r"<xm:sqref>(.*?)</xm:sqref>", blok.group(1))
                if not bereik:
                    continue
                for regel in re.finditer(r'<x14:cfRule type="containsText"[^>]*>(.*?)</x14:cfRule>', blok.group(1), re.S):
                    f = re.search(r"<xm:f>(.*?)</xm:f>", regel.group(1))
                    tekst = re.search(r'SEARCH\("([^"]*)"', f.group(1)) if f else None
                    kleur = re.search(r'<fgColor rgb="([0-9A-F]{8})"', regel.group(1))
                    if not (f and tekst and kleur):
                        continue
                    dxf = DifferentialStyle(font=Font(bold=True) if "<b/>" in regel.group(1) else None,
                                            fill=PatternFill(start_color=kleur.group(1), end_color=kleur.group(1),
                                                             fill_type="solid"))
                    formule = f.group(1).replace("&amp;", "&").replace("&quot;", '"')
                    wb[naam].conditional_formatting.add(
                        bereik.group(1),
                        Rule(type="containsText", operator="containsText", text=tekst.group(1),
                             formula=[formule], dxf=dxf))


def maak_twin_excel(pad, inst, jaar, kpi_sc, kpi_nu, scenario_naam, regel_tekst):
    """inst: dict met groei, maand (datetime of None), vulgraad, inval, meetbank_u, overwerk_u,
    extra_fte, droog_min, stno_stop, afkeur_half, vooruit.
    jaar: uitkomst van km.jaar_twin met alle maatregelen (voor de tafel-verschuivingen per maand)."""
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(pad)
    _herstel_x14_opmaak(pad, wb)

    # ---- Start: groei en maand
    ws = wb["Start"]
    ws["C4"] = inst["groei"]
    _opm(ws["C4"], f"Gezet door het dashboard: groei {inst['groei']:.0%}.")
    if inst.get("maand"):
        ws["C5"] = inst["maand"]
        _opm(ws["C5"], "Gezet door het dashboard (maand-keuze). Terug naar de drukste maand: typ =DruksteMaand")

    # ---- Parameters: vulgraad uit de simulatie van de gekozen startregel
    ws = wb["Parameters"]
    ws["B10"] = round(inst["vulgraad"], 4)
    _opm(ws["B10"], f"Gezet door het dashboard: vulgraad van '{scenario_naam}' uit de simulatie van sep-okt "
                    f"({regel_tekst}). Origineel: =VulgraadData")

    # ---- Beschikbaar: uren voor de ketelploeg (L2), de zagerij (L1) en de meetbank (L4)
    ws = wb["Beschikbaar"]
    extra_l2 = inst["inval"] + inst["meetbank_u"] + inst["overwerk_u"]
    for r in range(5, ws.max_row + 1):
        lijn = ws.cell(r, 2).value
        if not isinstance(ws.cell(r, 1).value, datetime):
            continue
        if lijn == "L2":
            if extra_l2:
                h = ws.cell(r, 8)
                h.value = f"={_formule(h.value)}+{extra_l2:g}"
                _opm(h, f"Dashboard: + {inst['inval']:g} u omgeschoolde invaller, + {inst['meetbank_u']:g} u meetbank, "
                        f"+ {inst['overwerk_u']:g} u overwerk per maand.")
            if inst["extra_fte"]:
                e = ws.cell(r, 5)
                e.value = f"={_formule(e.value)}+{inst['extra_fte']:g}*UrenPerDag*C{r}"
                _opm(e, f"Dashboard: + {inst['extra_fte']:g} fte extra operator.")
        elif lijn == "L1" and inst["inval"]:
            h = ws.cell(r, 8)
            h.value = f"={_formule(h.value)}-{inst['inval']:g}"
            _opm(h, f"Dashboard: de invaller gaat {inst['inval']:g} u per maand naar de ketel.")
        elif lijn == "L4" and inst["meetbank_u"]:
            e = ws.cell(r, 5)
            e.value = f"={_formule(e.value)}-{inst['meetbank_u']:g}"
            _opm(e, f"Dashboard: de meetbank leent {inst['meetbank_u']:g} u per maand uit aan de ketel.")

    # ---- Twin: tafels door de ketel (vooruitwerken, ST-NO, afkeur) en ploegtijd (droogkamer)
    ws = wb["Twin"]
    per_maand = {(r["maand"].year, r["maand"].month): r for r in jaar}
    droog_factor = (55 - inst["droog_min"]) / 55
    for r in range(6, ws.max_row + 1):
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        if not isinstance(a, datetime) or b not in ("Ketel", "Ketelploeg (mensen)"):
            continue
        rij = per_maand.get((a.year, a.month))
        if not rij:
            continue
        delta = rij["tafels_delta"]
        f, g = ws.cell(r, 6), ws.cell(r, 7)
        if abs(delta) > 0.05:
            f.value = f"={_formule(f.value)}+({delta:.2f})"
            _opm(f, "Dashboard: tafels erbij of eraf door "
                    + ", ".join(t for t, aan in [("vooruitwerken bijzettafels", inst["vooruit"]),
                                                  ("ST-NO niet meer voor de voorraad", inst["stno_stop"]),
                                                  ("halve afkeur bij de ketel", inst["afkeur_half"])] if aan) + ".")
        g_extra = []
        if abs(delta) > 0.05:
            g_extra.append(f"IF(E{r}=0,1,F{r}/(E{r}*(1+Groei)))")
        if b == "Ketelploeg (mensen)" and inst["droog_min"]:
            g_extra.append(f"{droog_factor:.4f}")
        if g_extra:
            g.value = f"=({_formule(g.value)})*" + "*".join(g_extra)
            _opm(g, "Dashboard: werk schaalt mee met de tafels"
                    + (f"; {inst['droog_min']:g} min per tafel droogkamer naar afwerking" if
                       b == "Ketelploeg (mensen)" and inst["droog_min"] else "") + ".")

    # ---- Twin: droogkamer-werk dat van de ketelploeg naar de afwerking gaat
    if inst["droog_min"]:
        ketelrij = {}
        for r in range(6, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if isinstance(a, datetime) and ws.cell(r, 2).value == "Ketel":
                ketelrij[(a.year, a.month)] = r
        for r in range(6, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if isinstance(a, datetime) and ws.cell(r, 2).value == "Afwerking" and (a.year, a.month) in ketelrij:
                g = ws.cell(r, 7)
                g.value = f"={_formule(g.value)}+F{ketelrij[(a.year, a.month)]}*{inst['droog_min']:g}/60"
                _opm(g, f"Dashboard: {inst['droog_min']:g} min per tafel droogkamer-werk komt hier bij.")

    # ---- extra blad: wat het dashboard heeft ingevuld en wat de simulatie zegt
    ds = wb.create_sheet("Dashboard")
    ds["A1"] = "Ingevuld door het ketel-dashboard"
    ds["A1"].font = Font(bold=True, size=14)
    ds["A2"] = (f"Gemaakt op {datetime.now():%d-%m-%Y %H:%M}. Cellen in de andere bladen met een opmerking "
                "(rood driehoekje) zijn door het dashboard ingevuld; de rest is precies de originele twin.")
    ds["A2"].alignment = Alignment(wrap_text=True)
    ds.merge_cells("A2:D2")
    ds.row_dimensions[2].height = 32
    rij = 4
    for kop, waarden in [
        ("Instelling", [
            ("Scenario", scenario_naam), ("Startregel", regel_tekst), ("Groei", f"{inst['groei']:.0%}"),
            ("Vulgraad (uit de simulatie)", f"{inst['vulgraad']:.1%}"),
            ("Omgeschoolde invaller op de ketel (u/maand)", inst["inval"]),
            ("Meetbank helpt op de ketel (u/maand)", inst["meetbank_u"]),
            ("Droogkamer naar afwerking (min/tafel)", inst["droog_min"]),
            ("Bijzettafels vooruit per piekmaand", inst["vooruit"]),
            ("ST-NO niet meer voor de voorraad", "ja" if inst["stno_stop"] else "nee"),
            ("Afkeur bij de ketel gehalveerd (sensoren)", "ja" if inst["afkeur_half"] else "nee"),
            ("Extra operator (fte)", inst["extra_fte"]), ("Overwerk ketelploeg (u/maand)", inst["overwerk_u"])]),
        ("Simulatie sep-okt 2026 (zoals nu → scenario)", [
            ("Ladingen", f"{kpi_nu['ladingen']} → {kpi_sc['ladingen']}"),
            ("Vulgraad", f"{kpi_nu['vulgraad']:.0%} → {kpi_sc['vulgraad']:.0%}"),
            ("Gemiddeld wachten voor de ketel (werk-uur)", f"{kpi_nu['wachten_gem']:.1f} → {kpi_sc['wachten_gem']:.1f}".replace(".", ",")),
            ("Langste wachttijd (werk-uur)", f"{kpi_nu['wachten_max']:.0f} → {kpi_sc['wachten_max']:.0f}"),
            ("Rij ketel, drukste avond (m²)", f"{kpi_nu['m2_max']:.0f} → {kpi_sc['m2_max']:.0f}"),
            ("Energie sep-okt", f"€ {kpi_nu['energie_eur']:,.0f} → € {kpi_sc['energie_eur']:,.0f}".replace(",", "."))]),
    ]:
        ds.cell(rij, 1, kop).font = Font(bold=True)
        rij += 1
        for naam, w in waarden:
            ds.cell(rij, 1, naam)
            c = ds.cell(rij, 2, w)
            c.fill = GEEL
            rij += 1
        rij += 1
    ds.column_dimensions["A"].width = 46
    ds.column_dimensions["B"].width = 60

    wb.calculation.fullCalcOnLoad = True     # Excel rekent alle formules opnieuw bij het openen
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
