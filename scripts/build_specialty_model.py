#!/usr/bin/env python3
"""Specialty-area gap model: dummy data + workbook (excel/SCyWF_Specialty_Gap_Model.xlsx).

Mapping comes from data/mapping/SCyWF_Mappings_All.xlsx (incident type / vulnerability type / ECC control
-> one SCyWF specialty area, with evidence strength). Three sources with equal weight.
  record weight = severity weight (ECC: status weight, only Not Applied / Partially Applied count) x evidence weight
  source share  = specialty score / source total
  gap index     = average of the source shares over the sources that have records (equal weights, editable)
Usage: python3 scripts/build_specialty_model.py [--seed 2026]
"""
import argparse
import csv
import json
import random
import re
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from build_excel import (GREEN, MUTED, F, bars, box, f_base, f_bold, f_h2, f_input, f_kpi, f_kpi_red, f_label,
                         f_note, f_small, f_title, fill_calc, fill_card, fill_input, header, merge, put, top_wrap)

ROOT = Path(__file__).resolve().parent.parent
MAPPING = ROOT / "data/mapping/SCyWF_Mappings_All.xlsx"
DATA = ROOT / "data/specialty_model"
OUT = ROOT / "excel/SCyWF_Specialty_Gap_Model.xlsx"
MAXR = 10000
SEVERITIES = ["Low", "Medium", "High", "Critical"]
ECC_STATUS = ["Applied", "Partially Applied", "Not Applied"]
SPECIALTIES = ["Cybersecurity Architecture (CA)", "Cybersecurity Research and Development (CRD)", "Leadership (L)",
               "Workforce Development (WD)", "Governance, Risk and Compliance (GRC)", "Laws and Data Protection (LDP)",
               "Defense (D)", "Protection (P)", "Vulnerability Assessment (VA)", "Incident Response (IR)",
               "Threat Management (TM)", "Industrial Control Systems and Operational Technologies (ICS/OT)"]


def read_mapping():
    wb = load_workbook(MAPPING, data_only=True)
    rows = []  # (source, title, description, category, specialty, strength, evidence)
    for src, sheet in (("Incident", "Incident_Types_to_SCyWF"), ("Vulnerability", "Vulnerability_Types_to_SCyWF")):
        for r in wb[sheet].iter_rows(min_row=2, values_only=True):
            if r[0]:
                rows.append((src, r[0], "", r[1], r[2], r[5], r[4]))
    for r in wb["ECC_to_SCyWF_Mapping"].iter_rows(min_row=2, values_only=True):
        if r[0]:
            rows.append(("ECC", r[0], f"{r[1].splitlines()[-1]}: {r[2]}", r[3], r[4], r[7], r[6]))
    main_ids = [r[0] for r in wb["ECC_Main_Controls_to_SCyWF"].iter_rows(min_row=2, values_only=True) if r[0]]
    assert len({r[1].lower() for r in rows}) == len(rows), "titles must be unique across sources"
    unknown = {r[4] for r in rows} - set(SPECIALTIES)
    assert not unknown, unknown
    return rows, main_ids


def generate(rows, main_ids, seed):
    """Dummy records: one row per incident / vulnerability; one ECC result per main control per entity."""
    rng = random.Random(seed)
    entities = list(csv.DictReader(open(ROOT / "data/generated/entities.csv", encoding="utf-8")))
    inc_types = [r[1] for r in rows if r[0] == "Incident"]
    vul_types = [r[1] for r in rows if r[0] == "Vulnerability"]
    start, span = date(2025, 1, 1), 669
    out = {"incidents": [], "vulnerabilities": [], "ecc": []}
    for e in entities:
        code = e["entity_code"]
        for kind, types, lo, hi in (("incidents", inc_types, 2, 25), ("vulnerabilities", vul_types, 5, 60)):
            w = [rng.uniform(0.2, 1.0) for _ in types]
            for i in rng.sample(range(len(types)), 2):  # each entity has two recurring weak spots
                w[i] *= 4
            for _ in range(rng.randint(lo, hi)):
                out[kind].append({"entity_code": code, "type": rng.choices(types, w)[0],
                                  "severity": rng.choices(SEVERITIES, [20, 35, 30, 15])[0],
                                  "date": (start + timedelta(days=rng.randint(0, span))).isoformat()})
        gap_rate = rng.uniform(0.1, 0.5)
        d = (start + timedelta(days=rng.randint(300, span))).isoformat()
        for cid in main_ids:
            status = rng.choices(ECC_STATUS, [1 - gap_rate, gap_rate * 0.6, gap_rate * 0.4])[0]
            out["ecc"].append({"entity_code": code, "control_id": cid, "status": status, "date": d})
    for kind, prefix in (("incidents", "INC"), ("vulnerabilities", "VUL")):
        out[kind].sort(key=lambda r: (r["date"], r["entity_code"]))
        for i, r in enumerate(out[kind], 1):
            r["id"] = f"{prefix}-{r['date'][:4]}-{i:05d}"
    DATA.mkdir(parents=True, exist_ok=True)
    for kind, cols in (("incidents", ["id", "entity_code", "type", "severity", "date"]),
                       ("vulnerabilities", ["id", "entity_code", "type", "severity", "date"]),
                       ("ecc", ["entity_code", "control_id", "status", "date"])):
        with open(DATA / f"{kind}.csv", "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
            w.writeheader()
            w.writerows(out[kind])
    return entities, out


def build(rows, entities, data):
    roles = json.loads((ROOT / "data/scywf/job_roles.json").read_text(encoding="utf-8"))
    short = lambda s: re.sub(r"\s*\([^)]*\)$", "", s).replace("Industrial Control Systems and Operational Technologies", "ICS/OT")
    roles_of = {s: "; ".join(r["name"] for r in roles if r["specialty_area"] == short(s)) for s in SPECIALTIES}

    wb = Workbook()
    names = ["Overview", "Calculation", "How It Works", "Weights", "Mapping", "Incidents", "Vulnerabilities", "ECC Compliance", "Entities"]
    ws = {n: (wb.active if i == 0 else wb.create_sheet(n)) for i, n in enumerate(names)}
    ws["Overview"].title = "Overview"
    for n, s in ws.items():
        s.sheet_view.showGridLines = False
        s.sheet_properties.tabColor = {"Weights": "FFC000", "Mapping": "FFC000"}.get(n, GREEN if n in names[:3] else None)

    def name(nm, ref):
        wb.defined_names[nm] = DefinedName(nm, attr_text=ref)

    # ---------------- Weights
    w = ws["Weights"]
    w["B1"], w["B1"].font = "Weights", f_title
    w["B2"], w["B2"].font = "Blue on yellow = input. Change any value and every score recalculates.", f_note
    header(w, 4, 2, ["Group", "Item", "Weight", "Why"], [24, 34, 10, 96])
    W_ROWS = [
        (5, "Data source weight", "Incidents", 1, "W_INC", "All three sources count equally. Change these to favour one source."),
        (6, "Data source weight", "Vulnerabilities", 1, "W_VUL", ""),
        (7, "Data source weight", "ECC compliance", 1, "W_ECC", ""),
        (10, "Severity (incidents, vulnerabilities)", "Low", 1, None, "Each level doubles: one Critical record counts as much as eight Low ones."),
        (11, "Severity (incidents, vulnerabilities)", "Medium", 2, None, "Frequency is built in: every record adds its weight."),
        (12, "Severity (incidents, vulnerabilities)", "High", 4, None, ""),
        (13, "Severity (incidents, vulnerabilities)", "Critical", 8, None, ""),
        (14, "ECC status", "Not Applied", 2, None, "Only Not Applied and Partially Applied controls count. A control not applied at all counts double."),
        (15, "ECC status", "Partially Applied", 1, None, ""),
        (16, "ECC status", "Applied", 0, None, "Not a gap."),
        (17, "ECC status", "Not Applicable", 0, None, "Not a gap."),
        (20, "Mapping evidence strength", "Direct", 1, None, "From the mapping file: the SCyWF job role directly performs this work."),
        (21, "Mapping evidence strength", "Indirect", 0.5, None, "The link is less direct, so the record counts half."),
        (22, "Mapping evidence strength", "Specialty Area description only", 0.25, None, "Matched only on the specialty area description. Set all three to 1 to ignore evidence strength."),
    ]
    for r, g, item, val, nm, why in W_ROWS:
        put(w, r, 2, g)
        put(w, r, 3, item)
        put(w, r, 4, val, font=f_input, fill=fill_input, fmt="0.00")
        put(w, r, 5, why, font=f_note, border=None)
        if nm:
            name(nm, f"Weights!$D${r}")
    for nm, ref in (("SevLabels", "$C$10:$C$17"), ("SevW", "$D$10:$D$17"), ("EvLabels", "$C$20:$C$22"), ("EvW", "$D$20:$D$22")):
        name(nm, f"Weights!{ref}")

    # ---------------- Entities
    e = ws["Entities"]
    NE = len(entities) + 1
    header(e, 1, 1, ["Entity code", "Entity name", "Sector", "Region", "Search match #", "", "Sectors"], [12, 40, 20, 18, 14, 3, 20])
    for i, x in enumerate(entities):
        r = i + 2
        for j, k in enumerate(("entity_code", "entity_name", "sector", "region")):
            put(e, r, j + 1, x[k])
        put(e, r, 5, f'=IF(ISNUMBER(SEARCH(Overview!$C$5,A{r}&" "&B{r}&" "&C{r})),MAX(E$1:E{r - 1})+1,"")', font=f_note)
    sectors = sorted({x["sector"] for x in entities})
    for i, s in enumerate(sectors):
        put(e, i + 2, 7, s)
    e.freeze_panes = "A2"
    name("EntCodes", f"Entities!$A$2:$A${NE}")
    name("EntNames", f"Entities!$B$2:$B${NE}")
    name("EntSectors", f"Entities!$C$2:$C${NE}")
    name("SectorList", f"Entities!$G$2:$G${len(sectors) + 1}")

    # ---------------- Mapping (from the user's file) + per-title score for the selection
    m = ws["Mapping"]
    header(m, 1, 1, ["Source", "Type / ECC control ID", "Description", "SCyWF category", "SCyWF specialty area",
                     "Evidence strength", "Evidence (from mapping file)", "Evidence weight", "Records (selection)",
                     "Score (selection)", "Sort key"], [13, 34, 60, 30, 34, 16, 60, 10, 11, 11, 10], height=30)
    for c in range(8, 12):
        m.cell(1, c).fill = fill_calc
    NM = len(rows) + 1
    for i, (src, title, desc, cat, spec, strength, ev) in enumerate(rows):
        r = i + 2
        for c, v in enumerate((src, title, desc, cat, spec, strength, ev), 1):
            put(m, r, c, v, font=f_small if c in (3, 7) else f_base, align=Alignment(vertical="top"))
        put(m, r, 8, f"=IFERROR(INDEX(EvW,MATCH(F{r},EvLabels,0)),1)", fmt="0.00")
        put(m, r, 9, f'=IF(A{r}="Incident",COUNTIFS(Incidents!$C$2:$C${MAXR},B{r},Incidents!$I$2:$I${MAXR},1),'
                     f'IF(A{r}="Vulnerability",COUNTIFS(Vulnerabilities!$C$2:$C${MAXR},B{r},Vulnerabilities!$I$2:$I${MAXR},1),'
                     f"COUNTIFS('ECC Compliance'!$B$2:$B${MAXR},B{r},'ECC Compliance'!$H$2:$H${MAXR},1,'ECC Compliance'!$G$2:$G${MAXR},\">0\")))")
        put(m, r, 10, f'=IF(A{r}="Incident",SUMIFS(Incidents!$H$2:$H${MAXR},Incidents!$C$2:$C${MAXR},B{r},Incidents!$I$2:$I${MAXR},1),'
                      f'IF(A{r}="Vulnerability",SUMIFS(Vulnerabilities!$H$2:$H${MAXR},Vulnerabilities!$C$2:$C${MAXR},B{r},Vulnerabilities!$I$2:$I${MAXR},1),'
                      f"SUMIFS('ECC Compliance'!$G$2:$G${MAXR},'ECC Compliance'!$B$2:$B${MAXR},B{r},'ECC Compliance'!$H$2:$H${MAXR},1)))", fmt="0.0")
        put(m, r, 11, f"=J{r}+ROW()/10000000", font=f_note, fmt="0.0000")
    m.freeze_panes, m.auto_filter.ref = "C2", f"A1:K{NM}"
    for nm, col in (("MapTitle", "B"), ("MapSpec", "E"), ("MapEvW", "H"), ("MapKey", "K"), ("MapSrc", "A"), ("MapDesc", "C"), ("MapRec", "I")):
        name(nm, f"Mapping!${col}$2:${col}${NM}")

    # ---------------- Data sheets (record weight = severity/status weight x evidence weight)
    specs = [
        ("Incidents", ["Incident ID", "Entity code", "Incident type", "Severity", "Date"],
         [[x["id"], x["entity_code"], x["type"], x["severity"], x["date"]] for x in data["incidents"]], [16, 11, 40, 10, 12], "B", "C", "D"),
        ("Vulnerabilities", ["Vulnerability ID", "Entity code", "Vulnerability type", "Severity", "Date"],
         [[x["id"], x["entity_code"], x["type"], x["severity"], x["date"]] for x in data["vulnerabilities"]], [16, 11, 40, 10, 12], "B", "C", "D"),
        ("ECC Compliance", ["Entity code", "ECC control ID", "Status", "Assessment date"],
         [[x["entity_code"], x["control_id"], x["status"], x["date"]] for x in data["ecc"]], [11, 14, 18, 15], "A", "B", "C"),
    ]
    for sh, heads, vals, widths, ent, title, lab in specs:
        s = ws[sh]
        n = len(heads)
        sec, spc, wt, sel = L(n + 1), L(n + 2), L(n + 3), L(n + 4)
        header(s, 1, 1, heads + ["Sector", "SCyWF specialty area", "Weight", "In selection"], widths + [18, 34, 8, 10], height=30)
        for c in range(n + 1, n + 5):
            s.cell(1, c).fill = fill_calc
        for i, row in enumerate(vals):
            r = i + 2
            s.append(row + [f'=IFERROR(INDEX(EntSectors,MATCH({ent}{r},EntCodes,0)),"")',
                            f'=IFERROR(INDEX(MapSpec,MATCH({title}{r},MapTitle,0)),"Unmapped")',
                            f"=IFERROR(INDEX(SevW,MATCH({lab}{r},SevLabels,0))*INDEX(MapEvW,MATCH({title}{r},MapTitle,0)),0)",
                            f'=IF(OR(Sel="All",{ent}{r}=Sel,{sec}{r}=Sel),1,0)'])
            for c in s[r]:
                c.font = f_base
        s.freeze_panes, s.auto_filter.ref = "A2", f"A1:{sel}{len(vals) + 1}"
    # column letters used below: Incidents/Vulnerabilities -> specialty G, weight H, selection I; ECC -> F, G, H
    SRC = {"Incident": ("Incidents", "G", "H", "I"), "Vulnerability": ("Vulnerabilities", "G", "H", "I"),
           "ECC": ("'ECC Compliance'", "F", "G", "H")}
    R = lambda src, i: f"{SRC[src][0]}!${SRC[src][i]}$2:${SRC[src][i]}${MAXR}"

    # ---------------- Overview
    o = ws["Overview"]
    for col, wd in zip("ABCDEFGHIJKLMN", [2, 7, 30, 12, 11, 11, 11, 11, 40, 46, 2, 2, 2, 2]):
        o.column_dimensions[col].width = wd
    o["B2"], o["B2"].font = "SCyWF Specialty Gap Model", f_title
    o["B3"] = ("Which SCyWF specialty areas an entity, a sector or the whole country most needs to build, from incidents, "
               "vulnerabilities and ECC compliance gaps. DUMMY DATA for a proof of concept.")
    o["B3"].font = f_note
    o["B5"], o["B5"].font = "Find", f_bold
    o["C5"] = "HLT-003"
    put(o, 5, 3, "HLT-003", font=f_input, fill=fill_input)
    dv = DataValidation(type="list", formula1="=EntCodes", allow_blank=True, showErrorMessage=False)
    o.add_data_validation(dv)
    dv.add("C5")
    o["D5"], o["D5"].font = "Entity code or name, a sector (e.g. Health), or All for the national view.", f_note
    o["B6"], o["B6"].font = "Showing", f_bold
    o["C6"] = ('=IF(OR(C5="",LOWER(C5)="all"),"All",IFERROR(INDEX(EntCodes,MATCH(C5,EntCodes,0)),'
               'IFERROR(INDEX(SectorList,MATCH(C5,SectorList,0)),IFERROR(INDEX(EntCodes,MATCH("*"&C5&"*",EntNames,0)),""))))')
    o["C6"].font = F(size=11, bold=True, color="008000")
    name("Sel", "Overview!$C$6")
    o["D6"] = '=IF(C6="","Nothing matches. See the search results on the right.","")'
    o["D6"].font = F(size=9, bold=True, color="B3203A")
    for col, wd in zip("PQRS", [12, 22, 18, 18]):
        o.column_dimensions[col].width = wd
    o["P4"], o["P4"].font = "SEARCH RESULTS", f_label
    for k in range(8):
        r, mt = 5 + k, f"MATCH({k + 1},Entities!$E$2:$E${NE},0)"
        o.cell(r, 16, f'=IFERROR(INDEX(EntCodes,{mt}),"")').font = F(size=9, bold=True, color=GREEN)
        o.cell(r, 17, f'=IFERROR(INDEX(EntNames,{mt}),"")').font = F(size=9)
        merge(o, r, 17, 18)
        o.cell(r, 19, f'=IFERROR(INDEX(EntSectors,{mt}),"")').font = F(size=9, color=MUTED)
    for row in o["P4:S12"]:
        for c in row:
            c.fill = fill_card

    o.merge_cells("B8:J8")
    o["B8"] = '=IF(Sel="All","All entities (national view)",IFERROR(INDEX(EntNames,MATCH(Sel,EntCodes,0)),IF(Sel="","",Sel&" sector")))'
    o["B8"].font = F(size=16, bold=True)
    o.merge_cells("B9:J9")
    o["B9"] = (f'=IFERROR(Sel&"   |   "&INDEX(EntSectors,MATCH(Sel,EntCodes,0))&"   |   "&INDEX(Entities!$D$2:$D${NE},MATCH(Sel,EntCodes,0)),'
               f'IF(Sel="","",COUNTIF(EntSectors,IF(Sel="All","*",Sel))&" entities"))')
    o["B9"].font = F(color=MUTED)
    for row in o["B7:J10"]:
        for c in row:
            c.fill = fill_card
    kpis = [("INCIDENTS", f"=SUM({R('Incident', 3)})", False, (2, 3)),
            ("CRITICAL INCIDENTS", f'=COUNTIFS({R("Incident", 3)},1,Incidents!$D$2:$D${MAXR},"Critical")', True, (4, 5)),
            ("VULNERABILITIES", f"=SUM({R('Vulnerability', 3)})", False, (6, 7)),
            ("CRITICAL VULNS", f'=COUNTIFS({R("Vulnerability", 3)},1,Vulnerabilities!$D$2:$D${MAXR},"Critical")', True, (8, 8)),
            ("ECC NOT APPLIED", f"=COUNTIFS({R('ECC', 3)},1,'ECC Compliance'!$C$2:$C${MAXR},\"Not Applied\")", True, (9, 9)),
            ("ECC PARTIALLY APPLIED", f"=COUNTIFS({R('ECC', 3)},1,'ECC Compliance'!$C$2:$C${MAXR},\"Partially Applied\")", False, (10, 10))]
    for lab, f, red, (c0, c1) in kpis:
        if c1 > c0:
            merge(o, 11, c0, c1)
            merge(o, 12, c0, c1)
        o.cell(11, c0, lab).font = f_label
        o.cell(11, c0).alignment = Alignment(wrap_text=True, vertical="bottom")
        o.cell(12, c0, f).font = f_kpi_red if red else f_kpi
        o.cell(12, c0).alignment = Alignment(horizontal="left")
    o.row_dimensions[11].height = 24
    o.row_dimensions[12].height = 30

    # calculation table (rows CT0..CT1), placed below the ranking
    NS = len(SPECIALTIES)
    RK0, RK1 = 21, 21 + NS - 1
    CT0 = 5
    CT1 = CT0 + NS - 1
    cs = ws["Calculation"]
    C = lambda col: f"Calculation!${col}${CT0}:${col}${CT1}"
    TOT = CT1 + 1

    o["B14"], o["B14"].font = "Data sources", f_h2
    header(o, 15, 2, ["Source", "", "Weight set", "Records with a gap", "Total score", "Weight used"])
    merge(o, 15, 2, 3)
    for i, (src, lab, wn, col) in enumerate((("Incident", "Incidents", "W_INC", "D"), ("Vulnerability", "Vulnerabilities", "W_VUL", "E"),
                                              ("ECC", "ECC compliance", "W_ECC", "F"))):
        r = 16 + i
        put(o, r, 2, lab, font=f_bold)
        put(o, r, 3, None)
        merge(o, r, 2, 3)
        put(o, r, 4, f"={wn}", fmt="0.00")
        put(o, r, 5, f'=COUNTIFS({R(src, 3)},1,{R(src, 2)},">0")', fmt="#,##0")
        put(o, r, 6, f"=Calculation!{col}{TOT}", fmt="#,##0.0")
        put(o, r, 7, f"=IFERROR(IF(F{r}>0,D{r},0)/SUMPRODUCT(($F$16:$F$18>0)*$D$16:$D$18),0)", font=f_bold, fmt="0%")
        name({"Incident": "NW_INC", "Vulnerability": "NW_VUL", "ECC": "NW_ECC"}[src], f"Overview!$G${r}")

    o["B19"], o["B19"].font = "SCyWF specialty areas, ranked", f_h2
    header(o, 20, 2, ["Rank", "SCyWF specialty area", "Gap index", "From incidents", "From vulns", "From ECC", "Records",
                      "Top driver", "SCyWF job roles in this area"], height=30)
    for k in range(NS):
        r, mt = RK0 + k, f"MATCH({k + 1},{C('K')},0)"
        put(o, r, 2, k + 1, align=Alignment(horizontal="center", vertical="top"))
        put(o, r, 3, f"=INDEX({C('C')},{mt})", font=f_bold, align=top_wrap)
        for c, sc in ((4, "J"), (5, "G"), (6, "H"), (7, "I")):
            put(o, r, c, f"=INDEX({C(sc)},{mt})", font=f_bold if c == 4 else f_base, fmt="0.0%", align=Alignment(vertical="top"))
        put(o, r, 8, f"=INDEX({C('L')},{mt})", fmt="#,##0", align=Alignment(vertical="top"))
        put(o, r, 9, f"=INDEX({C('M')},{mt})", font=f_small, align=top_wrap)
        put(o, r, 10, f"=INDEX({C('N')},{mt})", font=f_small, align=top_wrap)
        o.row_dimensions[r].height = 34
    bars(o, f"D{RK0}:D{RK1}")
    o.cell(RK1 + 1, 2, "Gap index = share of the weighted evidence (severity x frequency x evidence strength) that points to the "
                       "specialty area, averaged over the data sources. All areas add up to 100%.").font = f_note

    cs["B1"], cs["B1"].font = "Calculation", f_title
    cs["B2"] = '="Showing: "&Sel&"   (change it on the Overview sheet)"'
    cs["B2"].font = F(bold=True, color="008000")
    header(cs, CT0 - 1, 2, ["#", "SCyWF specialty area", "Incident score", "Vuln score", "ECC score", "From incidents",
                           "From vulns", "From ECC", "Gap index", "Rank", "Records", "Top driver", "SCyWF job roles"], height=30)
    for col, wd in zip("ABCDEFGHIJKLMN", [2, 5, 44, 11, 11, 11, 11, 11, 11, 11, 7, 9, 44, 90]):
        cs.column_dimensions[col].width = wd
    for i, spec in enumerate(SPECIALTIES):
        r = CT0 + i
        put(cs, r, 2, i + 1)
        put(cs, r, 3, spec, font=f_bold)
        for c, src in ((4, "Incident"), (5, "Vulnerability"), (6, "ECC")):
            put(cs, r, c, f"=SUMIFS({R(src, 2)},{R(src, 1)},$C{r},{R(src, 3)},1)", fmt="0.0")
        for c, sc, nw in ((7, "D", "NW_INC"), (8, "E", "NW_VUL"), (9, "F", "NW_ECC")):
            put(cs, r, c, f"=IF({sc}${TOT}=0,0,{nw}*{sc}{r}/{sc}${TOT})", fmt="0.0%")
        put(cs, r, 10, f"=G{r}+H{r}+I{r}", font=f_bold, fmt="0.0%")
        put(cs, r, 11, f"=RANK(J{r},$J${CT0}:$J${CT1})+COUNTIF($J${CT0 - 1}:J{r - 1},J{r})")
        put(cs, r, 12, f"=SUMIFS(MapRec,MapSpec,$C{r})", fmt="#,##0")
        put(cs, r, 13, f'=IF(J{r}=0,"-",INDEX(MapSrc,MATCH(_xlfn.MAXIFS(MapKey,MapSpec,$C{r}),MapKey,0))&": "&'
                      f'INDEX(MapTitle,MATCH(_xlfn.MAXIFS(MapKey,MapSpec,$C{r}),MapKey,0))&" ("&'
                      f'INDEX(MapRec,MATCH(_xlfn.MAXIFS(MapKey,MapSpec,$C{r}),MapKey,0))&" records)")', font=f_small)
        put(cs, r, 14, roles_of[spec] or "-", font=f_small)
    put(cs, TOT, 3, "Total", font=f_bold)
    for c in range(4, 11):
        put(cs, TOT, c, f"=SUM({L(c)}{CT0}:{L(c)}{CT1})", font=f_bold, fmt="0.0" if c < 7 else "0.0%")

    ch = BarChart()
    ch.type, ch.style, ch.title, ch.legend = "bar", 10, "Gap index by SCyWF specialty area", None
    ch.add_data(Reference(o, min_col=4, min_row=RK0, max_row=RK1), titles_from_data=False)
    ch.set_categories(Reference(o, min_col=3, min_row=RK0, max_row=RK1))
    ch.y_axis.numFmt, ch.y_axis.majorGridlines = "0%", None
    ch.x_axis.scaling.orientation = "maxMin"
    ch.x_axis.delete = ch.y_axis.delete = ch.roundedCorners = ch.title.overlay = False
    ch.series[0].graphicalProperties.solidFill = ch.series[0].graphicalProperties.line.solidFill = GREEN
    ch.height, ch.width = 11, 18
    o.add_chart(ch, "P14")
    o.freeze_panes = "A7"

    # ---------------- How It Works
    h = ws["How It Works"]
    h.column_dimensions["B"].width = 130
    lines = [
        ("How the model works", f_title), ("", None),
        ("Data: one row per incident and per vulnerability (entity code, type, severity, date) and one row per ECC control result (entity code, control ID, status, date).", f_bold),
        ("Filter the data to the period you want before pasting it in. Every row on the data sheets is used.", f_base), ("", None),
        ("Step 1. Each record points to one SCyWF specialty area", f_h2),
        ("The Mapping sheet (from SCyWF_Mappings_All.xlsx) links every incident type, vulnerability type and ECC control to one specialty area, with an evidence strength.", f_base), ("", None),
        ("Step 2. Weigh each record", f_h2),
        ("Record weight = severity weight x evidence weight", f_bold),
        ("Severity: Low 1, Medium 2, High 4, Critical 8. ECC: Not Applied 2, Partially Applied 1, Applied 0 (only gaps count).", f_base),
        ("Evidence strength: Direct 1, Indirect 0.5, Specialty Area description only 0.25.", f_base),
        ("Frequency counts automatically: every record adds its weight, so 5 Medium incidents (5 x 2 = 10) outweigh 1 Critical one (8).", f_base), ("", None),
        ("Step 3. Gap index", f_h2),
        ("For each source: share = specialty area score / total score of that source. Gap index = average of the three shares (all sources weigh the same).", f_bold),
        ("Example: an area with 30% of the incident evidence, 20% of the vulnerability evidence and 10% of the ECC evidence: (30% + 20% + 10%) / 3 = 20%.", f_base),
        ("Using shares stops the ECC assessment (108 controls per entity) from outweighing a handful of incidents just by having more rows.", f_base),
        ("All areas add up to 100%. If a source has no records for the selection, the average is taken over the other sources.", f_base), ("", None),
        ("Reading the result", f_h2),
        ("The top areas are where the entity, sector or country most needs skills. 'SCyWF job roles in this area' are the roles to hire or train; "
         "'Top driver' is the incident type, vulnerability type or ECC control contributing most.", f_base), ("", None),
        ("Sheets", f_h2),
        ("Overview: pick an entity, a sector or All; see the ranking. Calculation: the scores behind it. Weights and Mapping: inputs (yellow tabs). "
         "Incidents, Vulnerabilities, ECC Compliance, Entities: data.", f_base),
        ("Adding data: paste rows under the existing ones and copy the grey columns down. Types and control IDs must exist on the Mapping sheet, otherwise they show as Unmapped.", f_base), ("", None),
        ("Mapping: SCyWF_Mappings_All.xlsx. SCyWF 1.5 : 2026 job roles from Appendix A. Entities and records are fictional.", f_note),
    ]
    for i, (txt, fnt) in enumerate(lines):
        c = h.cell(i + 1, 2, txt)
        c.font, c.alignment = fnt or f_base, Alignment(wrap_text=True, vertical="top")

    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(f"Saved {OUT}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--seed", type=int, default=2026)
    args = ap.parse_args()
    rows, main_ids = read_mapping()
    entities, data = generate(rows, main_ids, args.seed)
    print(f"{len(rows)} mapped titles; {len(data['incidents'])} incidents, {len(data['vulnerabilities'])} vulnerabilities, "
          f"{len(data['ecc'])} ECC results for {len(entities)} entities")
    build(rows, entities, data)


if __name__ == "__main__":
    main()
