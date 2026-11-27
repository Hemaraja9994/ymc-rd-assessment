"""
Builds the Master Excel workbook (formula-driven; works without the website).
Usage: python3 tools/build_excel.py  -> excel/YMC_RD_Master_Workbook.xlsx
Row r (from 4) is the same department on Departments, HOD_Data, Team_Data, HOD_Metrics,
Team_Metrics and Summary, so formulas can refer across sheets by row.
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
SCH = json.load(open(os.path.join(ROOT, "config/schema.json")))
INST = json.load(open(os.path.join(ROOT, "config/institution.json")))
YEARS, FIELDS, METS, DOMS = SCH["years"], SCH["fields"], SCH["metrics"], SCH["domains"]
DEPTS = INST["departments"]; ND = len(DEPTS); R0 = 4; RN = R0 + ND - 1
FB = {f["code"]: f for f in FIELDS}
NAVY, TEAL = "1B2A4A", "0E5F73"
F = lambda **k: Font(name="Arial", **({"size": 10} | k))
HFILL = PatternFill("solid", fgColor="1B2A4A"); SUB = PatternFill("solid", fgColor="EEF2F6")
INPUT = PatternFill("solid", fgColor="FFF8DC"); GREYF = PatternFill("solid", fgColor="F2F2F2")
thin = Side(style="thin", color="C9CED8"); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top"); CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

wb = Workbook()
def title(ws, text, sub=None, width=10):
    ws["A1"] = text; ws["A1"].font = F(size=14, bold=True, color=NAVY)
    if sub: ws["A2"] = sub; ws["A2"].font = F(size=9, italic=True, color="5B6578")

# ---------- Data column map (identical for HOD_Data and Team_Data) ----------
COLS = []  # (key, field, year or None)
for f in FIELDS:
    if f["kind"] == "year":
        for y in YEARS: COLS.append((f"{f['code']}_{y}", f, y))
    else: COLS.append((f["code"], f, None))
DATA_FIRST = 5  # A Code, B Department, C Group, D Completed by → data from E
COL = {k: L(DATA_FIRST + i) for i, (k, f, y) in enumerate(COLS)}
LASTDATA = L(DATA_FIRST + len(COLS) - 1)

# ---------- Start Here ----------
ws = wb.active; ws.title = "Start Here"
title(ws, f"{INST['name']} — {INST['committee']}: Master Workbook", f"{INST['exercise']} · {INST['reference']} · Built from the same schema as the R&D portal and forms")
rows = [
 ("What this workbook does", ""),
 ("1", "Departments: allot teams, visit dates and status (yellow cells)."),
 ("2", "Department sheets (tabs named by code: ANAT, PHYS … ASLP): one form-style sheet per department, the same layout as the Word/PDF forms. Type in the yellow cells: columns D–F = HOD self-assessment, G–I = visiting team. A standalone file for each department, with the same layout, can be pasted in here (cells D:I) or uploaded to the portal."),
 ("2a", "HOD_Data / Team_Data: automatic one-row-per-department mirrors of the department sheets, used by every calculation. Do not type there."),
 ("3", "HOD_Metrics / Team_Metrics: calculated automatically. They hold the 31 advanced metrics, the metric scores, 12 domain scores, the R&D Index and the band. Do not type here."),
 ("4", "Summary and Dashboard: an institute view with charts. Dept_Profile: choose a department in cell B3 to see a printable one-page profile."),
 ("5", "Settings: domain weights, metric targets, department-group factors and band thresholds. Change these only as agreed by the RDC; every formula updates."),
 ("", ""),
 ("Conventions", ""),
 ("Yellow cells", "Input: type values here."),
 ("White / grey cells", "Formulas: do not overwrite."),
 ("Years", "Yearly fields have one column per calendar year (e.g. D01_2024, D01_2025, D01_2026)."),
 ("Checklist J01–J16", "Y / P / N / NA (drop-down)"), ("Rating K01–K08", "1–5 (drop-down)"), ("Support M01–M17", "Y if needed (drop-down)"),
 ("Verification N01–N09", "Y / P / N (team only)"), ("Amounts", "₹ lakh"),
 ("", ""),
 ("Example of expected format", "In a department sheet, for 10 faculty: row A01 → D = 10; row D01 → D/E/F = 4, 6, 8 (2024, 2025, 2026); row C02 → F = 12.5 (₹ lakh in 2026); row J04 → D = Y; row K01 → D = 4; row L01 → D = 'Two ICMR projects ongoing' (one point per line). Team values go in G–I the same way."),
 ("", ""),
 ("Index method", "Metric score = MIN(100, value ÷ target × 100). Per-faculty targets are multiplied by the group factor. Domain score = average of its metric scores (unreported ratios and bibliometrics are skipped; a domain with no data scores 0, except the panel rating, which is then left out). R&D Index = weighted mean of the domain scores. Bands: " + ", ".join(f"{b[1]} ≥ {b[0]}" for b in SCH["bands"]) + "."),
 ("Status", "The weights and targets are drafts for the RDC to ratify. The index is for directing support, not for ranking departments for reward."),
]
for i, (a, b) in enumerate(rows, 4):
    ws.cell(i, 1, a).font = F(bold=True, color=TEAL if b == "" else NAVY); ws.cell(i, 2, b).font = F(); ws.cell(i, 2).alignment = WRAP
    if a == "Yellow cells": ws.cell(i, 1).fill = INPUT
ws.column_dimensions["A"].width = 26; ws.column_dimensions["B"].width = 120

# ---------- Settings ----------
st = wb.create_sheet("Settings"); title(st, "Settings — weights, targets, group factors, bands", "Yellow = editable (RDC decision). Every formula in the workbook reads from here.")
st.append([]); hdr = ["Domain key", "Domain", "Weight"]
st["A4"], st["B4"], st["C4"] = hdr
DW = {}
for i, d in enumerate(DOMS, 5):
    st.cell(i, 1, d["k"]); st.cell(i, 2, d["l"]); c = st.cell(i, 3, d["w"]); c.fill = INPUT; DW[d["k"]] = f"Settings!$C${i}"
dlast = 4 + len(DOMS)
st.cell(dlast + 1, 2, "Total").font = F(bold=True); st.cell(dlast + 1, 3, f"=SUM(C5:C{dlast})").font = F(bold=True)
m0 = dlast + 4
for j, h in enumerate(["Metric", "Domain", "Metric name", "Type", "Target", "Unit"], 1): st.cell(m0 - 1, j, h)
MT = {}
for i, m in enumerate(METS, m0):
    st.cell(i, 1, m["id"]); st.cell(i, 2, m["domain"]); st.cell(i, 3, m["l"]); st.cell(i, 4, m["type"])
    c = st.cell(i, 5, m["target"]); c.fill = INPUT; st.cell(i, 6, m["unit"]); MT[m["id"]] = f"Settings!$E${i}"
g0 = m0 + len(METS) + 3
st.cell(g0 - 1, 1, "Department group"); st.cell(g0 - 1, 2, "Target factor")
for i, g in enumerate(INST["groups"], g0):
    st.cell(i, 1, g); c = st.cell(i, 2, 1); c.fill = INPUT
GRNG = (f"Settings!$A${g0}:$A${g0+len(INST['groups'])-1}", f"Settings!$B${g0}:$B${g0+len(INST['groups'])-1}")
b0 = g0 + len(INST["groups"]) + 3
st.cell(b0 - 1, 1, "Band"); st.cell(b0 - 1, 2, "Minimum index"); st.cell(b0 - 1, 3, "Label")
BT = {}
for i, b in enumerate(SCH["bands"], b0):
    st.cell(i, 1, b[1]); c = st.cell(i, 2, b[0]); c.fill = INPUT; st.cell(i, 3, b[2]); BT[b[1]] = f"Settings!$B${i}"
for r in (4, m0 - 1, g0 - 1, b0 - 1):
    for c in st[r]:
        if c.value: c.font = F(bold=True, color="FFFFFF"); c.fill = HFILL
for col, w in zip("ABCDEF", (16, 44, 52, 10, 10, 26)): st.column_dimensions[col].width = w

# ---------- Departments ----------
dp = wb.create_sheet("Departments"); title(dp, "Departments, teams and visit schedule", "Yellow = editable. Faculty (mapping) is from the YMC priority-mapping sheet; 0 means the department is not a separate tab there.")
H = ["Code", "Department", "Group", "Faculty (mapping sheet)", "Priority areas stated", "Team no.", "Visit date", "Status", "HOD / contact", "Chairperson", "Convenor", "Notes"]
for j, h in enumerate(H, 1): c = dp.cell(3, j, h); c.font = F(bold=True, color="FFFFFF"); c.fill = HFILL; c.alignment = CENTER
for i, d in enumerate(DEPTS, R0):
    for j, v in enumerate([d["code"], d["name"], d["group"], d["faculty"], d["priorityStated"]], 1): dp.cell(i, j, v)
    for j in range(6, 13): dp.cell(i, j).fill = INPUT
    dp.cell(i, 7).number_format = "dd-mmm-yyyy"
dv = DataValidation(type="list", formula1='"Not scheduled,Scheduled,Visited,Report submitted"', allow_blank=True); dp.add_data_validation(dv); dv.add(f"H{R0}:H{RN}")
dv = DataValidation(type="whole", operator="between", formula1="1", formula2=str(INST.get("teams", 6)), allow_blank=True); dp.add_data_validation(dv); dv.add(f"F{R0}:F{RN}")
for col, w in zip("ABCDEFGHIJKL", (7, 36, 28, 11, 11, 8, 12, 16, 24, 22, 22, 30)): dp.column_dimensions[col].width = w
dp.freeze_panes = "C4"

# ---------- Department form sheets (input) + Data sheets (automatic mirrors) ----------
# One layout for every department: rows = fields, columns D–F = HOD (2024–26 or a single value in D),
# G–I = Visiting team. The same layout is used for the standalone department files.
FORM_FIRST = 9
FORM_ROWS = []          # ('meta', code, label) | ('sec', section) | ('field', field)
for code, label in [("X02", "Completed by (name)"), ("X03", "Designation / role"), ("X04", "Date of completion / visit"), ("X05", "Visiting team no.")]:
    FORM_ROWS.append(("meta", code, label))
for sec in SCH["sections"]:
    FORM_ROWS.append(("sec", sec, None))
    for f in FIELDS:
        if f["sec"] == sec["id"]: FORM_ROWS.append(("field", f, None))
ROWOF = {}
for i, item in enumerate(FORM_ROWS):
    if item[0] == "meta": ROWOF[item[1]] = FORM_FIRST + i
    elif item[0] == "field": ROWOF[item[1]["code"]] = FORM_FIRST + i
HCOL, TCOL = ["D", "E", "F"], ["G", "H", "I"]
def form_cell(code, src, year=None):
    cols = HCOL if src == "HOD" else TCOL
    f = FB.get(code)
    if f and f["kind"] == "year": return f"{cols[YEARS.index(year)]}{ROWOF[code]}"
    return f"{cols[0]}{ROWOF[code]}"

def form_sheet(ws, d, master_row=None):
    ws.sheet_properties.tabColor = "0E5F73"
    ws["A1"] = f"{d['name']} — {INST['exercise']}"; ws["A1"].font = F(size=14, bold=True, color=NAVY)
    ws["A2"] = f"{INST['name']} · {INST['committee']}" + (f" · {d['group']}" if d['group'] != d['name'] else ""); ws["A2"].font = F(size=9, italic=True, color="5B6578")
    ws["A3"] = "Form ID"; ws["A3"].font = F(bold=True); ws["B3"] = f"YMCRD-XLSX-{d['code']}"; ws["B3"].font = F(bold=True, color=TEAL)
    if master_row:
        r = master_row
        ws["A4"] = "Live"; ws["A4"].font = F(bold=True)
        ws["B4"] = f'="HOD index: "&IF(HOD_Metrics!{HM_IX}{r}="","—",TEXT(HOD_Metrics!{HM_IX}{r},"0.0")&"  ("&HOD_Metrics!{HM_BD}{r}&")")&"     Team index: "&IF(Team_Metrics!{TM_IX}{r}="","—",TEXT(Team_Metrics!{TM_IX}{r},"0.0")&"  ("&Team_Metrics!{TM_BD}{r}&")")'
        ws["B4"].font = F(bold=True, color=TEAL)
        ws["B5"] = "Type in the yellow cells: columns D–F for the HOD self-assessment, G–I for the visiting team. Everything else in the workbook updates automatically."
    else:
        ws["B4"] = "Fill the yellow cells: D–F = HOD self-assessment, G–I = visiting team (2024 · 2025 · 2026, or one value). Keep the codes in column A unchanged."
        ws["B5"] = f"Then upload this file at ymcrd.vercel.app → Upload forms, or copy cells D{FORM_FIRST}:I{FORM_FIRST+len(FORM_ROWS)-1} into sheet '{d['code']}' of the Master workbook (same layout)."
    for c in ("B4", "B5"): ws[c].alignment = Alignment(wrap_text=False)
    ws["B5"].font = F(size=9, italic=True, color="5B6578")
    for c, v in (("A6", "Code"), ("B6", "Item"), ("C6", "Answer / unit"), ("D6", "HOD self-assessment"), ("G6", "Visiting team")):
        ws[c] = v
    ws.merge_cells("D6:F6"); ws.merge_cells("G6:I6")
    for j, v in enumerate(["", "", ""] + [str(y) for y in YEARS] * 2, 1):
        if v: ws.cell(7, j, v)
    ws["B7"] = "(yearly items: one column per year · other items: first column)"
    for r in (6, 7):
        for j in range(1, 10):
            c = ws.cell(r, j); c.font = F(bold=True, color="FFFFFF", size=9 if r == 7 else 10); c.fill = HFILL; c.alignment = CENTER
    vals = {"chk": [], "verify": [], "rate": [], "tick": [], "num": []}
    for i, item in enumerate(FORM_ROWS):
        r = FORM_FIRST + i
        if item[0] == "sec":
            sec = item[1]; ws.cell(r, 1, f"{sec['id']}. {sec['title']}" + (f" — {sec['note']}" if sec["note"] else ""))
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
            ws.cell(r, 1).font = F(bold=True, color=NAVY); ws.cell(r, 1).fill = SUB; continue
        if item[0] == "meta":
            code, label, kind, team_only = item[1], item[2], "meta", False
        else:
            f = item[1]; code, label, kind = f["code"], f["label"] + (f" ({f['unit']})" if f.get("unit") and f["unit"] != "number" else ""), f["kind"]
            team_only = "HOD" not in f["forms"]
            if code == "N10": kind = "text"
        ws.cell(r, 1, code).font = F(bold=True, color=TEAL); ws.cell(r, 2, label).alignment = WRAP
        ws.cell(r, 3, {"chk": "Y/P/N/NA", "verify": "Y/P/N", "rate": "1–5", "tick": "Y if needed", "text": "text", "meta": "text", "year": "number / year", "num": "number"}[kind]).font = F(size=8, color="5B6578")
        for cols, side in ((HCOL, "HOD"), (TCOL, "TEAM")):
            grey = side == "HOD" and team_only
            if kind == "year":
                for c in cols:
                    cell = ws[f"{c}{r}"]; cell.fill = GREYF if grey else INPUT; cell.border = BOX
                if not grey: vals["num"].append(f"{cols[0]}{r}:{cols[-1]}{r}")
            else:
                ws.merge_cells(f"{cols[0]}{r}:{cols[-1]}{r}")
                cell = ws[f"{cols[0]}{r}"]; cell.fill = GREYF if grey else INPUT; cell.border = BOX
                if kind in ("text", "meta"): cell.alignment = WRAP
                elif kind == "num" and not grey: vals["num"].append(f"{cols[0]}{r}")
                if kind in vals and kind != "num" and not grey: vals[kind].append(f"{cols[0]}{r}")
        if kind == "text": ws.row_dimensions[r].height = 60
    for kind, f1, typ, kw in (("chk", '"Y,P,N,NA"', "list", {}), ("verify", '"Y,P,N"', "list", {}), ("tick", '"Y"', "list", {}),
                              ("rate", "1", "whole", {"operator": "between", "formula2": "5"}), ("num", "0", "decimal", {"operator": "greaterThanOrEqual"})):
        if vals[kind]:
            v = DataValidation(type=typ, formula1=f1, allow_blank=True, **kw); ws.add_data_validation(v)
            for rg in vals[kind]: v.add(rg)
    for col, w in zip("ABCDEFGHI", (7, 58, 12, 10, 10, 10, 10, 10, 10)): ws.column_dimensions[col].width = w
    ws.freeze_panes = f"D{FORM_FIRST}"
    ws.print_title_rows = "6:7"; ws.page_setup.orientation = "portrait"; ws.page_setup.fitToWidth = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToHeight = 0

def data_sheet(name, src):
    ws = wb.create_sheet(name)
    ws["A1"], ws["B1"], ws["C1"], ws["D1"] = "Code", "Department", "Group", "X02 Completed by"
    ws["A2"] = f"AUTOMATIC — mirrors the {'HOD' if src=='HOD' else 'visiting-team'} columns of the department sheets. Do not type here."
    ws["A2"].font = F(bold=True, color="B5441B")
    for j, (k, f, y) in enumerate(COLS, DATA_FIRST):
        c1 = ws.cell(1, j, k); c1.font = F(bold=True, color="FFFFFF"); c1.fill = HFILL; c1.alignment = CENTER
        c2 = ws.cell(2 if j > DATA_FIRST + 3 else 3, j, None)
        c3 = ws.cell(3, j, f["label"] + (f" ({y})" if y else "")); c3.font = F(size=8); c3.alignment = WRAP; c3.fill = SUB
        ws.column_dimensions[L(j)].width = 30 if f["kind"] == "text" else 9
    for c in "ABCD": ws[f"{c}1"].font = F(bold=True, color="FFFFFF"); ws[f"{c}1"].fill = HFILL
    ws.row_dimensions[3].height = 64
    for i, d in enumerate(DEPTS):
        r = R0 + i; sh = f"'{d['code']}'"
        ws.cell(r, 1, f"=Departments!A{r}"); ws.cell(r, 2, f"=Departments!B{r}"); ws.cell(r, 3, f"=Departments!C{r}")
        x = form_cell("X02", src); ws.cell(r, 4, f'=IF({sh}!{x}="","",{sh}!{x})')
        for j, (k, f, y) in enumerate(COLS, DATA_FIRST):
            x = form_cell(f["code"], src, y); ws.cell(r, j, f'=IF({sh}!{x}="","",{sh}!{x})')
    ws.column_dimensions["A"].width = 7; ws.column_dimensions["B"].width = 32; ws.column_dimensions["C"].width = 18; ws.column_dimensions["D"].width = 18
    ws.freeze_panes = ws.cell(R0, DATA_FIRST)
    return ws
data_sheet("HOD_Data", "HOD"); data_sheet("Team_Data", "TEAM")

# ---------- Metrics sheets ----------
def fsum(data, code, r):
    f = FB[code]
    if f["kind"] == "year":
        return f"SUM({data}!{COL[code+'_'+str(YEARS[0])]}{r}:{COL[code+'_'+str(YEARS[-1])]}{r})"
    return f"N({data}!{COL[code]}{r})"
def terms(data, lst, r): return "+".join((f"{w}*" if w != 1 else "") + fsum(data, c, r) for c, w in lst)

def metrics_sheet(name, data):
    ws = wb.create_sheet(name)
    title(ws, f"{name.replace('_', ' ')} — calculated (do not type)", "Values → scores (0–100 vs target) → domain scores → R&D Index → band. Blank when the department has no data.")
    head = ["Code", "Department", "Group", "Values entered", "Faculty used"]
    mcol0 = len(head) + 1
    head += [f"{m['id']} {m['l']}" for m in METS] + [f"Score {m['id']}" for m in METS] + [f"Domain: {d['l']}" for d in DOMS] + ["R&D Index", "Band"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h); c.font = F(bold=True, size=8, color="FFFFFF"); c.fill = HFILL; c.alignment = CENTER
    ws.row_dimensions[3].height = 72
    MV = {m["id"]: L(mcol0 + i) for i, m in enumerate(METS)}
    MS = {m["id"]: L(mcol0 + len(METS) + i) for i, m in enumerate(METS)}
    DC = {d["k"]: L(mcol0 + 2 * len(METS) + i) for i, d in enumerate(DOMS)}
    IX = L(mcol0 + 2 * len(METS) + len(DOMS)); BD = L(mcol0 + 2 * len(METS) + len(DOMS) + 1)
    jrng = lambda sec: (COL[[f["code"] for f in FIELDS if f["sec"] == sec][0]], COL[[f["code"] for f in FIELDS if f["sec"] == sec][-1]])
    J1, J2 = jrng("J"); K1, K2 = jrng("K")
    for i in range(ND):
        r = R0 + i; has = f"$D{r}>0"
        ws.cell(r, 1, f"=Departments!A{r}"); ws.cell(r, 2, f"=Departments!B{r}"); ws.cell(r, 3, f"=Departments!C{r}")
        ws.cell(r, 4, f"=SUMPRODUCT(--(LEN({data}!{COL[COLS[0][0]]}{r}:{LASTDATA}{r})>0))")
        ws.cell(r, 5, f'=IF(N({data}!{COL["A01"]}{r})>0,{data}!{COL["A01"]}{r},IF(Departments!D{r}>0,Departments!D{r},""))')
        for m in METS:
            if m["type"] == "perFac": fx = f'=IF(AND({has},$E{r}<>""),({terms(data, m["num"], r)})/$E{r},"")'
            elif m["type"] == "ratio":
                den = terms(data, m["den"], r); fx = f'=IF(AND({has},({den})>0),({terms(data, m["num"], r)})/({den})*100,"")'
            elif m["type"] == "direct": fx = f'=IF({data}!{COL[m["code"]]}{r}="","",{data}!{COL[m["code"]]}{r})'
            elif m["type"] == "chk":
                rg = f"{data}!{J1}{r}:{J2}{r}"; n = f'(COUNTIF({rg},"Y")+COUNTIF({rg},"P")+COUNTIF({rg},"N"))'
                fx = f'=IF({n}=0,"",(COUNTIF({rg},"Y")+0.5*COUNTIF({rg},"P"))/{n}*100)'
            else:
                rg = f"{data}!{K1}{r}:{K2}{r}"; fx = f'=IF(COUNT({rg})=0,"",AVERAGE({rg})/5*100)'
            c = ws.cell(r, mcol0 + METS.index(m), fx); c.number_format = "0.00"
            tgt = MT[m["id"]] + (f"*INDEX({GRNG[1]},MATCH($C{r},{GRNG[0]},0))" if m["type"] == "perFac" else "")
            c = ws[f"{MS[m['id']]}{r}"]; c.value = f'=IF({MV[m["id"]]}{r}="","",MIN(100,{MV[m["id"]]}{r}/({tgt})*100))'; c.number_format = "0.0"
        for d in DOMS:
            ids = [m["id"] for m in METS if m["domain"] == d["k"]]; rg = f"{MS[ids[0]]}{r}:{MS[ids[-1]]}{r}"
            zero = '""' if d["k"] == "rate" else f'IF({has},0,"")'
            c = ws[f"{DC[d['k']]}{r}"]; c.value = f'=IF(COUNT({rg})=0,{zero},AVERAGE({rg}))'; c.number_format = "0.0"
        nonrate = [d for d in DOMS if d["k"] != "rate"]
        numr = "+".join(f"{DW[d['k']]}*N({DC[d['k']]}{r})" for d in nonrate); denr = "+".join(DW[d["k"]] for d in nonrate)
        rc = f"{DC['rate']}{r}"
        c = ws[f"{IX}{r}"]; c.value = f'=IF(NOT({has}),"",ROUND(({numr}+IF(ISNUMBER({rc}),{DW["rate"]}*{rc},0))/({denr}+IF(ISNUMBER({rc}),{DW["rate"]},0)),1))'; c.number_format = "0.0"; c.font = F(bold=True)
        ws[f"{BD}{r}"] = f'=IF({IX}{r}="","",IF({IX}{r}>={BT["A+"]},"A+",IF({IX}{r}>={BT["A"]},"A",IF({IX}{r}>={BT["B"]},"B",IF({IX}{r}>={BT["C"]},"C","D")))))'
    ws.column_dimensions["A"].width = 7; ws.column_dimensions["B"].width = 30; ws.column_dimensions["C"].width = 16
    for j in range(4, len(head) + 1): ws.column_dimensions[L(j)].width = 9
    ws.freeze_panes = "D4"
    ws.conditional_formatting.add(f"{MS[METS[0]['id']]}{R0}:{DC[DOMS[-1]['k']]}{RN}", ColorScaleRule(start_type="num", start_value=0, start_color="F7FBFC", end_type="num", end_value=100, end_color="3E8597"))
    return dict(MV=MV, MS=MS, DC=DC, IX=IX, BD=BD)
HM = metrics_sheet("HOD_Metrics", "HOD_Data"); TM = metrics_sheet("Team_Metrics", "Team_Data")
HM_IX, HM_BD, TM_IX, TM_BD = HM["IX"], HM["BD"], TM["IX"], TM["BD"]
for i, d in enumerate(DEPTS):
    form_sheet(wb.create_sheet(d["code"]), d, master_row=R0 + i)

# ---------- Summary ----------
sm = wb.create_sheet("Summary", 1)
title(sm, "Summary — R&D Index by department", "Basis = visiting-team entry when present, otherwise HOD self-assessment.")
H = ["Code", "Department", "Group", "Team no.", "Status", "HOD index", "HOD band", "Team index", "Team band", "Basis", "Index (basis)", "Band (basis)", "Team − HOD", "Rank"] + [f"{d['l']}" for d in DOMS] + ["Faculty", "Indexed papers 2024–26", "Q1 papers", "External funding (₹ lakh)", "Patents + copyrights"]
for j, h in enumerate(H, 1): c = sm.cell(3, j, h); c.font = F(bold=True, size=8, color="FFFFFF"); c.fill = HFILL; c.alignment = CENTER
sm.row_dimensions[3].height = 60
for i in range(ND):
    r = R0 + i
    sm[f"A{r}"] = f"=Departments!A{r}"; sm[f"B{r}"] = f"=Departments!B{r}"; sm[f"C{r}"] = f"=Departments!C{r}"
    sm[f"D{r}"] = f'=IF(Departments!F{r}="","",Departments!F{r})'; sm[f"E{r}"] = f'=IF(Departments!H{r}="","Not scheduled",Departments!H{r})'
    sm[f"F{r}"] = f"=HOD_Metrics!{HM['IX']}{r}"; sm[f"G{r}"] = f"=HOD_Metrics!{HM['BD']}{r}"
    sm[f"H{r}"] = f"=Team_Metrics!{TM['IX']}{r}"; sm[f"I{r}"] = f"=Team_Metrics!{TM['BD']}{r}"
    sm[f"J{r}"] = f'=IF(ISNUMBER(H{r}),"Team",IF(ISNUMBER(F{r}),"HOD",""))'
    sm[f"K{r}"] = f'=IF(J{r}="Team",H{r},IF(J{r}="HOD",F{r},""))'
    sm[f"L{r}"] = f'=IF(J{r}="Team",I{r},IF(J{r}="HOD",G{r},""))'
    sm[f"M{r}"] = f'=IF(AND(ISNUMBER(F{r}),ISNUMBER(H{r})),H{r}-F{r},"")'
    sm[f"N{r}"] = f'=IF(ISNUMBER(K{r}),RANK(K{r},$K${R0}:$K${RN},0),"")'
    for j, d in enumerate(DOMS):
        c = sm.cell(r, 15 + j, f'=IF(J{r}="Team",Team_Metrics!{TM["DC"][d["k"]]}{r},IF(J{r}="HOD",HOD_Metrics!{HM["DC"][d["k"]]}{r},""))'); c.number_format = "0"
    k = 15 + len(DOMS)
    def bs(code): return f'IF(J{r}="Team",{fsum("Team_Data", code, r)},IF(J{r}="HOD",{fsum("HOD_Data", code, r)},0))'
    sm.cell(r, k, f'=IF(J{r}="Team",Team_Metrics!E{r},IF(J{r}="HOD",HOD_Metrics!E{r},Departments!D{r}))')
    sm.cell(r, k + 1, f"={bs('D01')}"); sm.cell(r, k + 2, f"={bs('D02')}")
    sm.cell(r, k + 3, f"={bs('C02')}+{bs('C03')}+{bs('C04')}"); sm.cell(r, k + 4, f"={bs('G01')}+{bs('G02')}+{bs('G04')}")
    for col in "FHKM": sm[f"{col}{r}"].number_format = "0.0"
sm.column_dimensions["A"].width = 7; sm.column_dimensions["B"].width = 32; sm.column_dimensions["C"].width = 18
for j in range(4, len(H) + 1): sm.column_dimensions[L(j)].width = 9.5
sm.freeze_panes = "C4"
sm.conditional_formatting.add(f"O{R0}:{L(14+len(DOMS))}{RN}", ColorScaleRule(start_type="num", start_value=0, start_color="F7FBFC", end_type="num", end_value=100, end_color="3E8597"))
sm.conditional_formatting.add(f"K{R0}:K{RN}", ColorScaleRule(start_type="num", start_value=0, start_color="F7FBFC", end_type="num", end_value=100, end_color="0E5F73"))

# ---------- Dashboard ----------
db = wb.create_sheet("Dashboard", 1)
title(db, f"Dashboard — {INST['name']} R&D assessment", "Updates automatically from Summary.")
k = 15 + len(DOMS)
kp = [("Departments", f"=COUNTA(Summary!A{R0}:A{RN})"), ("Assessed (any entry)", f"=COUNT(Summary!K{R0}:K{RN})"),
      ("HOD entries", f"=COUNT(Summary!F{R0}:F{RN})"), ("Team entries", f"=COUNT(Summary!H{R0}:H{RN})"),
      ("Mean R&D Index", f'=IFERROR(ROUND(AVERAGE(Summary!K{R0}:K{RN}),1),"")'), ("Median R&D Index", f'=IFERROR(MEDIAN(Summary!K{R0}:K{RN}),"")'),
      ("Indexed papers 2024–26", f"=SUM(Summary!{L(k+1)}{R0}:{L(k+1)}{RN})"), ("Q1 papers", f"=SUM(Summary!{L(k+2)}{R0}:{L(k+2)}{RN})"),
      ("External funding (₹ lakh)", f"=SUM(Summary!{L(k+3)}{R0}:{L(k+3)}{RN})"), ("Patents + copyrights", f"=SUM(Summary!{L(k+4)}{R0}:{L(k+4)}{RN})"),
      ("Visits done / reports submitted", f'=COUNTIF(Summary!E{R0}:E{RN},"Visited")+COUNTIF(Summary!E{R0}:E{RN},"Report submitted")')]
for i, (a, f) in enumerate(kp, 4):
    db.cell(i, 1, a).font = F(bold=True); c = db.cell(i, 2, f); c.font = F(bold=True, size=12, color=TEAL)
db.cell(4, 4, "Band").font = F(bold=True); db.cell(4, 5, "Departments").font = F(bold=True)
for i, b in enumerate(SCH["bands"], 5):
    db.cell(i, 4, f"{b[1]} {b[2]}"); db.cell(i, 5, f'=COUNTIF(Summary!L{R0}:L{RN},"{b[1]}")')
db.cell(4, 7, "Domain").font = F(bold=True); db.cell(4, 8, "Institute mean").font = F(bold=True)
for i, d in enumerate(DOMS, 5):
    db.cell(i, 7, d["l"]); c = db.cell(i, 8, f'=IFERROR(AVERAGE(Summary!{L(15+DOMS.index(d))}{R0}:{L(15+DOMS.index(d))}{RN}),"")'); c.number_format = "0.0"
db.cell(4, 10, "Department group").font = F(bold=True); db.cell(4, 11, "Mean index").font = F(bold=True); db.cell(4, 12, "Assessed").font = F(bold=True)
for i, g in enumerate(INST["groups"], 5):
    db.cell(i, 10, g); c = db.cell(i, 11, f'=IFERROR(AVERAGEIF(Summary!C{R0}:C{RN},J{i},Summary!K{R0}:K{RN}),"")'); c.number_format = "0.0"
    db.cell(i, 12, f'=COUNTIFS(Summary!C{R0}:C{RN},J{i},Summary!K{R0}:K{RN},">=0")')
for col, w in zip("ABCDEFGHIJKL", (30, 12, 2, 26, 12, 2, 44, 14, 2, 30, 12, 10)): db.column_dimensions[col].width = w
def bar(title_, cats, vals, anchor, horiz=True, h=12, w=22):
    ch = BarChart(); ch.type = "bar" if horiz else "col"; ch.title = title_; ch.style = 10
    ch.add_data(vals, titles_from_data=False); ch.set_categories(cats); ch.legend = None
    ch.y_axis.scaling.min = 0; ch.y_axis.scaling.max = 100; ch.height = h; ch.width = w
    ch.roundedCorners = False; ch.x_axis.delete = False; ch.y_axis.delete = False
    if ch.title: ch.title.overlay = False
    ch.series[0].graphicalProperties.solidFill = "3E8597"
    db.add_chart(ch, anchor)
bar("Institute mean by domain", Reference(db, min_col=7, min_row=5, max_row=4 + len(DOMS)), Reference(db, min_col=8, min_row=5, max_row=4 + len(DOMS)), "A18", h=9, w=16)
bar("Mean index by group", Reference(db, min_col=10, min_row=5, max_row=4 + len(INST["groups"])), Reference(db, min_col=11, min_row=5, max_row=4 + len(INST["groups"])), "G18", h=9, w=16)
bar("R&D Index by department (basis)", Reference(sm, min_col=2, min_row=R0, max_row=RN), Reference(sm, min_col=11, min_row=R0, max_row=RN), "A38", h=24, w=30)

# ---------- Dept_Profile ----------
pf = wb.create_sheet("Dept_Profile", 2)
title(pf, "Department profile (printable)", "Choose a department in B3. Every value below updates.")
pf["A3"] = "Department"; pf["A3"].font = F(bold=True); pf["B3"] = DEPTS[0]["name"]; pf["B3"].fill = INPUT; pf["B3"].font = F(bold=True, size=12, color=TEAL)
v = DataValidation(type="list", formula1=f"=Departments!$B${R0}:$B${RN}", allow_blank=False); pf.add_data_validation(v); v.add("B3")
pf["D3"] = "Row"; pf["E3"] = f"=MATCH(B3,Departments!$B${R0}:$B${RN},0)+{R0-1}"; pf["D3"].font = F(color="999999"); pf["E3"].font = F(color="999999")
ix = lambda sheet, col: f'INDEX({sheet}!${col}:${col},$E$3)'
info = [("Group", ix("Departments", "C")), ("Team / visit", f'{ix("Departments","F")}&"  ·  "&IF({ix("Departments","G")}="","no date",TEXT({ix("Departments","G")},"dd-mmm-yyyy"))&"  ·  "&{ix("Departments","H")}'),
        ("HOD index / band", f'{ix("HOD_Metrics",HM["IX"])}&"  "&{ix("HOD_Metrics",HM["BD"])}'), ("Team index / band", f'{ix("Team_Metrics",TM["IX"])}&"  "&{ix("Team_Metrics",TM["BD"])}')]
for i, (a, f) in enumerate(info, 4): pf.cell(i, 1, a).font = F(bold=True); pf.cell(i, 2, "=" + f)
r = 9
for j, h in enumerate(["Domain / metric", "Unit", "HOD value", "Team value", "HOD score", "Team score", "Target"], 1):
    c = pf.cell(r, j, h); c.font = F(bold=True, color="FFFFFF"); c.fill = HFILL
r += 1
for d in DOMS:
    pf.cell(r, 1, d["l"]).font = F(bold=True, color=TEAL); c1 = pf.cell(r, 5, "=" + ix("HOD_Metrics", HM["DC"][d["k"]])); c2 = pf.cell(r, 6, "=" + ix("Team_Metrics", TM["DC"][d["k"]]))
    c1.number_format = c2.number_format = "0.0"; c1.font = c2.font = F(bold=True); r += 1
    for m in [m for m in METS if m["domain"] == d["k"]]:
        pf.cell(r, 1, f"   {m['id']} {m['l']}"); pf.cell(r, 2, m["unit"]).font = F(size=8, color="5B6578")
        for j, (sh, mp, key) in enumerate([("HOD_Metrics", HM, "MV"), ("Team_Metrics", TM, "MV"), ("HOD_Metrics", HM, "MS"), ("Team_Metrics", TM, "MS")], 3):
            c = pf.cell(r, j, "=" + ix(sh, mp[key][m["id"]])); c.number_format = "0.00" if key == "MV" else "0.0"
        pf.cell(r, 7, "=" + MT[m["id"]]); r += 1
r += 1
for j, h in enumerate(["Year-wise indicator", "Code"] + [f"HOD {y}" for y in YEARS] + [f"Team {y}" for y in YEARS], 1):
    c = pf.cell(r, j, h); c.font = F(bold=True, color="FFFFFF"); c.fill = HFILL
r += 1
for f in [f for f in FIELDS if f["kind"] == "year"]:
    pf.cell(r, 1, f["label"]); pf.cell(r, 2, f["code"]).font = F(size=8, color="5B6578")
    for j, y in enumerate(YEARS): pf.cell(r, 3 + j, f'=IF({ix("HOD_Data", COL[f["code"]+"_"+str(y)])}="","",{ix("HOD_Data", COL[f["code"]+"_"+str(y)])})')
    for j, y in enumerate(YEARS): pf.cell(r, 6 + j, f'=IF({ix("Team_Data", COL[f["code"]+"_"+str(y)])}="","",{ix("Team_Data", COL[f["code"]+"_"+str(y)])})')
    r += 1
r += 1
for code in ("L01", "L02", "L03", "L04", "L05", "L07"):
    pf.cell(r, 1, f"{FB[code]['label']} — team").font = F(bold=True); c = pf.cell(r, 2, f'=IF({ix("Team_Data", COL[code])}="","",{ix("Team_Data", COL[code])})'); c.alignment = WRAP; pf.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8); pf.row_dimensions[r].height = 45; r += 1
    pf.cell(r, 1, f"{FB[code]['label']} — HOD").font = F(bold=True); c = pf.cell(r, 2, f'=IF({ix("HOD_Data", COL[code])}="","",{ix("HOD_Data", COL[code])})'); c.alignment = WRAP; pf.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8); pf.row_dimensions[r].height = 45; r += 1
for col, w in zip("ABCDEFGH", (52, 18, 11, 11, 11, 11, 11, 11)): pf.column_dimensions[col].width = w
pf.print_area = f"A1:H{r}"; pf.page_setup.orientation = "portrait"; pf.page_setup.fitToWidth = 1; pf.sheet_properties.pageSetUpPr.fitToPage = True; pf.page_setup.fitToHeight = 0

# ---------- SWOT ----------
sw = wb.create_sheet("SWOT")
title(sw, "Consolidated SWOT, thrust areas and recommendations", "Pulled from HOD_Data and Team_Data.")
H = ["Code", "Department", "Source", "Strengths", "Weaknesses", "Opportunities", "Threats", "Thrust areas", "SDGs", "Recommendations"]
for j, h in enumerate(H, 1): c = sw.cell(3, j, h); c.font = F(bold=True, color="FFFFFF"); c.fill = HFILL
r = 4
for i in range(ND):
    dr = R0 + i
    for src in ("Team_Data", "HOD_Data"):
        sw.cell(r, 1, f"=Departments!A{dr}"); sw.cell(r, 2, f"=Departments!B{dr}"); sw.cell(r, 3, "Team" if src == "Team_Data" else "HOD")
        for j, code in enumerate(("L01", "L02", "L03", "L04", "L05", "L06", "L07"), 4):
            c = sw.cell(r, j, f'=IF({src}!{COL[code]}{dr}="","",{src}!{COL[code]}{dr})'); c.alignment = WRAP
        r += 1
for col, w in zip("ABCDEFGHIJ", (7, 30, 7, 34, 34, 34, 34, 28, 10, 40)): sw.column_dimensions[col].width = w
sw.freeze_panes = "D4"; sw.auto_filter.ref = f"A3:J{r-1}"

# ---------- Field dictionary ----------
fd = wb.create_sheet("Field_Dictionary")
for j, h in enumerate(["Code", "Section", "Field", "Type", "Unit", "On forms", "Data column"], 1): c = fd.cell(1, j, h); c.font = F(bold=True, color="FFFFFF"); c.fill = HFILL
for i, f in enumerate(FIELDS, 2):
    fd.append([f["code"], f["sec"], f["label"], f["kind"], f.get("unit", ""), "/".join(f["forms"]),
               ", ".join(COL[k] for k, ff, y in COLS if ff["code"] == f["code"])])
for col, w in zip("ABCDEFG", (8, 8, 60, 8, 10, 10, 18)): fd.column_dimensions[col].width = w

for s in wb.worksheets:
    for row in s.iter_rows():
        for c in row:
            if c.font and c.font.name != "Arial": c.font = Font(name="Arial", size=c.font.size or 10, bold=c.font.bold, italic=c.font.italic, color=c.font.color)
order = ["Start Here", "Dashboard", "Summary", "Dept_Profile", "Departments"] + [d["code"] for d in DEPTS] + ["Settings", "SWOT", "HOD_Data", "Team_Data", "HOD_Metrics", "Team_Metrics", "Field_Dictionary"]
wb._sheets = [wb[n] for n in order]; wb.active = 0
os.makedirs(os.path.join(ROOT, "excel"), exist_ok=True)
out = os.path.join(ROOT, "excel", "YMC_RD_Master_Workbook.xlsx"); wb.save(out); print("saved", out, len(wb.sheetnames), "sheets")
# ---------- standalone department files ----------
ddir = os.path.join(ROOT, "excel", "departments"); os.makedirs(ddir, exist_ok=True)
for d in DEPTS:
    w2 = Workbook(); ws2 = w2.active; ws2.title = "Form"; form_sheet(ws2, d)
    for row in ws2.iter_rows():
        for c in row:
            if c.font and c.font.name != "Arial": c.font = Font(name="Arial", size=c.font.size or 10, bold=c.font.bold, italic=c.font.italic, color=c.font.color)
    w2.save(os.path.join(ddir, f"YMCRD_{d['code']}.xlsx"))
print(len(DEPTS), "department files in", ddir)
