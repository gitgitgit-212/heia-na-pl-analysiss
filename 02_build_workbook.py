"""Builds HEIA_NA_PL_Model.xlsx: lookup-driven master P&L, ratios, bridges, segments, regions, charts, checks, DQ log.
Reads the cleaned CSVs produced by 01_clean_and_analyse.py. Every analytical cell is an Excel formula (INDEX/MATCH)."""
import json, pandas as pd, numpy as np, openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.chart import BarChart, LineChart, Reference, Series
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment

D = "/mnt/user-data/outputs/data/"; OUT = "/mnt/user-data/outputs/HEIA_NA_PL_Model.xlsx"
YEARS = list(range(2017, 2025)); YC = [CL(i) for i in range(3, 11)]          # C..J
fact = pd.read_csv(D + "fact_pl.csv"); seg = pd.read_csv(D + "fact_segment.csv"); geo = pd.read_csv(D + "fact_region_as_reported.csv")
ops = pd.read_csv(D + "fact_operations.csv"); dic = pd.read_csv(D + "dim_line_item.csv")
src = openpyxl.load_workbook("/mnt/user-data/uploads/HEIA_NA_Equity_Bloomberg_Extract_SYNTHETIC.xlsx")
opd_tot = {y: float(str(src["OPEX DETAIL"].cell(13, 3 + i).value).replace(",", "")) for i, y in enumerate(YEARS)}

# ---------- styles
NAVY, BLUE, GREEN, GREY = "1F3864", "0000FF", "008000", "7F7F7F"
F = lambda **k: Font(name="Arial", size=k.pop("size", 10), **k)
FILL = lambda c: PatternFill("solid", start_color=c, end_color=c)
thin = Side(style="thin", color="808080"); TOP = Border(top=thin); BOT = Border(bottom=thin)
NUM = '#,##0;(#,##0);"-"'; NUM1 = '#,##0.0;(#,##0.0);"-"'; PCT = '0.0%;(0.0%);"-"'; PP = '0.00;(0.00);"-"'; EPS = '0.00;(0.00);"-"'
def put(ws, ref, v, fmt=None, color=None, bold=False, fill=None, italic=False, align=None, size=10, wrap=False):
    c = ws[ref]; c.value = v; c.font = F(color=color, bold=bold, italic=italic, size=size)
    if fmt: c.number_format = fmt
    if fill: c.fill = FILL(fill)
    if align or wrap: c.alignment = Alignment(horizontal=align, wrap_text=wrap, vertical="top" if wrap else None)
    return c
def title(ws, t, sub):
    put(ws, "A1", t, bold=True, size=14, color=NAVY); put(ws, "A2", sub, italic=True, color=GREY)
def header(ws, row, labels, first_col=1, years_from=None):
    for i, l in enumerate(labels):
        c = ws.cell(row, first_col + i); c.value = l; c.font = F(bold=True, color="FFFFFF"); c.fill = FILL(NAVY)
        c.alignment = Alignment(horizontal="center" if i else "left", wrap_text=True, vertical="center")
def widths(ws, d):
    for k, v in d.items(): ws.column_dimensions[k].width = v
def page(ws, area, tall=0, land=True):
    ws.print_area = area; ws.page_setup.orientation = "landscape" if land else "portrait"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = tall
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.sheet_view.showGridLines = False

wb = Workbook(); wb.remove(wb.active)
names = ["Summary", "Master_PL", "Lookup_Tool", "Ratios", "Bridges", "Segments", "Regional", "Charts", "Checks", "Lookup_Dict", "Label_Match", "Clean_Data", "DQ_Log", "README"]
W = {n: wb.create_sheet(n) for n in names}

# ============================================================ Clean_Data (long, tidy; blue = hard-coded cleaned inputs)
ws = W["Clean_Data"]; header(ws, 1, ["Key (code|year)", "Dataset", "Code", "Label", "Fiscal year", "Value", "Unit", "Placeholder in source", "Fix applied"])
rows = []
for r in fact.itertuples():
    fx = "; ".join(x for x in ["Unit x1/1000 (thousands->millions)" if r.unit_fix else "", "Sign flipped (shown positive in source)" if r.sign_fix else "",
                              "N/A -> 0 (no disc. ops; NI total = NI cont.)" if (r.placeholder == "NA" and r.code == "IS_NIDISC") else ""] if x)
    rows.append(["Income statement", r.code, r.label, r.fiscal_year, r.value_model_eur, r.unit, r.placeholder if isinstance(r.placeholder, str) else "", fx])
for r in seg.itertuples():
    if pd.notna(r.value): rows.append(["Segment: " + r.dimension, r.code, r.member, r.fiscal_year, r.value, "EUR mn", "", ""])
for r in geo.itertuples():
    if pd.notna(r.value) and r.placeholder != "NIL": rows.append(["Region (as reported, " + r.regime + ")", r.code, r.region, r.fiscal_year, r.value, "EUR mn", "", ""])
for r in ops.itertuples():
    rows.append(["Operations", "OP_VOL", "Beer volume (mn hl)", r.fiscal_year, r.beer_volume_mn_hl, "mn hl", "", ""])
    rows.append(["Operations", "OP_EMP", "Employees (FTE, year-end)", r.fiscal_year, r.employees_fte, "FTE", "", ""])
for y in YEARS: rows.append(["Opex detail", "OPD_TOT", "OPEX DETAIL total (incl. impairment)", y, opd_tot[y], "EUR mn", "", ""])
for i, r in enumerate(rows, start=2):
    put(ws, f"A{i}", f'=C{i}&"|"&E{i}')
    for j, v in enumerate(r): put(ws, f"{CL(j+2)}{i}", v, color=BLUE if j == 4 else None, fmt=('#,##0.00' if j == 4 else None))
NCD = len(rows) + 1; ws.freeze_panes = "A2"; widths(ws, {"A": 18, "B": 34, "C": 13, "D": 40, "E": 11, "F": 12, "G": 12, "H": 14, "I": 42}); ws.auto_filter.ref = f"A1:I{NCD}"
KEY, VAL = f"Clean_Data!$A$2:$A${NCD}", f"Clean_Data!$F$2:$F${NCD}"
LK = lambda code, ycell, fb='"n.d."': f'IFERROR(INDEX({VAL},MATCH({code}&"|"&{ycell},{KEY},0)),{fb})'

# ============================================================ Lookup_Dict
ws = W["Lookup_Dict"]; title(ws, "Line-item dictionary (Table 1 of source, completed)", "Yellow = code blank in the source dictionary and added by the analyst. Blue = hard-coded reference data.")
header(ws, 4, ["Line Item Code", "Line Item Description", "Statement Group", "Sign Convention", "Source status", "Normalised label (formula)"])
d2 = dic.copy(); extra = pd.DataFrame([["OP_VOL", "Beer volume (mn hl)", "Operating metric", "Positive", False], ["OP_EMP", "Employees (FTE, year-end)", "Operating metric", "Positive", False]], columns=d2.columns)
d2 = pd.concat([d2, extra], ignore_index=True)
NORMF = lambda ref: f'TRIM(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(LOWER({ref}),CHAR(160)," "),"&","and"),"amortisation","amortization"))'
for i, r in enumerate(d2.itertuples(), start=5):
    added = bool(r.code_added_by_analyst) or r.code in ("OP_VOL", "OP_EMP")
    for j, v in enumerate([r.code, r.desc, r.group, r.sign]): put(ws, f"{CL(j+1)}{i}", v, color=BLUE, fill="FFFF00" if (added and j == 0) else None)
    put(ws, f"E{i}", "Added by analyst (blank / absent in source)" if added else "In source")
    put(ws, f"F{i}", "=" + NORMF(f"B{i}"))
DE = 4 + len(d2); widths(ws, {"A": 16, "B": 40, "C": 20, "D": 16, "E": 40, "F": 44}); ws.freeze_panes = "A5"
DC, DB, DG, DS, DF = [f"Lookup_Dict!${c}$5:${c}${DE}" for c in "ABCDF"]

# ============================================================ Label_Match
ws = W["Label_Match"]; title(ws, "Label normalisation demo: extract labels -> dictionary codes", "TRIM + SUBSTITUTE(CHAR(160)) + & -> 'and' + British -> American spelling; exact match (0) only")
header(ws, 4, ["Label as extracted (raw, incl. spaces)", "Normalised (formula)", "Matched code (exact match)", "Length raw", "Length trimmed"])
raw_labels = ["     On-Trade", "     Off-Trade ", "     Digital  B2B (eB2B)", "     Export & Other", "  Total Revenue (incl. Excise)", "  Excise Tax Expense", "  Net Revenue", "  Cost of Sales", "  GROSS PROFIT",
              "  Other Income", "        Personnel Expenses", "        Marketing & Selling Expenses", "        Distribution & Logistics", "        General & Administrative", "        Depreciation & Amortisation",
              "  Total Operating Expenses", "  Impairment of PP&E and Goodwill", "  OPERATING PROFIT (EBIT)", "  Share of Net Profit of Associates & JVs", "  Interest Income", "  Interest Expense",
              "  Other Net Finance Income/(Expense)", "  Income Before Taxes", "  Income Tax Expense", "  Net Income from Continuing Ops.", "  Net Income from Disc. Operations", "  Net Income (Total)", "  Less: Minority Interest",
              "  NET INCOME ATTRIB. TO SHAREHOLDERS", "  Basic EPS", "  Diluted EPS", "  Wtd. Avg Shares - Basic (mn)", "  Wtd. Avg Shares - Diluted (mn)", "  Dividend Per Share (DPS)", "  Net Revenue Growth  Y/Y"]
for i, l in enumerate(raw_labels, start=5):
    put(ws, f"A{i}", l, color=BLUE); put(ws, f"B{i}", "=" + NORMF(f"A{i}")); put(ws, f"C{i}", f'=IFERROR(INDEX({DC},MATCH(B{i},{DF},0)),"NO MATCH - ratio row, not a line item")')
    put(ws, f"D{i}", f"=LEN(A{i})"); put(ws, f"E{i}", f"=LEN(B{i})")
put(ws, "A41", "Reported ratio rows (growth, margins, ETR) intentionally have no code: they are recomputed in the Ratios sheet.", italic=True, color=GREY)
widths(ws, {"A": 44, "B": 44, "C": 36, "D": 11, "E": 13})

# ============================================================ Master_PL
ws = W["Master_PL"]; title(ws, "HEIA NA Equity - Master P&L, FY2017-FY2024 (EUR mn, except per-share, shares and operating metrics)", "Every figure is an INDEX/MATCH lookup into Clean_Data on the key 'code|year'. Costs negative. Source: Bloomberg extract (SYNTHETIC), cleaned in Python.")
header(ws, 4, ["Code", "Line item"] + YEARS + ["Statement group", "Sign"]); 
for i, y in enumerate(YEARS): ws[f"{YC[i]}4"].number_format = '"FY"0'
layout = [("REVENUE", None), ("IS_REV_ON", NUM), ("IS_REV_OFF", NUM), ("IS_REV_DIG", NUM), ("IS_REV_EXP", NUM), ("IS_REV_GRS", NUM), ("IS_EXCISE", NUM), ("IS_REV_NET", NUM),
          ("COST & GROSS PROFIT", None), ("IS_COGS", NUM), ("IS_GP", NUM), ("IS_OI", NUM),
          ("OPERATING EXPENSES", None), ("IS_PERS", NUM), ("IS_MKT", NUM), ("IS_DIST", NUM), ("IS_GA", NUM), ("IS_DA", NUM), ("IS_OPEX", NUM), ("IS_IMP", NUM), ("IS_EBIT", NUM),
          ("BELOW EBIT", None), ("IS_ASSOC", NUM), ("IS_INTINC", NUM), ("IS_INTEXP", NUM), ("IS_OFIN", NUM), ("IS_EBT", NUM), ("IS_TAX", NUM), ("IS_NICONT", NUM), ("IS_NIDISC", NUM), ("IS_NI", NUM), ("IS_MI", NUM), ("IS_NISH", NUM),
          ("PER SHARE & OPERATING METRICS", None), ("IS_EPSB", EPS), ("IS_EPSD", EPS), ("IS_SHB", NUM1), ("IS_SHD", NUM1), ("IS_DPS", EPS), ("OP_VOL", NUM1), ("OP_EMP", NUM)]
SUBT = {"IS_REV_GRS", "IS_REV_NET", "IS_GP", "IS_OPEX", "IS_EBIT", "IS_EBT", "IS_NICONT", "IS_NI", "IS_NISH"}
MR = {}; r = 5
for code, fmt in layout:
    if fmt is None:
        put(ws, f"A{r}", code, bold=True, color=NAVY)
        for c in range(1, 13): ws.cell(r, c).fill = FILL("D9E1F2")
    else:
        MR[code] = r; put(ws, f"A{r}", code, color=BLUE)
        put(ws, f"B{r}", f'=IFERROR(INDEX({DB},MATCH($A{r},{DC},0)),"UNMAPPED CODE - add to Lookup_Dict")', color=GREEN, bold=code in SUBT)
        for c in YC: put(ws, f"{c}{r}", "=" + LK(f"$A{r}", f"{c}$4"), fmt=fmt, color=GREEN, bold=code in SUBT, align="right")
        put(ws, f"K{r}", f'=IFERROR(INDEX({DG},MATCH($A{r},{DC},0)),"n/a")', color=GREEN); put(ws, f"L{r}", f'=IFERROR(INDEX({DS},MATCH($A{r},{DC},0)),"n/a")', color=GREEN)
        if code in SUBT:
            for c in range(1, 13): ws.cell(r, c).border = TOP
    r += 1
MEND = r - 1
put(ws, f"A{r+1}", "Notes: n.d. = not disclosed (none appear here). Excise is shown negative (sign corrected from source). Export & Other FY2019 corrected from 1,960,000 to 1,960.0. Disc. ops N/A (FY17, FY19, FY24) set to 0 - see DQ_Log.", italic=True, color=GREY)
put(ws, f"A{r+2}", "Colour code: blue = hard-coded input, black = calculation, green = link/lookup from another sheet. FY2019+ includes IFRS 16 effects; FY2022-23 restated for Russia exit (disc. ops).", italic=True, color=GREY)
widths(ws, {"A": 13, "B": 40, "K": 18, "L": 10, **{c: 10.5 for c in YC}}); ws.freeze_panes = "C5"; page(ws, f"A1:L{r+2}", 1)
M = lambda code, c: f"Master_PL!{c}{MR[code]}"

# ============================================================ Lookup_Tool (two-way)
ws = W["Lookup_Tool"]; title(ws, "Two-way lookup: any line item x any fiscal year", "Change the two yellow input cells. INDEX returns the cell at the row MATCHed by code and the column MATCHed by year.")
put(ws, "A4", "Line item code", bold=True); put(ws, "B4", "IS_EBIT", color=BLUE, fill="FFFF00"); put(ws, "A5", "Fiscal year", bold=True); put(ws, "B5", 2023, color=BLUE, fill="FFFF00")
put(ws, "A7", "Description", bold=True); put(ws, "B7", f'=IFERROR(INDEX(Master_PL!$B$5:$B${MEND},MATCH($B$4,Master_PL!$A$5:$A${MEND},0)),"Code not found")', color=GREEN)
put(ws, "A8", "Value", bold=True); put(ws, "B8", f'=IFERROR(INDEX(Master_PL!$C$5:$J${MEND},MATCH($B$4,Master_PL!$A$5:$A${MEND},0),MATCH($B$5,Master_PL!$C$4:$J$4,0)),"Check code / year")', fmt='#,##0.00;(#,##0.00)', color=GREEN, bold=True)
put(ws, "A9", "Group / sign", bold=True); put(ws, "B9", f'=IFERROR(INDEX(Master_PL!$K$5:$K${MEND},MATCH($B$4,Master_PL!$A$5:$A${MEND},0))&" / "&INDEX(Master_PL!$L$5:$L${MEND},MATCH($B$4,Master_PL!$A$5:$A${MEND},0)),"n/a")', color=GREEN)
put(ws, "A12", "Graceful-failure test (a code that is not in the dictionary):", bold=True); put(ws, "A13", "Test code", bold=True); put(ws, "B13", "IS_XYZ", color=BLUE)
put(ws, "A14", "Dictionary lookup", bold=True); put(ws, "B14", f'=IFERROR(INDEX({DB},MATCH(B13,{DC},0)),"UNMAPPED CODE - add to Lookup_Dict")', color=GREEN)
put(ws, "A16", "Without IFERROR the two source rows with blank codes (Distribution & Logistics, Share of Associates & JVs) would return #N/A and break every dependent total.", italic=True, color=GREY)
dv = DataValidation(type="list", formula1=f"=Master_PL!$A$5:$A${MEND}", allow_blank=False); ws.add_data_validation(dv); dv.add("B4")
dv2 = DataValidation(type="list", formula1='"2017,2018,2019,2020,2021,2022,2023,2024"'); ws.add_data_validation(dv2); dv2.add("B5")
widths(ws, {"A": 26, "B": 46}); page(ws, "A1:B16", 1, False)

# ============================================================ Ratios
ws = W["Ratios"]; title(ws, "Ratio, trend and margin analysis (EUR mn unless stated)", "Section A links to Master_PL (green); every section below is a calculation on section A (black).")
header(ws, 4, ["Metric", "Unit"] + YEARS + ["Note"]); 
for i, c in enumerate(YC): put(ws, f"{c}4", f"=Master_PL!{c}4", fmt='"FY"0', color="FFFFFF", bold=True, fill=NAVY, align="center")
RR = {}; r = 5
def sec(label):
    global r
    put(ws, f"A{r}", label, bold=True, color=NAVY)
    for c in range(1, 12): ws.cell(r, c).fill = FILL("D9E1F2")
    r += 1
def row(key, label, unit, fn, fmt, color=None, start=0, first=None, bold=False, note=None):
    global r
    RR[key] = r; put(ws, f"A{r}", label, bold=bold); put(ws, f"B{r}", unit, color=GREY)
    for i, c in enumerate(YC):
        if i < start: put(ws, f"{c}{r}", first, align="right", color=GREY); continue
        put(ws, f"{c}{r}", fn(c, YC[i - 1] if i else None), fmt=fmt, color=color, align="right", bold=bold)
    if note: put(ws, f"K{r}", note, italic=True, color=GREY)
    r += 1
sec("A. Linked inputs from Master_PL")
for key, code, lab, fmt in [("GRS", "IS_REV_GRS", "Total revenue (incl. excise)", NUM), ("NR", "IS_REV_NET", "Net revenue", NUM), ("COGS", "IS_COGS", "Cost of sales", NUM), ("GP", "IS_GP", "Gross profit", NUM),
        ("OI", "IS_OI", "Other income", NUM), ("PERS", "IS_PERS", "Personnel expenses", NUM), ("MKT", "IS_MKT", "Marketing & selling", NUM), ("DIST", "IS_DIST", "Distribution & logistics", NUM),
        ("GA", "IS_GA", "General & administrative", NUM), ("DA", "IS_DA", "Depreciation & amortisation", NUM), ("OPEX", "IS_OPEX", "Total operating expenses (excl. impairment)", NUM), ("IMP", "IS_IMP", "Impairment", NUM),
        ("EBIT", "IS_EBIT", "Operating profit (EBIT)", NUM), ("ASSOC", "IS_ASSOC", "Share of associates & JVs", NUM), ("INTINC", "IS_INTINC", "Interest income", NUM), ("INTEXP", "IS_INTEXP", "Interest expense", NUM),
        ("OFIN", "IS_OFIN", "Other net finance", NUM), ("EBT", "IS_EBT", "Income before taxes", NUM), ("TAX", "IS_TAX", "Income tax", NUM), ("NIDISC", "IS_NIDISC", "Disc. operations", NUM),
        ("NI", "IS_NI", "Net income (total)", NUM), ("MI", "IS_MI", "Minority interest", NUM), ("NISH", "IS_NISH", "Net income attributable", NUM), ("EPSB", "IS_EPSB", "Basic EPS (EUR)", EPS),
        ("DPS", "IS_DPS", "Dividend per share (EUR)", EPS), ("SHB", "IS_SHB", "Wtd. avg shares - basic (mn)", NUM1), ("VOL", "OP_VOL", "Beer volume (mn hl)", NUM1), ("EMP", "OP_EMP", "Employees (FTE)", NUM)]:
    row(key, lab, "EUR mn" if fmt == NUM and key not in ("EMP",) else "", lambda c, p, code=code: f"={M(code, c)}", fmt, GREEN)
r += 1; sec("B. Year-over-year growth (n.m. where prior year <= 0)")
for key, base, lab in [("g_NR", "NR", "Net revenue"), ("g_GP", "GP", "Gross profit"), ("g_EBIT", "EBIT", "Operating profit (EBIT)"), ("g_NISH", "NISH", "NI attributable to shareholders")]:
    row(key, lab, "%", lambda c, p, b=base: f'=IF({p}{RR[b]}>0,{c}{RR[b]}/{p}{RR[b]}-1,"n.m.")', PCT, start=1, first="n.a.")
row("d_NISH", "Absolute change in NI attributable", "EUR mn", lambda c, p: f"={c}{RR['NISH']}-{p}{RR['NISH']}", NUM, start=1, first="n.a.", note="Use where % growth is n.m.")
row("d_NR", "Absolute change in net revenue", "EUR mn", lambda c, p: f"={c}{RR['NR']}-{p}{RR['NR']}", NUM, start=1, first="n.a.")
row("d_EBIT", "Absolute change in EBIT", "EUR mn", lambda c, p: f"={c}{RR['EBIT']}-{p}{RR['EBIT']}", NUM, start=1, first="n.a.")
r += 1; sec("C. CAGR FY2017-FY2024 (7 periods)")
for key, base, lab in [("c_NR", "NR", "Net revenue"), ("c_GP", "GP", "Gross profit"), ("c_OPEX", "OPEX", "Total operating expenses"), ("c_EBIT", "EBIT", "Operating profit (EBIT)"), ("c_NISH", "NISH", "NI attributable")]:
    RR[key] = r; put(ws, f"A{r}", lab); put(ws, f"B{r}", "% p.a.", color=GREY)
    put(ws, f"C{r}", f'=IF(C{RR[base]}*J{RR[base]}>0,(J{RR[base]}/C{RR[base]})^(1/(J$4-C$4))-1,"n.m.")', fmt=PCT, align="right"); r += 1
r += 1; sec("D. Indexed series (FY2017 = 100)")
for key, base, lab in [("i_NR", "NR", "Net revenue"), ("i_GP", "GP", "Gross profit"), ("i_OPEX", "OPEX", "Total operating expenses")]:
    row(key, lab, "index", lambda c, p, b=base: f"={c}{RR[b]}/$C{RR[b]}*100", '0.0', bold=False)
r += 1; sec("E. Margins (on net revenue unless stated)")
row("GM", "Gross margin", "%", lambda c, p: f"={c}{RR['GP']}/{c}{RR['NR']}", PCT)
row("OM", "Operating margin (EBIT)", "%", lambda c, p: f"={c}{RR['EBIT']}/{c}{RR['NR']}", PCT)
row("NM", "Net margin (attributable)", "%", lambda c, p: f"={c}{RR['NISH']}/{c}{RR['NR']}", PCT)
row("OMU", "Underlying operating margin (impairment added back)", "%", lambda c, p: f"=({c}{RR['EBIT']}-{c}{RR['IMP']})/{c}{RR['NR']}", PCT)
row("GMG", "Gross margin on total revenue (incl. excise)", "%", lambda c, p: f"={c}{RR['GP']}/{c}{RR['GRS']}", PCT)
row("GMgap", "Gap: margin on net minus margin on total revenue", "pp", lambda c, p: f"=({c}{RR['GM']}-{c}{RR['GMG']})*100", PP)
r += 1; sec("F. Operating expenses as % of net revenue")
for key, base, lab in [("p_PERS", "PERS", "Personnel"), ("p_MKT", "MKT", "Marketing & selling"), ("p_DIST", "DIST", "Distribution & logistics"), ("p_GA", "GA", "General & administrative"), ("p_DA", "DA", "Depreciation & amortisation"), ("p_IMP", "IMP", "Impairment")]:
    row(key, lab, "%", lambda c, p, b=base: f"=-{c}{RR[b]}/{c}{RR['NR']}", PCT)
row("p_TOT", "Total operating expenses incl. impairment", "%", lambda c, p: f"=-({c}{RR['OPEX']}+{c}{RR['IMP']})/{c}{RR['NR']}", PCT, bold=True)
row("p_COGS", "Memo: cost of sales", "%", lambda c, p: f"=-{c}{RR['COGS']}/{c}{RR['NR']}", PCT)
r += 1; sec("G. Unit economics and tax")
row("PHL", "Net revenue per hectolitre (FY2017 derived)", "EUR/hl", lambda c, p: f"={c}{RR['NR']}/{c}{RR['VOL']}", '0.00')
row("PEMP", "Net revenue per employee", "EUR '000", lambda c, p: f"={c}{RR['NR']}/{c}{RR['EMP']}*1000", '0.0')
row("EBITHL", "EBIT per hectolitre", "EUR/hl", lambda c, p: f"={c}{RR['EBIT']}/{c}{RR['VOL']}", '0.00')
row("ETR", "Effective tax rate", "%", lambda c, p: f"=-{c}{RR['TAX']}/{c}{RR['EBT']}", PCT, note="FY2020 > 100%: tax on a near-zero base")
row("EPSC", "EPS recomputed = NI attrib. / basic shares", "EUR", lambda c, p: f"={c}{RR['NISH']}/{c}{RR['SHB']}", '0.000')
row("PAY", "Dividend payout (DPS / basic EPS, where EPS > 0)", "%", lambda c, p: f'=IF({c}{RR["EPSB"]}>0,{c}{RR["DPS"]}/{c}{RR["EPSB"]},"n.m.")', PCT)
RE = r - 1
# conditional formatting - margin direction
for k in ("GM", "OM", "NM", "OMU", "GMG"): ws.conditional_formatting.add(f"C{RR[k]}:J{RR[k]}", ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50, mid_color="FFEB84", end_type="max", end_color="63BE7B"))
for k in ("g_NR", "g_GP", "g_EBIT", "g_NISH"): ws.conditional_formatting.add(f"D{RR[k]}:J{RR[k]}", CellIsRule(operator="lessThan", formula=["0"], font=Font(name="Arial", size=10, color="C00000", bold=True)))
for k in ("p_PERS", "p_MKT", "p_DIST", "p_GA", "p_DA", "p_TOT"): ws.conditional_formatting.add(f"C{RR[k]}:J{RR[k]}", ColorScaleRule(start_type="min", start_color="63BE7B", mid_type="percentile", mid_value=50, mid_color="FFEB84", end_type="max", end_color="F8696B"))
ws.conditional_formatting.add(f"C{RR['ETR']}:J{RR['ETR']}", CellIsRule(operator="greaterThan", formula=["1"], fill=FILL("F8CBAD")))
widths(ws, {"A": 50, "B": 9, "K": 40, **{c: 10.5 for c in YC}}); ws.freeze_panes = "C5"; page(ws, f"A1:K{RE}", 0)
RF = lambda key, c: f"Ratios!{c}{RR[key]}"

# ============================================================ Bridges
ws = W["Bridges"]; title(ws, "Bridges and decompositions", "All cells are formulas on Ratios. pp = percentage points. Colour: green = link, black = calculation.")
header(ws, 4, ["1. Volume vs price/mix, FY2019 -> FY2024", "Value", "Note"])
b1 = [("FY2019 net revenue (EUR mn)", f"={RF('NR','E')}", NUM), ("FY2024 net revenue (EUR mn)", f"={RF('NR','J')}", NUM), ("FY2019 volume (mn hl)", f"={RF('VOL','E')}", NUM1), ("FY2024 volume (mn hl)", f"={RF('VOL','J')}", NUM1),
      ("FY2019 net revenue per hl (EUR)", "=B5/B7", '0.00'), ("FY2024 net revenue per hl (EUR)", "=B6/B8", '0.00'), ("Volume effect = (V24 - V19) x P19", "=(B8-B7)*B9", NUM), ("Price/mix effect = (P24 - P19) x V24", "=(B10-B9)*B8", NUM),
      ("Sum of effects", "=B11+B12", NUM), ("Actual change in net revenue", "=B6-B5", NUM), ("Check (should be 0)", "=B13-B14", NUM)]
for i, (l, f, fm) in enumerate(b1, start=5):
    put(ws, f"A{i}", l); put(ws, f"B{i}", f, fmt=fm, color=GREEN if "Ratios" in f else None, align="right")
put(ws, "C11", "Volume valued at the FY2019 price; price/mix on FY2024 volume (no residual).", italic=True, color=GREY)
header(ws, 18, ["Waterfall table", "Base (hidden)", "Increase", "Decrease", "Total"])
wf = [("FY2019 net revenue", "=0", "=0", "=0", "=B5"), ("Volume", "=MIN(B5,B5+B11)", "=MAX(B11,0)", "=MAX(-B11,0)", "=0"), ("Price / mix", "=MIN(B5+B11,B5+B11+B12)", "=MAX(B12,0)", "=MAX(-B12,0)", "=0"), ("FY2024 net revenue", "=0", "=0", "=0", "=B6")]
for i, rw in enumerate(wf, start=19):
    put(ws, f"A{i}", rw[0])
    for j, f in enumerate(rw[1:]): put(ws, f"{CL(j+2)}{i}", f, fmt=NUM, align="right")
put(ws, "A23", "Chart axis starts at 20,000 so the bridge steps are visible (truncated axis - stated on chart).", italic=True, color=GREY)
header(ws, 26, ["2. Operating-margin bridge FY2019 -> FY2024 (pp of net revenue)", "FY2019", "FY2024", "Change (pp)"])
comps = [("Gross margin", lambda c: f"={RF('GM', c)}"), ("Other income", lambda c: f"={RF('OI', c)}/{RF('NR', c)}"), ("Personnel", lambda c: f"=-{RF('p_PERS', c)}"), ("Marketing & selling", lambda c: f"=-{RF('p_MKT', c)}"),
         ("Distribution & logistics", lambda c: f"=-{RF('p_DIST', c)}"), ("General & administrative", lambda c: f"=-{RF('p_GA', c)}"), ("Depreciation & amortisation", lambda c: f"=-{RF('p_DA', c)}"), ("Impairment", lambda c: f"=-{RF('p_IMP', c)}")]
for i, (l, fn) in enumerate(comps, start=27):
    put(ws, f"A{i}", l); put(ws, f"B{i}", fn("E"), fmt=PCT, color=GREEN); put(ws, f"C{i}", fn("J"), fmt=PCT, color=GREEN); put(ws, f"D{i}", f"=(C{i}-B{i})*100", fmt=PP)
put(ws, "A35", "Operating margin (sum of components)", bold=True); put(ws, "B35", "=SUM(B27:B34)", fmt=PCT, bold=True); put(ws, "C35", "=SUM(C27:C34)", fmt=PCT, bold=True); put(ws, "D35", "=SUM(D27:D34)", fmt=PP, bold=True)
put(ws, "A36", "Reported operating margin (Ratios)"); put(ws, "B36", f"={RF('OM','E')}", fmt=PCT, color=GREEN); put(ws, "C36", f"={RF('OM','J')}", fmt=PCT, color=GREEN); put(ws, "D36", "=(C36-B36)*100", fmt=PP)
put(ws, "A37", "Check (should be 0)"); put(ws, "D37", "=D35-D36", fmt='0.0000')
header(ws, 40, ["3. EPS reconciliation FY2022 -> FY2024", "FY2022", "FY2024", "Change"])
put(ws, "A41", "NI attributable (EUR mn)"); put(ws, "B41", f"={RF('NISH','H')}", NUM, GREEN); put(ws, "C41", f"={RF('NISH','J')}", NUM, GREEN); put(ws, "D41", "=C41-B41", NUM)
put(ws, "A42", "Wtd. avg basic shares (mn)"); put(ws, "B42", f"={RF('SHB','H')}", NUM1, GREEN); put(ws, "C42", f"={RF('SHB','J')}", NUM1, GREEN); put(ws, "D42", "=C42-B42", NUM1)
put(ws, "A43", "EPS = NI / shares (EUR)"); put(ws, "B43", "=B41/B42", '0.000'); put(ws, "C43", "=C41/C42", '0.000'); put(ws, "D43", "=C43-B43", '0.000;(0.000)')
put(ws, "A44", "Profit effect = (NI24 - NI22) / shares22"); put(ws, "D44", "=D41/B42", '0.000;(0.000)')
put(ws, "A45", "Share-count effect = NI24 x (1/shares24 - 1/shares22)"); put(ws, "D45", "=C41*(1/C42-1/B42)", '0.000;(0.000)')
put(ws, "A46", "Check: effects - actual change (should be 0)"); put(ws, "D46", "=D44+D45-D43", '0.0000')
header(ws, 49, ["4. Below-EBIT lines, % of net revenue, FY2021 -> FY2023", "FY2021", "FY2023", "Change (pp)"])
bl = [("Associates & JVs", "ASSOC"), ("Interest income", "INTINC"), ("Interest expense", "INTEXP"), ("Other net finance", "OFIN"), ("Income tax", "TAX"), ("Disc. operations", "NIDISC"), ("Minority interest", "MI")]
for i, (l, k) in enumerate(bl, start=50):
    put(ws, f"A{i}", l); put(ws, f"B{i}", f"={RF(k,'G')}/{RF('NR','G')}", PCT, GREEN); put(ws, f"C{i}", f"={RF(k,'I')}/{RF('NR','I')}", PCT, GREEN); put(ws, f"D{i}", f"=(C{i}-B{i})*100", PP)
put(ws, "A57", "Sum of below-EBIT effects", bold=True); put(ws, "D57", "=SUM(D50:D56)", PP, bold=True)
put(ws, "A58", "Operating margin change"); put(ws, "D58", f"=({RF('OM','I')}-{RF('OM','G')})*100", PP)
put(ws, "A59", "Net margin change (= row 57 + row 58)"); put(ws, "D59", f"=({RF('NM','I')}-{RF('NM','G')})*100", PP); put(ws, "A60", "Check (should be 0)"); put(ws, "D60", "=D57+D58-D59", '0.0000')
header(ws, 63, ["5. FY2024 waterfall: total revenue -> NI attributable", "EUR mn", "Type", "End level", "Base (hidden)", "Increase", "Decrease", "Total"])
wl = [("Total revenue (incl. excise)", f"={RF('GRS','J')}", "T"), ("Excise", f"={M('IS_EXCISE','J')}", "D"), ("Net revenue", f"={RF('NR','J')}", "T"), ("Cost of sales", f"={RF('COGS','J')}", "D"), ("Gross profit", f"={RF('GP','J')}", "T"),
      ("Other income", f"={RF('OI','J')}", "D"), ("Operating expenses", f"={RF('OPEX','J')}", "D"), ("Impairment", f"={RF('IMP','J')}", "D"), ("Operating profit (EBIT)", f"={RF('EBIT','J')}", "T"),
      ("Associates & JVs", f"={RF('ASSOC','J')}", "D"), ("Net finance items", f"={RF('INTINC','J')}+{RF('INTEXP','J')}+{RF('OFIN','J')}", "D"), ("Income before taxes", f"={RF('EBT','J')}", "T"), ("Income tax", f"={RF('TAX','J')}", "D"),
      ("Disc. operations", f"={RF('NIDISC','J')}", "D"), ("Net income (total)", f"={RF('NI','J')}", "T"), ("Minority interest", f"={RF('MI','J')}", "D"), ("NI attributable", f"={RF('NISH','J')}", "T")]
for i, (l, f, t) in enumerate(wl, start=64):
    put(ws, f"A{i}", l, bold=t == "T"); put(ws, f"B{i}", f, NUM, GREEN); put(ws, f"C{i}", t, align="center")
    put(ws, f"D{i}", f"=B{i}" if t == "T" else f"=D{i-1}+B{i}", NUM)
    put(ws, f"E{i}", "=0" if t == "T" else f"=MIN(D{i-1},D{i})", NUM); put(ws, f"F{i}", "=0" if t == "T" else f"=MAX(B{i},0)", NUM); put(ws, f"G{i}", "=0" if t == "T" else f"=MAX(-B{i},0)", NUM); put(ws, f"H{i}", f"=B{i}" if t == "T" else "=0", NUM)
put(ws, "A82", "Check: running level at end - NI attributable (should be 0)"); put(ws, "D82", "=D79-D80", NUM)
widths(ws, {"A": 58, "B": 16, "C": 14, "D": 14, "E": 14, "F": 12, "G": 12, "H": 12}); page(ws, "A1:H82", 0, False)

# ============================================================ Regional
ws = W["Regional"]; title(ws, "Regional net revenue on a restated, comparable basis (EUR mn)", "Mapping table 2 (LOOKUP TABLES of source). Pre-FY2021 regions re-cut into the FY2021+ structure; CEE split between Europe and AMEE by the yellow allocation input.")
header(ws, 4, ["Region", "Code / key"] + YEARS + ["Chg FY17-24", "CAGR"])
for i, c in enumerate(YC): put(ws, f"{c}4", YEARS[i], fmt='"FY"0', color="FFFFFF", bold=True, fill=NAVY, align="center")
put(ws, "A5", "MAPPING TABLE (allocation of old region into new region)", bold=True, color=NAVY)
mp = [("Western Europe", "GEO_O_WE", "Europe", 1.0), ("Central & Eastern Europe", "GEO_O_CEE", "Europe", 0.6), ("Central & Eastern Europe", "GEO_O_CEE", "AMEE", None), ("Africa & Middle East", "GEO_O_AME", "AMEE", 1.0),
      ("Americas", "GEO_O_AM", "Americas", 1.0), ("Asia Pacific", "GEO_O_APAC", "Asia-Pacific", 1.0), ("Head Office & Eliminations", "GEO_O_HO", "Head Office", 1.0)]
for i, (o, code, n, a) in enumerate(mp, start=6):
    put(ws, f"A{i}", o); put(ws, f"B{i}", code, color=GREY); put(ws, f"C{i}", "->  " + n)
    if a is None: put(ws, "D8", "=1-D7", PCT)
    else: put(ws, f"D{i}", a, PCT, BLUE, fill="FFFF00" if code == "GEO_O_CEE" else None)
ws["D7"].comment = Comment("Company's approximate CEE split disclosed at FY2021 restatement (60% Europe / 40% AMEE). Not applied to prior years by the source. Change this cell to test sensitivity.", "Analyst")
put(ws, "F6", "Allocation % is the only judgement input in the regional view.", italic=True, color=GREY)
put(ws, "A14", "AS REPORTED - old segmentation (FY2017-20)", bold=True, color=NAVY); OLD = {}
for i, (o, code) in enumerate([(m[0], m[1]) for m in mp if m[1] != "GEO_O_CEE" or m[3] is not None], start=15):
    OLD[code] = i; put(ws, f"A{i}", o); put(ws, f"B{i}", code, color=GREY)
    for c in YC: put(ws, f"{c}{i}", f'=IF({c}$4<=2020,{LK(f"$B{i}", f"{c}$4")},"n.a.")', NUM, GREEN, align="right")
put(ws, "A21", "AS REPORTED - new segmentation (FY2021-24)", bold=True, color=NAVY); NEW = {}
for i, (o, code) in enumerate([("Europe", "GEO_N_EU"), ("Americas", "GEO_N_AM"), ("Africa, Middle East & Eastern Europe (AMEE)", "GEO_N_AMEE"), ("Asia-Pacific", "GEO_N_APAC"), ("Head Office & Eliminations", "GEO_N_HO")], start=22):
    NEW[code] = i; put(ws, f"A{i}", o); put(ws, f"B{i}", code, color=GREY)
    for c in YC: put(ws, f"{c}{i}", f'=IF({c}$4>=2021,{LK(f"$B{i}", f"{c}$4")},"n.a.")', NUM, GREEN, align="right")
put(ws, "A28", "RESTATED COMPARABLE BASIS (new segmentation, FY2017-24)", bold=True, color=NAVY)
rest = [("Europe *", "GEO_N_EU", f"{{c}}{OLD['GEO_O_WE']}*$D$6+{{c}}{OLD['GEO_O_CEE']}*$D$7"), ("Americas", "GEO_N_AM", f"{{c}}{OLD['GEO_O_AM']}*$D$10"),
        ("Africa, Middle East & Eastern Europe *", "GEO_N_AMEE", f"{{c}}{OLD['GEO_O_AME']}*$D$9+{{c}}{OLD['GEO_O_CEE']}*$D$8"), ("Asia-Pacific", "GEO_N_APAC", f"{{c}}{OLD['GEO_O_APAC']}*$D$11"), ("Head Office & Eliminations", "GEO_N_HO", f"{{c}}{OLD['GEO_O_HO']}*$D$12")]
REGR = {}
for i, (l, nk, expr) in enumerate(rest, start=29):
    REGR[nk] = i; put(ws, f"A{i}", l, bold=True); put(ws, f"B{i}", nk, color=GREY)
    for c in YC: put(ws, f"{c}{i}", f"=IF({c}$4<=2020,{expr.format(c=c)},{c}{NEW[nk]})", NUM, align="right")
    put(ws, f"K{i}", f"=J{i}-C{i}", NUM); put(ws, f"L{i}", f'=IF(C{i}*J{i}>0,(J{i}/C{i})^(1/7)-1,"n.m.")', PCT)
put(ws, "A34", "Total restated", bold=True)
for c in YC: put(ws, f"{c}34", f"=SUM({c}29:{c}33)", NUM, bold=True, align="right"); ws[f"{c}34"].border = TOP
put(ws, "A35", "Net revenue (Master_PL)")
for c in YC: put(ws, f"{c}35", f"={M('IS_REV_NET', c)}", NUM, GREEN, align="right")
put(ws, "A36", "Check: restated total - net revenue (should be 0)")
for c in YC: put(ws, f"{c}36", f"={c}34-{c}35", NUM, align="right")
put(ws, "A37", "* Europe and AMEE depend on the 60/40 CEE allocation for FY2017-20; Americas, Asia-Pacific and Head Office are unaffected. The series supports direction and relative scale, not precise Europe-vs-AMEE levels before FY2021.", italic=True, color=GREY)
header(ws, 40, ["Contribution to change in net revenue, FY2019 -> FY2024", "", "FY2019", "FY2024", "Change", "% of total change", "Allocation-dependent?"])
for i, (l, nk, _) in enumerate(rest, start=41):
    rr = REGR[nk]; put(ws, f"A{i}", l.replace(" *", "")); put(ws, f"C{i}", f"=E{rr}", NUM); put(ws, f"D{i}", f"=J{rr}", NUM); put(ws, f"E{i}", f"=D{i}-C{i}", NUM, bold=True)
    put(ws, f"F{i}", f"=E{i}/$E$46", PCT); put(ws, f"G{i}", "Yes" if "*" in l else "No")
put(ws, "A46", "Total", bold=True); put(ws, "C46", "=SUM(C41:C45)", NUM, bold=True); put(ws, "D46", "=SUM(D41:D45)", NUM, bold=True); put(ws, "E46", "=SUM(E41:E45)", NUM, bold=True); put(ws, "F46", "=SUM(F41:F45)", PCT, bold=True)
ws.conditional_formatting.add("E41:E45", CellIsRule(operator="lessThan", formula=["0"], font=Font(name="Arial", size=10, color="C00000", bold=True)))
widths(ws, {"A": 52, "B": 13, "G": 22, **{c: 10.5 for c in "CDEFHIJ"}, "K": 12, "L": 9}); ws.freeze_panes = "C5"; page(ws, "A1:L46", 0)

# ============================================================ Segments
ws = W["Segments"]; title(ws, "Segment mix: product category, distribution channel and brand (EUR mn net revenue)", "Values are lookups into Clean_Data. Brand revenue is not disclosed after FY2022 (source footnote 1) and is left as n.d., not imputed.")
header(ws, 4, ["Segment", "Code"] + YEARS + ["Chg FY17-24", "CAGR FY17-24"])
for i, c in enumerate(YC): put(ws, f"{c}4", YEARS[i], fmt='"FY"0', color="FFFFFF", bold=True, fill=NAVY, align="center")
SR = {}; r = 5
def segblock(name, items, totcode, lastcol="J"):
    global r
    put(ws, f"A{r}", name.upper(), bold=True, color=NAVY)
    for c in range(1, 13): ws.cell(r, c).fill = FILL("D9E1F2")
    r += 1; first = r
    for lab, code in items:
        SR[code] = r; put(ws, f"A{r}", lab); put(ws, f"B{r}", code, color=GREY)
        for c in YC: put(ws, f"{c}{r}", "=" + LK(f"$B{r}", f"{c}$4"), NUM, GREEN, align="right")
        put(ws, f"K{r}", f"={lastcol}{r}-C{r}", NUM); put(ws, f"L{r}", f'=IF(C{r}*{lastcol}{r}>0,({lastcol}{r}/C{r})^(1/({lastcol}$4-C$4))-1,"n.m.")', PCT); r += 1
    SR[totcode] = r; put(ws, f"A{r}", "Total (reported)", bold=True); put(ws, f"B{r}", totcode, color=GREY)
    for c in YC: put(ws, f"{c}{r}", "=" + LK(f"$B{r}", f"{c}$4"), NUM, GREEN, bold=True, align="right"); ws[f"{c}{r}"].border = TOP
    r += 1; put(ws, f"A{r}", "Check: sum of members - net revenue (should be 0)", italic=True, color=GREY)
    for c in YC: put(ws, f"{c}{r}", f'=IFERROR(SUM({c}{first}:{c}{first+len(items)-1})-{M("IS_REV_NET", c)},"n.d.")', NUM, align="right")
    SR[totcode + "_chk"] = r; r += 1
    put(ws, f"A{r}", "Share of net revenue", bold=True, color=GREY); r += 1
    for lab, code in items:
        SR["s_" + code] = r; put(ws, f"A{r}", "   " + lab + " - share"); 
        for c in YC: put(ws, f"{c}{r}", f'=IFERROR({c}{SR[code]}/{M("IS_REV_NET", c)},"n.d.")', PCT, align="right")
        put(ws, f"K{r}", f'=IFERROR(({lastcol}{r}-C{r})*100,"n.d.")', PP); put(ws, f"L{r}", "pp change", italic=True, color=GREY); r += 1
    r += 1
segblock("By distribution channel", [("On-trade", "SEG_C_ON"), ("Off-trade", "SEG_C_OFF"), ("Digital B2B (eB2B)", "SEG_C_DIG"), ("Export & other", "SEG_C_EXP")], "SEG_C_TOT")
segblock("By product category", [("Premium", "SEG_P_PREM"), ("Mainstream", "SEG_P_MAIN"), ("Low & no-alcohol", "SEG_P_LONO"), ("Beyond beer (cider/seltzer)", "SEG_P_BEY")], "SEG_P_TOT")
segblock("By brand (FY2017-FY2022 only; K, L measured to FY2022)", [("Heineken", "SEG_B_HEI"), ("Amstel", "SEG_B_AMS"), ("Desperados", "SEG_B_DES"), ("Tiger", "SEG_B_TIG"), ("Other brands", "SEG_B_OTH")], "SEG_B_TOT", lastcol="H")
put(ws, f"A{r}", "KEY METRICS", bold=True, color=NAVY); r += 1
on = SR["SEG_C_ON"]
put(ws, f"A{r}", "On-trade: fall FY2019->FY2020 (EUR mn)"); put(ws, f"C{r}", f"=F{on}-E{on}", NUM); r += 1
put(ws, f"A{r}", "On-trade: recovery FY2020->FY2024 as % of the fall"); put(ws, f"C{r}", f"=(J{on}-F{on})/(E{on}-F{on})", PCT); SR["recov"] = r; r += 1
put(ws, f"A{r}", "On-trade FY2024 vs FY2019"); put(ws, f"C{r}", f"=J{on}/E{on}-1", PCT); r += 1
put(ws, f"A{r}", "Digital B2B: multiple FY2024 / FY2017 (x)"); put(ws, f"C{r}", f"=J{SR['SEG_C_DIG']}/C{SR['SEG_C_DIG']}", '0.0"x"'); r += 1
put(ws, f"A{r}", "Digital B2B: absolute increase FY17-24 (EUR mn)"); put(ws, f"C{r}", f"=K{SR['SEG_C_DIG']}", NUM); r += 1
for k in ("SEG_C_ON",): pass
widths(ws, {"A": 50, "B": 12, "K": 12, "L": 14, **{c: 10.5 for c in YC}}); ws.freeze_panes = "C5"; page(ws, f"A1:L{r}", 0)

# ============================================================ Checks
ws = W["Checks"]; title(ws, "Reconciliation checks (formula-driven)", "Difference rows should be ~0. Tolerance cells are inputs. Status = PASS if every year is within tolerance.")
put(ws, "A3", "Tolerance - EUR mn lines"); put(ws, "C3", 1.5, '0.0', BLUE, fill="FFFF00"); put(ws, "A4", "Tolerance - EPS (EUR)"); put(ws, "C4", 0.011, '0.000', BLUE, fill="FFFF00")
header(ws, 6, ["Check", ""] + YEARS + ["Status"])
for i, c in enumerate(YC): put(ws, f"{c}6", YEARS[i], fmt='"FY"0', color="FFFFFF", bold=True, fill=NAVY, align="center")
rr = lambda k, c: RF(k, c)
CH = [("Channels sum to net revenue", lambda c: f"={M('IS_REV_ON',c)}+{M('IS_REV_OFF',c)}+{M('IS_REV_DIG',c)}+{M('IS_REV_EXP',c)}-{M('IS_REV_NET',c)}", "C3"),
      ("Total revenue + excise (negative) = net revenue", lambda c: f"={M('IS_REV_GRS',c)}+{M('IS_EXCISE',c)}-{M('IS_REV_NET',c)}", "C3"),
      ("Net revenue + cost of sales = gross profit", lambda c: f"={M('IS_REV_NET',c)}+{M('IS_COGS',c)}-{M('IS_GP',c)}", "C3"),
      ("Opex lines sum to total opex (excl. impairment)", lambda c: f"={M('IS_PERS',c)}+{M('IS_MKT',c)}+{M('IS_DIST',c)}+{M('IS_GA',c)}+{M('IS_DA',c)}-{M('IS_OPEX',c)}", "C3"),
      ("EBIT = GP + other income + opex + impairment", lambda c: f"={M('IS_GP',c)}+{M('IS_OI',c)}+{M('IS_OPEX',c)}+{M('IS_IMP',c)}-{M('IS_EBIT',c)}", "C3"),
      ("EBT = EBIT + associates + finance lines", lambda c: f"={M('IS_EBIT',c)}+{M('IS_ASSOC',c)}+{M('IS_INTINC',c)}+{M('IS_INTEXP',c)}+{M('IS_OFIN',c)}-{M('IS_EBT',c)}", "C3"),
      ("NI continuing = EBT + tax", lambda c: f"={M('IS_EBT',c)}+{M('IS_TAX',c)}-{M('IS_NICONT',c)}", "C3"),
      ("NI total = continuing + discontinued", lambda c: f"={M('IS_NICONT',c)}+{M('IS_NIDISC',c)}-{M('IS_NI',c)}", "C3"),
      ("NI attributable = NI total + minority interest (negative)", lambda c: f"={M('IS_NI',c)}+{M('IS_MI',c)}-{M('IS_NISH',c)}", "C3"),
      ("Basic EPS = NI attributable / basic shares", lambda c: f"={M('IS_NISH',c)}/{M('IS_SHB',c)}-{M('IS_EPSB',c)}", "C4"),
      ("Diluted EPS = NI attributable / diluted shares", lambda c: f"={M('IS_NISH',c)}/{M('IS_SHD',c)}-{M('IS_EPSD',c)}", "C4"),
      ("Product categories sum to net revenue", lambda c: f"=SUM(Segments!{c}{SR['SEG_P_PREM']}:{c}{SR['SEG_P_BEY']})-{M('IS_REV_NET',c)}", "C3"),
      ("Restated regions sum to net revenue", lambda c: f"=Regional!{c}36", "C3"),
      ("OPEX DETAIL total - (statement opex + impairment)", lambda c: f"=IFERROR(INDEX({VAL},MATCH(\"OPD_TOT|\"&{c}$6,{KEY},0)),0)+{M('IS_OPEX',c)}+{M('IS_IMP',c)}", "C3")]
for i, (l, fn, tol) in enumerate(CH, start=7):
    put(ws, f"A{i}", l)
    for c in YC: put(ws, f"{c}{i}", fn(c), '#,##0.000;(#,##0.000);"-"', GREEN, align="right")
    put(ws, f"K{i}", f'=IF(SUMPRODUCT(--(ABS(C{i}:J{i})>${tol[0]}${tol[1]}))=0,"PASS","FAIL")', bold=True, align="center")
i = 7 + len(CH) + 1
put(ws, f"A{i}", "Explained difference: OPEX DETAIL total - statement total opex"); 
for c in YC: put(ws, f"{c}{i}", f"=IFERROR(INDEX({VAL},MATCH(\"OPD_TOT|\"&{c}$6,{KEY},0)),0)+{M('IS_OPEX',c)}", NUM, GREEN, align="right")
put(ws, f"K{i}", "= impairment", align="center", italic=True)
put(ws, f"A{i+2}", "Overall", bold=True); put(ws, f"K{i+2}", f'=IF(COUNTIF(K7:K{6+len(CH)},"FAIL")=0,"ALL PASS","REVIEW")', bold=True, align="center")
ws.conditional_formatting.add(f"K7:K{i+2}", FormulaRule(formula=['OR(K7="PASS",K7="ALL PASS")'], fill=FILL("C6EFCE"))); ws.conditional_formatting.add(f"K7:K{i+2}", FormulaRule(formula=['OR(K7="FAIL",K7="REVIEW")'], fill=FILL("FFC7CE")))
widths(ws, {"A": 58, "B": 2, "K": 12, **{c: 10 for c in YC}}); page(ws, f"A1:K{i+2}", 1)
CHK_OVERALL = f"Checks!K{i+2}"

# ============================================================ DQ_Log
ws = W["DQ_Log"]; title(ws, "Data-quality log (Stage 1.11)", "Issue | sheet and row | evidence | fix. Row numbers refer to the source workbook / CSV mirror (same row numbers).")
header(ws, 4, ["#", "Issue", "Sheet and row", "Evidence", "Fix applied"])
R = json.load(open(D + "results.json")); pr = sorted({a for a, _, _, _ in R["placeholder_log"]})
dq = [
 ("Banner / metadata rows above the table", "HEIA NA Equity r1-6", "Rows 1-6 hold title, currency, units, a synthetic notice; first data row is r10", "Read with header=None, locate the 'In Millions' row, slice the body"),
 ("Two-row period header", "HEIA NA Equity r7-8", "r7 'FY 2017', r8 '12/31/2017'; other sheets use 'FY17', '2017', 'FY 2017'", "Treat r7 as the key, drop r8; coerce all years to integer fiscal_year"),
 ("Numbers stored as text with thousands commas", "All data cells, r11-54", "'9,180.0' is str; arithmetic or SUM() ignores/errs", "to_num(): strip commas -> float"),
 ("Padding spaces around values and labels", "r12 (' 10,870.0 '), label 'Off-Trade ' (r12), 'Tiger ' (SEG r18), 'Mainstream ' (SEG r8), 'Asia Pacific ' (GEO r11)", "Leading/trailing blanks; double space in 'Digital  B2B' (r13)", "strip + collapse whitespace (TRIM in Excel)"),
 ("Non-breaking spaces (U+00A0) as thousands separator", "r27 Personnel Expenses, C:J", "'(2\\xa0550.0)' - looks like a space, TRIM() does not remove CHAR(160)", "Replace U+00A0 with space before parsing; SUBSTITUTE(x,CHAR(160),\" \") in Excel"),
 ("Unicode minus sign (U+2212)", "D40 (Other Net Finance FY2018)", "'−40.0' fails float(); looks like '-'", "Map U+2212 -> '-'  (value -40.0, consistent with neighbours (60)/(90))"),
 ("Mixed negative styles", "Parentheses: r21, r27-33, r39-40, r42, r47-48, r50-51 etc. (96 cells); leading hyphen: F44, F46, I46 (+F18 growth); Unicode minus: D40", "Three styles on one sheet", "One parser handles (x), -x and U+2212x"),
 ("Em-dash '—' used as placeholder = nil / not reported", "r33 (Impairment: FY17,18,19,21,22,24), r45 (Disc. ops: FY18,20,21), GEO r7-12 / r15-19 (other regime)", "Dash is not a minus: 9 nil cells on the statement; impairment total opex ties to EBIT only if nil = 0", "Nil -> 0 (kept as flagged placeholder 'NIL'); out-of-regime region cells dropped"),
 ("'#N/A N/A' placeholder = field not available", "r45 Disc. ops FY2017, FY2019, FY2024; SEG r15-19 brand revenue FY2023-24", "In FY17/19/24 NI total = NI continuing exactly -> no disc. ops", "Disc. ops -> 0 for arithmetic (flagged); brand revenue left n.d. (disclosure stopped, footnote 1) - NOT imputed"),
 ("'NM' placeholder = not meaningful", "r18 Net revenue growth FY2017", "No prior year exists", "Growth recomputed; FY2017 shown 'n.a.'"),
 ("'n.a.' placeholder = not available from source", "OPEX DETAIL r26 FY2017 net revenue per hl", "Derivable: 21,880 / 218.0", "Derived = EUR 100.4/hl (Ratios sheet)"),
 ("Duplicate row on income statement", "r19 'Net Revenue' repeats r17", "Same label and identical 8 values; a repeat would double-count in any SUM", "Dropped r19 (duplicated on label + all values)"),
 ("Duplicate row on segment sheet", "REV BY SEGMENT r11 'Premium' repeats r7", "Identical label and values; with it the category block sums to 29,341 vs 21,880 net revenue", "Dropped r11; categories then foot exactly"),
 ("Subtotals mixed with line items", "r15 Total Revenue, r17 Net Revenue, r22 GP, r32 Total Opex, r34 EBIT, r41 EBT, r44 NI cont., r46 NI, r48 NI attrib.", "Summing the column would double-count", "is_subtotal flag in fact_pl; subtotals only ever reconciled, never summed"),
 ("Unit error: Export & Other FY2019", "E14 '1,960,000'", "Neighbours 1,710 / 1,750 / 950; channel sum with 1,960 = 23,970 = Net revenue; SEG r26 shows 1,960.0; footnote (2)", "Divided by 1,000 -> 1,960.0 (unit_fix flag)"),
 ("Excise sign opposite to other costs", "r16 Excise Tax Expense (positive)", "Dictionary says Negative; 28,200 - 4,230 = 23,970 = Net revenue", "Multiplied by -1 so Total revenue + Excise = Net revenue (sign_fix flag)"),
 ("Footnote markers inside data region", "Column B: r14 (2), r31 (3), r39 (3), r45 (1); SEG r15 (1)", "Text '(1)' in a numeric column; '(2)' is also a negative-number pattern", "Column B read separately as marker; never parsed as value"),
 ("OPEX DETAIL total differs from statement total", "OPEX DETAIL r13 vs r32: FY2020 9,220 v 8,320; FY2023 12,400 v 11,350", "Differences 900 and 1,050 = impairment (statement r33 shows it BELOW total opex)", "Keep statement presentation (impairment separate); opex detail total = opex + impairment (Checks sheet)"),
 ("Dictionary codes blank", "LOOKUP TABLES r17 (Distribution & Logistics), r23 (Associates & JVs)", "Code column empty -> MATCH returns #N/A", "Added IS_DIST, IS_ASSOC (yellow); IFERROR returns 'UNMAPPED CODE' for any other gap"),
 ("Dictionary has no entries for share counts", "LOOKUP TABLES (absent) vs r52-53", "Wtd. avg shares rows have no code", "Added IS_SHB, IS_SHD (+ OP_VOL, OP_EMP for operating metrics)"),
 ("Dictionary vs extract label drift", "'Digital B2B' / 'eB2B / Digital'; '&' vs 'and'; Amortisation vs Amortization; trailing spaces", "Exact match fails on raw labels", "norm(): lower, NBSP->space, & -> and, amortisation -> amortization, collapse blanks; Label_Match sheet"),
 ("Region label drift across sheets/regimes", "GEO r8 'C. & E. Europe' vs mapping 'Central & Eastern Europe'; r11 'Asia Pacific ' vs r18 'Asia-Pacific'; r17 'AMEE' vs 'Africa, Middle East & Eastern Europe'; 'Head Office & Elims' vs '& Eliminations'; 'Americas' twice (r9, r16)", "Judgement calls: Asia Pacific = Asia-Pacific (same perimeter); Americas FY17-20 = Americas FY21+", "Mapped by code (GEO_O_*, GEO_N_*) with mapping table"),
 ("Regional restatement break at FY2021", "GEO sheet r6-19", "Two regimes, no overlap year; CEE split 60/40 (approximate)", "Restated FY17-20 into new regions via allocation input; Europe and AMEE flagged as assumption-dependent"),
 ("Product categories 'may not foot'", "SEG r31 footnote", "Tested: categories (Premium once) foot to net revenue in all 8 years", "No adjustment needed once duplicate removed"),
 ("Reported ratio rows are text with %", "r18, r23, r35, r43", "'-17.7%', '138.1%' strings", "Parsed to fractions only to cross-check; all ratios recomputed (max diff <0.05pp)"),
 ("Accounting breaks (not errors)", "Footnotes (1) and (3)", "IFRS 16 from FY2019 (higher D&A and interest); Russia exit as disc. ops, FY2022-23 only", "Disclosed in memo; margin trends FY17-18 vs FY19+ not like-for-like; EBIT shown before disc. ops"),
 ("File encoding", "HEIA_NA_Equity_RAW_EXPORT.csv", "UTF-8 file with U+2014, U+2212, U+00A0; cp1252/latin-1 would turn them into mojibake and silently break parsing", "pd.read_csv(..., encoding='utf-8')"),
]
for i, t in enumerate(dq, start=5):
    put(ws, f"A{i}", i - 4, align="center")
    for j, v in enumerate(t): put(ws, f"{CL(j+2)}{i}", v, wrap=True)
widths(ws, {"A": 5, "B": 38, "C": 46, "D": 56, "E": 56}); ws.freeze_panes = "A5"; page(ws, f"A1:E{4+len(dq)}", 0)

# ============================================================ README
ws = W["README"]; title(ws, "HEIA NA Equity - P&L model (SYNTHETIC teaching data)", "Not actual company results. EUR mn unless stated. Built from the cleaned Python dataset.")
lines = ["SHEETS", "Summary - one page for management: KPIs, headline messages, three charts", "Master_PL - eight-year P&L, every cell an INDEX/MATCH lookup into Clean_Data (+ dictionary group and sign)",
         "Lookup_Tool - two-way lookup (pick any code and year); demonstrates graceful failure", "Ratios - growth, CAGR, index, margins, opex %, unit economics, tax", "Bridges - volume vs price/mix, operating-margin bridge, EPS reconciliation, below-EBIT, FY2024 waterfall",
         "Segments - channel, category, brand mix | Regional - restated comparable regions with allocation input | Charts - all charts | Checks - reconciliations", "Lookup_Dict - line-item dictionary (completed) | Label_Match - label normalisation demo | Clean_Data - tidy long data | DQ_Log - data-quality log",
         "", "COLOUR CODE", "Blue text = hard-coded input; black = calculation; green = link/lookup from another sheet; yellow fill = assumption or cell you may change.", "",
         "KEY CORRECTIONS (details in DQ_Log)", "Export & Other FY2019 1,960,000 -> 1,960.0 (unit); excise sign flipped to negative; duplicate rows removed; disc. ops N/A -> 0; impairment kept separate from total opex.", "",
         "TO RE-RUN NEXT QUARTER", "Append new rows to Clean_Data (same key pattern code|year), add the year header on Master_PL; all other sheets recalculate."]
for i, l in enumerate(lines, start=4): put(ws, f"A{i}", l, bold=l.isupper() and len(l) > 0)
widths(ws, {"A": 150})
for n in names: W[n].sheet_properties.tabColor = {"Summary": "1F3864", "Master_PL": "1F3864", "Charts": "2E75B6"}.get(n, "A5A5A5")

# ============================================================ Charts
PAL = ["1F3864", "2E75B6", "ED7D31", "A5A5A5", "70AD47", "C00000"]
def style(ch, ttl, w=16, h=8.5, legend=True):
    ch.title = ttl; ch.title.overlay = False; ch.roundedCorners = False; ch.width, ch.height = w, h
    if legend and ch.legend is not None: ch.legend.overlay = False; ch.legend.position = "b"
    if not legend: ch.legend = None
    ch.x_axis.delete = False; ch.y_axis.delete = False; ch.y_axis.majorGridlines = None
def ser(ws_, row, title_, color, line=False, c1=3, c2=10):
    s = Series(Reference(ws_, min_col=c1, max_col=c2, min_row=row, max_row=row), title=title_)
    if line: s.graphicalProperties.line.solidFill = color; s.graphicalProperties.line.width = 28000; s.smooth = False; s.marker.symbol = "circle"; s.marker.size = 6; s.marker.graphicalProperties = GraphicalProperties(solidFill=color)
    else: s.graphicalProperties.solidFill = color
    return s
cat = lambda ws_, row=4: Reference(ws_, min_col=3, max_col=10, min_row=row, max_row=row)
RS, BS, GS = W["Ratios"], W["Bridges"], W["Regional"]
def chart_combo():
    b = BarChart(); b.type = "col"; b.series.append(ser(RS, RR["NR"], "Net revenue (EUR mn, lhs)", PAL[1])); b.set_categories(cat(RS)); style(b, "Net revenue (bars) and operating margin (line)")
    b.y_axis.title = "EUR mn"; b.y_axis.number_format = "#,##0"; b.y_axis.title.overlay = False
    l = LineChart(); l.series.append(ser(RS, RR["OM"], "Operating margin (rhs)", PAL[2], True)); l.y_axis.axId = 200; l.y_axis.crosses = "max"; l.y_axis.number_format = "0%"; l.y_axis.title = "Operating margin"; l.y_axis.title.overlay = False
    l.y_axis.delete = False; l.y_axis.majorGridlines = None; l.y_axis.scaling.min = 0; b += l; return b
def chart_margins():
    l = LineChart()
    for k, t, c in [("GM", "Gross margin", PAL[0]), ("OM", "Operating margin", PAL[1]), ("NM", "Net margin (attrib.)", PAL[2])]: l.series.append(ser(RS, RR[k], t, c, True))
    l.set_categories(cat(RS)); style(l, "Gross, operating and net margin (% of net revenue)"); l.y_axis.number_format = "0%"; return l
def chart_opex():
    b = BarChart(); b.type = "col"; b.grouping = "stacked"; b.overlap = 100
    for (k, t), c in zip([("p_PERS", "Personnel"), ("p_MKT", "Marketing & selling"), ("p_DIST", "Distribution & logistics"), ("p_GA", "G&A"), ("p_DA", "D&A"), ("p_IMP", "Impairment")], PAL): b.series.append(ser(RS, RR[k], t, c))
    b.set_categories(cat(RS)); style(b, "Operating expenses as % of net revenue"); b.y_axis.number_format = "0%"; return b
def chart_region():
    b = BarChart(); b.type = "col"; b.grouping = "clustered"
    for (nk, t), c in zip([("GEO_N_EU", "Europe*"), ("GEO_N_AM", "Americas"), ("GEO_N_AMEE", "AMEE*"), ("GEO_N_APAC", "Asia-Pacific")], PAL): b.series.append(ser(GS, REGR[nk], t, c))
    b.set_categories(cat(GS)); style(b, "Net revenue by region, restated basis (EUR mn; *allocation-dependent FY17-20)"); b.y_axis.number_format = "#,##0"; return b
def chart_wf(ws_, r0, r1, ttl, cats_col, cols, ymin=None, w=16, h=8.5):
    b = BarChart(); b.type = "col"; b.grouping = "stacked"; b.overlap = 100; b.gapWidth = 40
    spec = [("Base", cols[0], None), ("Increase", cols[1], "70AD47"), ("Decrease", cols[2], "C00000"), ("Total", cols[3], "1F3864")]
    for t, col, color in spec:
        s = Series(Reference(ws_, min_col=col, min_row=r0, max_row=r1), title=t)
        if color is None: s.graphicalProperties.noFill = True; s.graphicalProperties.line.noFill = True
        else: s.graphicalProperties.solidFill = color
        b.series.append(s)
    b.set_categories(Reference(ws_, min_col=cats_col, min_row=r0, max_row=r1)); style(b, ttl, w, h, legend=False); b.y_axis.number_format = "#,##0"
    if ymin is not None: b.y_axis.scaling.min = ymin
    return b
def chart_index():
    l = LineChart()
    for k, t, c in [("i_NR", "Net revenue", PAL[1]), ("i_GP", "Gross profit", PAL[0]), ("i_OPEX", "Total opex", PAL[2])]: l.series.append(ser(RS, RR[k], t, c, True))
    l.set_categories(cat(RS)); style(l, "Indexed trend, FY2017 = 100"); l.y_axis.scaling.min = 80; return l
ws = W["Charts"]; title(ws, "Charts (Stage 7)", "Chart-type rationale is in the written report. Waterfall axes are truncated where stated.")
ws.add_chart(chart_combo(), "A4"); ws.add_chart(chart_margins(), "L4"); ws.add_chart(chart_opex(), "A22"); ws.add_chart(chart_region(), "L22")
ws.add_chart(chart_wf(BS, 19, 22, "Net revenue bridge FY2019 -> FY2024: volume vs price/mix (EUR mn; axis starts at 20,000)", 1, [2, 3, 4, 5], 20000), "A40")
ws.add_chart(chart_index(), "L40"); ws.add_chart(chart_wf(BS, 64, 80, "FY2024: total revenue to net income attributable (EUR mn)", 1, [5, 6, 7, 8], None, 30, 9), "A58")
ws.sheet_view.showGridLines = False; page(ws, "A1:V76", 0)

# ============================================================ Summary
ws = W["Summary"]; title(ws, "HEIA NA Equity - eight-year P&L summary, FY2017-FY2024 (EUR mn)", "SYNTHETIC teaching data - not actual company results. All numbers link to the model.")
header(ws, 4, ["Key metric", "FY2023", "FY2024", "Change", "FY2017", "CAGR / note"])
kp = [("Net revenue", "NR", NUM, "abs", "cagr"), ("Net revenue growth", "g_NR", PCT, None, None), ("Gross margin", "GM", PCT, "pp", None), ("Operating margin (EBIT)", "OM", PCT, "pp", None), ("Underlying operating margin", "OMU", PCT, "pp", None),
      ("Net margin (attributable)", "NM", PCT, "pp", None), ("Basic EPS (EUR)", "EPSB", EPS, "abs2", None), ("Dividend per share (EUR)", "DPS", EPS, "abs2", None), ("Beer volume (mn hl)", "VOL", NUM1, "abs1", None), ("Net revenue per hl (EUR)", "PHL", '0.0', "abs1", None)]
for i, (l, k, fm, ch, cg) in enumerate(kp, start=5):
    put(ws, f"A{i}", l); put(ws, f"B{i}", f"={RF(k,'I')}", fm, GREEN); put(ws, f"C{i}", f"={RF(k,'J')}", fm, GREEN, bold=True); put(ws, f"E{i}", f"=IFERROR({RF(k,'C')}+0,\"n.a.\")", fm, GREEN)
    if ch == "pp": put(ws, f"D{i}", f"=(C{i}-B{i})*100", '+0.0" pp";-0.0" pp"')
    elif ch: put(ws, f"D{i}", f"=C{i}-B{i}", '+#,##0.00;-#,##0.00' if ch != "abs" else '+#,##0;-#,##0')
    if cg: put(ws, f"F{i}", f"={RF('c_NR','C')}", '0.0%" p.a."', GREEN)
put(ws, "F6", "recomputed from n.a. FY17", italic=True, color=GREY)
put(ws, "F9", "FY2020 & FY2023 hit by impairment", italic=True, color=GREY)
ws.conditional_formatting.add("D5:D14", CellIsRule(operator="lessThan", formula=["0"], font=Font(name="Arial", size=10, color="C00000", bold=True)))
ws.conditional_formatting.add("D5:D14", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name="Arial", size=10, color="548235", bold=True)))
put(ws, "A16", "Headlines (live text)", bold=True, color=NAVY)
hl = [f'="Net revenue grew "&TEXT({RF("c_NR","C")},"0.0%")&" a year (FY17-24) but net income attributable shrank "&TEXT(-{RF("c_NISH","C")},"0.0%")&" a year: growth did not reach shareholders."',
      f'="Operating expenses (+"&TEXT({RF("c_OPEX","C")},"0.0%")&" p.a.) outgrew net revenue; gross margin fell "&TEXT(-({RF("GM","J")}-{RF("GM","E")})*100,"0.0")&" pp since FY2019 as cost of sales rose faster than price."',
      f'="Price/mix added EUR "&TEXT(Bridges!B12,"#,##0")&" mn and volume cost EUR "&TEXT(-Bridges!B11,"#,##0")&" mn of the FY19-24 change: growth is price-led, not volume-led."',
      f'="Model integrity: "&{CHK_OVERALL}&" reconciliation checks (see Checks sheet)."']
for i, f in enumerate(hl, start=17): put(ws, f"A{i}", f)
ws.add_chart(chart_combo(), "A23"); ws.add_chart(chart_margins(), "A41")
widths(ws, {"A": 34, "B": 12, "C": 12, "D": 13, "E": 12, "F": 34}); page(ws, "A1:J58", 1, False)
for n in names:
    for row_ in W[n].iter_rows():
        for c in row_:
            if c.font is None or c.font.name != "Arial": c.font = F(bold=c.font.bold if c.font else False)
wb.save(OUT); print("saved", OUT, "clean rows", NCD - 1)
