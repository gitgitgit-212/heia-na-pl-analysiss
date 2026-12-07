"""
HEIA NA Equity - Bloomberg P&L extract: cleaning, reconciliation and analysis (Stages 1, 2, 4, 5, 6, 9)
Run:  python 01_clean_and_analyse.py      (reads ../uploads files, writes ./data/*.csv and results.json)
All figures are SYNTHETIC teaching data (EUR mn unless stated).
"""
import re, json, unicodedata
import numpy as np, pandas as pd

SRC = "/mnt/user-data/uploads/"
OUT = "/mnt/user-data/outputs/data/"
YEARS = list(range(2017, 2025))

# ----------------------------------------------------------------------------------------------
# 1. READ - header=None + explicit slicing; UTF-8 needed (file holds em-dash U+2014, minus U+2212, NBSP U+00A0)
# ----------------------------------------------------------------------------------------------
raw = pd.read_csv(SRC + "HEIA_NA_Equity_RAW_EXPORT.csv", header=None, dtype=str, encoding="utf-8",
                  keep_default_na=False)                      # keep_default_na=False: 'NM'/'n.a.' must stay text
raw.index = raw.index + 1                                      # 1-based -> same row numbers as the Excel sheet
hdr_row = raw.index[raw[0].str.startswith("In Millions")][0]   # row 7 (labels) ; row 8 holds the dates
data = raw.loc[hdr_row + 3:].copy()                            # table body starts after blank row 9 (Revenue header, row 10)
data.columns = ["label_raw", "marker"] + YEARS
data = data[data["label_raw"].str.strip() != ""]
data = data[~data["label_raw"].str.startswith(("Source", "(", "NM =", "These figures"))]  # footnotes

# ----------------------------------------------------------------------------------------------
# 2. ONE numeric converter
# ----------------------------------------------------------------------------------------------
PLACEHOLDERS = {"—": "NIL", "#N/A N/A": "NA", "NM": "NM", "N.A.": "NA_SRC"}   # four placeholders
def to_num(x):
    """text -> (value, flag).  flag in {'', 'NIL','NA','NM','NA_SRC'}; pct strings returned as fractions."""
    s = str(x).replace("\u00a0", " ").replace("\u2009", " ").replace("\u202f", " ").strip()
    if s == "": return np.nan, "BLANK"
    if s.upper() in PLACEHOLDERS:
        flag = PLACEHOLDERS[s.upper()]
        return (0.0 if flag == "NIL" else np.nan), flag      # a dash is a true nil -> 0 ; others stay missing
    neg = False
    if s.startswith("(") and s.endswith(")"): neg, s = True, s[1:-1]
    s = s.replace("\u2212", "-")                              # Unicode minus -> ASCII
    if s.startswith("-"): neg, s = True, s[1:]
    pct = s.endswith("%"); s = s.rstrip("%")
    s = s.replace(",", "").replace(" ", "")
    v = float(s)
    if pct: v /= 100
    return (-v if neg else v), ""

demo = ["(2\u00a0550.0)", "\u221240.0", " 10,870.0 ", "-17.7%", "1,960,000"]
for d in demo: print(f"{d!r:>16} -> {to_num(d)[0]}")

# ----------------------------------------------------------------------------------------------
# 3. Label normalisation + dictionary (LOOKUP TABLES sheet)
# ----------------------------------------------------------------------------------------------
def norm(s):
    s = unicodedata.normalize("NFKC", str(s)).replace("\u00a0", " ").lower()
    s = s.replace("&", " and ").replace("amortisation", "amortization").replace("®", "")
    s = re.sub(r"[^a-z0-9()/%\. ]", " ", s)
    return re.sub(r"\s+", " ", s).strip()

lk = pd.read_excel(SRC + "HEIA_NA_Equity_Bloomberg_Extract_SYNTHETIC.xlsx", sheet_name="LOOKUP TABLES", header=None, dtype=str)
dic = lk.iloc[4:36, :4].copy(); dic.columns = ["code", "desc", "group", "sign"]
dic["norm"] = dic["desc"].map(norm)
missing_codes = dic[dic["code"].isna()]["desc"].tolist()
add = {"distribution and logistics": "IS_DIST", "share of net profit of associates and jvs": "IS_ASSOC"}
dic["code_fixed"] = dic.apply(lambda r: r["code"] if pd.notna(r["code"]) else add[r["norm"]], axis=1)
dic["code_added_by_analyst"] = dic["code"].isna()
extra = pd.DataFrame([["IS_SHB", "Wtd. Avg Shares - Basic (mn)", "Per share", "Positive", norm("Wtd. Avg Shares - Basic (mn)"), "IS_SHB", True],
                      ["IS_SHD", "Wtd. Avg Shares - Diluted (mn)", "Per share", "Positive", norm("Wtd. Avg Shares - Diluted (mn)"), "IS_SHD", True]],
                     columns=dic.columns)
dic = pd.concat([dic, extra], ignore_index=True)
norm2code = dict(zip(dic["norm"], dic["code_fixed"]))
dic_out = dic[["code_fixed", "desc", "group", "sign", "code_added_by_analyst"]].rename(columns={"code_fixed": "code"})

# ----------------------------------------------------------------------------------------------
# 4. Income statement: tag, de-duplicate, parse, fix unit and sign
# ----------------------------------------------------------------------------------------------
IS = data.copy(); IS["xl_row"] = IS.index
IS["norm"] = IS["label_raw"].map(norm)
IS["is_header"] = IS[YEARS].apply(lambda r: all(v.strip() == "" for v in r), axis=1)
IS = IS[~IS["is_header"]]
ratio_rows = IS["norm"].str.contains(r"growth|margin %|tax rate")          # reported ratios -> kept for checks only
dup_mask = IS.duplicated(subset=["norm"] + YEARS, keep="first")             # same label AND same 8 values
dups = IS[dup_mask][["xl_row", "label_raw"]]
ratios = IS[ratio_rows].copy()
IS = IS[~ratio_rows & ~dup_mask].copy()
IS["code"] = IS["norm"].map(norm2code)
assert IS["code"].notna().all(), IS[IS["code"].isna()]
dd = dic.set_index("code_fixed")
neg_styles, placeholder_log = {"parentheses": [], "hyphen": [], "unicode_minus": []}, []
rows = []
for _, r in IS.iterrows():
    for y in YEARS:
        txt = r[y]
        t = txt.replace("\u00a0", " ").strip()
        if "\u2212" in t: neg_styles["unicode_minus"].append(f"{r.xl_row}:{y}")
        elif t.startswith("("): neg_styles["parentheses"].append(f"{r.xl_row}:{y}")
        elif t.startswith("-"): neg_styles["hyphen"].append(f"{r.xl_row}:{y}")
        v, flag = to_num(txt)
        if flag: placeholder_log.append((r.xl_row, y, flag, r.code))
        rows.append(dict(code=r.code, label=dd.loc[r.code, "desc"], fiscal_year=y, value_raw=txt, value=v, placeholder=flag,
                         source_row=r.xl_row, unit_fix=False, sign_fix=False))
fact = pd.DataFrame(rows)

# 4a. unit error - Export & Other FY2019 = 1,960,000 (thousands, not millions). Proof: channel sum must equal Total Revenue
p = fact.pivot(index="code", columns="fiscal_year", values="value")
chan = ["IS_REV_ON", "IS_REV_OFF", "IS_REV_DIG", "IS_REV_EXP"]
bad = (p.loc["IS_REV_EXP"] / p.loc["IS_REV_EXP"].median()).abs()
unit_year = int(bad[bad > 100].index[0])
gap = p.loc["IS_REV_NET", unit_year] - p.loc[chan[:3], unit_year].sum()          # what Export must be for channels to foot
print("Unit-error year", unit_year, "value", p.loc["IS_REV_EXP", unit_year], "implied by footing", gap)
assert abs(gap - p.loc["IS_REV_EXP", unit_year] / 1000) < 1e-6
m = (fact.code == "IS_REV_EXP") & (fact.fiscal_year == unit_year)
fact.loc[m, ["value", "unit_fix"]] = [fact.loc[m, "value"].iloc[0] / 1000, True]
# 4b. sign convention - excise shown positive; dictionary says Negative -> multiply by -1 so Total Revenue + Excise = Net Revenue
m = fact.code == "IS_EXCISE"
fact.loc[m, "value"] *= -1; fact.loc[m, "sign_fix"] = True
# 4c. model value: nil -> 0 ; discontinued-ops '#N/A N/A' -> 0 in years where NI(total) = NI(continuing) (verified below)
fact["value_model"] = fact["value"]
p = fact.pivot(index="code", columns="fiscal_year", values="value_model")
na_disc = fact[(fact.code == "IS_NIDISC") & (fact.placeholder == "NA")]
for y in na_disc.fiscal_year:
    assert abs(p.loc["IS_NI", y] - p.loc["IS_NICONT", y]) < 0.5      # proof that N/A means "no discontinued ops"
fact.loc[(fact.code == "IS_NIDISC") & (fact.placeholder == "NA"), "value_model"] = 0.0
fact["statement_group"] = fact.code.map(dd["group"]); fact["sign_convention"] = fact.code.map(dd["sign"])
fact["is_subtotal"] = fact.statement_group.eq("Subtotal") | fact.code.isin(["IS_REV_GRS", "IS_REV_NET"])
fact["unit"] = np.where(fact.statement_group.eq("Per share"), np.where(fact.code.isin(["IS_SHB", "IS_SHD"]), "mn shares", "EUR per share"), "EUR mn")
P = fact.pivot(index="code", columns="fiscal_year", values="value_model")      # tidy -> wide for maths

# ----------------------------------------------------------------------------------------------
# 5. Reconciliation checks (tolerance: EUR 1.5 mn on EUR mn lines, 0.011 on EPS)
# ----------------------------------------------------------------------------------------------
# --- segment / geo / opex / ops sheets
def read_sheet(name):
    d = pd.read_excel(SRC + "HEIA_NA_Equity_Bloomberg_Extract_SYNTHETIC.xlsx", sheet_name=name, header=None, dtype=str, keep_default_na=False)
    d.index = d.index + 1
    return d
seg = read_sheet("REV BY SEGMENT"); geo = read_sheet("REV BY GEO"); opx = read_sheet("OPEX DETAIL")
def block(d, r0, r1, code_map, prefix):
    out, seen = [], set()
    for r in range(r0, r1 + 1):
        lab = d.loc[r, 0]; key = norm(lab)
        if key in seen: out.append(("DUP", r, lab)); continue            # duplicated row (Premium)
        seen.add(key)
        for i, y in enumerate(YEARS):
            v, fl = to_num(d.loc[r, 2 + i])
            out.append(dict(code=code_map[key], label=lab.strip(), fiscal_year=y, value=v, placeholder=fl, source_row=r))
    return out
cat_map = {"premium": "SEG_P_PREM", "mainstream": "SEG_P_MAIN", "low and no alc.": "SEG_P_LONO", "beyond beer (cider/seltzer)": "SEG_P_BEY", "total": "SEG_P_TOT"}
brd_map = {"heineken": "SEG_B_HEI", "amstel": "SEG_B_AMS", "desperados": "SEG_B_DES", "tiger": "SEG_B_TIG", "other brands": "SEG_B_OTH", "total": "SEG_B_TOT"}
chn_map = {"on trade": "SEG_C_ON", "off trade": "SEG_C_OFF", "eb2b / digital": "SEG_C_DIG", "export and other": "SEG_C_EXP", "total": "SEG_C_TOT"}
segrows = []; seg_dups = []
for (a, b, mp, dim) in [(7, 12, cat_map, "Product category"), (15, 20, brd_map, "Brand"), (23, 27, chn_map, "Distribution channel")]:
    for o in block(seg, a, b, mp, dim):
        if isinstance(o, tuple): seg_dups.append(o); continue
        o["dimension"] = dim; segrows.append(o)
segf = pd.DataFrame(segrows)
segf["member"] = segf.label.str.replace("®", "", regex=False)
segf["is_total"] = segf.code.str.endswith("_TOT")
segf["value_model"] = segf["value"]               # brand FY2023-24 stay missing (not disclosed) - NOT imputed
SG = segf.pivot(index="code", columns="fiscal_year", values="value")

# geo
old_map = {"western europe": "GEO_O_WE", "c. and e. europe": "GEO_O_CEE", "americas": "GEO_O_AM", "africa and middle east": "GEO_O_AME",
           "asia pacific": "GEO_O_APAC", "head office and elims": "GEO_O_HO"}
new_map = {"europe": "GEO_N_EU", "americas": "GEO_N_AM", "amee": "GEO_N_AMEE", "asia pacific": "GEO_N_APAC", "head office and eliminations": "GEO_N_HO"}
georows = []
for r in range(7, 13):
    for i, y in enumerate(YEARS):
        v, fl = to_num(geo.loc[r, 2 + i]); georows.append(dict(regime="Old (FY17-20)", code=old_map[norm(geo.loc[r, 0])], region=geo.loc[r, 0].strip(), fiscal_year=y, value=v, placeholder=fl, source_row=r))
for r in range(15, 20):
    for i, y in enumerate(YEARS):
        v, fl = to_num(geo.loc[r, 2 + i]); georows.append(dict(regime="New (FY21-24)", code=new_map[norm(geo.loc[r, 0])], region=geo.loc[r, 0].strip(), fiscal_year=y, value=v, placeholder=fl, source_row=r))
geof = pd.DataFrame(georows)
G = geof.pivot(index="code", columns="fiscal_year", values="value")
# restated comparable basis using mapping table (Table 2): CEE 60% Europe / 40% AMEE
alloc = {("GEO_O_WE", "EU"): 1, ("GEO_O_CEE", "EU"): .6, ("GEO_O_CEE", "AMEE"): .4, ("GEO_O_AME", "AMEE"): 1,
         ("GEO_O_AM", "AM"): 1, ("GEO_O_APAC", "APAC"): 1, ("GEO_O_HO", "HO"): 1}
REG = {}
for tgt, newc in [("EU", "GEO_N_EU"), ("AM", "GEO_N_AM"), ("AMEE", "GEO_N_AMEE"), ("APAC", "GEO_N_APAC"), ("HO", "GEO_N_HO")]:
    s = {}
    for y in YEARS:
        if y <= 2020: s[y] = sum(G.loc[o, y] * a for (o, t), a in alloc.items() if t == tgt)
        else: s[y] = G.loc[newc, y]
    REG[tgt] = pd.Series(s)
REG = pd.DataFrame(REG).T
region_names = {"EU": "Europe", "AM": "Americas", "AMEE": "Africa, Middle East & Eastern Europe", "APAC": "Asia-Pacific", "HO": "Head Office & Eliminations"}

# opex detail & ops
def rowvals(d, r): return pd.Series({y: to_num(d.loc[r, 2 + i])[0] for i, y in enumerate(YEARS)})
OP = {"OP_EMP": rowvals(opx, 24), "OP_VOL": rowvals(opx, 25)}
opex_detail_total = rowvals(opx, 13)
OPd = pd.DataFrame(OP).T
src_nr_hl = rowvals(opx, 26)

# ---- checks
checks = []
def chk(name, diff, tol):
    d = pd.Series(diff, index=YEARS); bad = d[d.abs() > tol]
    checks.append(dict(check=name, max_abs_diff=round(float(d.abs().max()), 4), tolerance=tol, status="PASS" if bad.empty else "FAIL", failing_years=",".join(map(str, bad.index))))
NR, GRS, EX = P.loc["IS_REV_NET"], P.loc["IS_REV_GRS"], P.loc["IS_EXCISE"]
chk("Channels sum to Net Revenue", P.loc[chan].sum() - NR, 1.5)
chk("Channels sum to Total Revenue (incl excise) [expected FAIL: channels are net]", P.loc[chan].sum() - GRS, 1.5)
chk("Total Revenue + Excise(neg) = Net Revenue", GRS + EX - NR, 1.5)
chk("Net Revenue + COGS = Gross Profit", NR + P.loc["IS_COGS"] - P.loc["IS_GP"], 1.5)
opx_lines = ["IS_PERS", "IS_MKT", "IS_DIST", "IS_GA", "IS_DA"]
chk("Opex lines sum to Total Opex (ex impairment)", P.loc[opx_lines].sum() - P.loc["IS_OPEX"], 1.5)
chk("EBIT = GP + OI + Opex + Impairment", P.loc["IS_GP"] + P.loc["IS_OI"] + P.loc["IS_OPEX"] + P.loc["IS_IMP"] - P.loc["IS_EBIT"], 1.5)
chk("EBT = EBIT + Assoc + IntInc + IntExp + OtherFin", P.loc[["IS_EBIT", "IS_ASSOC", "IS_INTINC", "IS_INTEXP", "IS_OFIN"]].sum() - P.loc["IS_EBT"], 1.5)
chk("NI cont = EBT + Tax", P.loc["IS_EBT"] + P.loc["IS_TAX"] - P.loc["IS_NICONT"], 1.5)
chk("NI total = NI cont + Disc ops", P.loc["IS_NICONT"] + P.loc["IS_NIDISC"] - P.loc["IS_NI"], 1.5)
chk("NI attributable = NI total + Minority(neg)", P.loc["IS_NI"] + P.loc["IS_MI"] - P.loc["IS_NISH"], 1.5)
chk("Basic EPS = NI attrib / basic shares", P.loc["IS_NISH"] / P.loc["IS_SHB"] - P.loc["IS_EPSB"], 0.011)
chk("Diluted EPS = NI attrib / diluted shares", P.loc["IS_NISH"] / P.loc["IS_SHD"] - P.loc["IS_EPSD"], 0.011)
chk("Product categories (Premium once) sum to Net Revenue", SG.loc[["SEG_P_PREM", "SEG_P_MAIN", "SEG_P_LONO", "SEG_P_BEY"]].sum() - NR, 1.5)
b = SG.loc[["SEG_B_HEI", "SEG_B_AMS", "SEG_B_DES", "SEG_B_TIG", "SEG_B_OTH"]].sum(min_count=5) - NR
chk("Brands sum to Net Revenue (FY17-22 only)", b.fillna(0), 1.5)
chk("Restated regions sum to Net Revenue", REG.sum() - NR, 1.5)
chk("OPEX DETAIL total = statement Total Opex [FAILS FY20, FY23 - impairment inside]", -P.loc["IS_OPEX"] - opex_detail_total, 1.5)
chk("OPEX DETAIL total = Total Opex + Impairment", -P.loc["IS_OPEX"] - P.loc["IS_IMP"] - opex_detail_total, 1.5)
checks = pd.DataFrame(checks); print(checks.to_string())
opex_gap = (-P.loc["IS_OPEX"] - opex_detail_total)
# reported ratios vs recomputed
rr = {}
for _, r in ratios.iterrows():
    rr[r.norm] = pd.Series({y: to_num(r[y])[0] for y in YEARS})

# ----------------------------------------------------------------------------------------------
# 6. Analysis
# ----------------------------------------------------------------------------------------------
R = {}                       # results for the write-up
S = lambda c: P.loc[c]
EBIT, GP, NI, NISH = S("IS_EBIT"), S("IS_GP"), S("IS_NI"), S("IS_NISH")
OPEXA = -S("IS_OPEX")
yoy = lambda s: s.pct_change().where(s.shift() > 0)                         # n.m. when prior year <= 0
growth = pd.DataFrame({"Net revenue": yoy(NR), "Gross profit": yoy(GP), "Operating profit (EBIT)": yoy(EBIT), "NI attributable": yoy(NISH)})
R["growth"] = growth.round(4).to_dict()
cagr = lambda a, b, n=7: (b / a) ** (1 / n) - 1
R["cagr_nr"] = cagr(NR[2017], NR[2024]); R["cagr_ni"] = cagr(NISH[2017], NISH[2024]); R["cagr_opex"] = cagr(OPEXA[2017], OPEXA[2024]); R["cagr_gp"] = cagr(GP[2017], GP[2024])
R["cagr_ebit"] = cagr(EBIT[2017], EBIT[2024])
idx = pd.DataFrame({"Net revenue": NR / NR[2017] * 100, "Gross profit": GP / GP[2017] * 100, "Total opex": OPEXA / OPEXA[2017] * 100})
R["index_2024"] = idx.loc[2024].round(1).to_dict()
GM, OM, NM = GP / NR, EBIT / NR, NISH / NR
GM_gross = GP / GRS
OM_und = (EBIT - S("IS_IMP")) / NR                                         # underlying: impairment added back
EPS = S("IS_EPSB")
R.update(nr_peak_year=int(NR.idxmax()), nr_peak=float(NR.max()), nr_change=float(NR[2024] - NR[2017]),
         ebit_best=int(EBIT.idxmax()), ebit_worst=int(EBIT.idxmin()), eps_best=int(EPS.idxmax()), eps_worst=int(EPS.idxmin()),
         nr_worst=int(NR.idxmin()), gm_best=int(GM.idxmax()), gm_worst=int(GM.idxmin()), gm_spread_pp=float((GM.max() - GM.min()) * 100))
d_ebit = EBIT.diff().dropna(); R["ebit_falls"] = d_ebit.sort_values().head(3).round(0).to_dict()
# base effect
R["ebit_2021_growth"] = float(EBIT[2021] / EBIT[2020] - 1); R["ebit_2021_vs_2019"] = float(EBIT[2021] / EBIT[2019] - 1)
R["nr_2021_vs_2019"] = float(NR[2021] / NR[2019] - 1); R["nr_2022_vs_2019"] = float(NR[2022] / NR[2019] - 1)
# volume / price
VOL = OPd.loc["OP_VOL"]; PRICE = NR / VOL; EMP = OPd.loc["OP_EMP"]
R["nr_per_hl"] = PRICE.round(2).to_dict()
vol_eff = (VOL[2024] - VOL[2019]) * PRICE[2019]; px_eff = (PRICE[2024] - PRICE[2019]) * VOL[2024]
R["vol_eff"], R["price_eff"], R["bridge_total"] = float(vol_eff), float(px_eff), float(NR[2024] - NR[2019])
assert abs(vol_eff + px_eff - (NR[2024] - NR[2019])) < 1e-6
R["rev_per_emp"] = (NR / EMP * 1000).round(1).to_dict()
# operating-margin bridge FY19 -> FY24
pct = lambda s: s / NR
comp = {"Gross margin": GM, "Other income": pct(S("IS_OI")), "Personnel": pct(S("IS_PERS")), "Marketing & selling": pct(S("IS_MKT")),
        "Distribution & logistics": pct(S("IS_DIST")), "General & admin": pct(S("IS_GA")), "D&A": pct(S("IS_DA")), "Impairment": pct(S("IS_IMP"))}
bridge = {k: float((v[2024] - v[2019]) * 100) for k, v in comp.items()}
R["om_bridge_pp"] = bridge; R["om_change_pp"] = float((OM[2024] - OM[2019]) * 100); assert abs(sum(bridge.values()) - R["om_change_pp"]) < 1e-9
opx_pct = pd.DataFrame({k: -S(c) / NR for k, c in [("Personnel", "IS_PERS"), ("Marketing & selling", "IS_MKT"), ("Distribution & logistics", "IS_DIST"), ("General & admin", "IS_GA"), ("D&A", "IS_DA"), ("Impairment", "IS_IMP")]})
opx_pct["Impairment"] = -S("IS_IMP") / NR
R["opex_pct_change_pp"] = ((opx_pct.loc[2024] - opx_pct.loc[2017]) * 100).round(2).to_dict()
R["opex_pct_change_pp_19_24"] = ((opx_pct.loc[2024] - opx_pct.loc[2019]) * 100).round(2).to_dict()
lines = P.loc[opx_lines].T * -1
R["opex_abs_std"] = lines.diff().std().round(1).to_dict(); R["opex_cv"] = (lines.std() / lines.mean()).round(3).to_dict()
R["opex_corr_with_nr"] = lines.corrwith(NR).round(2).to_dict(); R["opex_range"] = (lines.max() - lines.min()).to_dict()
# below EBIT FY21 -> FY23
below = {"Associates": "IS_ASSOC", "Interest income": "IS_INTINC", "Interest expense": "IS_INTEXP", "Other finance": "IS_OFIN", "Tax": "IS_TAX", "Disc ops": "IS_NIDISC", "Minority": "IS_MI"}
R["below_ebit_pp_21_23"] = {k: float((S(c)[2023] / NR[2023] - S(c)[2021] / NR[2021]) * 100) for k, c in below.items()}
R["nm_change_21_23_pp"] = float((NM[2023] - NM[2021]) * 100); R["om_change_21_23_pp"] = float((OM[2023] - OM[2021]) * 100)
# EPS decomposition
SB = S("IS_SHB"); eps_prof = (NISH[2024] - NISH[2022]) / SB[2022]; eps_sh = NISH[2024] * (1 / SB[2024] - 1 / SB[2022])
R["eps_22"], R["eps_24"] = float(NISH[2022] / SB[2022]), float(NISH[2024] / SB[2024]); R["eps_profit_eff"], R["eps_share_eff"] = float(eps_prof), float(eps_sh)
assert abs(eps_prof + eps_sh - (R["eps_24"] - R["eps_22"])) < 1e-9
ETR = -S("IS_TAX") / S("IS_EBT"); R["etr"] = ETR.round(4).to_dict()
# segments
chn = SG.loc[["SEG_C_ON", "SEG_C_OFF", "SEG_C_DIG", "SEG_C_EXP"]]
R["chan_share"] = (chn / NR).round(4).to_dict(); R["chan_cagr"] = {c: float(cagr(chn.loc[c, 2017], chn.loc[c, 2024])) for c in chn.index}
R["chan_abs_change"] = (chn[2024] - chn[2017]).to_dict()
R["on_share"] = (chn.loc["SEG_C_ON"] / NR).round(4).to_dict()
on = chn.loc["SEG_C_ON"]; R["on_recovery"] = float((on[2024] - on[2020]) / (on[2019] - on[2020]))
R["on_vs_2019"] = float(on[2024] / on[2019] - 1)
cat = SG.loc[["SEG_P_PREM", "SEG_P_MAIN", "SEG_P_LONO", "SEG_P_BEY"]]; R["cat_share"] = (cat / NR).round(4).to_dict()
brd = SG.loc[["SEG_B_HEI", "SEG_B_AMS", "SEG_B_DES", "SEG_B_TIG", "SEG_B_OTH"]]; R["brand_share"] = (brd / NR).round(4).to_dict()
R["region_contrib_19_24"] = {region_names[k]: float(REG.loc[k, 2024] - REG.loc[k, 2019]) for k in REG.index}
R["region_cagr_17_24"] = {region_names[k]: float(cagr(REG.loc[k, 2017], REG.loc[k, 2024])) for k in ["EU", "AM", "AMEE", "APAC"]}
R["region_abs_17_24"] = {region_names[k]: float(REG.loc[k, 2024] - REG.loc[k, 2017]) for k in REG.index}
R["region_series"] = {region_names[k]: REG.loc[k].round(1).to_dict() for k in REG.index}
R["nr_per_emp_k"] = R["rev_per_emp"]
R["margins"] = {"GM": GM.round(4).to_dict(), "OM": OM.round(4).to_dict(), "NM": NM.round(4).to_dict(), "GM_on_gross": GM_gross.round(4).to_dict(), "OM_underlying": OM_und.round(4).to_dict()}
R["eps"] = EPS.to_dict(); R["dps"] = S("IS_DPS").to_dict(); R["ebit"] = EBIT.to_dict(); R["nr"] = NR.to_dict(); R["nish"] = NISH.to_dict(); R["gp"] = GP.to_dict()
R["opex_abs"] = OPEXA.to_dict(); R["volume"] = VOL.to_dict()
R["gm_gross_gap_2024_pp"] = float((GM[2024] - GM_gross[2024]) * 100); R["gm_gross_gap_avg_pp"] = float((GM - GM_gross).mean() * 100)
R["tax_2020"] = float(ETR[2020])
R["cogs_pct"] = (-S("IS_COGS") / NR).round(4).to_dict()
R["unit_year"], R["opex_gap"] = unit_year, opex_gap[opex_gap.abs() > 1.5].to_dict()
R["checks"] = checks.to_dict("records"); R["neg_styles"] = neg_styles
R["ratio_check_maxdiff"] = {"gross margin": float((rr["gross margin %"] - GM).abs().max()), "op margin": float((rr["operating margin %"] - OM).abs().max()),
                            "growth": float((rr["net revenue growth y/y"].iloc[1:] - NR.pct_change().iloc[1:]).abs().max()), "etr": float((rr["effective tax rate %"] - ETR).abs().max())}
R["placeholder_log"] = [(int(a), int(b), c, d) for a, b, c, d in placeholder_log]
R["dups"] = [(int(r.xl_row), r.label_raw.strip()) for r in dups.itertuples()] + [(o[1], o[2].strip()) for o in seg_dups]
R["missing_codes"] = missing_codes
R["wtd_nr_hl_2017"] = float(PRICE[2017]); R["src_nr_hl"] = src_nr_hl.round(1).to_dict()
for k in ["IS_COGS"]: pass

# ----------------------------------------------------------------------------------------------
# 7. Export clean datasets (Excel + Power BI)
# ----------------------------------------------------------------------------------------------
cols = ["code", "label", "fiscal_year", "value_model", "value", "placeholder", "unit", "statement_group", "sign_convention", "is_subtotal", "unit_fix", "sign_fix", "source_row"]
fact[cols].rename(columns={"value_model": "value_model_eur"}).to_csv(OUT + "fact_pl.csv", index=False, encoding="utf-8-sig")
segf[["dimension", "code", "member", "fiscal_year", "value", "placeholder", "is_total", "source_row"]].to_csv(OUT + "fact_segment.csv", index=False, encoding="utf-8-sig")
reg_long = REG.stack().rename("net_revenue_restated").reset_index(); reg_long.columns = ["region_key", "fiscal_year", "net_revenue_restated"]
reg_long["region"] = reg_long.region_key.map(region_names); reg_long.to_csv(OUT + "fact_region_restated.csv", index=False, encoding="utf-8-sig")
geof.to_csv(OUT + "fact_region_as_reported.csv", index=False, encoding="utf-8-sig")
ops = pd.DataFrame({"fiscal_year": YEARS, "beer_volume_mn_hl": VOL.values, "employees_fte": EMP.values, "net_revenue_per_hl_eur": PRICE.values,
                    "net_revenue_per_employee_eur_k": (NR / EMP * 1000).values})
ops.to_csv(OUT + "fact_operations.csv", index=False, encoding="utf-8-sig")
dic_out.to_csv(OUT + "dim_line_item.csv", index=False, encoding="utf-8-sig")
pd.DataFrame([(o, n, a) for (o, n), a in alloc.items()], columns=["old_region_code", "new_region_key", "allocation"]).to_csv(OUT + "dim_region_map.csv", index=False)
checks.to_csv(OUT + "reconciliation_checks.csv", index=False)
json.dump(R, open(OUT + "results.json", "w"), indent=1, default=float)
P.round(4).to_csv(OUT + "pl_wide_clean.csv")
print("neg styles:", {k: len(v) for k, v in neg_styles.items()}); print("placeholders:", pd.Series([x[2] for x in R["placeholder_log"]]).value_counts().to_dict())
print("dups:", R["dups"]); print("opex gap:", R["opex_gap"]); print("ratio diffs:", R["ratio_check_maxdiff"])
