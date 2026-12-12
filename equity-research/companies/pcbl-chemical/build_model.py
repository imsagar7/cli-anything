"""Build the PCBL Chemical investment decision workbook (template: vikram-thermo/build_model.py)."""
import json, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, LineChart, Reference

OUT = sys.argv[1]
import os
HERE = os.path.dirname(os.path.abspath(__file__))
SCR = json.load(open(os.path.join(HERE, "data", "pcbl_screener.json")))
vt = SCR["consolidated"]
vs = SCR["standalone"]
peers = json.load(open(os.path.join(HERE, "data", "peers.json")))

# ---------- styles ----------
F = "Arial"
BLUE, BLACK, GREEN = "0000FF", "000000", "008000"
f_in = Font(name=F, size=10, color=BLUE)
f_calc = Font(name=F, size=10, color=BLACK)
f_link = Font(name=F, size=10, color=GREEN)
f_lbl = Font(name=F, size=10)
f_b = Font(name=F, size=10, bold=True)
f_h1 = Font(name=F, size=14, bold=True, color="1F3864")
f_h2 = Font(name=F, size=11, bold=True, color="FFFFFF")
f_note = Font(name=F, size=9, italic=True, color="595959")
f_big = Font(name=F, size=16, bold=True, color="1F3864")
fill_hdr = PatternFill("solid", fgColor="1F3864")
fill_sub = PatternFill("solid", fgColor="D9E1F2")
fill_key = PatternFill("solid", fgColor="FFFF00")
fill_out = PatternFill("solid", fgColor="E2EFDA")
thin = Side(style="thin", color="BFBFBF")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

CR = '#,##0.0;(#,##0.0);"-"'
CR0 = '#,##0;(#,##0);"-"'
RS = '"₹"#,##0;("₹"#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
MULT = '0.0"x"'
DAYS = '0'

wb = Workbook()
wb.remove(wb.active)
SHEETS = ["Decision", "Read Me", "Inputs", "Scorecard", "Red Flags", "Questions", "Valuation", "Products", "Product History",
          "Financials", "Quarterly", "AR Data", "Peers", "Feedback Log", "Sources"]
ws_ = {n: wb.create_sheet(n) for n in SHEETS}
def ref(sheet, cell, absolute=True):
    if absolute:
        col = "".join(c for c in cell if c.isalpha()); row = "".join(c for c in cell if c.isdigit())
        cell = f"${col}${row}"
    return f"'{sheet}'!{cell}"

def put(ws, cell, v, kind="lbl", fmt=None, bold=False, key=False, note=None):
    c = ws[cell]
    c.value = v
    c.font = {"in": f_in, "calc": f_calc, "link": f_link, "lbl": f_lbl, "b": f_b, "note": f_note}[kind]
    if bold:
        c.font = Font(name=F, size=10, bold=True, color=c.font.color.rgb if c.font.color else BLACK)
    if fmt: c.number_format = fmt
    if key: c.fill = fill_key
    if note: c.comment = Comment(note, "Model")
    return c

def title(ws, text, sub=None):
    ws["A1"].value = text; ws["A1"].font = f_h1
    if sub:
        ws["A2"].value = sub; ws["A2"].font = f_note
    ws.sheet_view.showGridLines = False

def hdr(ws, row, c1, values, fill=fill_hdr, font=f_h2):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=c1 + i, value=v)
        c.fill = fill; c.font = font; c.alignment = center; c.border = box

def section(ws, row, text, ncols=8):
    for i in range(1, ncols + 1):
        ws.cell(row=row, column=i).fill = fill_sub
    c = ws.cell(row=row, column=1, value=text); c.font = f_b

def widths(ws, d):
    for k, v in d.items(): ws.column_dimensions[k].width = v

def series(d, sec, key):
    return dict(zip(d[sec]["hdr"], d[sec]["rows"].get(key, [])))


# =====================================================================
# Financials (Screener, consolidated, ₹ crore, rounded)
# =====================================================================
ws = ws_["Financials"]
title(ws, "Financial history (Screener.in, consolidated, ₹ crore)",
      "Blue = data from Screener (rounded to ₹1 Cr). Black = formulas. Consolidated: carbon black + power + Aquapharm (from 31 Jan 2024) + Nanovace.")
YRS = ["Mar 2015", "Mar 2016", "Mar 2017", "Mar 2018", "Mar 2019", "Mar 2020", "Mar 2021", "Mar 2022",
       "Mar 2023", "Mar 2024", "Mar 2025", "Mar 2026", "TTM"]
LBL = ["FY15", "FY16", "FY17", "FY18", "FY19", "FY20", "FY21", "FY22", "FY23", "FY24", "FY25", "FY26", "TTM"]
cols = [CL(2 + i) for i in range(len(YRS))]  # B..N
FCOL = dict(zip(LBL, cols))
hdr(ws, 4, 1, ["₹ crore"] + LBL)
pl_rows = [("Sales", "Sales"), ("Expenses", "Expenses"), ("Other Income", "Other income"),
           ("Interest", "Interest"), ("Depreciation", "Depreciation"), ("Profit before tax", "Profit before tax"),
           ("Net Profit", "Net profit (reported)"), ("EPS in Rs", "EPS (₹, reported)"),
           ("Dividend Payout %", "Dividend payout")]
FR = {}
r = 5
section(ws, r, "Profit and loss", 14); r += 1
for key, lab in pl_rows:
    put(ws, f"A{r}", lab)
    s = series(vt, "profit-loss", key)
    for y, c in zip(YRS, cols):
        v = s.get(y)
        if key == "Dividend Payout %" and v is not None: v = v / 100
        put(ws, f"{c}{r}", v, "in", PCT if key == "Dividend Payout %" else ('0.00' if key.startswith("EPS") else CR0))
    FR[lab] = r; r += 1
    if key == "Expenses":
        put(ws, f"A{r}", "EBITDA (operating profit)", bold=True)
        for c in cols: put(ws, f"{c}{r}", f"={c}{FR['Sales']}-{c}{FR['Expenses']}", "calc", CR0)
        FR["EBITDA"] = r; r += 1
put(ws, f"A{r}", "Exceptional items to add back (post-tax)")
for c in cols: put(ws, f"{c}{r}", 0, "in", CR)
put(ws, f"{FCOL['FY25']}{r}", 0, "in", CR, note="FY25: ₹554.72 Cr Aquapharm goodwill impairment was offset by a ₹554.20 Cr deferred-tax reversal (AR FY26 consolidated note), so net ≈ 0.")
FR["Exceptional"] = r; r += 1
put(ws, f"A{r}", "Adjusted net profit", bold=True)
for c in cols: put(ws, f"{c}{r}", f"={c}{FR['Net profit (reported)']}+{c}{FR['Exceptional']}", "calc", CR)
FR["AdjPAT"] = r; r += 2
section(ws, r, "Margins and growth", 14); r += 1
for lab, f in [("Sales growth", lambda c, p: f"=IF({p}{FR['Sales']}=0,\"\",{c}{FR['Sales']}/{p}{FR['Sales']}-1)" if p else None),
               ("EBITDA margin", lambda c, p: f"=IF({c}{FR['Sales']}=0,\"\",{c}{FR['EBITDA']}/{c}{FR['Sales']})"),
               ("Adjusted net margin", lambda c, p: f"=IF({c}{FR['Sales']}=0,\"\",{c}{FR['AdjPAT']}/{c}{FR['Sales']})"),
               ("Interest / EBITDA", lambda c, p: f"=IF({c}{FR['EBITDA']}<=0,\"\",{c}{FR['Interest']}/{c}{FR['EBITDA']})"),
               ("Effective tax rate", lambda c, p: f"=IF({c}{FR['Profit before tax']}<=0,\"\",1-{c}{FR['Net profit (reported)']}/{c}{FR['Profit before tax']})")]:
    put(ws, f"A{r}", lab)
    for i, c in enumerate(cols):
        p = cols[i - 1] if i > 0 else None
        if lab == "Sales growth" and c == FCOL["TTM"]: continue
        v = f(c, p)
        if v: put(ws, f"{c}{r}", v, "calc", PCT)
    FR[lab] = r; r += 1
r += 1
section(ws, r, "Balance sheet (last column = Sep 2026 half-year, not TTM)", 14); r += 1
bs_y = YRS[:-1] + ["Sep 2026"]
for key, lab in [("Equity Capital", "Equity capital"), ("Reserves", "Reserves"), ("Borrowings", "Borrowings"),
                 ("Other Liabilities", "Other liabilities"), ("Total Liabilities", "Total liabilities"),
                 ("Fixed Assets", "Fixed assets"), ("CWIP", "Capital work in progress"), ("Investments", "Investments"),
                 ("Other Assets", "Other assets"), ("Total Assets", "Total assets")]:
    put(ws, f"A{r}", lab)
    s = series(vt, "balance-sheet", key)
    for y, c in zip(bs_y, cols): put(ws, f"{c}{r}", s.get(y), "in", CR0)
    FR[lab] = r; r += 1
    if key == "Reserves":
        put(ws, f"A{r}", "Net worth", bold=True)
        for c in cols: put(ws, f"{c}{r}", f"={c}{FR['Equity capital']}+{c}{FR['Reserves']}", "calc", CR0)
        FR["Net worth"] = r; r += 1
r += 1
section(ws, r, "Returns and leverage", 14); r += 1
put(ws, f"A{r}", "ROE (adjusted PAT / average net worth)")
for i, c in enumerate(cols[:-1]):
    p = cols[i - 1] if i > 0 else c
    put(ws, f"{c}{r}", f"=IF(({p}{FR['Net worth']}+{c}{FR['Net worth']})=0,\"\",{c}{FR['AdjPAT']}/AVERAGE({p}{FR['Net worth']},{c}{FR['Net worth']}))", "calc", PCT)
FR["ROE"] = r; r += 1
put(ws, f"A{r}", "ROCE (Screener)")
s = series(vt, "ratios", "ROCE %")
for y, c in zip(YRS, cols):
    if s.get(y) is not None: put(ws, f"{c}{r}", s[y] / 100, "in", PCT)
FR["ROCE"] = r; r += 1
put(ws, f"A{r}", "Debt / equity")
for c in cols: put(ws, f"{c}{r}", f"=IF({c}{FR['Net worth']}=0,\"\",{c}{FR['Borrowings']}/{c}{FR['Net worth']})", "calc", '0.00')
FR["D/E"] = r; r += 1
put(ws, f"A{r}", "Debt / EBITDA")
for c in cols[:-1]: put(ws, f"{c}{r}", f"=IF({c}{FR['EBITDA']}<=0,\"\",{c}{FR['Borrowings']}/{c}{FR['EBITDA']})", "calc", '0.0"x"')
FR["D/EBITDA"] = r; r += 2
section(ws, r, "Cash flow", 14); r += 1
for key, lab in [("Cash from Operating Activity", "Cash from operations (CFO)"), ("Cash from Investing Activity", "Cash from investing"),
                 ("Cash from Financing Activity", "Cash from financing"), ("Free Cash Flow", "Free cash flow (Screener)")]:
    put(ws, f"A{r}", lab)
    s = series(vt, "cash-flow", key)
    for y, c in zip(YRS[:-1], cols[:-1]): put(ws, f"{c}{r}", s.get(y), "in", CR0)
    FR[lab] = r; r += 1
put(ws, f"A{r}", "CFO / adjusted PAT")
for c in cols[:-1]: put(ws, f"{c}{r}", f"=IF({c}{FR['AdjPAT']}<=0,\"\",{c}{FR['Cash from operations (CFO)']}/{c}{FR['AdjPAT']})", "calc", '0.00')
FR["CFO/PAT"] = r; r += 1
put(ws, f"A{r}", "Cumulative free cash flow FY17–FY26", bold=True)
put(ws, f"{FCOL['FY26']}{r}", f"=SUM({FCOL['FY17']}{FR['Free cash flow (Screener)']}:{FCOL['FY26']}{FR['Free cash flow (Screener)']})", "calc", CR0)
FR["cumFCF"] = r; r += 2
section(ws, r, "Working capital (days, Screener)", 14); r += 1
for key, lab in [("Debtor Days", "Receivable days"), ("Inventory Days", "Inventory days"), ("Days Payable", "Payable days"),
                 ("Cash Conversion Cycle", "Cash conversion cycle")]:
    put(ws, f"A{r}", lab)
    s = series(vt, "ratios", key)
    for y, c in zip(YRS[:-1], cols[:-1]): put(ws, f"{c}{r}", s.get(y), "in", DAYS)
    FR[lab] = r; r += 1
r += 1
section(ws, r, "Standalone (carbon black + power only) for reference", 14); r += 1
for key, lab in [("Sales", "Standalone sales"), ("Operating Profit", "Standalone EBITDA"), ("Net Profit", "Standalone net profit")]:
    put(ws, f"A{r}", lab)
    s = series(vs, "profit-loss", key)
    for y, c in zip(YRS, cols): put(ws, f"{c}{r}", s.get(y), "in", CR0)
    FR[lab] = r; r += 1
put(ws, f"A{r}", "Standalone material cost (Screener expense schedule)")
tt = vs["sched"]["profit-loss|Expenses"]["Material Cost %"]["tooltips"]
for y, c in zip(YRS, cols):
    v = tt.get(y)
    if v: put(ws, f"{c}{r}", float(v.replace("₹", "").replace(",", "").replace("Cr", "").strip()), "in", CR0)
FR["SA mat"] = r; r += 1
put(ws, f"A{r}", "Standalone raw materials % of sales")
for c in cols: put(ws, f"{c}{r}", f"=IF({c}{FR['Standalone sales']}=0,\"\",{c}{FR['SA mat']}/{c}{FR['Standalone sales']})", "calc", PCT)
FR["SA rm%"] = r; r += 1
put(ws, f"A{r}", "Standalone EBITDA margin")
for c in cols: put(ws, f"{c}{r}", f"=IF({c}{FR['Standalone sales']}=0,\"\",{c}{FR['Standalone EBITDA']}/{c}{FR['Standalone sales']})", "calc", PCT)
FR["SA opm"] = r; r += 1
put(ws, f"A{r}", "Correlation: standalone raw-material % vs EBITDA margin, FY15–FY26", bold=True)
put(ws, f"{FCOL['FY26']}{r}", f"=CORREL(B{FR['SA rm%']}:{FCOL['FY26']}{FR['SA rm%']},B{FR['SA opm']}:{FCOL['FY26']}{FR['SA opm']})", "calc", '0.00')
FR["SA corr"] = r; r += 2
put(ws, f"A{r}", "Source: screener.in/company/PCBL/consolidated/ and /company/PCBL/ (standalone), fetched Dec 2026. Rounded to ₹1 Cr; exact annual-report figures are on 'AR Data'.", "note")
widths(ws, {"A": 46, **{c: 9 for c in cols}})
ws.freeze_panes = "B5"
from openpyxl.chart.series import SeriesLabel
ch = BarChart(); ch.type = "col"; ch.title = "Revenue and adjusted PAT (₹ Cr, consolidated)"
ch.add_data(Reference(ws, min_col=2, max_col=13, min_row=FR["Sales"]), from_rows=True, titles_from_data=False)
ch.add_data(Reference(ws, min_col=2, max_col=13, min_row=FR["AdjPAT"]), from_rows=True, titles_from_data=False)
ch.series[0].tx = SeriesLabel(v="Revenue"); ch.series[1].tx = SeriesLabel(v="Adjusted PAT")
ch.set_categories(Reference(ws, min_col=2, max_col=13, min_row=4))
ch.roundedCorners = False; ch.legend.position = "b"; ch.legend.overlay = False; ch.title.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False; ch.height = 7.5; ch.width = 16
ws.add_chart(ch, "P5")
lc = LineChart(); lc.title = "EBITDA margin (consolidated) vs standalone raw-material %"
lc.add_data(Reference(ws, min_col=2, max_col=13, min_row=FR["EBITDA margin"]), from_rows=True, titles_from_data=False)
lc.add_data(Reference(ws, min_col=2, max_col=13, min_row=FR["SA rm%"]), from_rows=True, titles_from_data=False)
lc.series[0].tx = SeriesLabel(v="EBITDA margin"); lc.series[1].tx = SeriesLabel(v="Raw materials % (standalone)")
lc.set_categories(Reference(ws, min_col=2, max_col=13, min_row=4))
lc.roundedCorners = False; lc.legend.position = "b"; lc.title.overlay = False
lc.x_axis.delete = False; lc.y_axis.delete = False; lc.y_axis.number_format = '0%'; lc.height = 7.5; lc.width = 16
ws.add_chart(lc, "P22")

# =====================================================================
# AR Data (exact figures from annual reports)
# =====================================================================
wa = ws_["AR Data"]
title(wa, "Annual-report figures (exact, ₹ crore unless stated)",
      "Blue = taken from PCBL's annual / integrated reports and Reg 23(9) filings. Black = formulas. Blank = not disclosed for that year.")
AY = ["FY22", "FY23", "FY24", "FY25", "FY26"]
ac = ["B", "C", "D", "E", "F"]
AC = dict(zip(AY, ac))
hdr(wa, 4, 1, ["₹ crore"] + AY + ["Source / note"])
A = {}
r = 5
def arow(lab, vals, fmt, src):
    global r
    put(wa, f"A{r}", lab)
    for c, v in zip(ac, vals):
        if v is not None: put(wa, f"{c}{r}", v, "in", fmt)
    put(wa, f"G{r}", src, "note"); A[lab] = r; r += 1
section(wa, r, "Segments and volumes (consolidated)", 7); r += 1
arow("Carbon black sales volume (tonnes)", [455389, 445184, 531849, 596262, 618956], '#,##0', "AR MD&A / highlights; FY24–FY26 include PCBL TN")
arow("Carbon black segment revenue", [4353.42, 5731.58, 6012.83, 6802.34, 6511.66], CR, "Segment note: total revenue from operations (FY22–FY23 standalone = group)")
arow("Power segment revenue (external)", [93.00, 142.31, 167.87, 182.10, 216.16], CR, "Segment note")
arow("Chemicals (Aquapharm) segment revenue", [None, None, 239.07, 1419.81, 1442.73], CR, "Segment note; FY24 = 2 months after 31 Jan 2024 acquisition")
arow("Carbon black segment EBIT", [None, None, 909.46, 1042.35, 721.05], CR, "Segment results before interest, tax, exceptional")
arow("Power segment EBIT", [None, None, 162.25, 185.94, 238.59], CR, "Segment results")
arow("Chemicals segment EBIT", [None, None, -8.15, 65.59, 17.43], CR, "Segment results")
arow("Consolidated revenue from operations", [4446.42, 5873.89, 6419.77, 8404.25, 8189.30], CR, "FY22–FY23 standalone (no material subsidiaries then)")
arow("Consolidated EBITDA (company figure)", [682.31, 774.84, None, 1384.00, 1082.00], CR, "AR highlights / Board's report; FY24 not stated as a clean figure")
arow("Aquapharm EBITDA (company figure)", [None, None, None, 194.00, 162.00], CR, "AR FY26 Aquapharm page")
arow("Finance cost (consolidated)", [None, None, 180.78, 460.91, 422.98], CR, "Segment reconciliation")
arow("Standalone PAT", [427.14, 444.09, 533.29, 451.00, 236.00], CR, "AR highlights FY22–FY24; FY25–FY26 Screener (rounded)")
r += 1
section(wa, r, "Related-party flows and governance (standalone unless stated)", 7); r += 1
arow("Licence fee to RPSG Resources (standalone)", [16.00, 18.40, 18.40, 26.50, 34.00], CR, "AR RPT note; FY26 = 25.5 + 8.5 (Reg 23(9) H1/H2)")
arow("Licence fee incl. subsidiaries (consolidated)", [16.00, 28.40, 28.40, 46.50, 45.00], CR, "AR consolidated RPT note; FY26 adds PCBL TN 5 + 6")
arow("Commission to non-executive directors", [17.47, 18.30, 22.50, 19.50, 11.50], CR, "AR RPT note; paid ≈50/50 to Sanjiv and Shashwat Goenka")
arow("KMP remuneration (MD, CFO, CS)", [17.71, 22.12, 26.34, 30.59, 29.48], CR, "AR RPT note")
arow("Sale of power to group companies", [77.65, 96.16, 148.09, 124.47, 120.08], CR, "AR RPT note (RPG Power Trading, CESC)")
arow("Group-company shares held (fair value)", [None, None, None, 505.43, 463.20], CR, "Note 4(a): CESC, RPSG Ventures, Spencer's, RPSG Resources, Ritushree, Solty, Spotboy, Woodlands")
arow("of which unlisted (Level 3)", [None, None, None, 210.09, 180.17], CR, "Note 28 fair-value hierarchy")
arow("Payments to statutory auditors", [0.83, 0.92, 1.81, 2.53, 2.00], CR, "Other expenses note")
r += 1
section(wa, r, "Aquapharm acquisition", 7); r += 1
arow("Purchase consideration", [None, None, 3851.00, None, None], CR, "AR FY24 business-combination note; EV ₹3,800 Cr")
arow("Aquapharm FY23 revenue (acquisition case)", [None, 2045.00, None, None, None], CR, "Acquisition investor presentation (Feb 2024)")
arow("Aquapharm FY23 EBITDA (acquisition case)", [None, 417.00, None, None, None], CR, "Acquisition investor presentation")
arow("Goodwill impairment (offset by DTL reversal of 554.20)", [None, None, None, 554.72, None], CR, "AR FY26 consolidated note on exceptional items")
r += 1
section(wa, r, "Raw material (standalone)", 7); r += 1
arow("Feedstock (CBFS) consumed (tonnes)", [None, None, None, 902170, 916107], '#,##0', "AR FY26 BRSR materials table")
arow("Standalone carbon black sales volume (tonnes)", [None, None, 482020, 492674, 496887], '#,##0', "Consolidated less PCBL TN (49,830 / 103,588 / 122,069)")
r += 1
section(wa, r, "Derived", 7); r += 1
def drv(lab, fm, fmt, cols_=ac, note=""):
    global r
    put(wa, f"A{r}", lab)
    for c in cols_: put(wa, f"{c}{r}", fm(c), "calc", fmt)
    if note: put(wa, f"G{r}", note, "note")
    A[lab] = r; r += 1
drv("Carbon black realisation (₹/kg)", lambda c: f"={c}{A['Carbon black segment revenue']}*10^7/({c}{A['Carbon black sales volume (tonnes)']}*1000)", '0.0')
drv("Carbon black + power EBITDA per tonne (₹)", lambda c: f"=({c}{A['Consolidated EBITDA (company figure)']}-{c}{A['Aquapharm EBITDA (company figure)']})*10^7/{c}{A['Carbon black sales volume (tonnes)']}", '#,##0', ["E", "F"], "Consolidated EBITDA less Aquapharm, per tonne sold; company quotes ≈₹19.9–20.9k for FY25")
drv("Aquapharm EBITDA margin", lambda c: f"={c}{A['Aquapharm EBITDA (company figure)']}/{c}{A['Chemicals (Aquapharm) segment revenue']}", PCT, ["E", "F"])
drv("Aquapharm segment EBIT / purchase price", lambda c: f"={c}{A['Chemicals segment EBIT']}/$D${A['Purchase consideration']}", PCT, ["E", "F"])
drv("Aquapharm revenue vs acquisition case", lambda c: f"={c}{A['Chemicals (Aquapharm) segment revenue']}/$C${A['Aquapharm FY23 revenue (acquisition case)']}-1", '+0%;-0%;0%', ["E", "F"])
drv("Aquapharm EBITDA vs acquisition case", lambda c: f"={c}{A['Aquapharm EBITDA (company figure)']}/$C${A['Aquapharm FY23 EBITDA (acquisition case)']}-1", '+0%;-0%;0%', ["E", "F"])
drv("Power share of segment EBIT", lambda c: f"={c}{A['Power segment EBIT']}/({c}{A['Carbon black segment EBIT']}+{c}{A['Power segment EBIT']}+{c}{A['Chemicals segment EBIT']})", PCT, ["D", "E", "F"])
drv("Feedstock per kg of carbon black (kg)", lambda c: f"={c}{A['Feedstock (CBFS) consumed (tonnes)']}/{c}{A['Standalone carbon black sales volume (tonnes)']}", '0.00', ["E", "F"], "FY07–FY11 was 1.79–1.85 (Product History)")
drv("Commission as % of standalone PAT", lambda c: f"={c}{A['Commission to non-executive directors']}/{c}{A['Standalone PAT']}", PCT)
drv("Licence fee as % of standalone PAT", lambda c: f"={c}{A['Licence fee to RPSG Resources (standalone)']}/{c}{A['Standalone PAT']}", PCT)
drv("Commission + KMP pay + licence fee, % of standalone PAT", lambda c: f"=({c}{A['Commission to non-executive directors']}+{c}{A['KMP remuneration (MD, CFO, CS)']}+{c}{A['Licence fee to RPSG Resources (standalone)']})/{c}{A['Standalone PAT']}", PCT, ac, "My governance measure, not a reported figure")
drv("KMP pay growth vs FY22", lambda c: f"={c}{A['KMP remuneration (MD, CFO, CS)']}/$B{A['KMP remuneration (MD, CFO, CS)']}", '0.0"x"')
widths(wa, {"A": 56, "B": 11, "C": 11, "D": 11, "E": 11, "F": 11, "G": 70})
wa.freeze_panes = "B5"

# =====================================================================
# Quarterly
# =====================================================================
wq = ws_["Quarterly"]
title(wq, "Quarterly results (Screener, consolidated, ₹ crore, rounded)", "Company's own Q2 FY27 consolidated EBITDA is ₹310 Cr (includes other income); Screener's operating profit is ₹294 Cr.")
QY = vt["quarters"]["hdr"]
qc = [CL(2 + i) for i in range(len(QY))]
hdr(wq, 4, 1, ["₹ crore"] + QY)
Q = {}
r = 5
for key, lab in [("Sales", "Sales"), ("Expenses", "Expenses"), ("Other Income", "Other income"), ("Interest", "Interest"), ("Depreciation", "Depreciation"),
                 ("Profit before tax", "Profit before tax"), ("Net Profit", "Net profit"), ("EPS in Rs", "EPS (₹)")]:
    put(wq, f"A{r}", lab)
    s = series(vt, "quarters", key)
    for y, c in zip(QY, qc): put(wq, f"{c}{r}", s.get(y), "in", '0.00' if "EPS" in lab else CR0)
    Q[lab] = r; r += 1
    if lab == "Expenses":
        put(wq, f"A{r}", "EBITDA", bold=True)
        for c in qc: put(wq, f"{c}{r}", f"={c}{Q['Sales']}-{c}{Q['Expenses']}", "calc", CR0)
        Q["EBITDA"] = r; r += 1
r += 1
put(wq, f"A{r}", "EBITDA margin")
for c in qc: put(wq, f"{c}{r}", f"=IF({c}{Q['Sales']}=0,\"\",{c}{Q['EBITDA']}/{c}{Q['Sales']})", "calc", PCT)
Q["OPM"] = r; r += 1
put(wq, f"A{r}", "Sales growth vs same quarter last year")
for i, c in enumerate(qc):
    if i >= 4: put(wq, f"{c}{r}", f"={c}{Q['Sales']}/{qc[i-4]}{Q['Sales']}-1", "calc", PCT)
Q["YoY"] = r; r += 2
section(wq, r, "First-half comparison", 14); r += 1
iJ25, iS25, iJ26, iS26 = QY.index("Jun 2025"), QY.index("Sep 2025"), QY.index("Jun 2026"), QY.index("Sep 2026")
put(wq, f"A{r}", "H1 FY26 sales"); put(wq, f"B{r}", f"={qc[iJ25]}{Q['Sales']}+{qc[iS25]}{Q['Sales']}", "calc", CR0); Q["H1a"] = r; r += 1
put(wq, f"A{r}", "H1 FY27 sales"); put(wq, f"B{r}", f"={qc[iJ26]}{Q['Sales']}+{qc[iS26]}{Q['Sales']}", "calc", CR0); Q["H1b"] = r; r += 1
put(wq, f"A{r}", "H1 FY27 sales growth", bold=True); put(wq, f"B{r}", f"=B{Q['H1b']}/B{Q['H1a']}-1", "calc", PCT); Q["H1g"] = r; r += 1
put(wq, f"A{r}", "H1 FY26 EBITDA"); put(wq, f"B{r}", f"={qc[iJ25]}{Q['EBITDA']}+{qc[iS25]}{Q['EBITDA']}", "calc", CR0); Q["H1ea"] = r; r += 1
put(wq, f"A{r}", "H1 FY27 EBITDA"); put(wq, f"B{r}", f"={qc[iJ26]}{Q['EBITDA']}+{qc[iS26]}{Q['EBITDA']}", "calc", CR0); Q["H1eb"] = r; r += 1
put(wq, f"A{r}", "H1 FY27 EBITDA growth", bold=True); put(wq, f"B{r}", f"=B{Q['H1eb']}/B{Q['H1ea']}-1", "calc", PCT); Q["H1eg"] = r; r += 1
put(wq, f"A{r}", "H1 FY27 net profit"); put(wq, f"B{r}", f"={qc[iJ26]}{Q['Net profit']}+{qc[iS26]}{Q['Net profit']}", "calc", CR0); Q["H1p"] = r; r += 1
put(wq, f"A{r}", "Q2 FY27 call: carbon black domestic 92,843 t, exports 41,337 t; Aquapharm 24,253 t, revenue ₹433 Cr, EBITDA ₹42 Cr; guidance 'double-digit growth in EBITDA per tonne over FY26'.", "note"); r += 2
section(wq, r, "Shareholding (%)", 14); r += 1
shp = vt["shareholding"]["quarterly-shp"]
SY = shp["hdr"]
hdr(wq, r, 1, ["Quarter"] + SY, fill=fill_sub, font=f_b); r += 1
for key in ["Promoters", "FIIs", "DIIs", "Public", "No. of Shareholders"]:
    put(wq, f"A{r}", key)
    s = dict(zip(SY, shp["rows"].get(key, [])))
    for y, c in zip(SY, [CL(2 + i) for i in range(len(SY))]):
        v = s.get(y)
        put(wq, f"{c}{r}", v / 100 if key != "No. of Shareholders" and v is not None else v, "in", PCT if key != "No. of Shareholders" else '#,##0')
    Q[key] = r; r += 1
put(wq, f"A{r}", "Promoter shares pledged: nil in every shareholding pattern checked (2016–2026). Promoter stake rose 51.41% → 53.38% on conversion of the 2024 warrants (₹280/share).", "note")
widths(wq, {"A": 36, **{c: 9.5 for c in qc}})
wq.freeze_panes = "B5"
lc = LineChart(); lc.title = "Quarterly EBITDA margin"
lc.add_data(Reference(wq, min_col=2, max_col=1 + len(QY), min_row=Q["OPM"]), from_rows=True, titles_from_data=False)
lc.series[0].tx = SeriesLabel(v="EBITDA margin")
lc.set_categories(Reference(wq, min_col=2, max_col=1 + len(QY), min_row=4))
lc.roundedCorners = False; lc.legend = None; lc.title.overlay = False
lc.x_axis.delete = False; lc.y_axis.delete = False; lc.y_axis.number_format = '0%'; lc.height = 7; lc.width = 18
wq.add_chart(lc, f"A{r + 2}")

# =====================================================================
# Peers
# =====================================================================
wp = ws_["Peers"]
title(wp, "Peer comparison (Screener, consolidated, latest 12 months, ₹ crore)",
      "Only Himadri is a listed carbon black peer. The others sell to the same tyre customers or (Ion Exchange, Chembond) are the nearest listed water-treatment chemicals businesses to Aquapharm.")
hdr(wp, 4, 1, ["Company", "What they make", "Sales TTM", "EBITDA TTM", "PAT TTM", "Gross margin (latest FY)", "EBITDA margin",
               "Net margin", "ROCE", "ROE", "Receivable days FY26", "Market cap", "P/E", "Market cap / EBITDA",
               "EBITDA margin FY21", "EBITDA margin change FY21→TTM"])
BIZ = {"PCBL": "Carbon black, power, phosphonates (Aquapharm)", "HSCL": "Carbon black, coal-tar pitch, battery materials",
       "RAIN": "Calcined petcoke, coal-tar pitch, advanced carbon", "NOCIL": "Rubber chemicals (tyre customers)",
       "OCCLLTD": "Insoluble sulphur (tyre customers)", "JGCHEM": "Zinc oxide (tyre customers)",
       "IONEXCHANG": "Water-treatment resins, chemicals, plants", "CHEMBONDCH": "Water-treatment and specialty chemicals"}
def pct(s):
    try: return float(str(s).replace("%", "").replace(",", "").replace("₹", "").replace("Cr.", "").strip()) / 100
    except: return None
def crn(s):
    try: return float(str(s).replace(",", "").replace("₹", "").replace("Cr.", "").strip())
    except: return None
P = {}
r = 5
order = ["PCBL", "HSCL", "RAIN", "NOCIL", "OCCLLTD", "JGCHEM", "IONEXCHANG", "CHEMBONDCH"]
for code in order:
    d = peers[code]
    sal = series(d, "profit-loss", "Sales"); op = series(d, "profit-loss", "Operating Profit"); npf = series(d, "profit-loss", "Net Profit")
    opm = series(d, "profit-loss", "OPM %")
    h = d["profit-loss"]["hdr"]; L = "TTM" if "TTM" in h else h[-1]; lastFY = [y for y in h if y != "TTM"][-1]
    tt_ = ((d["sched"].get("profit-loss") or {}).get("Material Cost %") or {}).get("tooltips", {})
    gm = (1 - crn(tt_[lastFY].replace("Cr", "")) / sal[lastFY]) if tt_.get(lastFY) and sal.get(lastFY) else None
    dd = (d["ratios"]["rows"].get("Debtor Days") or [None])[-1]
    name = d["name"].replace(" Ltd", "")
    put(wp, f"A{r}", name, bold=(code == "PCBL")); put(wp, f"B{r}", BIZ[code])
    put(wp, f"C{r}", sal.get(L), "in", CR0); put(wp, f"D{r}", op.get(L), "in", CR0); put(wp, f"E{r}", npf.get(L), "in", CR0)
    put(wp, f"F{r}", gm, "in", PCT)
    put(wp, f"G{r}", f"=IF(C{r}=0,\"\",D{r}/C{r})", "calc", PCT)
    put(wp, f"H{r}", f"=IF(C{r}=0,\"\",E{r}/C{r})", "calc", PCT)
    put(wp, f"I{r}", pct(d["top"].get("ROCE")), "in", PCT); put(wp, f"J{r}", pct(d["top"].get("ROE")), "in", PCT)
    put(wp, f"K{r}", dd, "in", DAYS)
    put(wp, f"L{r}", crn(d["top"].get("Market Cap")), "in", CR0)
    put(wp, f"M{r}", f"=IF(OR(L{r}=\"\",E{r}<=0),\"n.m.\",L{r}/E{r})", "calc", MULT)
    put(wp, f"N{r}", f"=IF(OR(L{r}=\"\",D{r}<=0),\"n.m.\",L{r}/D{r})", "calc", MULT)
    o21 = opm.get("Mar 2021") or opm.get("Dec 2020")
    if o21 is not None: put(wp, f"O{r}", o21 / 100, "in", PCT)
    if o21 is not None: put(wp, f"P{r}", f"=G{r}-O{r}", "calc", '+0.0%;-0.0%;0.0%')
    P[code] = r; r += 1
first_peer, last_peer = P["HSCL"], P["CHEMBONDCH"]
put(wp, f"A{r}", "Peer median (excl. PCBL)", bold=True)
for c in "FGHIJKMN":
    put(wp, f"{c}{r}", f"=MEDIAN({c}{first_peer}:{c}{last_peer})", "calc", MULT if c in "MN" else (DAYS if c == "K" else PCT))
P["median"] = r; r += 1
put(wp, f"A{r}", "PCBL minus peer median", bold=True)
for c in "FGHIJ":
    put(wp, f"{c}{r}", f"={c}{P['PCBL']}-{c}{P['median']}", "calc", '+0.0%;-0.0%;0.0%')
put(wp, f"K{r}", f"=K{P['PCBL']}-K{P['median']}", "calc", '+0;-0;0')
for c in "MN":
    put(wp, f"{c}{r}", f"={c}{P['PCBL']}/{c}{P['median']}-1", "calc", '+0%;-0%;0%')
P["diff"] = r; r += 1
put(wp, f"A{r}", "PCBL vs Himadri (the only listed carbon black peer)", bold=True)
for c in "GHIJ": put(wp, f"{c}{r}", f"={c}{P['PCBL']}-{c}{P['HSCL']}", "calc", '+0.0%;-0.0%;0.0%')
put(wp, f"N{r}", f"=N{P['PCBL']}/N{P['HSCL']}-1", "calc", '+0%;-0%;0%')
P["vsH"] = r; r += 1
put(wp, f"A{r}", "PCBL rank on EBITDA margin (1 = highest)", bold=True)
put(wp, f"G{r}", f"=RANK(G{P['PCBL']},G{P['PCBL']}:G{last_peer})", "calc", '0')
P["rank"] = r; r += 2
section(wp, r, "Unlisted Indian and global competitors (not in the formulas; verification level shown)", 16); r += 1
for name, biz, txt, src in [
    ("Birla Carbon (Aditya Birla)", "Carbon black; Indian plant at Gummidipoondi", "Global #1–2 by some estimates (≈17% share, GMI). India capacity not verified.", "birlacarbon.com; gminsights.com"),
    ("Epsilon Carbon", "Carbon black, Karnataka", "Company claims 215 kt (2025), plan for 600 kt — company claim only", "epsiloncarbon.com; european-rubber-journal.com"),
    ("BKT Carbon (Balkrishna Industries)", "Captive carbon black", "Expanding by 92 kt to ≈360 kt (press)", "european-rubber-journal.com"),
    ("Continental Carbon India", "Carbon black, Ghaziabad", "Directory listing only; capacity not found", "mordorintelligence.com"),
    ("Cabot, Orion, Tokai, CSRC, Jiangxi Black Cat", "Global carbon black leaders", "Top 5 ≈46% of world market (GMI); rankings inconsistent across sources", "gminsights.com; indexbox.io"),
    ("Italmatch, Shandong Taihe, Zschimmer & Schwarz, Lanxess, Nouryon", "Global phosphonates (Aquapharm's line)", "Market-research directories only; Chinese producers set the price floor", "gminsights.com; marketresearch.com")]:
    put(wp, f"A{r}", name, bold=True); put(wp, f"B{r}", biz); put(wp, f"C{r}", txt)
    put(wp, f"L{r}", src, "note"); r += 1
r += 1
put(wp, f"A{r}", "Source: screener.in (consolidated), fetched Dec 2026. Gross margin = 1 − material cost / sales (latest FY). OCCL has no market data on Screener after its restructuring.", "note")
widths(wp, {"A": 34, "B": 34, **{CL(i): 11 for i in range(3, 17)}})
wp.freeze_panes = "C5"
for rr in range(5, P["median"]):
    wp[f"B{rr}"].alignment = wrap

# =====================================================================
# Inputs
# =====================================================================
wi = ws_["Inputs"]
title(wi, "Inputs and assumptions — change the yellow cells",
      "Blue = hardcoded input. Green = linked from another sheet. Every valuation and score recalculates from here.")
I = {}
hdr(wi, 4, 1, ["Market data and base year (FY26)", "Value", "Unit", "Source / note"])
r = 5
arf = lambda key, c="F": f"={ref('AR Data', c + str(A[key]))}"
for key, lab, val, fmt, unit, note, kind, keyc in [
    ("price", "Current share price", 270, RS, "₹", "Screener, Dec 2026. Update before every decision.", "in", True),
    ("shares", "Shares outstanding", 39.3463, '0.0000', "crore", "39,34,62,604 shares after 1.6 crore warrant conversion (65th AGM voting results)", "in", False),
    ("mcap", "Market cap", None, CR0, "₹ Cr", "Price × shares", "calc", False),
    ("netdebt", "Net debt, 31 Mar 2026 (consolidated)", 4537, CR0, "₹ Cr", "AR FY26 Board's report: 'net borrowings reduced by ₹454 Cr to ₹4,537 Cr'", "in", False),
    ("inv", "Group-company shares held (fair value)", arf("Group-company shares held (fair value)"), CR0, "₹ Cr", "AR Data: CESC, RPSG Ventures, Spencer's + unlisted group companies", "link", False),
    ("invhc", "Haircut on group-company shares", 0.5, PCT, "%", "Illiquid, promoter-controlled; may never be sold. 50% = count half.", "in", True),
    ("vol0", "Carbon black sales volume FY26", arf("Carbon black sales volume (tonnes)"), '#,##0', "tonnes", "AR Data", "link", False),
    ("ebt0", "Carbon black + power EBITDA per tonne FY26", arf("Carbon black + power EBITDA per tonne (₹)"), '#,##0', "₹/t", "AR Data (consolidated EBITDA less Aquapharm)", "link", False),
    ("real0", "Carbon black realisation FY26", arf("Carbon black realisation (₹/kg)"), '0.0', "₹/kg", "AR Data", "link", False),
    ("pow0", "Power external revenue FY26", arf("Power segment revenue (external)"), CR, "₹ Cr", "AR Data", "link", False),
    ("chem0", "Aquapharm revenue FY26", arf("Chemicals (Aquapharm) segment revenue"), CR, "₹ Cr", "AR Data", "link", False),
    ("chemm0", "Aquapharm EBITDA margin FY26", arf("Aquapharm EBITDA margin"), PCT, "%", "AR Data", "link", False),
    ("da0", "Depreciation FY26", f"={ref('Financials', FCOL['FY26'] + str(FR['Depreciation']))}", CR0, "₹ Cr", "Financials", "link", False),
    ("pat_ttm", "PAT, latest 12 months", f"={ref('Financials', FCOL['TTM'] + str(FR['AdjPAT']))}", CR, "₹ Cr", "Financials (Screener TTM)", "link", False),
    ("ebitda_ttm", "EBITDA, latest 12 months", f"={ref('Financials', FCOL['TTM'] + str(FR['EBITDA']))}", CR, "₹ Cr", "Financials (Screener TTM)", "link", False),
    ("tax", "Tax rate", 0.2517, PCT, "%", "Section 115BAA rate incl. surcharge and cess", "in", False),
    ("govdisc", "Governance discount on intrinsic value", 0.20, PCT, "%", "Your haircut for the red flags (commission, licence fee, group investments, votes overridden). Lower it as questions are answered.", "in", True),
    ("mos", "Margin of safety required", 0.25, PCT, "%", "Buy-below price = probability-weighted value × (1 − this)", "in", True),
    ("dcfw", "Weight on DCF (rest on exit P/E method)", 0.5, PCT, "%", "", "in", True),
]:
    put(wi, f"A{r}", lab); I[key] = f"B{r}"
    if key == "mcap": val = f"=B{r-2}*B{r-1}"
    put(wi, f"B{r}", val, kind, fmt, key=keyc); put(wi, f"C{r}", unit); put(wi, f"D{r}", note, "note")
    r += 1
r += 1
hdr(wi, r, 1, ["Scenario assumptions", "Bear", "Base", "Bull", "What it means"]); r += 1
SC = {"Bear": "B", "Base": "C", "Bull": "D"}
S = {}
srows = [
    ("v1", "Carbon black volume growth FY27", (0.03, 0.08, 0.10), PCT, "H1 FY27 volumes up ≈ high single digit; capacity 880 kt vs 619 kt sold"),
    ("v2", "Carbon black volume growth FY28", (0.03, 0.08, 0.10), PCT, "Target 1 MTPA capacity by FY28"),
    ("v3", "Carbon black volume growth FY29", (0.03, 0.07, 0.08), PCT, ""),
    ("v4", "Carbon black volume growth FY30", (0.03, 0.06, 0.07), PCT, ""),
    ("v5", "Carbon black volume growth FY31", (0.03, 0.05, 0.06), PCT, ""),
    ("ebt", "Carbon black + power EBITDA per tonne (₹, reached by FY29)", (13000, 17500, 21000), '#,##0', "FY24 ≈20,000; FY26 ≈14,900; Q3 FY26 13,800; old guidance 25,000. Spread follows industry utilisation."),
    ("realg", "Carbon black realisation growth per year", (0.0, 0.02, 0.03), PCT, "Only drives revenue (working capital); feedstock is passed through"),
    ("chemg", "Aquapharm revenue growth per year", (0.0, 0.08, 0.15), PCT, "Management says 20–30%; FY24–FY26 actual ≈ flat"),
    ("chemm", "Aquapharm EBITDA margin (reached by FY29)", (0.09, 0.13, 0.18), PCT, "FY26 11.2%; acquisition case 20%"),
    ("dapct", "Depreciation, % of revenue", (0.046, 0.046, 0.046), PCT, "FY26 ₹373 Cr ≈ 4.6% of revenue"),
    ("capex", "Capex per year (₹ Cr)", (600, 750, 850), CR0, "FY26 ₹727 Cr; FY23–FY26 average ≈ ₹733 Cr (Screener)"),
    ("nwc", "Working capital, % of each extra ₹ of revenue", (0.15, 0.12, 0.10), PCT, "FY26 released ₹447 Cr of working capital; unlikely to repeat"),
    ("rate", "Interest rate on net debt", (0.09, 0.085, 0.08), PCT, "FY26 finance cost ₹423 Cr on ≈₹4,760 Cr average net debt ≈ 8.9%"),
    ("repay", "Maximum net debt repaid per year from surplus cash (₹ Cr)", (0, 300, 500), CR0, "Deficits are borrowed; surplus repays debt up to this amount, the rest is free cash flow to equity"),
    ("ke", "Cost of equity (discount rate)", (0.14, 0.13, 0.125), PCT, "Mid-cap cyclical, leveraged: risk-free ~6.5% + equity premium + leverage/cyclical premium"),
    ("tg", "Terminal growth after FY31", (0.04, 0.05, 0.055), PCT, "Must stay below cost of equity"),
    ("pe", "Exit P/E on FY31 PAT", (12, 18, 24), MULT, "Himadri ≈35x, PCBL's own long-run range ≈10–25x"),
    ("prob", "Probability of scenario", (0.30, 0.50, 0.20), PCT, "Must add to 100%"),
]
for key, lab, vals, fmt, note in srows:
    put(wi, f"A{r}", lab)
    for (nm, c), v in zip(SC.items(), vals): put(wi, f"{c}{r}", v, "in", fmt, key=True)
    put(wi, f"E{r}", note, "note"); S[key] = r; r += 1
put(wi, f"A{r}", "Check: probabilities add to 100%", bold=True)
put(wi, f"B{r}", f"=IF(ABS(SUM(B{S['prob']}:D{S['prob']})-1)<0.0001,\"OK\",\"Fix: probabilities add to \"&TEXT(SUM(B{S['prob']}:D{S['prob']}),\"0%\"))", "calc")
I["probcheck"] = f"B{r}"; r += 2
hdr(wi, r, 1, ["Decision thresholds", "Value", "", "Meaning"]); r += 1
for key, lab, v, note in [("t_inv", "Score needed to invest (full position)", 3.75, "Out of 5, from the Scorecard"),
                          ("t_start", "Score needed for a starter position", 3.25, ""),
                          ("t_watch", "Score needed to stay on the watchlist", 2.75, "Below this: avoid")]:
    put(wi, f"A{r}", lab); put(wi, f"B{r}", v, "in", '0.00', key=True); put(wi, f"D{r}", note, "note"); I[key] = f"B{r}"; r += 1
widths(wi, {"A": 56, "B": 12, "C": 12, "D": 12, "E": 80})
def IN(k): return ref("Inputs", I[k])
def SCN(k, sc): return ref("Inputs", f"{SC[sc]}{S[k]}")

# =====================================================================
# Valuation
# =====================================================================
wv = ws_["Valuation"]
title(wv, "Valuation: segment build, 5-year FCFE DCF and exit P/E, three scenarios (₹ crore unless stated)",
      "EBITDA = carbon black tonnes × EBITDA per tonne (incl. power and corporate costs) + Aquapharm revenue × margin. Debt is in the cash flows (interest and repayment), so no net debt is deducted at the end.")
YC = ["B", "C", "D", "E", "F", "G"]  # FY26A, FY27..FY31
V = {}
r = 4
for sc in ["Bear", "Base", "Bull"]:
    section(wv, r, f"{sc} case", 8); r += 1
    hdr(wv, r, 1, ["", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"], fill=fill_sub, font=f_b); r += 1
    rows = {}
    def line(key, lab, f0, fn, fmt, kind0="link", bold=False):
        global r
        rows[key] = r
        put(wv, f"A{r}", lab, bold=bold)
        if f0 is not None: put(wv, f"B{r}", f0, kind0, fmt)
        for i, c in enumerate(YC[1:], 1):
            v = fn(i, c)
            if v is not None: put(wv, f"{c}{r}", v, "calc" if "Inputs" not in v else "link", fmt)
        rows[key] = r; r += 1
    line("k", "Year number", 0, lambda i, c: f"={i}", '0', "calc")
    line("vg", "Carbon black volume growth", None, lambda i, c: f"={SCN('v' + str(i), sc)}", PCT)
    line("vol", "Carbon black volume (tonnes)", f"={IN('vol0')}", lambda i, c: f"={YC[i-1]}{rows['vol']}*(1+{c}{rows['vg']})", '#,##0')
    line("ebt", "EBITDA per tonne (glides to target by FY29, ₹)", f"={IN('ebt0')}", lambda i, c: f"=$B{rows['ebt']}+({SCN('ebt', sc)}-$B{rows['ebt']})*MIN(1,{c}{rows['k']}/3)", '#,##0')
    line("cbe", "Carbon black + power EBITDA", f"=B{rows['vol']}*B{rows['ebt']}/10^7", lambda i, c: f"={c}{rows['vol']}*{c}{rows['ebt']}/10^7", CR, "calc")
    line("chr", "Aquapharm revenue", f"={IN('chem0')}", lambda i, c: f"={YC[i-1]}{rows['chr']}*(1+{SCN('chemg', sc)})", CR)
    line("chm", "Aquapharm EBITDA margin (glides to target by FY29)", f"={IN('chemm0')}", lambda i, c: f"=$B{rows['chm']}+({SCN('chemm', sc)}-$B{rows['chm']})*MIN(1,{c}{rows['k']}/3)", PCT)
    line("che", "Aquapharm EBITDA", f"=B{rows['chr']}*B{rows['chm']}", lambda i, c: f"={c}{rows['chr']}*{c}{rows['chm']}", CR, "calc")
    line("ebitda", "Total EBITDA", f"=B{rows['cbe']}+B{rows['che']}", lambda i, c: f"={c}{rows['cbe']}+{c}{rows['che']}", CR, "calc", True)
    line("real", "Carbon black realisation (₹/kg)", f"={IN('real0')}", lambda i, c: f"={YC[i-1]}{rows['real']}*(1+{SCN('realg', sc)})", '0.0')
    line("rev", "Revenue (carbon black + power + Aquapharm)", f"=B{rows['vol']}*B{rows['real']}*1000/10^7+{IN('pow0')}+B{rows['chr']}",
         lambda i, c: f"={c}{rows['vol']}*{c}{rows['real']}*1000/10^7+{IN('pow0')}*{c}{rows['vol']}/$B{rows['vol']}+{c}{rows['chr']}", CR, "calc")
    line("margin", "EBITDA margin", f"=B{rows['ebitda']}/B{rows['rev']}", lambda i, c: f"={c}{rows['ebitda']}/{c}{rows['rev']}", PCT, "calc")
    line("da", "Depreciation", f"={IN('da0')}", lambda i, c: f"={c}{rows['rev']}*{SCN('dapct', sc)}", CR)
    line("debt", "Net debt, opening", None, lambda i, c: f"={IN('netdebt')}" if i == 1 else f"={YC[i-1]}{r}-{YC[i-1]}{r+1}", CR)  # r = this row, r+1 = repayment row
    line("rep", "Net debt repaid (negative = new borrowing to fund a deficit)", None, lambda i, c: f"=IF({c}{r+8}<0,{c}{r+8},MIN({SCN('repay', sc)},{c}{r+8},{c}{rows['debt']}))", CR)  # r+8 = FCFE before repayment row
    line("int", "Interest (on opening net debt)", None, lambda i, c: f"={c}{rows['debt']}*{SCN('rate', sc)}", CR)
    line("pbt", "Profit before tax", None, lambda i, c: f"={c}{rows['ebitda']}-{c}{rows['da']}-{c}{rows['int']}", CR)
    line("tax", "Tax", None, lambda i, c: f"=MAX(0,{c}{rows['pbt']})*{IN('tax')}", CR)
    line("pat", "PAT", None, lambda i, c: f"={c}{rows['pbt']}-{c}{rows['tax']}", CR, "calc", True)
    line("eps", "EPS (₹)", None, lambda i, c: f"={c}{rows['pat']}/{IN('shares')}", '0.00')
    line("capex", "Capex", None, lambda i, c: f"={SCN('capex', sc)}", CR)
    line("nwc", "Increase in working capital", None, lambda i, c: f"=({c}{rows['rev']}-{YC[i-1]}{rows['rev']})*{SCN('nwc', sc)}", CR)
    line("fcfu", "Free cash flow to equity before debt repayment", None, lambda i, c: f"={c}{rows['pat']}+{c}{rows['da']}-{c}{rows['capex']}-{c}{rows['nwc']}", CR)
    line("fcfe", "Free cash flow to equity (after repayment)", None, lambda i, c: f"={c}{rows['fcfu']}-{c}{rows['rep']}", CR, "calc", True)
    line("df", "Discount factor", None, lambda i, c: f"=1/(1+{SCN('ke', sc)})^{c}{rows['k']}", '0.000')
    line("pv", "Present value of FCFE", None, lambda i, c: f"={c}{rows['fcfe']}*{c}{rows['df']}", CR)
    r += 1
    put(wv, f"A{r}", "Sum of PV of FCFE, FY27–FY31"); put(wv, f"B{r}", f"=SUM(C{rows['pv']}:G{rows['pv']})", "calc", CR); rows["sumpv"] = r; r += 1
    put(wv, f"A{r}", "Terminal value at FY31 (Gordon, on FCFE before repayment)")
    put(wv, f"B{r}", f"=G{rows['fcfu']}*(1+{SCN('tg', sc)})/({SCN('ke', sc)}-{SCN('tg', sc)})", "calc", CR); rows["tv"] = r; r += 1
    put(wv, f"A{r}", "PV of terminal value"); put(wv, f"B{r}", f"=B{rows['tv']}*G{rows['df']}", "calc", CR); rows["pvtv"] = r; r += 1
    put(wv, f"A{r}", "Group-company shares after haircut"); put(wv, f"B{r}", f"={IN('inv')}*(1-{IN('invhc')})", "link", CR); rows["cash"] = r; r += 1
    put(wv, f"A{r}", "DCF equity value"); put(wv, f"B{r}", f"=MAX(0,B{rows['sumpv']}+B{rows['pvtv']}+B{rows['cash']})", "calc", CR, note="Floored at zero: shareholders cannot lose more than their equity"); rows["dcfeq"] = r; r += 1
    put(wv, f"A{r}", "DCF value per share (₹)", bold=True); put(wv, f"B{r}", f"=B{rows['dcfeq']}/{IN('shares')}", "calc", RS); rows["dcfps"] = r; r += 1
    put(wv, f"A{r}", "Exit P/E method: FY31 PAT × exit P/E, discounted, + group shares")
    put(wv, f"B{r}", f"=G{rows['pat']}*{SCN('pe', sc)}*G{rows['df']}+B{rows['cash']}", "calc", CR); rows["exiteq"] = r; r += 1
    put(wv, f"A{r}", "Exit P/E value per share (₹)", bold=True); put(wv, f"B{r}", f"=B{rows['exiteq']}/{IN('shares')}", "calc", RS); rows["exitps"] = r; r += 1
    put(wv, f"A{r}", "Blended value per share (₹)"); put(wv, f"B{r}", f"={IN('dcfw')}*B{rows['dcfps']}+(1-{IN('dcfw')})*B{rows['exitps']}", "calc", RS); rows["blend"] = r; r += 1
    put(wv, f"A{r}", "After governance discount (₹)", bold=True)
    c = put(wv, f"B{r}", f"=B{rows['blend']}*(1-{IN('govdisc')})", "calc", RS); c.fill = fill_out; rows["final"] = r; r += 1
    put(wv, f"A{r}", "Upside / (downside) vs current price"); put(wv, f"B{r}", f"=B{rows['final']}/{IN('price')}-1", "calc", '+0%;-0%;0%'); rows["up"] = r; r += 1
    put(wv, f"A{r}", "Implied P/E on FY27E PAT at current price"); put(wv, f"B{r}", f"=IF(C{rows['pat']}<=0,\"n.m.\",{IN('mcap')}/C{rows['pat']})", "calc", MULT); rows["pe27"] = r; r += 2
    V[sc] = rows

section(wv, r, "Scenario summary", 8); r += 1
hdr(wv, r, 1, ["", "Bear", "Base", "Bull", "Probability-weighted"], fill=fill_sub, font=f_b); r += 1
VS = {}
for key, lab, fmt in [("final", "Value per share after governance discount (₹)", RS), ("dcfps", "DCF value per share (₹)", RS),
                      ("exitps", "Exit P/E value per share (₹)", RS), ("up", "Upside vs price", '+0%;-0%;0%')]:
    put(wv, f"A{r}", lab)
    for sc, c in zip(["Bear", "Base", "Bull"], "BCD"): put(wv, f"{c}{r}", f"=B{V[sc][key]}", "calc", fmt)
    if key in ("final", "dcfps", "exitps"):
        put(wv, f"E{r}", f"=SUMPRODUCT(B{r}:D{r},{ref('Inputs', 'B' + str(S['prob']))}:{ref('Inputs', 'D' + str(S['prob']))})", "calc", fmt)
    VS[key] = r; r += 1
put(wv, f"A{r}", "FY31 PAT (₹ Cr)")
for sc, c in zip(["Bear", "Base", "Bull"], "BCD"): put(wv, f"{c}{r}", f"=G{V[sc]['pat']}", "calc", CR)
VS["pat31"] = r; r += 1
put(wv, f"A{r}", "FY31 net debt after repayment (₹ Cr)")
for sc, c in zip(["Bear", "Base", "Bull"], "BCD"): put(wv, f"{c}{r}", f"=G{V[sc]['debt']}-G{V[sc]['rep']}", "calc", CR)
VS["debt31"] = r; r += 1
put(wv, f"A{r}", "Probability-weighted value per share (₹)", bold=True)
c = put(wv, f"E{r}", f"=E{VS['final']}", "calc", RS); c.fill = fill_out; VS["pw"] = r; r += 1
put(wv, f"A{r}", "Buy-below price after margin of safety (₹)", bold=True)
c = put(wv, f"E{r}", f"=E{VS['pw']}*(1-{IN('mos')})", "calc", RS); c.fill = fill_out; VS["buy"] = r; r += 1
put(wv, f"A{r}", "Upside / (downside) of probability-weighted value vs price", bold=True)
put(wv, f"E{r}", f"=E{VS['pw']}/{IN('price')}-1", "calc", '+0%;-0%;0%'); VS["pwup"] = r; r += 1
put(wv, f"A{r}", "Current P/E on latest-12-month PAT"); put(wv, f"E{r}", f"={IN('mcap')}/{IN('pat_ttm')}", "calc", MULT); VS["pe_ttm"] = r; r += 1
put(wv, f"A{r}", "Current market cap / latest-12-month EBITDA"); put(wv, f"E{r}", f"={IN('mcap')}/{IN('ebitda_ttm')}", "calc", MULT); VS["ev_ttm"] = r; r += 1
put(wv, f"A{r}", "Current EV / latest-12-month EBITDA"); put(wv, f"E{r}", f"=({IN('mcap')}+{IN('netdebt')})/{IN('ebitda_ttm')}", "calc", MULT); VS["evx_ttm"] = r; r += 2

section(wv, r, "Sensitivity (base-case volume and Aquapharm path, exit P/E method, after governance discount, ₹ per share)", 8); r += 1
put(wv, f"A{r}", "Carbon black EBITDA per tonne in FY31 ↓  /  Exit P/E →", bold=True)
pes = [10, 14, 18, 22, 26, 30]
for j, pe in enumerate(pes): put(wv, f"{CL(2 + j)}{r}", pe, "in", MULT)
peh = r; r += 1
VS["sens_top"] = r
B_ = V["Base"]
for e in [11000, 13000, 15000, 17500, 20000, 23000]:
    put(wv, f"A{r}", e, "in", '#,##0')
    for j in range(len(pes)):
        cc = CL(2 + j)
        pat = (f"(($G${B_['vol']}*$A{r}/10^7+$G${B_['che']}-$G${B_['da']}-$G${B_['int']})*(1-{IN('tax')}))")
        f = f"=({pat}*{cc}${peh}*$G${B_['df']}+{IN('inv')}*(1-{IN('invhc')}))/{IN('shares')}*(1-{IN('govdisc')})"
        put(wv, f"{cc}{r}", f, "calc", RS)
    r += 1
put(wv, f"A{r}", "Green = at or above today's price. Read across to see which EBITDA per tonne and multiple the market is paying for.", "note")
sens_range = f"B{VS['sens_top']}:G{r-1}"
wv.conditional_formatting.add(sens_range, CellIsRule(operator="greaterThanOrEqual", formula=[IN("price")], fill=PatternFill("solid", fgColor="C6EFCE")))
wv.conditional_formatting.add(sens_range, CellIsRule(operator="lessThan", formula=[IN("price")], fill=PatternFill("solid", fgColor="FCE4D6")))
r += 2
put(wv, f"A{r}", "Check: FY26A total EBITDA in the model vs company figure (AR Data)", bold=True)
put(wv, f"B{r}", f"=B{V['Base']['ebitda']}", "calc", CR); put(wv, f"C{r}", f"={ref('AR Data', 'F' + str(A['Consolidated EBITDA (company figure)']))}", "link", CR)
put(wv, f"D{r}", f"=IF(ABS(B{r}-C{r})<5,\"OK\",\"Check base year\")", "calc"); VS["chk"] = r
widths(wv, {"A": 58, **{c: 12 for c in "BCDEFG"}})

# =====================================================================
# Red Flags
# =====================================================================
wr = ws_["Red Flags"]
title(wr, "Red-flag register", "Edit severity, likelihood and status as you learn more. Risk points = severity × likelihood, and drop to 0 once resolved. A confirmed kill-switch flag forces an AVOID on the Decision sheet.")
hdr(wr, 4, 1, ["ID", "Category", "Issue", "Evidence", "Severity (1–5)", "Likelihood it is a real problem", "Status",
               "Kill switch? (Y/N)", "Risk points", "Max points", "Linked questions", "Your notes"])
FLAGS = [
    ("RF1", "Promoter pay", "Non-executive Chairman Sanjiv Goenka and his son Shashwat each take ≈₹9.3 Cr a year in commission; total commission 3–6% of standalone PAT since FY20; son paid the same as father since FY21",
     "AR FY26 p.134 (commission ₹9.30 Cr each); AR RPT notes FY19–FY26; Rule 5(1) pay ratios", 3, 0.9, "N", "Q3"),
    ("RF2", "Related party", "Licence fee to group company RPSG Resources up from ₹0.28 Cr (FY20) to ₹34 Cr standalone / ₹45 Cr group (FY26), never put to a shareholder vote (AOC-2 'not applicable'); PCBL also owns ₹37.8 Cr of RPSG Resources shares",
     "AR RPT notes FY20–FY26; Reg 23(9) H1/H2 FY26; AR FY26 note 4(a)", 4, 0.7, "N", "Q1, Q2"),
    ("RF3", "Capital allocation", "≈₹464 Cr held in promoter-group company shares (CESC ₹253 Cr, RPSG Ventures, Spencer's, plus ₹180 Cr unlisted: Spotboy, Ritushree, Solty, RPSG Resources, Woodlands)",
     "AR FY26 note 4(a) and note 28", 3, 0.8, "N", "Q4"),
    ("RF4", "Related party", "History of using PCBL's balance sheet for group purposes: GDPL subsidiary holding group shares (2010–17), 2% preference shares of parent Rainbow (₹47.75 Cr, to FY20), Lebnitze swap (₹13.56 Cr loss, redeemed at ₹7.04 Cr vs ₹12.41 Cr carrying), Devise stake sold to an unnamed related party (FY26)",
     "AR FY11–FY21 RPT and investment notes; AR FY21 other equity; AR FY26 note 4(a)", 3, 0.6, "Y", "Q5, Q6"),
    ("RF5", "Minority rights", "Promoter block carries resolutions public institutions oppose: Jan 2024 Sec 185 loans (65% of institutions against), Sec 186 limits (54% against), 2019 Chairman's medical expenses (44% against), 2021 Preeti Goenka (32%), 2025 MD appointment (29%)",
     "Reg 44(3) voting results / scrutinizer reports 2019, 2021, 2024, 2025", 3, 0.8, "N", "Q8, Q9"),
    ("RF6", "Capital allocation", "Aquapharm bought for ₹3,851 Cr at 9.1x peak FY23 EBITDA; FY26 revenue −29% and EBITDA −61% vs acquisition case; segment EBIT ₹17 Cr (≈0.5% on price); ₹555 Cr goodwill written down (offset by tax reversal)",
     "Acquisition deck Feb 2024; AR FY25–FY26 segment notes; AR FY26 Aquapharm page", 4, 0.8, "N", "Q7"),
    ("RF7", "Business risk", "Carbon black EBITDA per tonne fell from ≈₹20k (FY24–FY25) to ≈₹13.8k (Q3 FY26) against ₹25k guidance; industry capacity additions (BKT, Epsilon, Birla, PCBL itself) threaten spreads",
     "Concall transcripts Q1 FY25–Q2 FY27; Peers sheet", 4, 0.6, "N", "Q10"),
    ("RF8", "Leverage", "Net debt ₹4,537 Cr (≈4x FY26 EBITDA); FY26 interest ₹423 Cr took 39% of EBITDA; PAT fell to ₹198 Cr",
     "AR FY26 Board's report; Screener", 3, 0.7, "N", "Q11"),
    ("RF9", "Promoter pay", "KMP pay up 2.2x (₹13.4 Cr FY19 → ₹29.5 Cr FY26) while standalone PAT fell 39%",
     "AR RPT notes", 2, 0.8, "N", "Q3"),
    ("RF10", "Disclosure", "Reg 23(9) filings net power sales against expenses (SEBI format forbids netting); H2 FY20, H2 FY24 and H1 FY25 filings missing from the website; ₹11.16 Cr reimbursement raised and reversed in FY25",
     "Reg 23(9) H1/H2 FY26; AR FY25–FY26 RPT footnote", 2, 0.5, "N", "Q12"),
    ("RF11", "Related party", "Power sold to the grid partly through group company RPG Power Trading (₹110 Cr net in FY26); trading margin to the group not disclosed",
     "Reg 23(9) H1/H2 FY26; AR RPT note", 2, 0.5, "N", "Q13"),
    ("RF12", "Business risk", "Margin % moves with feedstock prices (correlation −0.87 on changes); pass-through has a 1-quarter lag, and yield has not improved in 20 years (1.84 kg oil/kg)",
     "Financials sheet (standalone RM% vs margin); Product History", 2, 0.7, "N", "Q10"),
    ("RF13", "Promoter benefit", "1.6 crore warrants issued to promoter companies at ₹280 (floor ₹278.81), 25% upfront with an 18-month option; 20% of institutions voted against",
     "Postal ballot notice and voting results 2024", 1, 0.5, "N", ""),
]
RFr0 = 5
for i, (fid, cat, issue, ev, sev, lik, ks, q) in enumerate(FLAGS):
    rr = RFr0 + i
    put(wr, f"A{rr}", fid, bold=True); put(wr, f"B{rr}", cat); put(wr, f"C{rr}", issue); put(wr, f"D{rr}", ev, "note")
    put(wr, f"E{rr}", sev, "in", '0', key=True); put(wr, f"F{rr}", lik, "in", '0%', key=True)
    put(wr, f"G{rr}", "Open", "in", key=True); put(wr, f"H{rr}", ks, "in", key=True)
    put(wr, f"I{rr}", f"=IF(G{rr}=\"Resolved - satisfactory\",0,IF(G{rr}=\"Confirmed adverse\",E{rr},E{rr}*F{rr}))", "calc", '0.0')
    put(wr, f"J{rr}", f"=E{rr}", "calc", '0')
    put(wr, f"K{rr}", q)
    for col in "ABCDEFGHIJKL": wr[f"{col}{rr}"].alignment = wrap; wr[f"{col}{rr}"].border = box
RFr1 = RFr0 + len(FLAGS) - 1
r = RFr1 + 2
put(wr, f"C{r}", "Total risk points", bold=True); put(wr, f"I{r}", f"=SUM(I{RFr0}:I{RFr1})", "calc", '0.0'); put(wr, f"J{r}", f"=SUM(J{RFr0}:J{RFr1})", "calc", '0')
RF_TOT = r; r += 1
put(wr, f"C{r}", "Risk ratio (points ÷ max)", bold=True); put(wr, f"I{r}", f"=I{RF_TOT}/J{RF_TOT}", "calc", PCT); RF_RATIO = r; r += 1
put(wr, f"C{r}", "Open flags", bold=True); put(wr, f"I{r}", f"=COUNTIF(G{RFr0}:G{RFr1},\"Open\")", "calc", '0'); RF_OPEN = r; r += 1
put(wr, f"C{r}", "Confirmed kill-switch flags", bold=True)
put(wr, f"I{r}", f"=COUNTIFS(G{RFr0}:G{RFr1},\"Confirmed adverse\",H{RFr0}:H{RFr1},\"Y\")", "calc", '0'); RF_KILL = r; r += 2
put(wr, "C" + str(r), "Status options: Open · Resolved - satisfactory · Confirmed adverse. Severity: 1 = cosmetic, 5 = could destroy value. Likelihood: your estimate that the issue is real and material. RF4 is the kill switch: new loans or investments into promoter entities would confirm it.", "note")
dv = DataValidation(type="list", formula1='"Open,Resolved - satisfactory,Confirmed adverse"', allow_blank=False)
wr.add_data_validation(dv); dv.add(f"G{RFr0}:G{RFr1 + 10}")
dv2 = DataValidation(type="list", formula1='"Y,N"'); wr.add_data_validation(dv2); dv2.add(f"H{RFr0}:H{RFr1 + 10}")
dv3 = DataValidation(type="whole", operator="between", formula1="1", formula2="5"); wr.add_data_validation(dv3); dv3.add(f"E{RFr0}:E{RFr1 + 10}")
rng = f"A{RFr0}:L{RFr1}"
wr.conditional_formatting.add(rng, FormulaRule(formula=[f'$G{RFr0}="Confirmed adverse"'], fill=PatternFill("solid", fgColor="F8CBAD")))
wr.conditional_formatting.add(rng, FormulaRule(formula=[f'$G{RFr0}="Resolved - satisfactory"'], fill=PatternFill("solid", fgColor="C6EFCE")))
widths(wr, {"A": 6, "B": 16, "C": 62, "D": 42, "E": 10, "F": 12, "G": 20, "H": 10, "I": 9, "J": 9, "K": 12, "L": 36})
wr.freeze_panes = "D5"

# =====================================================================
# Questions
# =====================================================================
wqq = ws_["Questions"]
title(wqq, "Questions for management — record answers here", "Set the status once you have an answer. Unsatisfactory answers lower the Governance score; also update the linked red flag.")
hdr(wqq, 4, 1, ["#", "Question", "Why it matters", "Linked flag", "Status", "Answer received", "Date", "Source of answer"])
QS = [
    ("What exactly does the RPSG Resources licence fee buy (brand, trademark, services), how is it calculated, and why did it rise from ₹16 Cr to ₹34 Cr standalone (₹45 Cr group) while profit fell?", "Largest recurring payment to a promoter company", "RF2"),
    ("Will the licence-fee agreement be put to a majority-of-minority shareholder vote? Why does PCBL also own ₹37.8 Cr of RPSG Resources shares?", "Arm's-length test; circular holding", "RF2"),
    ("How is the non-executive commission set and split? Why does Shashwat Goenka receive the same as the Chairman? Is any of it linked to performance (EBITDA/t, ROCE)?", "Share of profit going to the family", "RF1, RF9"),
    ("Is there a plan to sell the ₹464 Cr of group-company shares (CESC, RPSG Ventures, Spencer's, Spotboy, Ritushree, Solty, Woodlands) and use the cash to cut debt?", "Capital tied up outside the business", "RF3"),
    ("Who bought the Devise Properties shares in FY26, at what price, and who did the valuation?", "Possible value transfer to the promoter group", "RF4"),
    ("Why was the Lebnitze preference stake redeemed for ₹7.04 Cr vs ₹12.41 Cr carrying value and ₹9.5 Cr cost? Who decided the swap terms in FY20?", "Past losses on group dealings", "RF4"),
    ("Aquapharm: consolidated revenue, EBITDA, volume and utilisation by product for FY25–FY26 vs the ₹2,045 Cr / ₹417 Cr acquisition case. When does it earn its cost of capital? What is goodwill headroom now?", "₹3,851 Cr earning ≈0.5%", "RF6"),
    ("Why did 54–65% of public institutions vote against the Jan 2024 Sec 185/186 approvals? Which loans or guarantees to director-interested entities are contemplated?", "Minority trust", "RF5"),
    ("What has been paid under the 2019 resolution on the Chairman's and spouse's medical expenses?", "Perquisite approved over 44% institutional opposition", "RF5"),
    ("What EBITDA per tonne is assumed at 1 MTPA, what is PCBL TN's utilisation, and how much new industry capacity do you expect by FY28?", "The main value driver", "RF7, RF12"),
    ("What is the net-debt target and timeline? Is any further large acquisition planned?", "Leverage; interest took 39% of EBITDA", "RF8"),
    ("Why are three Reg 23(9) filings missing from the website, why are power sales reported net, and what was the ₹11.16 Cr reimbursement raised and reversed in FY25?", "Disclosure quality", "RF10"),
    ("How much power is sold through RPG Power Trading, at what tariff, and what margin does the group trading company keep?", "Possible leakage on a ₹200+ Cr profit pool", "RF11"),
    ("What share of carbon black volume is on formula pricing, with what lag? Top-5 / top-10 customer share?", "Pass-through and concentration risk", "RF12"),
    ("Why did Kaushik Roy resign in Nov 2025, and what are Nilesh Koul's incentive targets?", "Leadership continuity", ""),
]
Qr0 = 5
for i, (q, why, fl) in enumerate(QS):
    rr = Qr0 + i
    put(wqq, f"A{rr}", f"Q{i+1}", bold=True); put(wqq, f"B{rr}", q); put(wqq, f"C{rr}", why, "note"); put(wqq, f"D{rr}", fl)
    put(wqq, f"E{rr}", "Open", "in", key=True)
    for col in "ABCDEFGH": wqq[f"{col}{rr}"].alignment = wrap; wqq[f"{col}{rr}"].border = box
Qr1 = Qr0 + len(QS) - 1
r = Qr1 + 2
put(wqq, f"B{r}", "Open", bold=True); put(wqq, f"E{r}", f"=COUNTIF(E{Qr0}:E{Qr1},\"Open\")", "calc", '0'); Q_OPEN = r; r += 1
put(wqq, f"B{r}", "Answered — satisfactory", bold=True); put(wqq, f"E{r}", f"=COUNTIF(E{Qr0}:E{Qr1},\"Answered - satisfactory\")", "calc", '0'); Q_OK = r; r += 1
put(wqq, f"B{r}", "Answered — unsatisfactory", bold=True); put(wqq, f"E{r}", f"=COUNTIF(E{Qr0}:E{Qr1},\"Answered - unsatisfactory\")", "calc", '0'); Q_BAD = r; r += 1
dvq = DataValidation(type="list", formula1='"Open,Answered - satisfactory,Answered - unsatisfactory"')
wqq.add_data_validation(dvq); dvq.add(f"E{Qr0}:E{Qr1 + 10}")
rngq = f"A{Qr0}:H{Qr1}"
wqq.conditional_formatting.add(rngq, FormulaRule(formula=[f'$E{Qr0}="Answered - unsatisfactory"'], fill=PatternFill("solid", fgColor="F8CBAD")))
wqq.conditional_formatting.add(rngq, FormulaRule(formula=[f'$E{Qr0}="Answered - satisfactory"'], fill=PatternFill("solid", fgColor="C6EFCE")))
widths(wqq, {"A": 5, "B": 72, "C": 34, "D": 10, "E": 24, "F": 50, "G": 11, "H": 22})
wqq.freeze_panes = "C5"

# =====================================================================
# Products, raw materials, sensitivity, substitutes
# =====================================================================
wpr = ws_["Products"]
title(wpr, "Products, raw materials, raw-material sensitivity and substitution threats",
      "Product facts come from PCBL's annual reports, data sheets on pcblltd.com and concall transcripts. Yellow cells are estimates or judgements to edit.")
PR = {}
def wrow(ws, r, vals, kinds=None, fmts=None, height=None, bold_first=True):
    for i, v in enumerate(vals):
        col = CL(1 + i)
        k = (kinds[i] if kinds else "lbl")
        put(ws, f"{col}{r}", v, k, fmts[i] if fmts else None, bold=(bold_first and i == 0))
        ws[f"{col}{r}"].alignment = wrap; ws[f"{col}{r}"].border = box
    if height: ws.row_dimensions[r].height = height
r = 4
section(wpr, r, "1. Product line-up", 10); r += 1
hdr(wpr, r, 1, ["Product / segment", "What it is", "Grades / brands", "Used for", "Customers / end markets", "Main raw materials",
                "Main competitors", "Stickiness and margin (my view)", "FY26 scale"]); r += 1
PRODUCTS = [
    ("Rubber black — tyre", "Furnace carbon black reinforcing filler (≈25–30% of a tyre's weight)", "N100–N700 series (N110, N115, N134, N220, N234, N330, N339, N550, N660, N762, N774)",
     "Tread (abrasion resistance), carcass, sidewall, inner liner", "Indian and global tyre makers; ≈56% of Indian tyre demand is replacement", "Carbon black feedstock oil (CBFS/CBFO), coal-tar oil, now tyre pyrolysis oil",
     "Birla Carbon, Himadri, Epsilon, BKT Carbon, Continental Carbon; imports from China/Russia/Thailand", "Qualification takes 1–2 years, but product is a spec commodity; margin = spread per tonne, follows utilisation", "Majority of 619 kt"),
    ("Rubber black — non-tyre", "Same chemistry, grades for moulded rubber", "N550, N660, N762, N774, semi-reinforcing grades", "Belts, hoses, automotive mouldings, footwear", "Technical rubber goods makers", "Same as above",
     "Same as above", "More fragmented customers, slightly better pricing", "Part of rubber black"),
    ("Specialty black", "Engineered blacks for colour, UV protection, conductivity", "Royale Black (plastics), Bleumina (inks/coatings), Nu-Tone, Vedablack, Energia (conductive/battery), Carbo Next, Ecozen (sustainable)",
     "Masterbatch, pipes, cables, inks, paints, fibres, Li-ion conductive additive", "Plastics, ink, coatings, cable, battery makers", "Higher-purity feedstock, after-treatment",
     "Cabot, Orion, Birla Carbon (global specialty leaders)", "Higher margin per tonne, customer-specific; ≈11% of volume", "69,635 t (+12%)"),
    ("Power", "Co-generation from carbon black tail gas", "122 MW across 5 plants", "Captive use + export to grid", "State grids, group company RPG Power Trading, CESC", "Free by-product of carbon black",
     "—", "High margin (segment EBIT ₹239 Cr on ₹235 Cr revenue incl. internal); falls if carbon black output falls", "839 MU generated, 511 MU to grid"),
    ("Aquapharm — phosphonates and specialty chemicals", "Organophosphonates (ATMP, HEDP, DTPMP etc.), polymers, oil & gas chemicals, green chelates (GLDA)", "275+ products",
     "Scale/corrosion inhibition in water treatment and desalination, detergents, oilfield", "Home care, water treatment, oil & gas; 50% North America, 20% Europe", "Phosphorus trichloride / phosphorous acid, formaldehyde, amines, acrylics",
     "Italmatch, Shandong Taihe and other Chinese producers, Zschimmer & Schwarz, Lanxess", "Price set by Chinese producers; margin fell from 20% (FY23) to 11% (FY26)", "94,445 t, ₹1,443 Cr"),
    ("Nanovace — battery materials", "Nano-silicon anode material, acetylene black (Chinese technology licence), super-conductive black", "Pilot plant at Palej",
     "Li-ion anodes and conductive additives", "Cell makers (pre-revenue)", "Silicon, acetylene", "Global battery-material makers, CNT/graphene suppliers", "Option value only; 51% owned", "Pre-revenue"),
]
for p in PRODUCTS:
    wrow(wpr, r, p, height=88); r += 1
r += 1
put(wpr, f"A{r}", "Exports ≈40% of carbon black volume (Q4 FY26 call). Specialty blacks + specialty solutions ≈23% of revenue (AR FY26). Capacity 880 kt incl. 112 kt specialty; target 1 MTPA by FY28. No customer-concentration figures are disclosed.", "note")
wpr.merge_cells(f"A{r}:I{r}"); wpr[f"A{r}"].alignment = wrap; wpr.row_dimensions[r].height = 30; r += 2

section(wpr, r, "2. Raw materials", 10); r += 1
hdr(wpr, r, 1, ["Raw material", "Used in", "Made from / source", "What drives its price", "Est. share of PCBL raw-material bill", "Main suppliers / origin", "Notes"]); r += 1
PR["rm0"] = r
RMS = [
    ("Carbon black feedstock oil (CBFS: PFS + SFS)", "Rubber and specialty black", "Heavy aromatic refinery residue (FCC decant / clarified slurry oil), ethylene-cracker tar", "Crude and fuel-oil prices, refinery runs, sanctions on Russian supply", 0.75, "US Gulf Coast refiners, Middle East, Russia (shrinking), Indian refineries", "916,107 t used in FY26 (standalone). 81–92% imported in FY07–FY11."),
    ("Coal-tar based oil (creosote / anthracene oil)", "Rubber black blend", "Coal-tar distillation (steel coke ovens)", "Steel output, coal-tar availability, China", 0.05, "Domestic distillers (incl. Himadri), China", "Himadri is integrated here; PCBL is not"),
    ("Tyre pyrolysis oil (TPO)", "Sustainable grades", "Pyrolysis of scrap tyres", "Scrap-tyre collection, pyrolysis capacity", 0.01, "Indian pyrolysis plants", "Small but rising; supports 'circular' grades"),
    ("Phosphorus chemicals (PCl3, phosphorous acid)", "Aquapharm phosphonates", "Yellow phosphorus (mostly China)", "Chinese phosphorus prices and export policy", 0.12, "China, India", "Not disclosed; estimate"),
    ("Formaldehyde, amines, other organics", "Aquapharm", "Methanol, ammonia", "Methanol and gas prices", 0.05, "India, Middle East", "Estimate"),
    ("Packaging, additives, catalysts", "All", "Various", "Small", 0.02, "Various", ""),
]
for rm in RMS:
    wrow(wpr, r, rm, kinds=["lbl", "lbl", "lbl", "lbl", "in", "lbl", "note"], fmts=[None, None, None, None, PCT, None, None], height=42)
    wpr[f"E{r}"].fill = fill_key; r += 1
PR["rm1"] = r - 1
put(wpr, f"A{r}", "Total (should be 100%)", bold=True)
put(wpr, f"E{r}", f"=SUM(E{PR['rm0']}:E{PR['rm1']})", "calc", PCT); PR["rmtot"] = r; r += 1
put(wpr, f"A{r}", "PCBL does not split its raw-material bill. Shares are my estimates; feedstock oil dominates the carbon black bill (FY07–FY11 quantity tables: feedstock + tar oil ≈ 95%+ of carbon black raw materials).", "note")
wpr.merge_cells(f"A{r}:I{r}"); wpr[f"A{r}"].alignment = wrap; wpr.row_dimensions[r].height = 30; r += 2

section(wpr, r, "3. Feedstock sensitivity calculator (carbon black; change the yellow cells)", 10); r += 1
for key, lab, v, fmt, note in [
    ("fs_chg", "Change in feedstock oil price (₹/kg)", 5, '+0.0;-0.0;0.0', "FY26 implied price ≈ ₹43/kg (standalone material cost ÷ feedstock tonnes)"),
    ("pass", "Share passed on to customers (after the lag)", 0.95, '0%', "FY07–FY24 history: ≈73–107% (Product History)"),
    ("lagq", "Pass-through lag (quarters)", 1, '0', "Company: formula pricing with a quarterly lag"),
]:
    put(wpr, f"A{r}", lab); put(wpr, f"B{r}", v, "in", fmt, key=True); put(wpr, f"C{r}", note, "note"); PR[key] = r; r += 1
r += 1
put(wpr, f"A{r}", "Feedstock per kg of carbon black (FY26)"); put(wpr, f"B{r}", f"={ref('AR Data', 'F' + str(A['Feedstock per kg of carbon black (kg)']))}", "link", '0.00'); PR["yield"] = r; r += 1
put(wpr, f"A{r}", "Carbon black volume FY26 (tonnes)"); put(wpr, f"B{r}", f"={IN('vol0')}", "link", '#,##0'); PR["vol"] = r; r += 1
put(wpr, f"A{r}", "Annual cost change (₹ Cr)"); put(wpr, f"B{r}", f"=B{PR['fs_chg']}*B{PR['yield']}*B{PR['vol']}*1000/10^7", "calc", CR); PR["dcost"] = r; r += 1
put(wpr, f"A{r}", "EBITDA hit during the lag (₹ Cr, one-off)"); put(wpr, f"B{r}", f"=-B{PR['dcost']}*B{PR['lagq']}/4", "calc", CR); PR["laghit"] = r; r += 1
put(wpr, f"A{r}", "Permanent EBITDA change after pass-through (₹ Cr a year)"); put(wpr, f"B{r}", f"=-B{PR['dcost']}*(1-B{PR['pass']})", "calc", CR); PR["perm"] = r; r += 1
put(wpr, f"A{r}", "FY26 consolidated EBITDA (₹ Cr)"); put(wpr, f"B{r}", f"={ref('AR Data', 'F' + str(A['Consolidated EBITDA (company figure)']))}", "link", CR); PR["e0"] = r; r += 1
put(wpr, f"A{r}", "Permanent change as % of EBITDA", bold=True); c = put(wpr, f"B{r}", f"=B{PR['perm']}/B{PR['e0']}", "calc", '+0.0%;-0.0%;0.0%'); c.fill = fill_out; PR["permp"] = r; r += 1
put(wpr, f"A{r}", "Lag hit as % of EBITDA"); put(wpr, f"B{r}", f"=B{PR['laghit']}/B{PR['e0']}", "calc", '+0.0%;-0.0%;0.0%'); PR["lagp"] = r; r += 1
put(wpr, f"A{r}", "EBITDA margin effect even with full pass-through (revenue rises, rupee spread unchanged)")
put(wpr, f"B{r}", f"=B{PR['e0']}/({ref('AR Data','F'+str(A['Consolidated revenue from operations']))}+B{PR['dcost']})-B{PR['e0']}/{ref('AR Data','F'+str(A['Consolidated revenue from operations']))}", "calc", '+0.0%;-0.0%;0.0%'); PR["mfx"] = r; r += 2
put(wpr, f"A{r}", "Spread sensitivity: each ₹1,000 per tonne of EBITDA = ₹ Cr of EBITDA at FY26 volume", bold=True)
put(wpr, f"B{r}", f"=B{PR['vol']}*1000/10^7", "calc", CR); PR["perk"] = r; r += 2
put(wpr, f"A{r}", "EBITDA per tonne grid: feedstock change ↓ / pass-through →  (permanent effect, ₹/t)", bold=True); r += 1
passes = [0.7, 0.85, 0.95, 1.0]
put(wpr, f"A{r}", "Feedstock change (₹/kg)", bold=True)
for j, pth in enumerate(passes): put(wpr, f"{CL(2+j)}{r}", pth, "in", '0%" passed on"')
gh = r; r += 1
g0 = r
for chg in [-10, -5, 0, 5, 10, 20]:
    put(wpr, f"A{r}", chg, "in", '+0;-0;0')
    for j in range(len(passes)):
        cc = CL(2 + j)
        put(wpr, f"{cc}{r}", f"={IN('ebt0')}-$A{r}*$B${PR['yield']}*1000*(1-{cc}${gh})", "calc", '#,##0')
    r += 1
wpr.conditional_formatting.add(f"B{g0}:E{r-1}", CellIsRule(operator="lessThan", formula=["13000"], fill=PatternFill("solid", fgColor="F8CBAD")))
wpr.conditional_formatting.add(f"B{g0}:E{r-1}", CellIsRule(operator="greaterThanOrEqual", formula=["17500"], fill=PatternFill("solid", fgColor="C6EFCE")))
put(wpr, f"A{r}", "Starts from FY26 EBITDA per tonne (Inputs). Red = below the bear-case ₹13,000/t; green = base case ₹17,500/t or better. In practice the spread is set more by industry utilisation than by feedstock.", "note")
wpr.merge_cells(f"A{r}:I{r}"); wpr[f"A{r}"].alignment = wrap; r += 2

section(wpr, r, "4. Substitutes and threats (score = likelihood × impact; edit the yellow cells)", 10); r += 1
hdr(wpr, r, 1, ["Threat", "Product hit", "How it would hurt", "Likelihood (1–5)", "Impact (1–5)", "Threat score", "Early warning signs", "What protects PCBL"]); r += 1
PR["t0"] = r
THREATS = [
    ("Indian capacity additions (BKT, Epsilon, Birla, Himadri, PCBL's own 1 MTPA)", "Rubber black", "Oversupply compresses the spread per tonne, as in FY13–FY14 (₹10–12/kg)", 4, 4, "Falling EBITDA/t, export push, utilisation below 75%", "Scale, coastal plants, export reach"),
    ("Imports from China, Russia, Thailand", "Rubber black", "Low-priced imports cap domestic prices", 3, 3, "Import volumes, expiry of anti-dumping duties", "Sanctions on Russia; freight; tyre-maker qualification"),
    ("Silica in tyre treads (green / EV tyres)", "Tread-grade rubber black", "Silica replaces part of tread black in passenger tyres", 3, 2, "Silica capacity in India, EV tyre specs", "Carcass, TBR and OTR still need black; EV tyres wear faster"),
    ("Recovered carbon black (tyre pyrolysis)", "Lower rubber grades", "Circularity mandates push rCB", 2, 2, "Tyre makers' recycled-content targets", "PCBL moving into TPO feedstock and sustainable grades"),
    ("Chinese phosphonate producers", "Aquapharm", "Price floor set by low-cost China", 4, 3, "Aquapharm margin, US/EU anti-dumping", "US/Saudi plants, specialty blends"),
    ("Phosphorus discharge regulation", "Aquapharm", "Restrictions on phosphonates in detergents/water", 2, 3, "EU/US detergent rules", "GLDA and phosphorus-free chemistries"),
    ("CNTs / graphene in battery conductive additives", "Specialty / Nanovace", "Alternative conductive materials", 3, 1, "Cell makers' bill of materials", "Small part of value today"),
    ("Tyre and auto cycle downturn", "All carbon black", "Volumes tied to tyre production", 3, 3, "Auto sales, tyre capex", "56% replacement demand; exports"),
    ("Loss of tail-gas power value (grid tariffs, open access)", "Power", "Lower tariff on 511 MU exported", 2, 2, "State tariff orders", "Captive use"),
]
for t in THREATS:
    name, prod, how, L_, I_, warn, prot = t
    wrow(wpr, r, [name, prod, how, L_, I_, None, warn, prot], kinds=["lbl", "lbl", "lbl", "in", "in", "calc", "note", "note"], fmts=[None, None, None, '0', '0', '0', None, None], height=46)
    wpr[f"D{r}"].fill = fill_key; wpr[f"E{r}"].fill = fill_key
    put(wpr, f"F{r}", f"=D{r}*E{r}", "calc", '0'); wpr[f"F{r}"].border = box; wpr[f"F{r}"].alignment = center
    r += 1
PR["t1"] = r - 1
dvt = DataValidation(type="whole", operator="between", formula1="1", formula2="5"); wpr.add_data_validation(dvt); dvt.add(f"D{PR['t0']}:E{PR['t1']}")
wpr.conditional_formatting.add(f"F{PR['t0']}:F{PR['t1']}", CellIsRule(operator="greaterThanOrEqual", formula=["12"], fill=PatternFill("solid", fgColor="F8CBAD")))
wpr.conditional_formatting.add(f"F{PR['t0']}:F{PR['t1']}", CellIsRule(operator="between", formula=["6", "11"], fill=PatternFill("solid", fgColor="FFEB9C")))
wpr.conditional_formatting.add(f"F{PR['t0']}:F{PR['t1']}", CellIsRule(operator="lessThan", formula=["6"], fill=PatternFill("solid", fgColor="C6EFCE")))
put(wpr, f"A{r}", "Average threat score (feeds the Scorecard)", bold=True)
put(wpr, f"F{r}", f"=AVERAGE(F{PR['t0']}:F{PR['t1']})", "calc", '0.0'); PR["tavg"] = r; r += 1
put(wpr, f"A{r}", "Highest threat score", bold=True)
put(wpr, f"F{r}", f"=MAX(F{PR['t0']}:F{PR['t1']})", "calc", '0'); PR["tmax"] = r; r += 1
put(wpr, f"A{r}", "Biggest threat", bold=True)
put(wpr, f"C{r}", f"=INDEX(A{PR['t0']}:A{PR['t1']},MATCH(F{PR['tmax']},F{PR['t0']}:F{PR['t1']},0))", "calc"); PR["tname"] = r; r += 2

section(wpr, r, "5. Moat check (score 1–5; edit the yellow cells)", 10); r += 1
hdr(wpr, r, 1, ["Source of advantage", "Evidence", "Strength (1–5)"]); r += 1
PR["m0"] = r
for src, ev, s in [
    ("Scale", "India's largest (880 kt), ~7th globally by company claim; cost spread over large plants", 3),
    ("Location / logistics", "Coastal plants (Mundra, Kochi, Chennai) for imported feedstock and exports", 3),
    ("Customer qualification", "Tyre approvals take 1–2 years; 110+ grades", 3),
    ("Captive power", "Tail-gas power earns ₹200+ Cr segment EBIT a year", 3),
    ("Technology / IP", "Yield unchanged at 1.84 kg oil/kg for 20 years; R&D ≈1% of spend; few patents", 1),
    ("Pricing power", "Margin % follows feedstock; spread follows industry utilisation", 1),
    ("Aquapharm position", "India's largest phosphonate maker, but margin set by Chinese producers", 2),
]:
    wrow(wpr, r, [src, ev, s], kinds=["lbl", "lbl", "in"], fmts=[None, None, '0'], height=30)
    wpr[f"C{r}"].fill = fill_key; r += 1
PR["m1"] = r - 1
put(wpr, f"A{r}", "Average moat score (feeds the Scorecard)", bold=True)
put(wpr, f"C{r}", f"=AVERAGE(C{PR['m0']}:C{PR['m1']})", "calc", '0.0'); PR["mavg"] = r; r += 2

section(wpr, r, "6. KPIs to track each quarter", 10); r += 1
for t in ["Carbon black EBITDA per tonne (company figure) vs ₹17,500 base case",
          "Domestic vs export volumes; PCBL TN utilisation",
          "Aquapharm revenue, EBITDA margin and volume vs the ₹2,045 Cr / 20% acquisition case",
          "Net debt and interest cover; any new investment in group companies",
          "Licence fee and commission in the half-yearly Reg 23(9) filings",
          "Industry capacity announcements (BKT, Epsilon, Birla, Himadri) and import volumes"]:
    put(wpr, f"A{r}", "• " + t); wpr.merge_cells(f"A{r}:I{r}"); r += 1
widths(wpr, {"A": 36, "B": 26, "C": 34, "D": 30, "E": 28, "F": 30, "G": 30, "H": 32, "I": 22})
wpr.freeze_panes = "A4"

# =====================================================================
# Product History (old annual reports FY07–FY11 + later disclosures)
# =====================================================================
wh = ws_["Product History"]
title(wh, "Product history: volumes, prices, feedstock and capacity, FY06–FY26",
      "Blue = copied from the filings (₹ lakh / tonnes unless stated). Black = formulas. Until FY11 the reports gave quantities of production, sales and feedstock; later years give volumes in the MD&A only.")
H = {}
r = 4
section(wh, r, "A. Old Schedule VI quantity disclosures (carbon black, standalone)", 12); r += 1
OY = ["FY06", "FY07", "FY08", "FY09", "FY10", "FY11"]
oc = ["B", "C", "D", "E", "F", "G"]
hdr(wh, r, 1, [""] + OY + ["Unit", "Source / note"]); r += 1
QA = [
    ("cap", "Installed capacity (carbon black)", [None, 270000, 270000, 270000, 360000, 360000], '#,##0', "tonnes/yr", "As certified by management"),
    ("prod", "Actual production", [220960, 244900, 250484, 212150, 258374, 305950], '#,##0', "tonnes", "Incl. R&D runs and reprocessing"),
    ("sales", "Sales quantity (incl. sweepings)", [222383, 246508, 249476, 210553, 255777, 308605], '#,##0', "tonnes", ""),
    ("sval", "Sales value, carbon black (incl. excise)", [81725.09, 111276.24, 114983.75, 127208.19, 128985.57, 180280.31], '#,##0', "₹ lakh", "FY10 report restates FY09 to 118,482.23"),
    ("exc", "Excise duty", [None, 12469.05, 13159.12, 12431.13, 11180.51, 18869.60], '#,##0', "₹ lakh", "P&L 'Less: Excise Duty'"),
    ("fsq", "Feedstock (CBFS) consumed, indigenous/main", [371179, 406803, 427380, 357039, 465599, 549521], '#,##0', "tonnes", "FY10–FY11: total CBFS"),
    ("fsv", "Feedstock (CBFS) consumed, value", [45919.71, 60531.26, 60603.32, 87179.23, 86487.88, 119477.74], '#,##0', "₹ lakh", ""),
    ("fiq", "Imported feedstock (separate line, FY07–FY09)", [31666, 31501, 10859, 11764, None, None], '#,##0', "tonnes", ""),
    ("fiv", "Imported feedstock value", [4313.72, 4969.36, 1825.67, 3162.31, None, None], '#,##0', "₹ lakh", ""),
    ("tq", "Tar oil consumed", [3221, 10323, 10517, 14467, 9396, 16602], '#,##0', "tonnes", ""),
    ("tv", "Tar oil value", [365.50, 1655.35, 1583.99, 3676.38, 1796.50, 3953.40], '#,##0', "₹ lakh", ""),
    ("pg", "Power generated", [76.54, 93.81, 91.25, 86.54, 240.48, 339.06], '0.00', "million kWh", ""),
    ("ps", "Power sold", [None, 54.76, 60.25, 59.16, 158.80, 229.60], '0.00', "million kWh", ""),
    ("pr", "Power sales value", [825.83, 1054.62, 1493.53, 1550.79, 5452.34, 7603.64], '#,##0', "₹ lakh", ""),
]
for key, lab, vals, fmt, unit, src in QA:
    put(wh, f"A{r}", lab)
    for c, v in zip(oc, vals):
        if v is not None: put(wh, f"{c}{r}", v, "in", fmt)
    put(wh, f"H{r}", unit); put(wh, f"I{r}", src, "note"); H[key] = r; r += 1
r += 1
section(wh, r, "Derived: prices, unit costs, spread, pass-through, utilisation", 12); r += 1
def drow(key, lab, f, fmt, unit="", note="", cols=oc[1:]):
    global r
    put(wh, f"A{r}", lab)
    for c in cols:
        v = f(c)
        if v is not None: put(wh, f"{c}{r}", v, "calc", fmt)
    put(wh, f"H{r}", unit); put(wh, f"I{r}", note, "note"); H[key] = r; r += 1
prev = lambda c: chr(ord(c) - 1)
drow("netp", "Net realisation (excl. excise)", lambda c: f"=({c}{H['sval']}-{c}{H['exc']})*10^5/({c}{H['sales']}*1000)", '0.0', "₹/kg")
drow("fsp", "Feedstock price paid", lambda c: f"={c}{H['fsv']}*10^5/({c}{H['fsq']}*1000)", '0.00', "₹/kg", "", oc)
drow("rmk", "Raw material per kg produced (feedstock + imported + tar oil)", lambda c: f"=({c}{H['fsv']}+N({c}{H['fiv']})+{c}{H['tv']})*10^5/({c}{H['prod']}*1000)", '0.0', "₹/kg", "", oc)
drow("spr", "Spread over raw material", lambda c: f"={c}{H['netp']}-{c}{H['rmk']}", '0.0', "₹/kg")
drow("rmp", "Raw material as % of net price", lambda c: f"={c}{H['rmk']}/{c}{H['netp']}", PCT)
drow("yld", "Oil per kg of carbon black", lambda c: f"=({c}{H['fsq']}+N({c}{H['fiq']})+{c}{H['tq']})/{c}{H['prod']}", '0.00', "kg/kg", "Compare FY25–FY26 ≈1.82–1.84 (AR Data)", oc)
drow("util", "Capacity utilisation", lambda c: f"={c}{H['prod']}/{c}{H['cap']}", '0%')
drow("dp", "Change in net price", lambda c: None if c == "C" else f"={c}{H['netp']}-{prev(c)}{H['netp']}", '+0.0;-0.0;0.0', "₹/kg")
drow("dc", "Change in raw material per kg", lambda c: None if c == "C" else f"={c}{H['rmk']}-{prev(c)}{H['rmk']}", '+0.0;-0.0;0.0', "₹/kg")
drow("pt", "Pass-through within the year (price change ÷ cost change)", lambda c: None if c == "C" else f"=IF(ABS({c}{H['dc']})<1,\"n.m.\",{c}{H['dp']}/{c}{H['dc']})", '0%', "", "FY09: oil spike, 73% passed on within the year")
drow("pwp", "Power realisation", lambda c: f"={c}{H['pr']}*10^5/({c}{H['ps']}*10^6)", '0.00', "₹/kWh")
r += 1
section(wh, r, "B. FY12–FY26 series (carbon black; volumes from MD&A, revenue from segment notes)", 12); r += 1
NY = ["FY13", "FY14", "FY15", "FY16", "FY17", "FY18", "FY19", "FY20", "FY21", "FY22", "FY23", "FY24", "FY25", "FY26"]
nc = [CL(2 + i) for i in range(len(NY))]
NC = dict(zip(NY, nc))
hdr(wh, r, 1, [""] + NY); r += 1
ND = [
    ("n_cap", "Capacity, standalone (tonnes/yr)", [472000, 472000, 472000, 472000, 472000, 515000, 571000, 571000, 603000, 603000, 666000, 623000, 643000, 718000], '#,##0'),
    ("n_vol", "Volume, standalone (tonnes; FY13–FY14 = production)", [296555, 288676, 313562, 335146, 387406, 401781, 403423, 406791, 389261, 455389, 445184, 482020, 492674, 496887], '#,##0'),
    ("n_rev", "Carbon black revenue, net of excise (₹ Cr)", [2196.33, 2212.23, 2401.06, 1818.40, 1841.86, 2473.39, 3431.10, 3157.06, 2592.27, 4353.42, 5731.58, 5511.16, 5723.00, 5360.00], '#,##0'),
    ("n_rm", "Raw material consumed, standalone (₹ Cr)", [1889.63, 1856.05, 1864.41, 1291.46, 1237.00, 1670.00, 2297.00, 2190.00, 1609.00, 3134.00, 4447.00, 3945.00, 4093.00, 3934.00], '#,##0'),
]
for key, lab, vals, fmt in ND:
    put(wh, f"A{r}", lab)
    for c, v in zip(nc, vals): put(wh, f"{c}{r}", v, "in", fmt)
    H[key] = r; r += 1
for y in ["FY25", "FY26"]:
    wh[f"{NC[y]}{H['n_rev']}"].fill = fill_key
    wh[f"{NC[y]}{H['n_cap']}"].fill = fill_key
wh[f"{NC['FY25']}{H['n_rev']}"].comment = Comment("Estimate: standalone segment split not disclosed. Standalone revenue ₹5,905 Cr less power ≈₹182 Cr.", "Model")
wh[f"{NC['FY26']}{H['n_rev']}"].comment = Comment("Estimate: standalone revenue ₹5,576 Cr less power ≈₹216 Cr.", "Model")
wh[f"{NC['FY26']}{H['n_cap']}"].comment = Comment("Estimate: 880 kt group less PCBL TN 147–177 kt.", "Model")
for key, lab, f, fmt in [
    ("n_p", "Net realisation (₹/kg)", lambda c: f"={c}{H['n_rev']}*10^7/({c}{H['n_vol']}*1000)", '0.0'),
    ("n_rmk", "Raw material per kg (₹/kg)", lambda c: f"={c}{H['n_rm']}*10^7/({c}{H['n_vol']}*1000)", '0.0'),
    ("n_spr", "Spread (₹/kg)", lambda c: f"={c}{H['n_p']}-{c}{H['n_rmk']}", '0.0'),
    ("n_rmp", "Raw material % of price", lambda c: f"={c}{H['n_rmk']}/{c}{H['n_p']}", PCT),
    ("n_u", "Utilisation (volume ÷ year-end capacity)", lambda c: f"={c}{H['n_vol']}/{c}{H['n_cap']}", '0%'),
]:
    put(wh, f"A{r}", lab, bold=(key == "n_spr"))
    for c in nc: put(wh, f"{c}{r}", f(c), "calc", fmt)
    H[key] = r; r += 1
put(wh, f"A{r}", "Notes: FY13–FY16 revenue = segment external sales (net of excise); FY17–FY18 Ind AS revenue less excise (₹204.3 Cr, ₹53.3 Cr); FY17+ raw material = Screener standalone material cost; FY13–FY16 = AR 'cost of materials consumed'. FY12 volume not disclosed.", "note")
wh.merge_cells(f"A{r}:O{r}"); wh[f"A{r}"].alignment = wrap; wh.row_dimensions[r].height = 30; r += 2

section(wh, r, "C. Extrapolation to today (edit the yellow cells)", 12); r += 1
put(wh, f"A{r}", "CPI inflation assumption (per year)"); put(wh, f"B{r}", 0.06, "in", PCT, key=True); put(wh, f"C{r}", "Approximate Indian CPI; not an official series", "note"); H["cpi"] = r; r += 1
put(wh, f"A{r}", "Spread FY07–FY11 average (₹/kg)"); put(wh, f"B{r}", f"=AVERAGE(C{H['spr']}:G{H['spr']})", "calc", '0.0'); H["s0"] = r; r += 1
put(wh, f"A{r}", "Spread FY24 (₹/kg)"); put(wh, f"B{r}", f"={NC['FY24']}{H['n_spr']}", "calc", '0.0'); H["s1"] = r; r += 1
put(wh, f"A{r}", "Nominal spread growth per year, FY09 (mid-point) → FY24"); put(wh, f"B{r}", f"=(B{H['s1']}/B{H['s0']})^(1/15)-1", "calc", PCT); H["sg"] = r; r += 1
put(wh, f"A{r}", "Real spread growth per year (after CPI)", bold=True); put(wh, f"B{r}", f"=(1+B{H['sg']})/(1+B{H['cpi']})-1", "calc", '+0.0%;-0.0%;0.0%'); H["sgr"] = r; r += 1
put(wh, f"A{r}", "FY07–FY11 spread in FY26 rupees (₹/kg)"); put(wh, f"B{r}", f"=B{H['s0']}*(1+B{H['cpi']})^17", "calc", '0.0'); H["s0r"] = r; r += 1
put(wh, f"A{r}", "FY26 spread (₹/kg, estimate)"); put(wh, f"B{r}", f"={NC['FY26']}{H['n_spr']}", "calc", '0.0'); H["s26"] = r; r += 1
put(wh, f"A{r}", "Implied FY26 feedstock price (standalone raw material ÷ feedstock tonnes, ₹/kg)", bold=True)
put(wh, f"B{r}", f"={NC['FY26']}{H['n_rm']}*10^7/({ref('AR Data','F'+str(A['Feedstock (CBFS) consumed (tonnes)']))}*1000)", "link", '0.0'); put(wh, f"C{r}", "Includes small non-feedstock materials, so slightly overstated", "note"); H["fs26"] = r; r += 1
put(wh, f"A{r}", "Feedstock price growth per year, FY11 → FY26"); put(wh, f"B{r}", f"=(B{H['fs26']}/G{H['fsp']})^(1/15)-1", "calc", PCT); H["fsg"] = r; r += 1
put(wh, f"A{r}", "Realisation growth per year, FY11 → FY26"); put(wh, f"B{r}", f"=({NC['FY26']}{H['n_p']}/G{H['netp']})^(1/15)-1", "calc", PCT); H["pg"] = r; r += 1
put(wh, f"A{r}", "Volume growth per year, FY11 → FY26 (standalone)"); put(wh, f"B{r}", f"=({NC['FY26']}{H['n_vol']}/G{H['sales']})^(1/15)-1", "calc", PCT); H["vg"] = r; r += 1
put(wh, f"A{r}", "Yield FY07–FY11 average vs FY26 (kg oil per kg black)"); put(wh, f"B{r}", f"=AVERAGE(C{H['yld']}:G{H['yld']})", "calc", '0.00'); put(wh, f"C{r}", f"={ref('AR Data','F'+str(A['Feedstock per kg of carbon black (kg)']))}", "link", '0.00'); H["y"] = r; r += 1
put(wh, f"A{r}", "Real spread in FY26 rupees (₹/kg), FY13–FY26", bold=True)
for i, y in enumerate(NY): put(wh, f"{NC[y]}{r}", f"={NC[y]}{H['n_spr']}*(1+$B${H['cpi']})^({len(NY)-1-i})", "calc", '0.0')
H["n_sprr"] = r; r += 1
put(wh, f"A{r}", "Correlation of nominal spread with utilisation, FY13–FY26"); put(wh, f"B{r}", f"=CORREL(B{H['n_spr']}:{NC['FY26']}{H['n_spr']},B{H['n_u']}:{NC['FY26']}{H['n_u']})", "calc", '0.00'); H["cu"] = r; r += 1
put(wh, f"A{r}", "Correlation of real spread with utilisation, FY13–FY26", bold=True); put(wh, f"B{r}", f"=CORREL(B{H['n_sprr']}:{NC['FY26']}{H['n_sprr']},B{H['n_u']}:{NC['FY26']}{H['n_u']})", "calc", '0.00'); H["cur"] = r; r += 1
put(wh, f"A{r}", "Read: a weak correlation means utilisation is only part of the story (feedstock cycles, mix, Chinese/Russian imports and specialty share also move the spread). The clearest link is FY13–FY14: utilisation 61–63% and the lowest spreads in the series.", "note")
wh.merge_cells(f"A{r}:O{r}"); wh[f"A{r}"].alignment = wrap; wh.row_dimensions[r].height = 30; r += 2

section(wh, r, "D. What the old reports tell us", 12); r += 1
for t in [
    "Volumes: 246 kt (FY07) → 309 kt (FY11) standalone → 619 kt group (FY26): about 6% a year for 19 years, mostly from new capacity (270 kt → 880 kt).",
    "Feedstock is ≈95%+ of carbon black raw materials, and PCBL has used ≈1.8 kg of oil per kg of black throughout — no yield gain in 20 years.",
    "Cost changes are passed on: in FY09 the feedstock price jumped 72% and 73% of the cost rise reached customers within the year; FY10–FY11 recovered fully. Later years show the same pattern (75–107%).",
    "What PCBL earns is a rupee spread per kg. It was ≈₹12/kg in FY07–FY11 and ≈₹29–33/kg in FY23–FY26: roughly inflation, i.e. flat in real terms. It dipped to ≈₹10–12/kg in FY13–FY14 when utilisation fell to 61–63%.",
    "Power has grown from 94 MU (FY07) to 839 MU (FY26) and is now ≈24% of segment EBIT; its realisation rose from ₹1.9 to ≈₹4.2 per kWh.",
    "Annual reports before FY07 are not reachable from this environment (BSE/NSE blocked); FY12 volume is not disclosed.",
]:
    put(wh, f"A{r}", "• " + t); wh.merge_cells(f"A{r}:O{r}"); wh[f"A{r}"].alignment = wrap; wh.row_dimensions[r].height = 30; r += 1
widths(wh, {"A": 62, **{CL(i): 10.5 for i in range(2, 16)}})
wh.column_dimensions["H"].width = 12; wh.column_dimensions["I"].width = 12
wh.freeze_panes = "B4"

# =====================================================================
# Scorecard
# =====================================================================
wsc = ws_["Scorecard"]
title(wsc, "Investment scorecard (1 = poor, 5 = excellent)",
      "Each metric is scored on a straight line between your 'score 1' and 'score 5' levels (either direction). Type a number in 'Override' to replace a score with your own judgement.")
hdr(wsc, 4, 1, ["Category", "Parameter", "Current value", "Score 1 at", "Score 5 at", "Formula score", "Override (1–5)",
                "Final score", "Weight in category", "Basis / comment"])
fin = lambda lab, y: ref("Financials", FCOL[y] + str(FR[lab]))
ar = lambda key, c="F": ref("AR Data", c + str(A[key]))
SCROWS = [
    ("Business quality", "ROCE, FY26 (consolidated)", f"={fin('ROCE','FY26')}", PCT, 0.08, 0.22, 2, "Screener; Himadri ≈22%"),
    ("Business quality", "EBITDA margin, latest 12 months", f"={ref('Peers', 'G' + str(P['PCBL']))}", PCT, 0.08, 0.22, 1, "Peers sheet"),
    ("Business quality", "Gross margin, latest FY", f"={ref('Peers', 'F' + str(P['PCBL']))}", PCT, 0.20, 0.45, 1, "Peers sheet"),
    ("Business quality", "EBITDA margin vs Himadri (points)", f"={ref('Peers', 'G' + str(P['vsH']))}", PCT, -0.08, 0.04, 1, "Peers sheet"),
    ("Business quality", "Moat score (average, Products sheet)", f"={ref('Products', 'C' + str(PR['mavg']))}", '0.0', 1, 5, 2, "Products sheet section 5"),
    ("Business quality", "Substitution / competition threat (average score)", f"={ref('Products', 'F' + str(PR['tavg']))}", '0.0', 16, 4, 1.5, "Products sheet section 4: lower is better"),
    ("Business quality", "Aquapharm segment EBIT / purchase price, FY26", f"={ar('Aquapharm segment EBIT / purchase price')}", PCT, 0.0, 0.12, 1.5, "AR Data"),
    ("Financial strength", "Debt / EBITDA, FY26", f"={fin('D/EBITDA','FY26')}", '0.0"x"', 5.0, 1.0, 2, "Screener"),
    ("Financial strength", "Interest / EBITDA, FY26", f"={fin('Interest / EBITDA','FY26')}", PCT, 0.40, 0.10, 1, "Screener"),
    ("Financial strength", "Cash from operations / EBITDA, FY24–FY26 combined", f"=SUM({fin('Cash from operations (CFO)','FY24')}:{fin('Cash from operations (CFO)','FY26')})/SUM({fin('EBITDA','FY24')}:{fin('EBITDA','FY26')})", '0.00', 0.5, 1.1, 1, "Screener; FY26 helped by ₹447 Cr working-capital release"),
    ("Growth", "Standalone (organic) revenue CAGR FY21–FY26", f"=({fin('Standalone sales','FY26')}/{fin('Standalone sales','FY21')})^(1/5)-1", PCT, 0.05, 0.20, 1, "Excludes the Aquapharm acquisition; inflated by feedstock pass-through"),
    ("Growth", "Carbon black volume growth FY24–FY26 (per year)", f"=({ar('Carbon black sales volume (tonnes)','F')}/{ar('Carbon black sales volume (tonnes)','D')})^(1/2)-1", PCT, 0.02, 0.12, 1, "AR Data"),
    ("Growth", "H1 FY27 EBITDA growth", f"={ref('Quarterly', 'B' + str(Q['H1eg']))}", PCT, -0.10, 0.25, 1, "Quarterly sheet"),
    ("Earnings quality", "Carbon black + power EBITDA per tonne, FY26 (₹)", f"={ar('Carbon black + power EBITDA per tonne (₹)')}", '#,##0', 11000, 22000, 2, "AR Data"),
    ("Earnings quality", "Correlation of raw-material % with margin (more negative = more commodity)", f"={fin('SA corr','FY26')}", '0.00', -0.9, 0.0, 1, "Financials sheet"),
    ("Earnings quality", "Receivable days, FY26", f"={fin('Receivable days','FY26')}", DAYS, 100, 45, 1, "Screener"),
    ("Governance", "Red-flag risk ratio (points ÷ max)", f"={ref('Red Flags', 'I' + str(RF_RATIO))}", PCT, 0.80, 0.10, 3, "Red Flags sheet"),
    ("Governance", "Commission + KMP pay + licence fee, % of standalone PAT", f"={ar('Commission + KMP pay + licence fee, % of standalone PAT')}", PCT, 0.30, 0.05, 1.5, "AR Data"),
    ("Governance", "Group-company shares as % of market cap", f"={IN('inv')}/{IN('mcap')}", PCT, 0.10, 0.0, 1, "Capital outside the business"),
    ("Governance", "Unsatisfactory management answers", f"={ref('Questions', 'E' + str(Q_BAD))}", '0', 3, 0, 2, "Questions sheet"),
    ("Governance", "Promoter shares pledged", 0, PCT, 0.20, 0.0, 1, "Nil in every filing checked"),
    ("Governance", "Treatment of minority holders (your judgement)", 2, '0.0', 1, 5, 1, "Institutions' opposition overridden on Sec 185/186, medical expenses"),
    ("Valuation", "P/E, latest 12 months", f"={ref('Valuation', 'E' + str(VS['pe_ttm']))}", MULT, 40, 12, 1, "Depressed earnings inflate this"),
    ("Valuation", "EV / EBITDA, latest 12 months", f"={ref('Valuation', 'E' + str(VS['evx_ttm']))}", MULT, 16, 7, 1, "Valuation sheet"),
    ("Valuation", "Upside to probability-weighted value", f"={ref('Valuation', 'E' + str(VS['pwup']))}", '+0%;-0%;0%', -0.30, 0.40, 2, "Valuation sheet"),
]
r0 = 5
for i, (cat, lab, val, fmt, bad, good, w, note) in enumerate(SCROWS):
    rr = r0 + i
    put(wsc, f"A{rr}", cat); put(wsc, f"B{rr}", lab)
    kind = "in" if not str(val).startswith("=") else ("link" if "!" in str(val) else "calc")
    put(wsc, f"C{rr}", val, kind, fmt, key=(kind == "in"))
    put(wsc, f"D{rr}", bad, "in", fmt if fmt != DAYS else '0'); put(wsc, f"E{rr}", good, "in", fmt if fmt != DAYS else '0')
    put(wsc, f"F{rr}", f"=IF(OR(C{rr}=\"\",D{rr}=E{rr}),\"\",MAX(1,MIN(5,1+4*(C{rr}-D{rr})/(E{rr}-D{rr}))))", "calc", '0.0')
    put(wsc, f"G{rr}", None, "in", '0.0', key=True)
    put(wsc, f"H{rr}", f"=IF(G{rr}<>\"\",G{rr},F{rr})", "calc", '0.0')
    put(wsc, f"I{rr}", w, "in", '0.0')
    put(wsc, f"J{rr}", note, "note")
    for col in "ABCDEFGHIJ": wsc[f"{col}{rr}"].border = box
SC1 = r0 + len(SCROWS) - 1
dvs = DataValidation(type="decimal", operator="between", formula1="1", formula2="5", allow_blank=True)
wsc.add_data_validation(dvs); dvs.add(f"G{r0}:G{SC1}")
wsc.conditional_formatting.add(f"H{r0}:H{SC1}", CellIsRule(operator="greaterThanOrEqual", formula=["3.75"], fill=PatternFill("solid", fgColor="C6EFCE")))
wsc.conditional_formatting.add(f"H{r0}:H{SC1}", CellIsRule(operator="lessThan", formula=["2.5"], fill=PatternFill("solid", fgColor="F8CBAD")))
r = SC1 + 2
hdr(wsc, r, 1, ["Category", "Category weight", "Category score", "Weighted"], fill=fill_sub, font=f_b); r += 1
CATS = [("Business quality", 0.25), ("Financial strength", 0.15), ("Growth", 0.10), ("Earnings quality", 0.15), ("Governance", 0.20), ("Valuation", 0.15)]
CAT0 = r
for cat, w in CATS:
    put(wsc, f"A{r}", cat, bold=True); put(wsc, f"B{r}", w, "in", PCT, key=True)
    put(wsc, f"C{r}", f"=SUMPRODUCT(($A${r0}:$A${SC1}=A{r})*($H${r0}:$H${SC1})*($I${r0}:$I${SC1}))/SUMIF($A${r0}:$A${SC1},A{r},$I${r0}:$I${SC1})", "calc", '0.00')
    put(wsc, f"D{r}", f"=B{r}*C{r}", "calc", '0.00'); r += 1
CAT1 = r - 1
put(wsc, f"A{r}", "Overall score (out of 5)", bold=True)
put(wsc, f"B{r}", f"=SUM(B{CAT0}:B{CAT1})", "calc", PCT)
c = put(wsc, f"D{r}", f"=SUMPRODUCT(B{CAT0}:B{CAT1},C{CAT0}:C{CAT1})/B{r}", "calc", '0.00'); c.fill = fill_out; c.font = Font(name=F, size=12, bold=True)
SC_TOTAL = r; r += 1
put(wsc, f"A{r}", "Category weights should add to 100%; the overall score is rescaled if they don't.", "note")
widths(wsc, {"A": 20, "B": 56, "C": 13, "D": 11, "E": 11, "F": 11, "G": 12, "H": 11, "I": 11, "J": 60})
wsc.freeze_panes = "C5"

# =====================================================================
# Decision (dashboard)
# =====================================================================
wd = ws_["Decision"]
title(wd, "PCBL Chemical Ltd — NSE: PCBL, BSE: 506590: invest or not?",
      "Everything on this page is calculated. Change assumptions on Inputs, flags on Red Flags, answers on Questions, judgements on Scorecard.")
put(wd, "A4", "Verdict", bold=True)
verdict = (f"=IF({ref('Red Flags','I'+str(RF_KILL))}>0,\"AVOID — a kill-switch red flag is confirmed\","
           f"IF({ref('Inputs','B'+str(S['prob']))}+{ref('Inputs','C'+str(S['prob']))}+{ref('Inputs','D'+str(S['prob']))}<>1,\"Fix scenario probabilities on Inputs\","
           f"IF(B9>={IN('t_inv')},IF(B13<=B17,\"INVEST — score and price both pass\",\"GOOD BUSINESS, PRICE TOO HIGH — wait for ₹\"&TEXT(B17,\"0\")&\" or lower\"),"
           f"IF(B9>={IN('t_start')},IF(B13<=B17,\"STARTER POSITION — add as red flags are resolved\",\"WATCHLIST — score is fair but price is above the buy-below level of ₹\"&TEXT(B17,\"0\")),"
           f"IF(B9>={IN('t_watch')},\"WATCHLIST — resolve the open red flags first\",\"AVOID — score below your threshold\")))))")
c = put(wd, "B4", verdict, "calc"); c.font = f_big
wd.merge_cells("B4:F4")
wd.row_dimensions[4].height = 30
hdr(wd, 6, 1, ["Headline", "Value", "", "What drives it"])
rows_def = [
    (8, "Score needed to invest", f"={IN('t_inv')}", '0.00', "Inputs"),
    (9, "Overall score (out of 5)", f"={ref('Scorecard','D'+str(SC_TOTAL))}", '0.00', "Scorecard"),
    (10, "Open red flags", f"={ref('Red Flags','I'+str(RF_OPEN))}", '0', "Red Flags"),
    (11, "Confirmed kill-switch flags", f"={ref('Red Flags','I'+str(RF_KILL))}", '0', "Red Flags"),
    (12, "Management questions: open / unsatisfactory", f"={ref('Questions','E'+str(Q_OPEN))}&\" open / \"&{ref('Questions','E'+str(Q_BAD))}&\" unsatisfactory\"", None, "Questions"),
    (13, "Current share price (₹)", f"={IN('price')}", RS, "Inputs"),
    (14, "Value per share — bear (₹)", f"={ref('Valuation','B'+str(VS['final']))}", RS, "Valuation, after governance discount"),
    (15, "Value per share — base (₹)", f"={ref('Valuation','C'+str(VS['final']))}", RS, "Valuation, after governance discount"),
    (16, "Value per share — bull (₹)", f"={ref('Valuation','D'+str(VS['final']))}", RS, "Valuation, after governance discount"),
    (17, "Buy-below price (₹)", f"={ref('Valuation','E'+str(VS['buy']))}", RS, "Probability-weighted value less margin of safety"),
    (18, "Probability-weighted value (₹)", f"={ref('Valuation','E'+str(VS['pw']))}", RS, "Valuation"),
    (19, "Upside / (downside) to weighted value", f"={ref('Valuation','E'+str(VS['pwup']))}", '+0%;-0%;0%', "Valuation"),
    (20, "EV / EBITDA, latest 12 months", f"={ref('Valuation','E'+str(VS['evx_ttm']))}", MULT, "Valuation"),
    (21, "Himadri market cap / EBITDA", f"={ref('Peers','N'+str(P['HSCL']))}", MULT, "Peers"),
    (22, "Carbon black EBITDA per tonne, FY26 (₹)", f"={IN('ebt0')}", '#,##0', "AR Data; base case assumes recovery to the Inputs target"),
    (23, "Net debt (₹ Cr)", f"={IN('netdebt')}", CR0, "Inputs"),
    (24, "Governance discount applied", f"={IN('govdisc')}", PCT, "Inputs"),
]
for rr, lab, f, fmt, src in rows_def:
    put(wd, f"A{rr}", lab, bold=rr in (9, 17))
    c = put(wd, f"B{rr}", f, "link", fmt)
    if rr in (9, 17): c.fill = fill_out; c.font = Font(name=F, size=11, bold=True, color=GREEN)
    put(wd, f"D{rr}", src, "note")
hdr(wd, 6, 6, ["Scorecard category", "Score", "Weight"])
for i, (cat, w) in enumerate(CATS):
    rr = 7 + i
    put(wd, f"F{rr}", cat)
    put(wd, f"G{rr}", f"={ref('Scorecard','C'+str(CAT0+i))}", "link", '0.00')
    put(wd, f"H{rr}", f"={ref('Scorecard','B'+str(CAT0+i))}", "link", PCT)
wd.conditional_formatting.add("G7:G12", CellIsRule(operator="greaterThanOrEqual", formula=["3.75"], fill=PatternFill("solid", fgColor="C6EFCE")))
wd.conditional_formatting.add("G7:G12", CellIsRule(operator="lessThan", formula=["2.75"], fill=PatternFill("solid", fgColor="F8CBAD")))
r = 26
section(wd, r, "How to read this (my summary as of Dec 2026 — update as you go)", 8); r += 1
for t in [
    "Business: India's largest carbon black maker (880 kt) plus captive power; a cost-plus converter whose rupee spread per tonne follows industry utilisation. EBITDA/t fell from ≈₹20k (FY24–FY25) to ≈₹14.9k (FY26).",
    "Aquapharm (bought for ₹3,851 Cr in 2024) earns little: FY26 revenue −29% and EBITDA −61% vs the acquisition case; segment EBIT ₹17 Cr.",
    "Balance sheet: net debt ₹4,537 Cr; interest took 39% of FY26 EBITDA. Recovery in EBITDA/t plus debt reduction is the equity story.",
    "Governance: family commission ≈₹19 Cr a year, ₹34–45 Cr licence fee to a group company, ≈₹464 Cr in group-company shares, institutions outvoted on Sec 185/186. No pledges; audits clean.",
    "Valuation: cheap on EBITDA vs Himadri, but the base case needs EBITDA/t back to ₹17,500. Use the sensitivity table on Valuation to see what the price implies.",
    "This workbook is an analysis aid built from public filings, not investment advice. Check any figure you rely on against the filing.",
]:
    put(wd, f"A{r}", "• " + t); wd.merge_cells(f"A{r}:H{r}"); wd[f"A{r}"].alignment = wrap; wd.row_dimensions[r].height = 30; r += 1
widths(wd, {"A": 44, "B": 16, "C": 3, "D": 44, "E": 3, "F": 22, "G": 10, "H": 10})

# =====================================================================
# Read Me
# =====================================================================
wm = ws_["Read Me"]
title(wm, "How to use this workbook")
r = 3
hdr(wm, r, 1, ["Colour code", "Meaning"]); r += 1
for txt, font, fill, meaning in [
    ("1,234", f_in, None, "Blue text: hardcoded input or data (from a filing or Screener)"),
    ("1,234", f_calc, None, "Black text: formula"),
    ("1,234", f_link, None, "Green text: formula pulling from another sheet"),
    ("1,234", f_in, fill_key, "Yellow fill: key assumption, estimate or judgement — these are the cells to change"),
    ("1,234", f_calc, fill_out, "Light green fill: key output")]:
    c = wm.cell(row=r, column=1, value=txt); c.font = font
    if fill: c.fill = fill
    put(wm, f"B{r}", meaning); r += 1
r += 1
hdr(wm, r, 1, ["Sheet", "What it does"]); r += 1
for n, d in [
    ("Decision", "One-page verdict: score, valuation range, buy-below price, open red flags. Nothing to edit here."),
    ("Inputs", "Share price, net debt, haircut on group shares, governance discount, margin of safety, bear/base/bull assumptions (volume, EBITDA per tonne, Aquapharm, capex, debt), thresholds."),
    ("Scorecard", f"{len(SCROWS)} parameters in 6 categories, each scored 1–5. Edit the thresholds, weights, overrides and judgement scores."),
    ("Red Flags", f"{len(FLAGS)} governance and business risks. Update severity, likelihood and status. RF4 (using PCBL's balance sheet for group purposes) is the kill switch."),
    ("Questions", f"{len(QS)} questions for management or the AGM. Record answers and status; unsatisfactory answers lower the score."),
    ("Valuation", "Segment EBITDA build (tonnes × EBITDA/t + Aquapharm), 5-year FCFE DCF with interest and debt repayment, exit P/E, probability-weighted value, buy-below price, EBITDA/t × multiple sensitivity."),
    ("Products", "Product line-up, raw materials, feedstock sensitivity calculator and grid, substitution and competition threats, moat check, KPIs."),
    ("Product History", "FY06–FY11 quantity disclosures (capacity, production, sales, feedstock tonnes and ₹), FY13–FY26 series, ₹/kg realisation, feedstock price, spread, yield, pass-through, utilisation, extrapolation to today."),
    ("Financials", "FY15–FY26 + latest 12 months from Screener (consolidated), margins, returns, leverage, cash flow, working capital, standalone raw-material ratio vs margin."),
    ("Quarterly", "Last 13 quarters, quarterly margin chart, first-half comparison, shareholding."),
    ("AR Data", "Exact annual-report figures: segments, volumes, Aquapharm, licence fee, commission, KMP pay, group-company shares, feedstock tonnes; derived EBITDA per tonne."),
    ("Peers", "Listed Indian peers on margins, returns, receivables and valuation, plus unlisted and global competitors."),
    ("Feedback Log", "Record each change you ask for."),
    ("Sources", "Where every block of data came from.")]:
    put(wm, f"A{r}", n, bold=True); put(wm, f"B{r}", d); wm[f"B{r}"].alignment = wrap; r += 1
r += 1
hdr(wm, r, 1, ["Routine", "Steps"]); r += 1
for n, d in [
    ("Before any buy decision", "Update the share price on Inputs. Read the verdict on Decision."),
    ("After new quarterly results", "Update Quarterly and the TTM column on Financials; update EBITDA per tonne and volumes on Inputs if the trend changes."),
    ("After a management answer", "Set the status on Questions, then update the linked red flag on Red Flags."),
    ("If you disagree with a score", "Type your own score (1–5) in the Override column on Scorecard and write why."),
    ("To change how much each area matters", "Edit category weights at the bottom of Scorecard (they should add to 100%).")]:
    put(wm, f"A{r}", n, bold=True); put(wm, f"B{r}", d); wm[f"B{r}"].alignment = wrap; r += 1
widths(wm, {"A": 34, "B": 120})

# =====================================================================
# Feedback Log
# =====================================================================
wf = ws_["Feedback Log"]
title(wf, "Feedback and change log", "Add a row for each change. The first row shows the format.")
hdr(wf, 4, 1, ["Date", "Requested by", "Change requested", "Sheets changed", "Effect on verdict", "Version"])
for col, v in zip("ABCDEF", ["2026-12-12", "Analysis", "Initial build from Phases 1–4: financials, AR data, product history, peers, segment-based valuation, scorecard, red flags, questions", "All", "Baseline", "v1"]):
    put(wf, f"{col}5", v, "in"); wf[f"{col}5"].alignment = wrap
widths(wf, {"A": 12, "B": 16, "C": 70, "D": 24, "E": 30, "F": 9})

# =====================================================================
# Sources
# =====================================================================
wsrc = ws_["Sources"]
title(wsrc, "Sources")
r = 3
hdr(wsrc, r, 1, ["Data", "Source"]); r += 1
for a, b in [
    ("Financials, Quarterly", "screener.in/company/PCBL/consolidated/ and /company/PCBL/ (standalone), fetched Dec 2026"),
    ("Peers", "screener.in: PCBL, HSCL, RAIN, NOCIL, OCCLLTD, JGCHEM, IONEXCHANG, CHEMBONDCH (consolidated), fetched Dec 2026"),
    ("AR Data", "PCBL annual / integrated reports FY2021-22 to FY2025-26 (pcblltd.com): segment notes, related-party notes, note 4(a) investments, note 28 fair value, Board's report, BRSR; Reg 23(9) half-yearly related-party filings"),
    ("Aquapharm", "Investor presentation on the acquisition (Feb 2024, exchange intimation); AR FY24 business-combination note; AR FY26 Aquapharm page and consolidated notes; Q4 FY26 and Q2 FY27 concall transcripts"),
    ("Product History", "Annual reports FY2006-07 to FY2010-11 (quantitative information schedules: capacity, production, sales, raw materials consumed), FY12–FY26 segment notes and MD&A volumes"),
    ("Red flags and votes", "Reg 44(3) voting results and scrutinizer reports 2016–2026, postal ballot notices (2019, 2024), GDPL scheme papers (2016–17), annual reports FY11–FY26"),
    ("Net debt", "AR FY26 Board's report: net borrowings ₹4,537 Cr"),
    ("Competitors", "Company and press sources listed on Peers sheet (epsiloncarbon.com, european-rubber-journal.com, birlacarbon.com, gminsights.com, mordorintelligence.com, statista.com) — verification level marked"),
    ("Caveat", "Some older PDFs were scanned and read by OCR. Estimates are marked in yellow or with comments. Check any figure you rely on against the original filing.")]:
    put(wsrc, f"A{r}", a, bold=True); put(wsrc, f"B{r}", b); wsrc[f"B{r}"].alignment = wrap; r += 1
widths(wsrc, {"A": 30, "B": 130})

for w in wb.worksheets:
    w.sheet_properties.tabColor = {"Decision": "1F3864", "Inputs": "FFC000", "Scorecard": "FFC000", "Red Flags": "C00000", "Questions": "C00000"}.get(w.title, "70AD47" if w.title in ("Products", "Product History") else "A6A6A6")
wb.save(OUT)
print("saved", OUT)
