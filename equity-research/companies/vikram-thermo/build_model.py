"""Build the Vikram Thermo investment decision workbook."""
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
vt = json.load(open(os.path.join(HERE, "data", "vt_screener.json")))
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
# Financials (Screener, ₹ crore, rounded)
# =====================================================================
ws = ws_["Financials"]
title(ws, "Financial history (Screener.in, standalone, ₹ crore)",
      "Blue = data from Screener (rounded to ₹1 Cr). Black = formulas. FY15–FY23 include the aroma unit; Screener restates FY24 onwards to continuing pharma operations.")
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
put(ws, f"A{r}", "Exceptional items to add back")
for c in cols: put(ws, f"{c}{r}", 0, "in", CR)
put(ws, f"{FCOL['FY25']}{r}", 25.34, "in", CR, note="FY25 non-cash 'loss on transfer of net assets on demerger' of ₹25.34 Cr (AR 2024-25, exceptional item). Not tax-deductible.")
FR["Exceptional"] = r; r += 1
put(ws, f"A{r}", "Adjusted net profit", bold=True)
for c in cols: put(ws, f"{c}{r}", f"={c}{FR['Net profit (reported)']}+{c}{FR['Exceptional']}", "calc", CR)
FR["AdjPAT"] = r; r += 2
section(ws, r, "Margins and growth", 14); r += 1
for lab, f in [("Sales growth", lambda c, p: f"=IF({p}{FR['Sales']}=0,\"\",{c}{FR['Sales']}/{p}{FR['Sales']}-1)" if p else None),
               ("EBITDA margin", lambda c, p: f"=IF({c}{FR['Sales']}=0,\"\",{c}{FR['EBITDA']}/{c}{FR['Sales']})"),
               ("Adjusted net margin", lambda c, p: f"=IF({c}{FR['Sales']}=0,\"\",{c}{FR['AdjPAT']}/{c}{FR['Sales']})"),
               ("Adjusted PAT growth", lambda c, p: f"=IF({p}{FR['AdjPAT']}<=0,\"\",{c}{FR['AdjPAT']}/{p}{FR['AdjPAT']}-1)" if p else None),
               ("Effective tax rate", lambda c, p: f"=IF({c}{FR['Profit before tax']}<=0,\"\",1-{c}{FR['Net profit (reported)']}/{c}{FR['Profit before tax']})")]:
    put(ws, f"A{r}", lab)
    for i, c in enumerate(cols):
        p = cols[i - 1] if i > 0 else None
        if lab in ("Sales growth", "Adjusted PAT growth") and c == FCOL["TTM"]:
            continue  # TTM vs FY26 not a like-for-like growth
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
FR["D/E"] = r; r += 2
section(ws, r, "Cash flow", 14); r += 1
for key, lab in [("Cash from Operating Activity", "Cash from operations (CFO)"), ("Cash from Investing Activity", "Cash from investing"),
                 ("Cash from Financing Activity", "Cash from financing"), ("Free Cash Flow", "Free cash flow (Screener)")]:
    put(ws, f"A{r}", lab)
    s = series(vt, "cash-flow", key)
    for y, c in zip(YRS[:-1], cols[:-1]): put(ws, f"{c}{r}", s.get(y), "in", CR0)
    FR[lab] = r; r += 1
put(ws, f"A{r}", "CFO / adjusted PAT")
for c in cols[:-1]: put(ws, f"{c}{r}", f"=IF({c}{FR['AdjPAT']}<=0,\"\",{c}{FR['Cash from operations (CFO)']}/{c}{FR['AdjPAT']})", "calc", '0.00')
FR["CFO/PAT"] = r; r += 2
section(ws, r, "Working capital (days, Screener)", 14); r += 1
for key, lab in [("Debtor Days", "Receivable days"), ("Inventory Days", "Inventory days"), ("Days Payable", "Payable days"),
                 ("Cash Conversion Cycle", "Cash conversion cycle")]:
    put(ws, f"A{r}", lab)
    s = series(vt, "ratios", key)
    for y, c in zip(YRS[:-1], cols[:-1]): put(ws, f"{c}{r}", s.get(y), "in", DAYS)
    FR[lab] = r; r += 1
r += 1
put(ws, f"A{r}", "Source: screener.in/company/530477/ (standalone), fetched Dec 2026. Figures are rounded to ₹1 Cr, so small ratios can be noisy; exact annual-report figures for FY22–FY26 are on the 'AR Data' sheet.", "note")
FIN_NOTE_ROW = r
widths(ws, {"A": 38, **{c: 9 for c in cols}})
ws.freeze_panes = "B5"
# chart
ch = BarChart(); ch.type = "col"; ch.title = "Revenue and adjusted PAT (₹ Cr)"
ch.add_data(Reference(ws, min_col=7, max_col=14, min_row=FR["Sales"]), from_rows=True, titles_from_data=False)
ch.add_data(Reference(ws, min_col=7, max_col=14, min_row=FR["AdjPAT"]), from_rows=True, titles_from_data=False)
ch.series[0].tx = None; ch.series[1].tx = None
from openpyxl.chart.series import SeriesLabel
ch.series[0].tx = SeriesLabel(v="Revenue"); ch.series[1].tx = SeriesLabel(v="Adjusted PAT")
ch.set_categories(Reference(ws, min_col=7, max_col=14, min_row=4))
ch.roundedCorners = False; ch.legend.position = "b"; ch.legend.overlay = False; ch.title.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False; ch.height = 7.5; ch.width = 16
ws.add_chart(ch, f"P5")
lc = LineChart(); lc.title = "EBITDA margin"
lc.add_data(Reference(ws, min_col=7, max_col=14, min_row=FR["EBITDA margin"]), from_rows=True, titles_from_data=False)
lc.series[0].tx = SeriesLabel(v="EBITDA margin")
lc.set_categories(Reference(ws, min_col=7, max_col=14, min_row=4))
lc.roundedCorners = False; lc.legend = None; lc.title.overlay = False
lc.x_axis.delete = False; lc.y_axis.delete = False; lc.y_axis.number_format = '0%'; lc.height = 7.5; lc.width = 16
ws.add_chart(lc, "P22")

# =====================================================================
# AR Data (exact figures from annual reports)
# =====================================================================
wa = ws_["AR Data"]
title(wa, "Annual-report figures (exact, ₹ crore unless stated)",
      "Blue = taken from the company's annual reports (FY22–FY24 include the aroma unit; FY25–FY26 are continuing operations). Black = formulas.")
AY = ["FY22", "FY23", "FY24", "FY25", "FY26"]
ac = ["B", "C", "D", "E", "F"]
AC = dict(zip(AY, ac))
hdr(wa, 4, 1, ["₹ crore"] + AY + ["Source / note"])
A = {}
r = 5
data = [
    ("Revenue", [92.6, 111.5, 126.4, 126.2, 134.1], CR, "Statement of profit and loss"),
    ("Raw materials as % of revenue", [0.629, 0.510, 0.491, 0.406, 0.323], PCT, "Cost of materials consumed / revenue"),
    ("Operating margin (company's figure)", [0.157, 0.235, 0.297, 0.370, 0.403], PCT, "EBITDA excluding other income / revenue"),
    ("PAT (continuing operations)", [8.7, 16.9, 25.4, 33.8, 38.5], CR, "FY25 excludes the ₹25.34 Cr demerger write-off"),
    ("Cash from operations", [6.0, 13.1, 23.2, 23.6, 51.6], CR, "Cash-flow statement"),
    ("Exports", [16.0, 26.4, 34.2, 39.8, 36.5], CR, "Directors' report / MD&A"),
    ("Trade receivables, net", [23.6, 33.4, 39.3, 44.2, 46.0], CR, "Balance sheet"),
    ("R&D spend (₹ lakh)", [9.0, 7.3, 16.1, 27.8, 46.8], CR, "Section 134 annexure (statutory R&D disclosure)"),
]
for lab, vals, fmt, src in data:
    put(wa, f"A{r}", lab)
    for c, v in zip(ac, vals): put(wa, f"{c}{r}", v, "in", fmt)
    put(wa, f"G{r}", src, "note"); A[lab] = r; r += 1
r += 1
section(wa, r, "Derived", 7); r += 1
for lab, fm, fmt in [
    ("EBITDA", lambda c: f"={c}{A['Revenue']}*{c}{A[chr(79)+'perating margin (company'+chr(39)+'s figure)']}", CR),
    ("Export share of revenue", lambda c: f"={c}{A['Exports']}/{c}{A['Revenue']}", PCT),
    ("Receivable days (net receivables)", lambda c: f"={c}{A['Trade receivables, net']}/{c}{A['Revenue']}*365", DAYS),
    ("R&D as % of revenue", lambda c: f"={c}{A['R&D spend (₹ lakh)']}/100/{c}{A['Revenue']}", '0.00%'),
    ("CFO / PAT", lambda c: f"={c}{A['Cash from operations']}/{c}{A['PAT (continuing operations)']}", '0.00'),
    ("Net margin", lambda c: f"={c}{A['PAT (continuing operations)']}/{c}{A['Revenue']}", PCT)]:
    put(wa, f"A{r}", lab)
    for c in ac: put(wa, f"{c}{r}", fm(c), "calc", fmt)
    A[lab] = r; r += 1
put(wa, f"A{r}", "CFO / PAT, FY23–FY26 combined", bold=True)
put(wa, f"F{r}", f"=SUM(C{A['Cash from operations']}:F{A['Cash from operations']})/SUM(C{A['PAT (continuing operations)']}:F{A['PAT (continuing operations)']})", "calc", '0.00')
A["CFO/PAT 4y"] = r; r += 2

section(wa, r, "Capital advances (the ₹33.6 Cr prepaid capex)", 7); r += 1
for lab, vals, fmt, src in [
    ("Advances for property, plant & equipment", [None, None, 4.1, 37.8, 33.6], CR, "Note 6 / note 3A; equals full contract value per note 40"),
    ("Actual additions to fixed assets", [None, None, None, 6.8, 15.0], CR, "Note 3 (PPE schedule)")]:
    put(wa, f"A{r}", lab)
    for c, v in zip(ac, vals):
        if v is not None: put(wa, f"{c}{r}", v, "in", fmt)
    put(wa, f"G{r}", src, "note"); A[lab] = r; r += 1
put(wa, f"A{r}", "Capital advances as % of total assets")
for y in ["FY24", "FY25", "FY26"]:
    c = AC[y]
    put(wa, f"{c}{r}", f"={c}{A['Advances for property, plant & equipment']}/{ref('Financials', FCOL[y] + str(FR['Total assets']))}", "calc", PCT)
put(wa, f"G{r}", "Total assets from Screener (Financials sheet)", "note")
A["Adv%TA"] = r; r += 1
put(wa, f"A{r}", "Capital advances as multiple of PAT")
for y in ["FY24", "FY25", "FY26"]:
    c = AC[y]; put(wa, f"{c}{r}", f"={c}{A['Advances for property, plant & equipment']}/{c}{A['PAT (continuing operations)']}", "calc", '0.00"x"')
A["Adv/PAT"] = r; r += 2

section(wa, r, "Receivable quality (FY26)", 7); r += 1
for lab, v, fmt, src, cols_ in [
    ("Gross trade receivables", 50.6, CR, "Note 10, FY26", ["F"]),
    ("Credit-impaired receivables", 8.98, CR, "Overdue 3+ months", ["F"]),
    ("Bad-debt allowance", None, CR, "Up from ₹2.55 Cr (FY25) to ₹4.68 Cr (FY26)", ["E", "F"])]:
    put(wa, f"A{r}", lab)
    if lab == "Bad-debt allowance":
        put(wa, f"E{r}", 2.55, "in", CR); put(wa, f"F{r}", 4.68, "in", CR)
    else:
        put(wa, f"F{r}", v, "in", fmt)
    put(wa, f"G{r}", src, "note"); A[lab] = r; r += 1
put(wa, f"A{r}", "Credit-impaired as % of gross receivables")
put(wa, f"F{r}", f"=F{A['Credit-impaired receivables']}/F{A['Gross trade receivables']}", "calc", PCT); A["CI%"] = r; r += 1
put(wa, f"A{r}", "Receivable days (gross)")
put(wa, f"F{r}", f"=F{A['Gross trade receivables']}/F{A['Revenue']}*365", "calc", DAYS); A["GrossDays"] = r; r += 2

section(wa, r, "Related party: balance owed by Vikram Aroma", 7); r += 1
put(wa, f"A{r}", "Balance outstanding"); put(wa, f"E{r}", 5.80, "in", CR); put(wa, f"F{r}", 5.16, "in", CR)
put(wa, f"G{r}", "Related-party note; annual report's related-party loans table shows nil", "note"); A["RPbal"] = r; r += 1
put(wa, f"A{r}", "Interest earned from Vikram Aroma"); put(wa, f"E{r}", 0.2507, "in", '0.00'); put(wa, f"F{r}", 0.2943, "in", '0.00')
A["RPint"] = r; r += 1
put(wa, f"A{r}", "Balance as % of PAT")
for c in ["E", "F"]: put(wa, f"{c}{r}", f"={c}{A['RPbal']}/{c}{A['PAT (continuing operations)']}", "calc", PCT)
A["RP%"] = r; r += 2

section(wa, r, "Promoter (KMP) pay", 7); r += 1
put(wa, f"A{r}", "Total KMP remuneration (₹ lakh)")
for c, v in zip(ac, [141, 233, 278, 505, 595]): put(wa, f"{c}{r}", v, "in", CR0)
put(wa, f"G{r}", "MGT-7 annual returns and annual reports", "note"); A["KMP"] = r; r += 1
put(wa, f"A{r}", "KMP pay as % of PAT")
for c in ac: put(wa, f"{c}{r}", f"={c}{A['KMP']}/100/{c}{A['PAT (continuing operations)']}", "calc", PCT)
A["KMP%"] = r; r += 1
put(wa, f"A{r}", "KMP pay growth vs FY22")
for c in ac[1:]: put(wa, f"{c}{r}", f"={c}{A['KMP']}/$B{A['KMP']}", "calc", '0.0"x"')
A["KMPx"] = r; r += 2

section(wa, r, "Net cash, 31 Mar 2026", 7); r += 1
for lab, v in [("Liquid mutual funds", 20.0), ("Margin-money deposits", 11.5), ("Cash and bank", 4.8), ("Term debt", 4.6)]:
    put(wa, f"A{r}", lab); put(wa, f"F{r}", v, "in", CR); A[lab] = r; r += 1
put(wa, f"A{r}", "Net cash", bold=True)
put(wa, f"F{r}", f"=F{A['Liquid mutual funds']}+F{A['Margin-money deposits']}+F{A['Cash and bank']}-F{A['Term debt']}", "calc", CR)
put(wa, f"G{r}", "Margin deposits may be lien-marked against bank limits", "note"); A["NetCash"] = r; r += 2

section(wa, r, "Raw-material sensitivity: EBITDA margin if raw materials return to a given % of revenue", 7); r += 1
put(wa, f"A{r}", "Raw materials % of revenue"); put(wa, f"B{r}", "Implied EBITDA margin", "b"); put(wa, f"C{r}", "Like year", "b"); r += 1
A["RMgrid"] = r
for x, like in [(0.30, ""), (0.323, "FY26"), (0.35, ""), (0.406, "FY25"), (0.45, ""), (0.491, "FY24"), (0.51, "FY23"), (0.55, "")]:
    put(wa, f"A{r}", x, "in", PCT)
    put(wa, f"B{r}", f"=$F${A[chr(79)+'perating margin (company'+chr(39)+'s figure)']}+($F${A['Raw materials as % of revenue']}-A{r})", "calc", PCT)
    put(wa, f"C{r}", like, "note"); r += 1
put(wa, f"A{r}", "Assumes every point of raw-material cost comes straight off the margin, with no price pass-through. Real outcomes sit between this and full pass-through.", "note")
A["RM_at_FY24"] = A["RMgrid"] + 5
widths(wa, {"A": 44, "B": 11, "C": 11, "D": 11, "E": 11, "F": 11, "G": 62})
wa.freeze_panes = "B5"

# =====================================================================
# Quarterly
# =====================================================================
wq = ws_["Quarterly"]
title(wq, "Quarterly results (Screener, ₹ crore, rounded)", "Jun 2024 includes the ₹24–25 Cr demerger write-off in other income.")
QY = vt["quarters"]["hdr"]
qc = [CL(2 + i) for i in range(len(QY))]
hdr(wq, 4, 1, ["₹ crore"] + QY)
Q = {}
r = 5
for key, lab in [("Sales", "Sales"), ("Expenses", "Expenses"), ("Other Income", "Other income"), ("Depreciation", "Depreciation"),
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
put(wq, f"A{r}", "H1 FY27 net profit"); put(wq, f"B{r}", f"={qc[iJ26]}{Q['Net profit']}+{qc[iS26]}{Q['Net profit']}", "calc", CR0); Q["H1p"] = r; r += 1
put(wq, f"A{r}", "Company figure: H1 FY27 revenue ₹82.2 Cr, up 30% (results for quarter ended 30-09-2026). Screener's rounding gives a slightly different %.", "note"); r += 2
section(wq, r, "Shareholding (%)", 14); r += 1
SY = vt["shareholding"]["hdr"]
hdr(wq, r, 1, ["Quarter"] + SY, fill=fill_sub, font=f_b); r += 1
for key in ["Promoters", "DIIs", "Public", "No. of Shareholders"]:
    put(wq, f"A{r}", key)
    s = series(vt, "shareholding", key)
    for y, c in zip(SY, [CL(2 + i) for i in range(len(SY))]):
        v = s.get(y)
        put(wq, f"{c}{r}", v / 100 if key != "No. of Shareholders" and v is not None else v, "in", PCT if key != "No. of Shareholders" else '#,##0')
    Q[key] = r; r += 1
put(wq, f"A{r}", "Promoter shares pledged: nil in every filing since 2016.", "note")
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
title(wp, "Peer comparison (Screener, latest 12 months, ₹ crore)",
      "No listed Indian company sells the same products (Colorcon India, Ideal Cures and Signet are private). These are the nearest listed businesses.")
hdr(wp, 4, 1, ["Company", "What they make", "Sales TTM", "EBITDA TTM", "PAT TTM", "Gross margin TTM", "EBITDA margin",
               "Net margin", "ROCE", "ROE", "Receivable days FY26", "Market cap", "P/E", "Market cap / EBITDA",
               "EBITDA margin FY21", "EBITDA margin change FY21→TTM"])
BIZ = {"530477": "Coating polymers, ready-mix coatings", "SIGACHI": "Microcrystalline cellulose excipient",
       "NATCAPSUQ": "Empty capsule shells", "NITTAGELA": "Gelatin and collagen", "IONEXCHANG": "Resins, mainly water treatment",
       "FINEORG": "Food and plastic additives", "CLEAN": "Process-IP specialty chemicals", "544371": "Aroma chemicals (demerged sibling)"}
def pct(s):
    try: return float(str(s).replace("%", "").replace(",", "").replace("₹", "").replace("Cr.", "").strip()) / 100
    except: return None
def crn(s):
    try: return float(str(s).replace(",", "").replace("₹", "").replace("Cr.", "").strip())
    except: return None
P = {}
r = 5
order = ["530477", "CLEAN", "NITTAGELA", "FINEORG", "SIGACHI", "NATCAPSUQ", "IONEXCHANG", "544371"]
for code in order:
    d = peers[code]
    sal = series(d, "profit-loss", "Sales"); op = series(d, "profit-loss", "Operating Profit"); npf = series(d, "profit-loss", "Net Profit")
    opm = series(d, "profit-loss", "OPM %")
    mat = (d["sched"]["profit-loss"] or {}).get("Material Cost %", {})
    gm = mat.get("TTM")
    gm = 1 - pct(gm) if gm not in (None, "") else None
    dd = series(d, "ratios", "Debtor Days").get("Mar 2026")
    name = d["name"].replace(" Ltd", "")
    put(wp, f"A{r}", name, bold=(code == "530477")); put(wp, f"B{r}", BIZ[code])
    put(wp, f"C{r}", sal.get("TTM"), "in", CR0); put(wp, f"D{r}", op.get("TTM"), "in", CR0); put(wp, f"E{r}", npf.get("TTM"), "in", CR0)
    put(wp, f"F{r}", gm, "in", PCT)
    put(wp, f"G{r}", f"=IF(C{r}=0,\"\",D{r}/C{r})", "calc", PCT)
    put(wp, f"H{r}", f"=IF(C{r}=0,\"\",E{r}/C{r})", "calc", PCT)
    put(wp, f"I{r}", pct(d["top"].get("ROCE")), "in", PCT); put(wp, f"J{r}", pct(d["top"].get("ROE")), "in", PCT)
    put(wp, f"K{r}", dd, "in", DAYS)
    put(wp, f"L{r}", crn(d["top"].get("Market Cap")), "in", CR0)
    put(wp, f"M{r}", f"=IF(E{r}<=0,\"n.m.\",L{r}/E{r})", "calc", MULT)
    put(wp, f"N{r}", f"=IF(D{r}<=0,\"n.m.\",L{r}/D{r})", "calc", MULT)
    o21 = opm.get("Mar 2021")
    if o21 is not None and code != "544371": put(wp, f"O{r}", o21 / 100, "in", PCT)
    if code != "544371": put(wp, f"P{r}", f"=G{r}-O{r}", "calc", '+0.0%;-0.0%;0.0%')
    P[code] = r; r += 1
first_peer, last_peer = P["CLEAN"], P["IONEXCHANG"]
put(wp, f"A{r}", "Peer median (excl. Vikram Thermo and Vikram Aroma)", bold=True)
for c in "FGHIJKMN":
    put(wp, f"{c}{r}", f"=MEDIAN({c}{first_peer}:{c}{last_peer})", "calc", MULT if c in "MN" else (DAYS if c == "K" else PCT))
P["median"] = r; r += 1
put(wp, f"A{r}", "Vikram Thermo minus peer median", bold=True)
for c in "FGHIJ":
    put(wp, f"{c}{r}", f"={c}{P['530477']}-{c}{P['median']}", "calc", '+0.0%;-0.0%;0.0%')
put(wp, f"K{r}", f"=K{P['530477']}-K{P['median']}", "calc", '+0;-0;0')
for c in "MN":
    put(wp, f"{c}{r}", f"={c}{P['530477']}/{c}{P['median']}-1", "calc", '+0%;-0%;0%')
P["diff"] = r; r += 1
put(wp, f"A{r}", "Vikram Thermo rank on EBITDA margin (1 = highest)", bold=True)
put(wp, f"G{r}", f"=RANK(G{P['530477']},G{P['530477']}:G{last_peer})", "calc", '0')
P["rank"] = r; r += 2
section(wp, r, "Global excipient benchmarks (not in the formulas; for context)", 16); r += 1
for name, biz, txt, src in [
    ("Ashland Life Sciences", "Excipients, tablet coatings, injectables", "Adjusted EBITDA margin about 32–33% a quarter in FY25; management called a full-year margin above 30% a first for the segment", "investor.ashland.com, Q3 and Q4 FY2025 results"),
    ("Evonik Care (includes Health Care / Eudragit)", "Closest direct competitor to DRUGCOAT", "Adjusted EBITDA margin about 16–20%; Health Care not reported separately", "evonik.com, Q3 2025, Q4 2025 and Q2 2026 results"),
    ("Colorcon / Ideal Cures (India)", "Film-coat ready-mixes (DRCOAT competitors)", "Private; no margin figures. Ideal Cures revenue listed only as a ₹200–300 Cr range", "tofler.in")]:
    put(wp, f"A{r}", name, bold=True); put(wp, f"B{r}", biz); put(wp, f"C{r}", txt)
    put(wp, f"L{r}", src, "note"); r += 1
r += 1
put(wp, f"A{r}", "Source: screener.in (consolidated where available; Vikram Thermo and Vikram Aroma standalone), fetched Dec 2026. Gross margin = 1 − material cost %.", "note")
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
hdr(wi, 4, 1, ["Market data and base year", "Value", "Unit", "Source / note"])
r = 5
for key, lab, val, fmt, unit, note, kind, keyc in [
    ("price", "Current share price", 306, RS, "₹", "Screener, Dec 2026. Update before every decision.", "in", True),
    ("shares", "Shares outstanding", 3.1358, '0.0000', "crore", "3,13,57,850 shares after 2022 bonus and FY25 demerger (unchanged)", "in", False),
    ("mcap", "Market cap", None, CR0, "₹ Cr", "Price × shares", "calc", False),
    ("netcash", "Net cash, 31 Mar 2026", f"={ref('AR Data', 'F' + str(A['NetCash']))}", CR, "₹ Cr", "AR Data sheet", "link", False),
    ("advval", "Value of capital advances to add to equity value", 0, CR, "₹ Cr", "0 = assume the ₹33.6 Cr advances become plant already captured in the forecast. Raise it only if you think they are a separate recoverable asset.", "in", True),
    ("rev0", "Base-year revenue (FY26)", f"={ref('AR Data', 'F' + str(A['Revenue']))}", CR, "₹ Cr", "AR Data", "link", False),
    ("ebm0", "Base-year EBITDA margin (FY26)", f"={ref('AR Data', 'F' + str(A[chr(79)+'perating margin (company'+chr(39)+'s figure)']))}", PCT, "%", "AR Data", "link", False),
    ("pat0", "Base-year PAT (FY26)", f"={ref('AR Data', 'F' + str(A['PAT (continuing operations)']))}", CR, "₹ Cr", "AR Data", "link", False),
    ("pat_ttm", "PAT, latest 12 months", f"={ref('Financials', FCOL['TTM'] + str(FR['AdjPAT']))}", CR, "₹ Cr", "Financials (Screener TTM)", "link", False),
    ("ebitda_ttm", "EBITDA, latest 12 months", f"={ref('Financials', FCOL['TTM'] + str(FR['EBITDA']))}", CR, "₹ Cr", "Financials (Screener TTM)", "link", False),
    ("tax", "Tax rate", 0.2517, PCT, "%", "Section 115BAA rate incl. surcharge and cess", "in", False),
    ("govdisc", "Governance discount on intrinsic value", 0.15, PCT, "%", "Your haircut for the red flags. Lower it as questions are answered satisfactorily.", "in", True),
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
    ("g1", "Revenue growth FY27", (0.15, 0.25, 0.30), PCT, "H1 FY27 grew about 30%"),
    ("g2", "Revenue growth FY28", (0.10, 0.18, 0.22), PCT, ""),
    ("g3", "Revenue growth FY29", (0.08, 0.15, 0.20), PCT, ""),
    ("g4", "Revenue growth FY30", (0.08, 0.13, 0.18), PCT, ""),
    ("g5", "Revenue growth FY31", (0.08, 0.12, 0.15), PCT, ""),
    ("ebm", "Long-run EBITDA margin (reached by FY29)", (0.26, 0.35, 0.40), PCT, "Bear ≈ raw materials back near FY24 levels; bull = today's margin holds. See AR Data raw-material grid."),
    ("da", "Depreciation, % of revenue", (0.03, 0.03, 0.03), PCT, "FY26 ≈ 2.5%; rising as new plant is commissioned"),
    ("capex", "Capex, % of revenue", (0.08, 0.06, 0.05), PCT, "FY26 additions ≈ 11% incl. R&D centre; ₹33.6 Cr is already prepaid"),
    ("nwc", "Working capital, % of each extra ₹ of revenue", (0.30, 0.25, 0.20), PCT, "FY26 working-capital days ≈ 89 (≈ 24% of revenue)"),
    ("ke", "Cost of equity (discount rate)", (0.14, 0.13, 0.12), PCT, "Small-cap India: risk-free ~6.5% + equity premium + size premium"),
    ("tg", "Terminal growth after FY31", (0.045, 0.05, 0.06), PCT, "Must stay below cost of equity"),
    ("pe", "Exit P/E on FY31 PAT", (14, 22, 28), MULT, "Peer median P/E is on the Peers sheet"),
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
widths(wi, {"A": 46, "B": 12, "C": 12, "D": 12, "E": 70})
for rr in range(5, 19): wi[f"D{rr}"].alignment = Alignment(vertical="top")
def IN(k): return ref("Inputs", I[k])
def SCN(k, sc): return ref("Inputs", f"{SC[sc]}{S[k]}")

# =====================================================================
# Valuation
# =====================================================================
wv = ws_["Valuation"]
title(wv, "Valuation: DCF and exit P/E, three scenarios (₹ crore unless stated)",
      "All drivers come from the Inputs sheet. The forecast excludes treasury income; net cash is added at the end instead.")
YC = ["B", "C", "D", "E", "F", "G"]  # FY26A, FY27..FY31
V = {}
r = 4
for sc in ["Bear", "Base", "Bull"]:
    section(wv, r, f"{sc} case", 8); r += 1
    hdr(wv, r, 1, ["", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"], fill=fill_sub, font=f_b); yr = r; r += 1
    rows = {}
    put(wv, f"A{r}", "Year number"); [put(wv, f"{c}{r}", i, "calc", '0') for i, c in enumerate(YC)]; rows["k"] = r; r += 1
    put(wv, f"A{r}", "Revenue growth")
    for i, c in enumerate(YC[1:], 1): put(wv, f"{c}{r}", f"={SCN('g' + str(i), sc)}", "link", PCT)
    rows["g"] = r; r += 1
    put(wv, f"A{r}", "Revenue"); put(wv, f"B{r}", f"={IN('rev0')}", "link", CR)
    for i, c in enumerate(YC[1:], 1): put(wv, f"{c}{r}", f"={YC[i-1]}{r}*(1+{c}{rows['g']})", "calc", CR)
    rows["rev"] = r; r += 1
    put(wv, f"A{r}", "EBITDA margin (glides to target by FY29)"); put(wv, f"B{r}", f"={IN('ebm0')}", "link", PCT)
    for c in YC[1:]: put(wv, f"{c}{r}", f"=$B{r}+({SCN('ebm', sc)}-$B{r})*MIN(1,{c}{rows['k']}/3)", "calc", PCT)
    rows["m"] = r; r += 1
    put(wv, f"A{r}", "EBITDA")
    for c in YC: put(wv, f"{c}{r}", f"={c}{rows['rev']}*{c}{rows['m']}", "calc", CR)
    rows["ebitda"] = r; r += 1
    put(wv, f"A{r}", "Depreciation")
    for c in YC[1:]: put(wv, f"{c}{r}", f"={c}{rows['rev']}*{SCN('da', sc)}", "calc", CR)
    rows["da"] = r; r += 1
    put(wv, f"A{r}", "Tax")
    for c in YC[1:]: put(wv, f"{c}{r}", f"=MAX(0,{c}{rows['ebitda']}-{c}{rows['da']})*{IN('tax')}", "calc", CR)
    rows["tax"] = r; r += 1
    put(wv, f"A{r}", "Operating PAT", bold=True)
    for c in YC[1:]: put(wv, f"{c}{r}", f"={c}{rows['ebitda']}-{c}{rows['da']}-{c}{rows['tax']}", "calc", CR)
    rows["pat"] = r; r += 1
    put(wv, f"A{r}", "Capex")
    for c in YC[1:]: put(wv, f"{c}{r}", f"={c}{rows['rev']}*{SCN('capex', sc)}", "calc", CR)
    rows["capex"] = r; r += 1
    put(wv, f"A{r}", "Increase in working capital")
    for i, c in enumerate(YC[1:], 1): put(wv, f"{c}{r}", f"=({c}{rows['rev']}-{YC[i-1]}{rows['rev']})*{SCN('nwc', sc)}", "calc", CR)
    rows["nwc"] = r; r += 1
    put(wv, f"A{r}", "Free cash flow to equity", bold=True)
    for c in YC[1:]: put(wv, f"{c}{r}", f"={c}{rows['pat']}+{c}{rows['da']}-{c}{rows['capex']}-{c}{rows['nwc']}", "calc", CR)
    rows["fcfe"] = r; r += 1
    put(wv, f"A{r}", "Discount factor")
    for c in YC[1:]: put(wv, f"{c}{r}", f"=1/(1+{SCN('ke', sc)})^{c}{rows['k']}", "calc", '0.000')
    rows["df"] = r; r += 1
    put(wv, f"A{r}", "Present value of FCFE")
    for c in YC[1:]: put(wv, f"{c}{r}", f"={c}{rows['fcfe']}*{c}{rows['df']}", "calc", CR)
    rows["pv"] = r; r += 2
    # summary block in columns A/B
    put(wv, f"A{r}", "Sum of PV of FCFE, FY27–FY31"); put(wv, f"B{r}", f"=SUM(C{rows['pv']}:G{rows['pv']})", "calc", CR); rows["sumpv"] = r; r += 1
    put(wv, f"A{r}", "Terminal value at FY31 (Gordon growth)")
    put(wv, f"B{r}", f"=G{rows['fcfe']}*(1+{SCN('tg', sc)})/({SCN('ke', sc)}-{SCN('tg', sc)})", "calc", CR); rows["tv"] = r; r += 1
    put(wv, f"A{r}", "PV of terminal value"); put(wv, f"B{r}", f"=B{rows['tv']}*G{rows['df']}", "calc", CR); rows["pvtv"] = r; r += 1
    put(wv, f"A{r}", "Net cash + capital advances counted"); put(wv, f"B{r}", f"={IN('netcash')}+{IN('advval')}", "link", CR); rows["cash"] = r; r += 1
    put(wv, f"A{r}", "DCF equity value"); put(wv, f"B{r}", f"=B{rows['sumpv']}+B{rows['pvtv']}+B{rows['cash']}", "calc", CR); rows["dcfeq"] = r; r += 1
    put(wv, f"A{r}", "DCF value per share (₹)", bold=True); put(wv, f"B{r}", f"=B{rows['dcfeq']}/{IN('shares')}", "calc", RS); rows["dcfps"] = r; r += 1
    put(wv, f"A{r}", "Exit P/E method: FY31 PAT × exit P/E, discounted, + net cash")
    put(wv, f"B{r}", f"=G{rows['pat']}*{SCN('pe', sc)}*G{rows['df']}+B{rows['cash']}", "calc", CR); rows["exiteq"] = r; r += 1
    put(wv, f"A{r}", "Exit P/E value per share (₹)", bold=True); put(wv, f"B{r}", f"=B{rows['exiteq']}/{IN('shares')}", "calc", RS); rows["exitps"] = r; r += 1
    put(wv, f"A{r}", "Blended value per share (₹)"); put(wv, f"B{r}", f"={IN('dcfw')}*B{rows['dcfps']}+(1-{IN('dcfw')})*B{rows['exitps']}", "calc", RS); rows["blend"] = r; r += 1
    put(wv, f"A{r}", "After governance discount (₹)", bold=True)
    c = put(wv, f"B{r}", f"=B{rows['blend']}*(1-{IN('govdisc')})", "calc", RS); c.fill = fill_out; rows["final"] = r; r += 1
    put(wv, f"A{r}", "Upside / (downside) vs current price"); put(wv, f"B{r}", f"=B{rows['final']}/{IN('price')}-1", "calc", '+0%;-0%;0%'); rows["up"] = r; r += 1
    put(wv, f"A{r}", "Implied P/E on FY27E PAT at current price"); put(wv, f"B{r}", f"={IN('mcap')}/C{rows['pat']}", "calc", MULT); rows["pe27"] = r; r += 2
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
put(wv, f"A{r}", "Probability-weighted value per share (₹)", bold=True)
c = put(wv, f"E{r}", f"=E{VS['final']}", "calc", RS); c.fill = fill_out; VS["pw"] = r; r += 1
put(wv, f"A{r}", "Buy-below price after margin of safety (₹)", bold=True)
c = put(wv, f"E{r}", f"=E{VS['pw']}*(1-{IN('mos')})", "calc", RS); c.fill = fill_out; VS["buy"] = r; r += 1
put(wv, f"A{r}", "Upside / (downside) of probability-weighted value vs price", bold=True)
put(wv, f"E{r}", f"=E{VS['pw']}/{IN('price')}-1", "calc", '+0%;-0%;0%'); VS["pwup"] = r; r += 1
put(wv, f"A{r}", "Current P/E on latest-12-month PAT"); put(wv, f"E{r}", f"={IN('mcap')}/{IN('pat_ttm')}", "calc", MULT); VS["pe_ttm"] = r; r += 1
put(wv, f"A{r}", "Current market cap / latest-12-month EBITDA"); put(wv, f"E{r}", f"={IN('mcap')}/{IN('ebitda_ttm')}", "calc", MULT); VS["ev_ttm"] = r; r += 2

section(wv, r, "Sensitivity (base-case revenue path, exit P/E method, after governance discount, ₹ per share)", 8); r += 1
put(wv, f"A{r}", "Long-run EBITDA margin ↓  /  Exit P/E →", bold=True)
pes = [12, 16, 20, 24, 28, 32]
for j, pe in enumerate(pes): put(wv, f"{CL(2 + j)}{r}", pe, "in", MULT)
peh = r; r += 1
VS["sens_top"] = r
for m in [0.22, 0.26, 0.30, 0.34, 0.38, 0.42]:
    put(wv, f"A{r}", m, "in", PCT)
    for j in range(len(pes)):
        cc = CL(2 + j)
        f = (f"=(($G${V['Base']['rev']}*($A{r}-{SCN('da','Base')})*(1-{IN('tax')}))*{cc}${peh}*$G${V['Base']['df']}"
             f"+{IN('netcash')}+{IN('advval')})/{IN('shares')}*(1-{IN('govdisc')})")
        put(wv, f"{cc}{r}", f, "calc", RS)
    r += 1
put(wv, f"A{r}", "Green = at or above today's price. Read across to see which margin and multiple the market is paying for.", "note")
sens_range = f"B{VS['sens_top']}:G{r-1}"
wv.conditional_formatting.add(sens_range, CellIsRule(operator="greaterThanOrEqual", formula=[IN("price")], fill=PatternFill("solid", fgColor="C6EFCE")))
wv.conditional_formatting.add(sens_range, CellIsRule(operator="lessThan", formula=[IN("price")], fill=PatternFill("solid", fgColor="FCE4D6")))
widths(wv, {"A": 58, **{c: 12 for c in "BCDEFG"}})

# =====================================================================
# Red Flags
# =====================================================================
wr = ws_["Red Flags"]
title(wr, "Red-flag register", "Edit severity, likelihood and status as you learn more. Risk points = severity × likelihood, and drop to 0 once resolved. A confirmed kill-switch flag forces an AVOID on the Decision sheet.")
hdr(wr, 4, 1, ["ID", "Category", "Issue", "Evidence", "Severity (1–5)", "Likelihood it is a real problem", "Status",
               "Kill switch? (Y/N)", "Risk points", "Max points", "Linked questions", "Your notes"])
FLAGS = [
    ("RF1", "Related party", "₹5.16 Cr interest-bearing balance owed by Vikram Aroma (promoter company), while the annual report shows loans to related parties as nil",
     "AR FY26 related-party note; Section 186 annexure; BSE related-party filings call it an 'unsecured loan'", 4, 0.6, "Y", "Q1, Q2, Q3"),
    ("RF2", "Capital allocation", "₹33.6 Cr of capital advances, 100% of contract value prepaid, supplier and project undisclosed for two years",
     "AR FY25–FY26 notes 6, 40 and 3A; cash-flow statement", 5, 0.4, "Y", "Q7"),
    ("RF3", "Promoter pay", "KMP pay up about 4x in four years (₹1.41 Cr → ₹5.95 Cr), mostly profit commission, near the Section 197 ceiling",
     "MGT-7 returns; AR remuneration tables", 3, 0.8, "N", "Q4"),
    ("RF4", "Minority rights", "Public shareholders voted against the MD's pay in 2019 (72% against) and 2022 (61% against); promoter votes carried it",
     "AGM scrutinizer reports 2019, 2022", 2, 0.9, "N", ""),
    ("RF5", "Minority rights", "2026 AGM: promoter-group members voted 1.18 Cr shares on a related-party pay resolution, apparently breaching SEBI LODR Reg 23(4)",
     "2026 scrutinizer report; AGM notice", 3, 0.6, "N", "Q11"),
    ("RF6", "Earnings quality", "Receivables about 125 days against stated 30–90 day terms; ₹9 Cr (18%) credit-impaired",
     "AR FY26 note 10; Screener debtor days", 3, 0.5, "N", "Q6, Q8"),
    ("RF7", "Business risk", "40% margin rests largely on cheap raw materials; at FY24 raw-material levels the margin would be about 23%",
     "AR raw-material ratios; AR Data sensitivity grid", 3, 0.7, "N", "Q9"),
    ("RF8", "Disclosure", "Chairman's message calls R&D the 'North Star'; statutory disclosure shows nil R&D capex and 0.35% of revenue",
     "AR FY26 chairman's message vs Section 134 annexure", 2, 0.5, "N", "Q10"),
    ("RF9", "Oversight", "Thin independent oversight: MD sits on the audit committee; family members on payroll at ₹60–95 lakh each (≈₹10 Cr+ a year to the family)",
     "CG report; related-party note; AGM notice 2026", 3, 0.6, "N", "Q5"),
    ("RF10", "Disclosure", "Sloppy or misleading filings: 'demerger deferred' statement while scheme was filed, template audit report to NCLT, 'nil' adjudication despite a BSE fine",
     "Board outcome 13 Feb 2023; NCLT filings; abridged prospectus", 2, 0.7, "N", "Q12"),
    ("RF11", "Demerger", "About ₹25.9 Cr of book assets moved to Vikram Aroma, valued at 10%; scheme effectively untested by minority holders",
     "Valuation report 2022; cost-of-acquisition letter 2024; scrutinizer report 2023", 2, 0.5, "N", ""),
    ("RF12", "Audit", "Audit fee only ₹4 lakh; auditor states no loans were granted, despite the Vikram Aroma 'unsecured loan'",
     "AR FY24–FY26 auditor's report (CARO 3(iii))", 2, 0.5, "N", "Q1"),
    ("RF13", "Liquidity", "Free float 34%, mostly retail; institutions about 1%; thin trading makes exit harder",
     "Shareholding pattern Sep 2026", 2, 1.0, "N", ""),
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
put(wr, "C" + str(r), "Status options: Open · Resolved - satisfactory · Confirmed adverse. Severity: 1 = cosmetic, 5 = could destroy value. Likelihood: your estimate that the issue is real and material.", "note")
dv = DataValidation(type="list", formula1='"Open,Resolved - satisfactory,Confirmed adverse"', allow_blank=False)
wr.add_data_validation(dv); dv.add(f"G{RFr0}:G{RFr1 + 10}")
dv2 = DataValidation(type="list", formula1='"Y,N"'); wr.add_data_validation(dv2); dv2.add(f"H{RFr0}:H{RFr1 + 10}")
dv3 = DataValidation(type="whole", operator="between", formula1="1", formula2="5"); wr.add_data_validation(dv3); dv3.add(f"E{RFr0}:E{RFr1 + 10}")
rng = f"A{RFr0}:L{RFr1}"
wr.conditional_formatting.add(rng, FormulaRule(formula=[f'$G{RFr0}="Confirmed adverse"'], fill=PatternFill("solid", fgColor="F8CBAD")))
wr.conditional_formatting.add(rng, FormulaRule(formula=[f'$G{RFr0}="Resolved - satisfactory"'], fill=PatternFill("solid", fgColor="C6EFCE")))
widths(wr, {"A": 6, "B": 16, "C": 58, "D": 40, "E": 10, "F": 12, "G": 20, "H": 10, "I": 9, "J": 9, "K": 12, "L": 36})
wr.freeze_panes = "D5"

# =====================================================================
# Questions
# =====================================================================
wqq = ws_["Questions"]
title(wqq, "Questions for management — record answers here", "Set the status once you have an answer. Unsatisfactory answers lower the Governance score; also update the linked red flag.")
hdr(wqq, 4, 1, ["#", "Question", "Why it matters", "Linked flag", "Status", "Answer received", "Date", "Source of answer"])
QS = [
    ("What is the ₹5.16 Cr owed by Vikram Aroma, which balance-sheet line holds it, what interest does it carry, and when will it be repaid? Why do the loan table and Section 186 annexure show nil?", "Promoter company funded by the listed company; disclosure conflict", "RF1"),
    ("Why did Vikram Thermo receive ₹10.19 Cr 'on behalf of' Vikram Aroma in FY24, when Aroma had no operations?", "Explains how the balance arose", "RF1"),
    ("Does Vikram Thermo still buy from or sell to Vikram Aroma, share premises, staff or utilities, or guarantee its borrowings?", "Ongoing leakage channels", "RF1"),
    ("What is the basis for raising promoter KMP pay from ₹1.4 Cr (FY22) to ₹5.95 Cr (FY26)? How is the commission calculated?", "Share of profit going to promoters", "RF3"),
    ("Who sits on the audit and nomination committees now, and do the independent directors have family or business ties to the promoters?", "Quality of oversight", "RF9"),
    ("Who are the debtors behind the ₹8.98 Cr of credit-impaired receivables? Are any related?", "Possible write-offs or hidden related parties", "RF6"),
    ("Who received the ₹33.6 Cr of capital advances, why was 100% paid upfront, what is the project, when will it be commissioned, and is any supplier connected to the promoters?", "Largest single unexplained cash outflow", "RF2"),
    ("Why are receivables about 125 days when stated terms are 30–90 days?", "Earnings quality", "RF6"),
    ("What margin does management expect if raw-material prices return to FY24 levels? How much can be passed on to customers?", "Sustainability of the 40% margin", "RF7"),
    ("The chairman describes a new R&D centre, but the statutory disclosure shows nil R&D capex and 0.35% of revenue. Which is right?", "Credibility of management communication", "RF8"),
    ("Why did promoter-group members vote 1.18 Cr shares on the 2026 related-party resolution for Vikalp Patel, given Reg 23(4)? Would it have passed without them?", "Respect for minority-protection rules", "RF5"),
    ("Why did the 13 Feb 2023 board outcome tell BSE the demerger had been deferred, when the scheme was already approved and filed?", "Accuracy of exchange filings", "RF10"),
    ("What is the revenue split between enteric DRUGCOAT grades and DRCOAT film-coat ready-mixes, and how has it moved?", "Drives how durable the margin is", "RF7"),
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
widths(wqq, {"A": 5, "B": 70, "C": 34, "D": 9, "E": 24, "F": 50, "G": 11, "H": 22})
wqq.freeze_panes = "C5"

# =====================================================================
# Products, raw materials, sensitivity, substitutes
# =====================================================================
wpr = ws_["Products"]
title(wpr, "Products, raw materials, raw-material sensitivity and substitution threats",
      "Product facts come from the company's annual reports and website; chemistry from pharmacopoeia definitions. Yellow cells are estimates to replace when management discloses the real numbers.")
PR = {}
def wrow(ws, r, vals, kinds=None, fmts=None, height=None, bold_first=True):
    for i, v in enumerate(vals):
        col = CL(1 + i)
        k = (kinds[i] if kinds else "lbl")
        put(ws, f"{col}{r}", v, k, fmts[i] if fmts else None, bold=(bold_first and i == 0))
        ws[f"{col}{r}"].alignment = wrap; ws[f"{col}{r}"].border = box
    if height: ws.row_dimensions[r].height = height

r = 4
section(wpr, r, "1. Product line-up (the company sells four brands)", 10); r += 1
hdr(wpr, r, 1, ["Brand", "What it is", "Grades / pharmacopoeia names", "Job in the medicine", "Typical drugs or uses",
                "Main raw materials", "Main competing products", "Stickiness and margin (my view)", "Company's own description"]); r += 1
PRODUCTS = [
    ("DRUGCOAT", "Methacrylic acid copolymers (powder and aqueous dispersion)",
     "Methacrylic acid copolymer types A, B, C (enteric); ammonio methacrylate copolymer (sustained release); amino methacrylate copolymer (taste masking, moisture barrier)",
     "Functional coating: keeps the drug intact in the stomach (enteric), releases it slowly (sustained release), or hides bitter taste",
     "Pantoprazole, rabeprazole, omeprazole, esomeprazole (the '-prazole' acid reducers), aspirin, diclofenac, mesalamine, probiotics",
     "Methacrylic acid, ethyl acrylate, methyl methacrylate, methyl acrylate; butyl methacrylate and dimethylaminoethyl methacrylate for amino grades",
     "Evonik Eudragit (global leader), BASF Kollicoat MAE, Colorcon Acryl-EZE, Chinese and Indian generics",
     "High stickiness: the polymer is named in each drug's regulatory filing, so switching needs re-testing. Highest-margin line.",
     "'Excellent potential as versatile and unique application in enteric coating, taste masking and sustained release pharmaceutical formulations'"),
    ("DRCOAT", "Ready-to-use coating powder: customer just mixes with water",
     "HPMC-based, PVA-based and methacrylic-based systems; plain, coloured and enteric versions",
     "Film coat for appearance, swallowing, taste and moisture protection; enteric ready-mixes as well",
     "Most branded and generic film-coated tablets (metformin, statins, antibiotics, etc.)",
     "Bought-in HPMC and PVA, titanium dioxide, iron oxides, talc, plasticizers (PEG, triethyl citrate), plus its own DRUGCOAT polymer",
     "Colorcon Opadry (global leader), Ideal Cures Instacoat, Signet, many small Indian blenders",
     "Low-to-medium stickiness for plain film coats (easy to copy, blending business). Enteric ready-mixes are stickier.",
     "'Ready to use polymers for coating solution in newer coating processes by the pharmaceutical industry'"),
    ("APION", "Ion-exchange resin for pharma",
     "Polacrilin potassium type (methacrylic acid–divinylbenzene resin); likely other resinates",
     "Taste masking of bitter drugs, very fast tablet disintegration, sustained release",
     "Mouth-dissolving tablets, paediatric medicines, bitter antibiotics",
     "Methacrylic acid, divinylbenzene (cross-linker)",
     "Dow/DuPont Amberlite IRP, Ion Exchange (India) Indion, Thermax Tulsion",
     "Medium-high stickiness (in filings); small, niche volumes",
     "'An ion exchange pharma polymer used for taste masking of bitter drugs, for superfast tablet disintegration, for manufacture of sustained release drugs'"),
    ("AQUAPOL", "Carbomer (cross-linked polyacrylic acid)",
     "Carbomer grades (tagline 'Carbomer at its best')",
     "Thickener and gelling agent; also used in some sustained-release tablets and topical gels",
     "Shampoos, body and face cleansers, hair gels, lotions, creams; pharma gels",
     "Acrylic acid, small amount of cross-linker",
     "Lubrizol Carbopol (global leader), Chinese carbomer makers",
     "Low-to-medium stickiness in cosmetics (price-driven buyers); higher in pharma grades",
     "'A synthetic polymer used as a thickening agent and gelling agent… shampoo, body cleanser, face cleanser, hair gel, lotion, cream'"),
]
PR["prod0"] = r
for p in PRODUCTS:
    wrow(wpr, r, p, height=96); r += 1
r += 1
put(wpr, f"A{r}", "Other facts: 1,000+ customers in 45+ countries; no customer above 10% of revenue; Excipact GMP certified; US-DMF filed; ISO 9001/14001. Exports were 27% of FY26 revenue. The last disclosed installed capacity (FY11) was 1,200 t/yr of liquid DRUGCOAT and 120 t/yr of powder; no recent figure is published.", "note")
wpr.merge_cells(f"A{r}:I{r}"); wpr[f"A{r}"].alignment = wrap; wpr.row_dimensions[r].height = 30; r += 2

section(wpr, r, "2. Where the products sit in a tablet", 10); r += 1
hdr(wpr, r, 1, ["Tablet component", "Typical share of tablet weight", "What it does", "Common materials", "Does Vikram sell it?"]); r += 1
for row in [
    ("Active ingredient (API)", "1–80%", "The drug itself", "—", "No"),
    ("Filler / diluent", "20–90%", "Bulk so the tablet is big enough to handle", "Microcrystalline cellulose, lactose, mannitol, starch", "No (Sigachi makes MCC)"),
    ("Binder", "2–10%", "Holds the powder together", "Povidone, HPMC, starch", "No"),
    ("Disintegrant", "2–8%", "Makes the tablet break apart in the body", "Croscarmellose, sodium starch glycolate, crospovidone", "Partly: APION for super-fast disintegration"),
    ("Lubricant and glidant", "0.25–2%", "Stops sticking to machines, helps powder flow", "Magnesium stearate, colloidal silica, talc", "No"),
    ("Release-control matrix", "10–40% (SR tablets only)", "Slows release from inside the tablet", "HPMC (dominant), carbomer, methacrylates", "Small: AQUAPOL carbomer, DRUGCOAT RS/RL grades"),
    ("Plain film coat", "2–4%", "Looks, taste, swallowing, moisture and light protection", "HPMC or PVA + TiO2, pigments, plasticizer", "Yes: DRCOAT"),
    ("Functional coat (enteric, SR, taste-mask)", "5–15%", "Controls where and when the drug is released", "Methacrylic copolymers, HPMC-AS, HPMC-P, ethylcellulose, shellac", "Yes: DRUGCOAT (core business)"),
]:
    wrow(wpr, r, row, height=30); r += 1
r += 1
hdr(wpr, r, 1, ["Coating level", "Rough share of oral solid products", "Polymer used", "Vikram's position"]); r += 1
for row in [
    ("Uncoated tablets", "About a third or more", "None", "No market"),
    ("Plain film-coated", "Probably the largest group", "HPMC or PVA", "DRCOAT competes here: big market, many competitors"),
    ("Functional coating", "Roughly 10–20%", "Mostly methacrylates (enteric), HPMC/ethylcellulose (SR)", "DRUGCOAT's market: smaller but sticky and high-margin"),
]:
    wrow(wpr, r, row, height=30); r += 1
put(wpr, f"A{r}", "Shares are industry rules of thumb, not measured statistics.", "note"); r += 2

section(wpr, r, "3. Raw materials", 10); r += 1
hdr(wpr, r, 1, ["Raw material", "Used in", "Made from", "What drives its price", "Est. share of raw-material bill", "Main global producers", "Notes"]); r += 1
PR["rm0"] = r
RMS = [
    ("Methacrylic acid (MAA)", "DRUGCOAT, APION", "Acetone + hydrogen cyanide, or isobutylene (petrochemical)", "Crude oil, propylene/acetone, Chinese capacity additions", 0.25, "Mitsubishi Chemical, Röhm, Dow, Chinese producers", "Core monomer for all enteric grades"),
    ("Ethyl acrylate (EA)", "DRUGCOAT (enteric L 30 D-type, NE, RS/RL)", "Acrylic acid + ethanol", "Propylene → acrylic acid price", 0.20, "BASF, Dow, Arkema, LG Chem, Chinese producers", ""),
    ("Methyl methacrylate (MMA)", "DRUGCOAT (S, RS/RL, NE grades)", "Acetone cyanohydrin, ethylene or isobutylene routes", "Crude oil; global MMA cycle (acrylic sheet, paints demand)", 0.15, "Mitsubishi Chemical, Röhm, Dow, Sumitomo, Chinese producers", "MMA prices are cyclical and widely tracked"),
    ("Acrylic acid", "AQUAPOL (carbomer)", "Propylene oxidation", "Propylene; superabsorbent (diaper) demand", 0.08, "BASF, Dow, Nippon Shokubai, LG Chem, Satellite/Wanhua", ""),
    ("Other specialty monomers (butyl methacrylate, DMAEMA, methyl acrylate)", "DRUGCOAT amino and specialty grades", "Methacrylic acid / acrylic acid derivatives", "Same as above, plus small-volume premium", 0.05, "Evonik, BASF, Mitsubishi", "Small volumes, often imported"),
    ("HPMC and PVA (bought-in polymers)", "DRCOAT", "Cellulose (wood pulp) + propylene oxide; PVA from vinyl acetate", "Pulp prices, propylene oxide, Shin-Etsu/Dow/Ashland pricing", 0.15, "Shin-Etsu, Dow, Ashland, Lotte (HPMC); Kuraray, Sekisui (PVA)", "Not petrochemical-monomer linked in the same way"),
    ("Titanium dioxide, pigments, talc, plasticizers", "DRCOAT", "Ilmenite ore (TiO2); minerals; PEG from ethylene oxide", "TiO2 cycle; EU restriction on TiO2 in food", 0.07, "Chemours, Tronox, Kronos, Chinese TiO2", ""),
    ("Cross-linkers, initiators, surfactants, solvents", "All", "Petrochemicals", "Small cost share", 0.05, "Various", ""),
]
for rm in RMS:
    wrow(wpr, r, rm, kinds=["lbl", "lbl", "lbl", "lbl", "in", "lbl", "note"], fmts=[None, None, None, None, PCT, None, None], height=42)
    wpr[f"E{r}"].fill = fill_key
    r += 1
PR["rm1"] = r - 1
put(wpr, f"A{r}", "Total (should be 100%)", bold=True)
put(wpr, f"E{r}", f"=SUM(E{PR['rm0']}:E{PR['rm1']})", "calc", PCT); PR["rmtot"] = r; r += 1
put(wpr, f"A{r}", "Acrylic monomers' share of the raw-material bill", bold=True)
put(wpr, f"E{r}", f"=SUM(E{PR['rm0']}:E{PR['rm0']+4})", "calc", PCT); PR["monoshare"] = r; r += 1
put(wpr, f"A{r}", "The annual reports do not split raw materials. The shares above are my estimates from product chemistry; replace them if management gives a breakdown. The FY26 MD&A says only that raw materials are 'petrochemical based', and foreign-currency material spending is negligible (mostly bought in India).", "note")
wpr.merge_cells(f"A{r}:I{r}"); wpr[f"A{r}"].alignment = wrap; wpr.row_dimensions[r].height = 30; r += 2

section(wpr, r, "4. History: raw-material cost vs margin (from AR Data)", 10); r += 1
hdr(wpr, r, 1, ["", "FY22", "FY23", "FY24", "FY25", "FY26"]); r += 1
put(wpr, f"A{r}", "Raw materials as % of revenue")
for i, c in enumerate("BCDEF"): put(wpr, f"{c}{r}", f"={ref('AR Data', c + str(A['Raw materials as % of revenue']))}", "link", PCT)
PR["h_rm"] = r; r += 1
put(wpr, f"A{r}", "EBITDA margin")
for c in "BCDEF": put(wpr, f"{c}{r}", f"={ref('AR Data', c + str(A[chr(79)+'perating margin (company'+chr(39)+'s figure)']))}", "link", PCT)
PR["h_m"] = r; r += 1
put(wpr, f"A{r}", "Change in raw-material % (points)")
for i, c in enumerate("CDEF"): put(wpr, f"{c}{r}", f"={c}{PR['h_rm']}-{'BCDE'[i]}{PR['h_rm']}", "calc", '+0.0%;-0.0%;0.0%')
PR["h_drm"] = r; r += 1
put(wpr, f"A{r}", "Change in EBITDA margin (points)")
for i, c in enumerate("CDEF"): put(wpr, f"{c}{r}", f"={c}{PR['h_m']}-{'BCDE'[i]}{PR['h_m']}", "calc", '+0.0%;-0.0%;0.0%')
PR["h_dm"] = r; r += 1
put(wpr, f"A{r}", "Correlation of raw-material % and margin, FY22–FY26", bold=True)
put(wpr, f"F{r}", f"=CORREL(B{PR['h_rm']}:F{PR['h_rm']},B{PR['h_m']}:F{PR['h_m']})", "calc", '0.00'); PR["corr"] = r; r += 1
put(wpr, f"A{r}", "Share of the FY22→FY26 margin gain explained by lower raw-material cost", bold=True)
put(wpr, f"F{r}", f"=(B{PR['h_rm']}-F{PR['h_rm']})/(F{PR['h_m']}-B{PR['h_m']})", "calc", '0%'); PR["explained"] = r; r += 1
put(wpr, f"A{r}", "A value near or above 100% means the whole margin gain came from cheaper inputs (other costs rose as a share of sales). FY22–FY24 include the aroma unit, which flatters the trend.", "note")
wpr.merge_cells(f"A{r}:I{r}"); wpr[f"A{r}"].alignment = wrap; r += 2

section(wpr, r, "5. Product mix (estimates — not disclosed; ask management, Questions Q13)", 10); r += 1
hdr(wpr, r, 1, ["Product", "Est. share of revenue", "Raw materials as % of that product's revenue", "Acrylic-monomer share of its raw materials", "Contribution to company raw-material %", "Monomer cost as % of company revenue"]); r += 1
PR["mix0"] = r
for name, sh, rmp, mono in [("DRUGCOAT", 0.55, 0.30, 0.85), ("DRCOAT", 0.25, 0.45, 0.30), ("APION", 0.08, 0.25, 0.70), ("AQUAPOL", 0.12, 0.35, 0.85)]:
    put(wpr, f"A{r}", name, bold=True)
    for c, v in zip("BCD", (sh, rmp, mono)): put(wpr, f"{c}{r}", v, "in", PCT, key=True)
    put(wpr, f"E{r}", f"=B{r}*C{r}", "calc", PCT)
    put(wpr, f"F{r}", f"=B{r}*C{r}*D{r}", "calc", PCT)
    for col in "ABCDEF": wpr[f"{col}{r}"].border = box
    r += 1
PR["mix1"] = r - 1
put(wpr, f"A{r}", "Total / weighted", bold=True)
put(wpr, f"B{r}", f"=SUM(B{PR['mix0']}:B{PR['mix1']})", "calc", PCT)
put(wpr, f"E{r}", f"=SUM(E{PR['mix0']}:E{PR['mix1']})", "calc", PCT)
put(wpr, f"F{r}", f"=SUM(F{PR['mix0']}:F{PR['mix1']})", "calc", PCT); PR["mixtot"] = r; r += 1
put(wpr, f"A{r}", "Calibration check: actual FY26 raw-material %", bold=True)
put(wpr, f"E{r}", f"={ref('AR Data', 'F' + str(A['Raw materials as % of revenue']))}", "link", PCT)
put(wpr, f"F{r}", f"=IF(ABS(E{r}-E{PR['mixtot']})<=0.03,\"Mix estimate is consistent\",\"Adjust the estimates: gap of \"&TEXT(E{PR['mixtot']}-E{r},\"0.0%\"))", "calc"); PR["calib"] = r; r += 2

section(wpr, r, "6. Raw-material sensitivity (formula-driven; change the yellow cells)", 10); r += 1
for key, lab, v, fmt, note in [
    ("mono_chg", "Change in acrylic-monomer prices", 0.30, '+0%;-0%;0%', "e.g. +30% if monomers return toward FY22–FY23 levels"),
    ("oth_chg", "Change in other raw-material prices (HPMC, PVA, TiO2, etc.)", 0.10, '+0%;-0%;0%', ""),
    ("pass", "Share of cost increase passed on to customers in price", 0.30, '0%', "Evidence: in FY11 about 48% of the monomer cost rise was passed on within the year (Product History sheet)"),
]:
    put(wpr, f"A{r}", lab); put(wpr, f"B{r}", v, "in", fmt, key=True); put(wpr, f"C{r}", note, "note"); PR[key] = r; r += 1
r += 1
put(wpr, f"A{r}", "Base: FY26 revenue (₹ Cr)"); put(wpr, f"B{r}", f"={IN('rev0')}", "link", CR); PR["s_rev"] = r; r += 1
put(wpr, f"A{r}", "Base: FY26 EBITDA margin"); put(wpr, f"B{r}", f"={IN('ebm0')}", "link", PCT); PR["s_m"] = r; r += 1
put(wpr, f"A{r}", "Monomer cost as % of revenue (from mix)"); put(wpr, f"B{r}", f"=F{PR['mixtot']}", "calc", PCT); PR["s_mono"] = r; r += 1
put(wpr, f"A{r}", "Other raw-material cost as % of revenue"); put(wpr, f"B{r}", f"=E{PR['mixtot']}-F{PR['mixtot']}", "calc", PCT); PR["s_oth"] = r; r += 1
put(wpr, f"A{r}", "Margin hit, before pass-through (points)")
put(wpr, f"B{r}", f"=B{PR['s_mono']}*B{PR['mono_chg']}+B{PR['s_oth']}*B{PR['oth_chg']}", "calc", '+0.0%;-0.0%;0.0%'); PR["s_hit"] = r; r += 1
put(wpr, f"A{r}", "Margin hit, after pass-through (points)")
put(wpr, f"B{r}", f"=B{PR['s_hit']}*(1-B{PR['pass']})", "calc", '+0.0%;-0.0%;0.0%'); PR["s_net"] = r; r += 1
put(wpr, f"A{r}", "New EBITDA margin", bold=True)
c = put(wpr, f"B{r}", f"=B{PR['s_m']}-B{PR['s_net']}", "calc", PCT); c.fill = fill_out; PR["s_new"] = r; r += 1
put(wpr, f"A{r}", "Change in EBITDA (₹ Cr, at FY26 revenue)"); put(wpr, f"B{r}", f"=-B{PR['s_net']}*B{PR['s_rev']}", "calc", CR); PR["s_debitda"] = r; r += 1
put(wpr, f"A{r}", "Change in PAT (₹ Cr)"); put(wpr, f"B{r}", f"=B{PR['s_debitda']}*(1-{IN('tax')})", "calc", CR); PR["s_dpat"] = r; r += 1
put(wpr, f"A{r}", "Change in PAT (%)"); put(wpr, f"B{r}", f"=B{PR['s_dpat']}/{IN('pat0')}", "calc", '+0%;-0%;0%'); PR["s_dpatp"] = r; r += 1
put(wpr, f"A{r}", "Change in EPS (₹)"); put(wpr, f"B{r}", f"=B{PR['s_dpat']}/{IN('shares')}", "calc", '+0.00;-0.00;0.00'); PR["s_deps"] = r; r += 1
put(wpr, f"A{r}", "Monomer price rise that cuts the margin to 30% (with other inputs flat)")
put(wpr, f"B{r}", f"=IF(B{PR['s_mono']}*(1-B{PR['pass']})=0,\"n.a.\",(B{PR['s_m']}-0.30)/(B{PR['s_mono']}*(1-B{PR['pass']})))", "calc", '+0%;-0%;0%'); PR["s_be30"] = r; r += 1
put(wpr, f"A{r}", "Monomer price rise that cuts the margin to 25% (with other inputs flat)")
put(wpr, f"B{r}", f"=IF(B{PR['s_mono']}*(1-B{PR['pass']})=0,\"n.a.\",(B{PR['s_m']}-0.25)/(B{PR['s_mono']}*(1-B{PR['pass']})))", "calc", '+0%;-0%;0%'); PR["s_be25"] = r; r += 2

put(wpr, f"A{r}", "EBITDA margin grid: monomer price change ↓ / pass-through →  (other inputs flat)", bold=True); r += 1
passes = [0, 0.25, 0.5, 0.75]
put(wpr, f"A{r}", "Monomer price change", bold=True)
for j, pth in enumerate(passes): put(wpr, f"{CL(2+j)}{r}", pth, "in", '0%" passed on"')
gh = r; r += 1
g0 = r
for chg in [-0.20, 0, 0.20, 0.40, 0.60, 0.80]:
    put(wpr, f"A{r}", chg, "in", '+0%;-0%;0%')
    for j in range(len(passes)):
        cc = CL(2 + j)
        put(wpr, f"{cc}{r}", f"=$B${PR['s_m']}-$B${PR['s_mono']}*$A{r}*(1-{cc}${gh})", "calc", PCT)
    r += 1
wpr.conditional_formatting.add(f"B{g0}:E{r-1}", CellIsRule(operator="lessThan", formula=["0.25"], fill=PatternFill("solid", fgColor="F8CBAD")))
wpr.conditional_formatting.add(f"B{g0}:E{r-1}", CellIsRule(operator="greaterThanOrEqual", formula=["0.35"], fill=PatternFill("solid", fgColor="C6EFCE")))
put(wpr, f"A{r}", "Red = below 25% margin (bear case territory); green = 35% or more (base case or better). Uses the product-mix estimates above. Simplification: ignores the effect of price changes on revenue.", "note")
wpr.merge_cells(f"A{r}:I{r}"); wpr[f"A{r}"].alignment = wrap; r += 2

section(wpr, r, "7. Substitutes and threats (score = likelihood × impact; edit the yellow cells)", 10); r += 1
hdr(wpr, r, 1, ["Threat", "Product hit", "How it would hurt", "Likelihood (1–5)", "Impact (1–5)", "Threat score", "Early warning signs", "What protects Vikram"]); r += 1
PR["t0"] = r
THREATS = [
    ("P-CAB drugs replacing '-prazole' acid reducers (vonoprazan, tegoprazan, fexuprazan)", "DRUGCOAT enteric",
     "P-CABs are acid-stable and need no enteric coat. If they take share from pantoprazole/rabeprazole, the biggest enteric use shrinks.",
     3, 4, "Vonoprazan generics launching in India; P-CAB prescriptions growing; Indian PPI volume flat or falling", "PPIs are cheap, entrenched generics; switch will take years; aspirin, diclofenac, mesalamine still need enteric coats"),
    ("HPMC-AS and HPMC-P enteric polymers", "DRUGCOAT enteric",
     "Cellulose-based enteric polymers (Shin-Etsu, Ashland) can replace methacrylates in new formulations",
     2, 3, "New generic filings choosing HPMC-AS; Shin-Etsu capacity expansions in India", "Existing products locked in by filings; methacrylates cheaper and well understood"),
    ("Enteric capsules and coating-free technologies", "DRUGCOAT enteric (pellets)",
     "Acid-resistant capsule shells (e.g. Lonza Capsugel enTRinsic, DRcaps) remove the need to coat pellets",
     2, 3, "Pellet-in-capsule PPIs moving to enteric shells; Indian capsule makers launching acid-resistant shells", "Higher cost per dose; regulatory re-filing needed"),
    ("Evonik price cuts or Indian/Chinese copycats in methacrylate copolymers", "DRUGCOAT",
     "Price competition would compress the main source of margin",
     3, 4, "Falling realisations, rising receivable days, competitor capacity announcements", "Low-cost base, local service, DMF and Excipact; Evonik positioned premium"),
    ("Ready-mix competition (Colorcon, Ideal Cures, small blenders)", "DRCOAT",
     "Plain film coats are easy to copy; strong incumbents and price-driven buyers",
     4, 2, "DRCOAT share of sales rising while margin falls", "Bundling with DRUGCOAT enteric ready-mixes; customer relationships"),
    ("Raw-material spike (acrylic monomer cycle)", "All",
     "Monomer prices rising faster than selling prices would cut margin (see section 6)",
     3, 4, "MMA / acrylic acid price indices rising; quarterly gross margin falling", "Partial pass-through; history shows recovery within 1–2 years"),
    ("Customers integrating backward (big pharma making own coating systems)", "DRCOAT, DRUGCOAT",
     "Large Indian generic makers could buy polymers directly from global producers or blend in-house",
     2, 2, "Large customers' purchases falling", "1,000+ customers, none above 10%"),
    ("Regulatory: TiO2 restrictions, residual-monomer or nitrosamine limits", "DRCOAT, DRUGCOAT",
     "EU's TiO2 ban in food could spread to medicines; tighter impurity limits raise compliance cost",
     2, 2, "EMA/USFDA guidance on TiO2 and residual monomers", "Can also be an opportunity: TiO2-free ready-mixes; small players may exit"),
    ("Cosmetics carbomer price war (Lubrizol, Chinese makers)", "AQUAPOL",
     "Cosmetics buyers are price-sensitive; Chinese carbomer is cheap",
     3, 1, "AQUAPOL volumes or prices falling", "Small share of revenue (estimated)"),
    ("Shift to HPMC matrix tablets for sustained release", "DRUGCOAT RS/RL, AQUAPOL",
     "Sustained release already mostly uses HPMC matrices; methacrylate share could shrink further",
     2, 1, "New SR filings using HPMC", "Sustained release is not Vikram's main market"),
]
for t in THREATS:
    name, prod, how, L_, I_, warn, prot = t
    vals = [name, prod, how, L_, I_, None, warn, prot]
    wrow(wpr, r, vals, kinds=["lbl", "lbl", "lbl", "in", "in", "calc", "note", "note"], fmts=[None, None, None, '0', '0', '0', None, None], height=58)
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

section(wpr, r, "8. Moat check (score 1–5; edit the yellow cells)", 10); r += 1
hdr(wpr, r, 1, ["Source of advantage", "Evidence", "Strength (1–5)"]); r += 1
PR["m0"] = r
for src, ev, s in [
    ("Regulatory switching cost", "Coating polymer is named in customers' drug filings; changing it needs stability and dissolution re-testing", 4),
    ("Cost advantage", "Indian cost base, small overhead; highest margin in peer set while selling below Evonik prices", 4),
    ("Product range and service", "Enteric, SR, taste-masking, ready-mixes and resins from one supplier; formulation support from F&D lab", 3),
    ("Certifications", "Excipact GMP, US-DMF, ISO — needed to sell to regulated-market generics", 3),
    ("Intellectual property", "No patents found; R&D only 0.35% of revenue; products are pharmacopoeia generics", 1),
    ("Scale", "₹134 Cr revenue vs Evonik/Colorcon global scale; capacity not disclosed", 2),
]:
    wrow(wpr, r, [src, ev, s], kinds=["lbl", "lbl", "in"], fmts=[None, None, '0'], height=30)
    wpr[f"C{r}"].fill = fill_key; r += 1
PR["m1"] = r - 1
put(wpr, f"A{r}", "Average moat score (feeds the Scorecard)", bold=True)
put(wpr, f"C{r}", f"=AVERAGE(C{PR['m0']}:C{PR['m1']})", "calc", '0.0'); PR["mavg"] = r; r += 2

section(wpr, r, "9. Product KPIs to track each quarter", 10); r += 1
for t in ["Quarterly gross margin (1 − material cost / sales) vs MMA and acrylic acid price trend",
          "Revenue split DRUGCOAT vs DRCOAT vs APION vs AQUAPOL (ask management; not disclosed)",
          "Export share and new regulated-market approvals (US-DMF references, customer audits)",
          "Indian sales volumes of pantoprazole/rabeprazole vs vonoprazan (P-CAB) — demand driver for enteric coats",
          "Capacity utilisation and commissioning of the plant behind the ₹33.6 Cr capital advances",
          "Receivable days — falling pricing power usually shows up first as slower collections"]:
    put(wpr, f"A{r}", "• " + t); wpr.merge_cells(f"A{r}:I{r}"); r += 1
widths(wpr, {"A": 34, "B": 22, "C": 34, "D": 32, "E": 30, "F": 30, "G": 30, "H": 32, "I": 40})
wpr.freeze_panes = "A4"

# =====================================================================
# Product History (old annual reports FY09–FY17 + demerger valuation report)
# =====================================================================
wh = ws_["Product History"]
title(wh, "Product history from old annual reports (FY09–FY17) and the 2022 demerger valuation",
      "Blue = copied from the filings (rupees unless stated). Black = formulas. Until FY11 the reports gave quantities; FY12–FY17 give values only; FY18 onward give no product split.")
H = {}
r = 4
section(wh, r, "A. Volumes, prices and raw-material quantities (FY09–FY11, old Schedule VI disclosures)", 12); r += 1
hdr(wh, r, 1, ["", "FY09", "FY10", "FY11", "Unit", "Source / note"]); r += 1
QA = [
    ("dc_kg", "DRUGCOAT sold (quantity)", [1048804, 1147401, 1535105], '#,##0', "kg", "Turnover table"),
    ("dc_rs", "DRUGCOAT sales value (incl. excise)", [119142269, 117770900, 170811161], '#,##0', "₹", ""),
    ("dpo_kg", "Diphenyl oxide (DPO) sold", [418405, 787980, 903265], '#,##0', "kg", "Aroma unit, demerged in 2024"),
    ("dpo_rs", "DPO sales value (incl. excise)", [52534133, 87303673, 148768005], '#,##0', "₹", ""),
    ("gross", "Total turnover (incl. excise)", [171858277, 205286110, 319854785], '#,##0', "₹", "Profit and loss account"),
    ("excise", "Excise duty", [18515125, 13920045, 26994138], '#,##0', "₹", ""),
    ("p_liq", "Production: DRUGCOAT liquid", [1031.30, 1104.48, 1485.28], '#,##0.0', "tonnes", "Capacities note"),
    ("p_pow", "Production: DRUGCOAT powder", [21.95, 20.57, 39.96], '#,##0.0', "tonnes", ""),
    ("p_dpo", "Production: DPO", [441.26, 758.41, 902.27], '#,##0.0', "tonnes", ""),
    ("c_liq", "Installed capacity: DRUGCOAT liquid", [1200, 1200, 1200], '#,##0', "tonnes/yr", "As certified by management"),
    ("c_pow", "Installed capacity: DRUGCOAT powder", [120, 120, 120], '#,##0', "tonnes/yr", ""),
    ("c_dpo", "Installed capacity: DPO", [600, 600, 840], '#,##0', "tonnes/yr", ""),
    ("maa_kg", "Methacrylic acid consumed", [159816, 174280, 241367], '#,##0', "kg", "Raw material consumed table"),
    ("maa_rs", "Methacrylic acid consumed (value)", [20217886, 23133837, 39457084], '#,##0', "₹", ""),
    ("ea_kg", "Ethyl acrylate consumed", [157381, 174306, 236606], '#,##0', "kg", ""),
    ("ea_rs", "Ethyl acrylate consumed (value)", [14247256, 15684739, 32429760], '#,##0', "₹", ""),
    ("ph_kg", "Phenol consumed (DPO input)", [234637, 406031, 484367], '#,##0', "kg", ""),
    ("ph_rs", "Phenol consumed (value)", [15640928, 24546196, 48107034], '#,##0', "₹", ""),
    ("mcb_kg", "Monochlorobenzene (MCB) consumed (DPO input)", [413799, 714288, 835417], '#,##0', "kg", ""),
    ("mcb_rs", "MCB consumed (value)", [16714450, 27274488, 38559399], '#,##0', "₹", ""),
    ("cs_rs", "Caustic soda consumed (value, DPO input)", [3500074, 5103729, 5231887], '#,##0', "₹", ""),
    ("oth_rs", "Other materials consumed (value)", [4228739, 5565379, 8403150], '#,##0', "₹", ""),
    ("imp", "Imported share of raw materials", [0.1424, 0.0879, 0.0644], PCT, "%", "Falls to 0% by FY14"),
]
for key, lab, vals, fmt, unit, src in QA:
    put(wh, f"A{r}", lab)
    for c, v in zip("BCD", vals): put(wh, f"{c}{r}", v, "in", fmt)
    put(wh, f"E{r}", unit); put(wh, f"F{r}", src, "note"); H[key] = r; r += 1
r += 1
section(wh, r, "Derived: prices, unit costs, spread, pass-through, utilisation", 12); r += 1
def drow(key, lab, f, fmt, unit="", note="", cols="BCD"):
    global r
    put(wh, f"A{r}", lab)
    for c in cols:
        v = f(c)
        if v is not None: put(wh, f"{c}{r}", v, "calc", fmt)
    put(wh, f"E{r}", unit); put(wh, f"F{r}", note, "note"); H[key] = r; r += 1
drow("exr", "Excise as % of gross turnover", lambda c: f"={c}{H['excise']}/{c}{H['gross']}", PCT)
drow("dc_p", "DRUGCOAT price, incl. excise", lambda c: f"={c}{H['dc_rs']}/{c}{H['dc_kg']}", '0.0', "₹/kg", "Mostly a 30%-solids liquid dispersion, so ≈3.3x per kg of dry polymer")
drow("dc_pn", "DRUGCOAT price, excl. excise", lambda c: f"={c}{H['dc_p']}*(1-{c}{H['exr']})", '0.0', "₹/kg")
drow("dpo_p", "DPO price, excl. excise", lambda c: f"={c}{H['dpo_rs']}/{c}{H['dpo_kg']}*(1-{c}{H['exr']})", '0.0', "₹/kg")
drow("maa_p", "Methacrylic acid price paid", lambda c: f"={c}{H['maa_rs']}/{c}{H['maa_kg']}", '0.0', "₹/kg")
drow("ea_p", "Ethyl acrylate price paid", lambda c: f"={c}{H['ea_rs']}/{c}{H['ea_kg']}", '0.0', "₹/kg")
drow("mono_p", "Average monomer price (MAA + EA)", lambda c: f"=({c}{H['maa_rs']}+{c}{H['ea_rs']})/({c}{H['maa_kg']}+{c}{H['ea_kg']})", '0.0', "₹/kg")
drow("ph_p", "Phenol price paid", lambda c: f"={c}{H['ph_rs']}/{c}{H['ph_kg']}", '0.0', "₹/kg")
drow("mcb_p", "MCB price paid", lambda c: f"={c}{H['mcb_rs']}/{c}{H['mcb_kg']}", '0.0', "₹/kg")
drow("int", "Monomer used per kg of DRUGCOAT sold", lambda c: f"=({c}{H['maa_kg']}+{c}{H['ea_kg']})/{c}{H['dc_kg']}", '0.000', "kg/kg", "≈0.31: consistent with a 30%-solids dispersion")
drow("dc_mc", "Monomer cost per kg of DRUGCOAT", lambda c: f"=({c}{H['maa_rs']}+{c}{H['ea_rs']})/{c}{H['dc_kg']}", '0.0', "₹/kg")
drow("dc_mc%", "Monomer cost as % of DRUGCOAT net sales", lambda c: f"={c}{H['dc_mc']}/{c}{H['dc_pn']}", PCT)
drow("spread", "DRUGCOAT spread over monomers (net price − monomer cost)", lambda c: f"={c}{H['dc_pn']}-{c}{H['dc_mc']}", '0.0', "₹/kg")
drow("d_price", "Change in DRUGCOAT net price", lambda c: None if c == "B" else f"={c}{H['dc_pn']}-{chr(ord(c)-1)}{H['dc_pn']}", '+0.0;-0.0;0.0', "₹/kg")
drow("d_cost", "Change in monomer cost per kg", lambda c: None if c == "B" else f"={c}{H['dc_mc']}-{chr(ord(c)-1)}{H['dc_mc']}", '+0.0;-0.0;0.0', "₹/kg")
drow("pass", "Rupee pass-through (price change ÷ cost change)", lambda c: None if c == "B" else f"=IF(ABS({c}{H['d_cost']})<1,\"n.m.\",{c}{H['d_price']}/{c}{H['d_cost']})", '0%', "", "FY11: monomer costs jumped; how much of it reached customers within the year")
drow("dpo_rm", "DPO direct raw materials (phenol + MCB + caustic) as % of DPO net sales", lambda c: f"=({c}{H['ph_rs']}+{c}{H['mcb_rs']}+{c}{H['cs_rs']})/({c}{H['dpo_rs']}*(1-{c}{H['exr']}))", PCT, "", "Why the aroma unit earned little")
drow("u_liq", "Capacity utilisation: DRUGCOAT liquid", lambda c: f"={c}{H['p_liq']}/{c}{H['c_liq']}", '0%')
drow("u_pow", "Capacity utilisation: DRUGCOAT powder", lambda c: f"={c}{H['p_pow']}/{c}{H['c_pow']}", '0%')
drow("u_dpo", "Capacity utilisation: DPO", lambda c: f"={c}{H['p_dpo']}/{c}{H['c_dpo']}", '0%')
r += 1

section(wh, r, "B. Sales and raw materials by value, FY09–FY17 (₹; sales include excise)", 12); r += 1
BY = ["FY09", "FY10", "FY11", "FY12", "FY13", "FY14", "FY15", "FY16", "FY17"]
bc = [CL(2 + i) for i in range(len(BY))]  # B..J
BC = dict(zip(BY, bc))
hdr(wh, r, 1, ["₹"] + BY + ["Source / note"]); r += 1
VB = [
    ("b_dc", "DRUGCOAT sales", [119142269, 117770900, 170811160, 192917077, 235103412, 273415529, 272883474, 301028128, 355874542]),
    ("b_dpo", "DPO sales", [52534133, 87303673, 148768005, 197854921, 175747956, 195961181, 133844456, 123500022, 141367591]),
    ("b_oth", "Other and trading sales", [181875, 211536, 275620, 797462, 681430, 2505191, 2362711, 825300, 969075]),
    ("b_gross", "Total sales (incl. excise)", [171858277, 205286110, 319854785, 391569460, 411532798, 471881901, 409090642, 425353450, 498211208]),
    ("b_exc", "Excise duty", [18515125, 13920045, 26994138, 32383188, 34515439, 39360316, 36963159, 41053973, 46838202]),
    ("b_maa", "Methacrylic acid consumed", [20217886, 23133837, 39457084, 43397881, 49797203, 61376469, 68525309, 53583601, 60331762]),
    ("b_ea", "Ethyl acrylate consumed", [14247256, 15684739, 32429760, 35442118, 36597028, 47999149, 51157439, 38122676, 41178731]),
    ("b_ph", "Phenol consumed", [15640928, 24546196, 48107034, 46185441, 41624650, 48150311, 40080522, 34247020, 45106894]),
    ("b_mcb", "MCB consumed", [16714450, 27274488, 38559399, 43731642, 41804276, 54132493, 40825098, 33164029, 42240494]),
    ("b_pack", "Packing material", [None, None, 11660152, 10943855, 11195521, 14846601, 16734834, 14975472, 17626685]),
    ("b_rmo", "Other materials", [7728813, 10669108, 14811677, 19433317, 18364305, 20651985, 26050287, 31240241, 40794300]),
]
for key, lab, vals in VB:
    put(wh, f"A{r}", lab)
    for c, v in zip(bc, vals):
        if v is not None: put(wh, f"{c}{r}", v, "in", '#,##0')
    H[key] = r; r += 1
put(wh, f"K{H['b_dc']}", "AR notes 'Particulars of sale of products'; FY09–FY10 from quantity tables", "note")
put(wh, f"K{H['b_rmo']}", "FY09–FY10: caustic soda + other; packing not shown separately", "note")
put(wh, f"K{H['b_gross']}", "FY12 uses the FY12 report's own figures", "note")
r += 1
def brow(key, lab, f, fmt, note=""):
    global r
    put(wh, f"A{r}", lab)
    for c in bc:
        v = f(c)
        if v is not None: put(wh, f"{c}{r}", v, "calc", fmt)
    put(wh, f"K{r}", note, "note"); H[key] = r; r += 1
brow("b_exr", "Excise as % of sales", lambda c: f"={c}{H['b_exc']}/{c}{H['b_gross']}", PCT)
brow("b_dcn", "DRUGCOAT net sales (₹ Cr, excise removed pro rata)", lambda c: f"={c}{H['b_dc']}*(1-{c}{H['b_exr']})/10^7", '0.00')
brow("b_dpon", "DPO net sales (₹ Cr)", lambda c: f"={c}{H['b_dpo']}*(1-{c}{H['b_exr']})/10^7", '0.00')
brow("b_dcsh", "DRUGCOAT share of product sales", lambda c: f"={c}{H['b_dc']}/({c}{H['b_dc']}+{c}{H['b_dpo']})", PCT)
brow("b_dcg", "DRUGCOAT sales growth", lambda c: None if c == "B" else f"={c}{H['b_dc']}/{chr(ord(c)-1)}{H['b_dc']}-1", '+0%;-0%;0%')
brow("b_mono", "Monomers (MAA + EA) as % of DRUGCOAT sales (excl. excise)", lambda c: f"=({c}{H['b_maa']}+{c}{H['b_ea']})/({c}{H['b_dc']}*(1-{c}{H['b_exr']}))", PCT, "The key margin driver: swings between ~31% and ~48%")
brow("b_spr", "DRUGCOAT sales less monomers (₹ Cr)", lambda c: f"={c}{H['b_dcn']}-({c}{H['b_maa']}+{c}{H['b_ea']})/10^7", '0.00', "A rough 'gross spread' before other materials, packing, power and labour")
brow("b_monog", "Monomer bill growth", lambda c: None if c == "B" else f"=({c}{H['b_maa']}+{c}{H['b_ea']})/({chr(ord(c)-1)}{H['b_maa']}+{chr(ord(c)-1)}{H['b_ea']})-1", '+0%;-0%;0%', "Compare with DRUGCOAT sales growth: the gap is price pass-through plus volume")
brow("b_dporm", "Phenol + MCB as % of DPO sales (excl. excise)", lambda c: f"=({c}{H['b_ph']}+{c}{H['b_mcb']})/({c}{H['b_dpo']}*(1-{c}{H['b_exr']}))", PCT)
brow("b_rmall", "Total materials as % of net sales (whole company)", lambda c: f"=SUM({c}{H['b_maa']}:{c}{H['b_rmo']})/({c}{H['b_gross']}-{c}{H['b_exc']})", PCT)
r += 1
put(wh, f"A{r}", "FY17 report: 'substantial capacity expansion of DRUGCOAT polymer production and that of DRCOAT … app. ₹10 Crores … expected to be ready by Sept. 2017.'", "note")
wh.merge_cells(f"A{r}:K{r}"); r += 2

section(wh, r, "C. Pharma (DRUGCOAT/DRCOAT) business over 18 years (₹ crore, net of excise/GST)", 12); r += 1
CY = ["FY09", "FY10", "FY11", "FY12", "FY13", "FY14", "FY15", "FY16", "FY17", "FY18", "FY19", "FY20", "FY21", "FY22", "FY23", "FY24", "FY25", "FY26"]
cc = [CL(2 + i) for i in range(len(CY))]  # B..S
CCOL = dict(zip(CY, cc))
hdr(wh, r, 1, ["₹ crore"] + CY); r += 1
put(wh, f"A{r}", "Pharma revenue", bold=True)
for y in CY[:9]: put(wh, f"{CCOL[y]}{r}", f"={BC[y]}{H['b_dcn']}", "calc", '0.0')
put(wh, f"{CCOL['FY18']}{r}", "n.d.", "note"); put(wh, f"{CCOL['FY19']}{r}", "n.d.", "note")
for y, v in [("FY20", 40.2501), ("FY21", 56.4937), ("FY22", 69.1492)]: put(wh, f"{CCOL[y]}{r}", v, "in", '0.0')
put(wh, f"{CCOL['FY23']}{r}", 76.1, "in", '0.0', key=True, note="Estimate: FY23 total revenue ₹111.5 Cr less the valuer's projected aroma revenue of ₹35.4 Cr. Not disclosed.")
put(wh, f"{CCOL['FY24']}{r}", "=126.4-25.2", "in", '0.0', note="FY24 total ₹126.4 Cr less discontinued aroma revenue ₹25.2 Cr (AR 2024-25)")
put(wh, f"{CCOL['FY25']}{r}", f"={ref('AR Data', 'E' + str(A['Revenue']))}", "link", '0.0')
put(wh, f"{CCOL['FY26']}{r}", f"={ref('AR Data', 'F' + str(A['Revenue']))}", "link", '0.0')
H["c_rev"] = r; r += 1
put(wh, f"A{r}", "Pharma cost of goods (valuer)")
for y, v in [("FY20", 17.1197), ("FY21", 22.9782), ("FY22", 37.7323)]: put(wh, f"{CCOL[y]}{r}", v, "in", '0.0')
H["c_cogs"] = r; r += 1
put(wh, f"A{r}", "Pharma gross margin", bold=True)
for y in ["FY20", "FY21", "FY22"]: put(wh, f"{CCOL[y]}{r}", f"=1-{CCOL[y]}{H['c_cogs']}/{CCOL[y]}{H['c_rev']}", "calc", PCT)
for y, c in [("FY25", "E"), ("FY26", "F")]: put(wh, f"{CCOL[y]}{r}", f"=1-{ref('AR Data', c + str(A['Raw materials as % of revenue']))}", "link", PCT)
H["c_gm"] = r; r += 1
put(wh, f"A{r}", "Monomers as % of pharma sales")
for y in CY[:9]: put(wh, f"{CCOL[y]}{r}", f"={BC[y]}{H['b_mono']}", "calc", PCT)
H["c_mono"] = r; r += 1
put(wh, f"A{r}", "Pharma revenue growth")
for i, y in enumerate(CY):
    if i == 0: continue
    p = CY[i - 1]
    put(wh, f"{CCOL[y]}{r}", f"=IF(OR(ISTEXT({CCOL[y]}{H['c_rev']}),ISTEXT({CCOL[p]}{H['c_rev']})),\"\",{CCOL[y]}{H['c_rev']}/{CCOL[p]}{H['c_rev']}-1)", "calc", '+0%;-0%;0%')
H["c_g"] = r; r += 1
put(wh, f"A{r}", "Aroma (DPO) revenue, for reference")
for y in CY[:9]: put(wh, f"{CCOL[y]}{r}", f"={BC[y]}{H['b_dpon']}", "calc", '0.0')
for y, v in [("FY20", 16.3662), ("FY21", 18.1143), ("FY22", 15.1825)]: put(wh, f"{CCOL[y]}{r}", v, "in", '0.0')
put(wh, f"{CCOL['FY24']}{r}", 25.2, "in", '0.0')
H["c_dpo"] = r; r += 1
r += 1
put(wh, f"A{r}", "Pharma revenue CAGR FY11→FY26", bold=True); put(wh, f"D{r}", f"=({CCOL['FY26']}{H['c_rev']}/{CCOL['FY11']}{H['c_rev']})^(1/15)-1", "calc", PCT); H["cagr15"] = r; r += 1
put(wh, f"A{r}", "Pharma revenue CAGR FY17→FY26", bold=True); put(wh, f"D{r}", f"=({CCOL['FY26']}{H['c_rev']}/{CCOL['FY17']}{H['c_rev']})^(1/9)-1", "calc", PCT); H["cagr9"] = r; r += 1
put(wh, f"A{r}", "Pharma revenue multiple FY11→FY26", bold=True); put(wh, f"D{r}", f"={CCOL['FY26']}{H['c_rev']}/{CCOL['FY11']}{H['c_rev']}", "calc", '0.0"x"'); r += 1
put(wh, f"A{r}", "Sources: FY09–FY17 annual reports; FY20–FY22 pharma and aroma from the registered valuer's report (12 Sep 2022, earning track record of each unit; ₹ lakh converted). The valuer's FY22 aroma figure (₹15.2 Cr) plus pharma (₹69.1 Cr) is ₹8 Cr short of reported FY22 revenue (₹92.6 Cr), another sign the valuation paperwork was loose. FY18–FY19 not disclosed (n.d.).", "note")
wh.merge_cells(f"A{r}:S{r}"); wh[f"A{r}"].alignment = wrap; wh.row_dimensions[r].height = 30; r += 2

section(wh, r, "D. Extrapolation to FY26: how much are they making, and at what price? (edit the yellow cells)", 12); r += 1
put(wh, f"A{r}", "Route 1 — from price: assume how fast the average selling price per kg has grown since FY11", bold=True); r += 1
hdr(wh, r, 1, ["", "Low price growth", "Mid", "High price growth", "Note"], fill=fill_sub, font=f_b); r += 1
put(wh, f"A{r}", "FY11 DRUGCOAT price, excl. excise (₹/kg)")
for c in "BCD": put(wh, f"{c}{r}", f"=$D${H['dc_pn']}", "calc", '0.0')
H["e_p0"] = r; r += 1
put(wh, f"A{r}", "Assumed average price growth per year, FY11→FY26")
for c, v in zip("BCD", (0.03, 0.05, 0.07)): put(wh, f"{c}{r}", v, "in", PCT, key=True)
put(wh, f"E{r}", "Mix shift to powder grades and DRCOAT ready-mixes (sold at a higher ₹/kg) pushes this up", "note")
H["e_g"] = r; r += 1
put(wh, f"A{r}", "Implied FY26 average price (₹/kg)")
for c in "BCD": put(wh, f"{c}{r}", f"={c}{H['e_p0']}*(1+{c}{H['e_g']})^15", "calc", '0.0')
H["e_p1"] = r; r += 1
put(wh, f"A{r}", "FY26 pharma revenue (₹ Cr)")
for c in "BCD": put(wh, f"{c}{r}", f"=${CCOL['FY26']}${H['c_rev']}", "link", '0.0')
H["e_rev"] = r; r += 1
put(wh, f"A{r}", "Implied FY26 volume (tonnes, liquid-equivalent)", bold=True)
for c in "BCD": put(wh, f"{c}{r}", f"={c}{H['e_rev']}*10^7/{c}{H['e_p1']}/1000", "calc", '#,##0')
H["e_vol"] = r; r += 1
put(wh, f"A{r}", "Implied volume growth per year since FY11")
for c in "BCD": put(wh, f"{c}{r}", f"=({c}{H['e_vol']}/($D${H['dc_kg']}/1000))^(1/15)-1", "calc", PCT)
H["e_vg"] = r; r += 1
put(wh, f"A{r}", "Implied volume vs FY11 installed DRUGCOAT capacity (1,320 t)")
for c in "BCD": put(wh, f"{c}{r}", f"={c}{H['e_vol']}/($D${H['c_liq']}+$D${H['c_pow']})", "calc", '0.0"x"')
H["e_cap"] = r; r += 2

put(wh, f"A{r}", "Route 2 — from cost: work back from the FY26 raw-material bill", bold=True); r += 1
for key, lab, val, fmt, kind, keyc, note in [
    ("r_rm", "FY26 raw-material cost (₹ Cr)", f"={ref('AR Data', 'F' + str(A['Revenue']))}*{ref('AR Data', 'F' + str(A['Raw materials as % of revenue']))}", '0.0', "link", False, "AR Data"),
    ("r_ms", "Monomers' share of the raw-material bill", f"={ref('Products', 'E' + str(PR['monoshare']))}", PCT, "link", False, "Products sheet estimate (FY17 actual for the whole company incl. DPO: see section B)"),
    ("r_mp", "Average monomer price paid in FY26 (₹/kg)", 140, '0.0', "in", True, "PLACEHOLDER: replace with current Indian prices for methacrylic acid, ethyl acrylate and MMA. FY11 actual was ₹150/kg."),
    ("r_int", "Monomer per kg of product (FY11 actual)", f"=D{H['int']}", '0.000', "calc", False, "Assumes the product mix still looks like FY11 (liquid dispersions)"),
]:
    put(wh, f"A{r}", lab); put(wh, f"B{r}", val, kind, fmt, key=keyc); put(wh, f"C{r}", note, "note"); H[key] = r; r += 1
put(wh, f"A{r}", "Implied FY26 monomer use (tonnes)", bold=True); put(wh, f"B{r}", f"=B{H['r_rm']}*B{H['r_ms']}*10^7/B{H['r_mp']}/1000", "calc", '#,##0'); H["r_mt"] = r; r += 1
put(wh, f"A{r}", "Implied FY26 volume (tonnes, liquid-equivalent)", bold=True); put(wh, f"B{r}", f"=B{H['r_mt']}/B{H['r_int']}", "calc", '#,##0'); H["r_vol"] = r; r += 1
put(wh, f"A{r}", "Implied FY26 average price (₹/kg)", bold=True); put(wh, f"B{r}", f"=${CCOL['FY26']}${H['c_rev']}*10^7/(B{H['r_vol']}*1000)", "calc", '0.0'); H["r_p"] = r; r += 1
put(wh, f"A{r}", "Implied price growth per year since FY11"); put(wh, f"B{r}", f"=(B{H['r_p']}/D{H['dc_pn']})^(1/15)-1", "calc", PCT); H["r_pg"] = r; r += 1
put(wh, f"A{r}", "Implied volume growth per year since FY11"); put(wh, f"B{r}", f"=(B{H['r_vol']}/(D{H['dc_kg']}/1000))^(1/15)-1", "calc", PCT); H["r_vg"] = r; r += 1
put(wh, f"A{r}", "Implied volume vs FY11 installed capacity"); put(wh, f"B{r}", f"=B{H['r_vol']}/(D{H['c_liq']}+D{H['c_pow']})", "calc", '0.0"x"'); H["r_cap"] = r; r += 1
put(wh, f"A{r}", "Implied monomer cost as % of pharma revenue"); put(wh, f"B{r}", f"=B{H['r_rm']}*B{H['r_ms']}/${CCOL['FY26']}${H['c_rev']}", "calc", PCT); H["r_m%"] = r; r += 1
put(wh, f"A{r}", "Compare: monomers as % of DRUGCOAT sales in FY11 / FY17"); put(wh, f"B{r}", f"=D{H['dc_mc%']}", "calc", PCT); put(wh, f"C{r}", f"={BC['FY17']}{H['b_mono']}", "calc", PCT); r += 2
put(wh, f"A{r}", "Caveat: both routes are estimates. Since FY17 the company sells more powder grades and DRCOAT ready-mixes (which use bought-in HPMC/PVA, not monomers), so a kg today is worth more and uses less monomer per rupee than in FY11. Treat the outputs as a range, and ask management for actual volumes and product split (Questions Q13).", "note")
wh.merge_cells(f"A{r}:K{r}"); wh[f"A{r}"].alignment = wrap; wh.row_dimensions[r].height = 42; r += 2

section(wh, r, "E. What the old reports tell us", 12); r += 1
for t in [
    "Pharma has compounded about 15% a year for 15 years (₹15 Cr in FY11 to ₹134 Cr in FY26). It was already the larger, steadier business; DPO swung with phenol and MCB prices and earned thin margins (raw materials alone took 50–77% of DPO sales).",
    "DRUGCOAT was sold mainly as a liquid dispersion at about ₹96–102 per kg before excise (≈ ₹320–340 per kg of dry polymer), made from roughly 0.31 kg of methacrylic acid + ethyl acrylate per kg.",
    "Monomers took 31–48% of DRUGCOAT sales over FY09–FY17. Peaks (FY11–FY12, FY15) followed monomer price spikes; troughs (FY16–FY17) followed falls. The margin has always moved with the monomer cycle — the same pattern as FY22→FY26.",
    "Pass-through is partial: in FY11 methacrylic acid rose ~23% and ethyl acrylate ~52%; DRUGCOAT's price rose only ~6.5% (before excise), recovering about half of the rupee cost increase within the year, so the spread over monomers fell from ₹62 to ₹55 per kg. In FY10 the price fell even though costs were flat.",
    "Capacity was a constraint early: in FY11 liquid DRUGCOAT ran at ~124% of its stated 1,200 t capacity. The FY17 expansion (₹10 Cr) and FY22 capex (₹24 Cr) added room; no recent capacity is disclosed.",
    "Imports fell from 14% of raw materials in FY09 to zero by FY14 — monomers are sourced in India, so rupee prices of Indian monomer producers are the right benchmark.",
]:
    put(wh, f"A{r}", "• " + t); wh.merge_cells(f"A{r}:K{r}"); wh[f"A{r}"].alignment = wrap; wh.row_dimensions[r].height = 30; r += 1
widths(wh, {"A": 58, **{CL(i): 11.5 for i in range(2, 20)}})
wh.column_dimensions["F"].width = 14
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
    ("Business quality", "ROCE, FY26", f"={fin('ROCE','FY26')}", PCT, 0.10, 0.30, 2, "Screener"),
    ("Business quality", "EBITDA margin, latest 12 months", f"={ref('Peers', 'G' + str(P['530477']))}", PCT, 0.12, 0.30, 1, "Peers sheet"),
    ("Business quality", "Gross margin, latest 12 months", f"={ref('Peers', 'F' + str(P['530477']))}", PCT, 0.35, 0.60, 1, "Peers sheet"),
    ("Business quality", "EBITDA margin vs peer median (points)", f"={ref('Peers', 'G' + str(P['diff']))}", PCT, -0.05, 0.10, 1, "Peers sheet"),
    ("Business quality", "Largest customer, % of revenue", 0.10, PCT, 0.30, 0.05, 1, "AR: no customer is 10% of revenue (blue = input)"),
    ("Business quality", "Moat score (average, Products sheet)", f"={ref('Products', 'C' + str(PR['mavg']))}", '0.0', 1, 5, 2, "Products sheet section 8"),
    ("Business quality", "Product substitution threat (average score, Products sheet)", f"={ref('Products', 'F' + str(PR['tavg']))}", '0.0', 16, 4, 1.5, "Products sheet section 7: lower is better"),
    ("Earnings quality", "EBITDA margin under your raw-material scenario", f"={ref('Products', 'B' + str(PR['s_new']))}", PCT, 0.15, 0.35, 1, "Products sheet section 6"),
    ("Financial strength", "Debt / equity, FY26", f"={fin('D/E','FY26')}", '0.00', 1.0, 0.0, 1, "Screener"),
    ("Financial strength", "Net cash as % of market cap", f"={IN('netcash')}/{IN('mcap')}", PCT, -0.10, 0.10, 1, ""),
    ("Financial strength", "Cash from operations / PAT, FY23–FY26", f"={ar('CFO/PAT 4y')}", '0.00', 0.5, 1.0, 2, "AR Data"),
    ("Growth", "Revenue CAGR FY21–FY26", f"=({fin('Sales','FY26')}/{fin('Sales','FY21')})^(1/5)-1", PCT, 0.05, 0.18, 1, "Screener; FY21 includes aroma, so understates pharma growth"),
    ("Growth", "PAT CAGR FY23–FY26 (continuing)", f"=({ar('PAT (continuing operations)','F')}/{ar('PAT (continuing operations)','C')})^(1/3)-1", PCT, 0.05, 0.25, 1, "AR Data"),
    ("Growth", "H1 FY27 revenue growth", f"={ref('Quarterly', 'B' + str(Q['H1g']))}", PCT, 0.0, 0.25, 1, "Quarterly sheet"),
    ("Earnings quality", "Receivable days (gross), FY26", f"={ar('GrossDays')}", DAYS, 150, 60, 1, "AR Data"),
    ("Earnings quality", "Credit-impaired receivables, % of gross", f"={ar('CI%')}", PCT, 0.20, 0.02, 1, "AR Data"),
    ("Earnings quality", "Capital advances, % of total assets", f"={ar('Adv%TA')}", PCT, 0.20, 0.02, 1.5, "AR Data"),
    ("Earnings quality", "EBITDA margin if raw materials return to FY24 level", f"={ref('AR Data', 'B' + str(A['RM_at_FY24']))}", PCT, 0.12, 0.30, 1, "AR Data sensitivity grid"),
    ("Governance", "Red-flag risk ratio (points ÷ max)", f"={ref('Red Flags', 'I' + str(RF_RATIO))}", PCT, 0.80, 0.10, 3, "Red Flags sheet"),
    ("Governance", "KMP pay as % of PAT, FY26", f"={ar('KMP%')}", PCT, 0.15, 0.03, 1, "AR Data"),
    ("Governance", "Unsatisfactory management answers", f"={ref('Questions', 'E' + str(Q_BAD))}", '0', 3, 0, 2, "Questions sheet"),
    ("Governance", "Promoter shares pledged", 0, PCT, 0.20, 0.0, 1, "Nil in every filing since 2016"),
    ("Governance", "Treatment of minority holders (your judgement)", 2, '0.0', 1, 5, 1, "Votes against MD pay overridden; Reg 23(4) issue"),
    ("Valuation", "P/E, latest 12 months", f"={ref('Valuation', 'E' + str(VS['pe_ttm']))}", MULT, 35, 12, 1, "Valuation sheet"),
    ("Valuation", "Market cap / EBITDA, latest 12 months", f"={ref('Valuation', 'E' + str(VS['ev_ttm']))}", MULT, 25, 8, 1, "Valuation sheet"),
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
CATS = [("Business quality", 0.25), ("Financial strength", 0.10), ("Growth", 0.15), ("Earnings quality", 0.15), ("Governance", 0.20), ("Valuation", 0.15)]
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
widths(wsc, {"A": 20, "B": 50, "C": 13, "D": 11, "E": 11, "F": 11, "G": 12, "H": 11, "I": 11, "J": 60})
wsc.freeze_panes = "C5"

# =====================================================================
# Decision (dashboard)
# =====================================================================
wd = ws_["Decision"]
title(wd, "Vikram Thermo (India) Ltd — BSE 530477: invest or not?",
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
r = 6
hdr(wd, r, 1, ["Headline", "Value", "", "What drives it"]); r += 1
DEC = [
    ("Overall score (out of 5)", f"={ref('Scorecard','D'+str(SC_TOTAL))}", '0.00', "Scorecard"),
    ("Score needed to invest", f"={IN('t_inv')}", '0.00', "Inputs"),
]
# fixed row positions used by the verdict formula: B9 score, B13 price, B17 buy-below
rows_def = [
    (7, "Scorecard categories →", None, None, ""),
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
    (20, "P/E, latest 12 months", f"={ref('Valuation','E'+str(VS['pe_ttm']))}", MULT, "Peer median on Peers sheet"),
    (21, "Peer median P/E", f"={ref('Peers','M'+str(P['median']))}", MULT, "Peers"),
    (22, "EBITDA margin, latest 12 months", f"={ref('Peers','G'+str(P['530477']))}", PCT, "Peers"),
    (23, "Peer median EBITDA margin", f"={ref('Peers','G'+str(P['median']))}", PCT, "Peers"),
    (24, "Governance discount applied", f"={IN('govdisc')}", PCT, "Inputs"),
]
wd.cell(row=6, column=1).value = "Headline"
for rr, lab, f, fmt, src in rows_def:
    if rr == 7: continue
    put(wd, f"A{rr}", lab, bold=rr in (9, 17))
    c = put(wd, f"B{rr}", f, "link", fmt)
    if rr in (9, 17): c.fill = fill_out; c.font = Font(name=F, size=11, bold=True, color=GREEN)
    put(wd, f"D{rr}", src, "note")
# category scores to the right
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
    "Business: strong. Highest EBITDA margin in the peer set (~41%), ROCE ~36%, net cash, profits convert to cash, H1 FY27 revenue +30%.",
    "Margin risk: about half of the margin gain since FY22 came from cheaper raw materials. The bear case uses a 26% margin; check the AR Data raw-material grid.",
    "Governance: the main reason for caution. Undisclosed ₹5.16 Cr loan to a promoter company, ₹33.6 Cr unexplained prepaid capex, promoter pay up ~4x, minority votes overridden.",
    "Price: at ~21x trailing earnings the market already assumes today's margins last. The sensitivity table on Valuation shows what margin and multiple the price implies.",
    "Next step: get answers to the questions on the Questions sheet (especially Q1 and Q7), update statuses, and this verdict will move.",
    "This workbook is an analysis aid built from public filings, not investment advice. Check any figure you rely on against the filing on BSE.",
]:
    put(wd, f"A{r}", "• " + t); wd.merge_cells(f"A{r}:H{r}"); wd[f"A{r}"].alignment = wrap; wd.row_dimensions[r].height = 28; r += 1
widths(wd, {"A": 44, "B": 16, "C": 3, "D": 40, "E": 3, "F": 22, "G": 10, "H": 10})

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
    ("1,234", f_in, fill_key, "Yellow fill: key assumption or judgement — these are the cells to change"),
    ("1,234", f_calc, fill_out, "Light green fill: key output")]:
    c = wm.cell(row=r, column=1, value=txt); c.font = font
    if fill: c.fill = fill
    put(wm, f"B{r}", meaning); r += 1
r += 1
hdr(wm, r, 1, ["Sheet", "What it does"]); r += 1
for n, d in [
    ("Decision", "One-page verdict: score, valuation range, buy-below price, open red flags. Nothing to edit here."),
    ("Inputs", "Share price, governance discount, margin of safety, bear/base/bull assumptions, decision thresholds."),
    ("Scorecard", "26 parameters in 6 categories, each scored 1–5. Edit the thresholds, weights, overrides and judgement scores."),
    ("Red Flags", "13 governance and business risks. Update severity, likelihood and status as answers come in. A confirmed kill-switch flag forces AVOID."),
    ("Questions", "13 questions for management or the AGM. Record answers and status; unsatisfactory answers lower the score."),
    ("Valuation", "5-year DCF and exit-P/E value for each scenario, probability-weighted value, buy-below price, and a margin × multiple sensitivity table."),
    ("Financials", "FY15–FY26 + latest 12 months from Screener, with margins, returns, cash flow and working-capital days."),
    ("Quarterly", "Last 13 quarters, quarterly margin chart, first-half growth, shareholding."),
    ("AR Data", "Exact annual-report figures: raw-material ratios, capital advances, receivable quality, Vikram Aroma balance, KMP pay, net cash, raw-material sensitivity."),
    ("Products", "What they sell, where it sits in a tablet, raw materials, raw-material sensitivity calculator, substitution threats, moat check, product KPIs."),
    ("Product History", "Old annual reports FY09–FY17: volumes, ₹/kg prices, raw-material quantities and prices, capacity, product split; pharma revenue FY09–FY26; extrapolation of today's volumes and prices."),
    ("Peers", "Listed Indian peers on margins, returns, receivables and valuation, plus global excipient benchmarks."),
    ("Feedback Log", "Record each change you ask for, so the model's history stays visible."),
    ("Sources", "Where every block of data came from.")]:
    put(wm, f"A{r}", n, bold=True); put(wm, f"B{r}", d); wm[f"B{r}"].alignment = wrap; r += 1
r += 1
hdr(wm, r, 1, ["Routine", "Steps"]); r += 1
for n, d in [
    ("Before any buy decision", "Update the share price on Inputs. Read the verdict on Decision."),
    ("After new quarterly results", "Add the quarter on Quarterly; update the TTM column on Financials and Peers; revisit FY27 growth on Inputs."),
    ("After a management answer", "Set the status on Questions, then update the linked red flag's likelihood or status on Red Flags."),
    ("If you disagree with a score", "Type your own score (1–5) in the Override column on Scorecard and write why in the comment column."),
    ("To change how much each area matters", "Edit category weights at the bottom of Scorecard (they should add to 100%).")]:
    put(wm, f"A{r}", n, bold=True); put(wm, f"B{r}", d); wm[f"B{r}"].alignment = wrap; r += 1
widths(wm, {"A": 34, "B": 110})

# =====================================================================
# Feedback Log
# =====================================================================
wf = ws_["Feedback Log"]
title(wf, "Feedback and change log", "Add a row for each change. The first row shows the format.")
hdr(wf, 4, 1, ["Date", "Requested by", "Change requested", "Sheets changed", "Effect on verdict", "Version"])
for col, v in zip("ABCDEF", ["2026-12-05", "Analysis", "Initial build: financials, peers, valuation scenarios, scorecard, red flags, questions", "All", "Baseline", "v1"]):
    put(wf, f"{col}1".replace("1", "5"), v, "in")
for col, v in zip("ABCDEF", ["2026-12-05", "User", "Add a sheet on products, raw materials, raw-material sensitivity and substitutes", "Products (new), Scorecard, Read Me", "Two new scorecard parameters; moat score now comes from Products", "v2"]):
    put(wf, f"{col}6", v, "in")
for col, v in zip("ABCDEF", ["2026-12-06", "User", "Mine the old annual reports (FY09 onward) for volumes, raw-material consumption and product prices, and extrapolate", "Product History (new), Read Me, Sources", "No score change; adds evidence on pass-through and volumes", "v3"]):
    put(wf, f"{col}7", v, "in")
for rr in (5, 6, 7):
    for col in "ABCDEF": wf[f"{col}{rr}"].alignment = wrap
widths(wf, {"A": 12, "B": 16, "C": 60, "D": 24, "E": 30, "F": 9})

# =====================================================================
# Sources
# =====================================================================
wsrc = ws_["Sources"]
title(wsrc, "Sources")
r = 3
hdr(wsrc, r, 1, ["Data", "Source"]); r += 1
for a, b in [
    ("Financials, Quarterly, Peers (Indian)", "screener.in company pages: 530477, CLEAN, NITTAGELA, FINEORG, SIGACHI, NATCAPSUQ, IONEXCHANG, 544371 — fetched Dec 2026"),
    ("AR Data", "Vikram Thermo annual reports FY2021-22 to FY2025-26 (vikramthermo.com): statements, notes 3, 3A, 6, 10, 40, related-party note, Section 134 and 186 annexures"),
    ("KMP pay", "MGT-7 annual returns 2020-21, 2022-23, 2024-25; annual-report remuneration disclosures"),
    ("Red flags", "Board outcomes, half-yearly related-party filings to BSE, AGM scrutinizer reports 2019–2026, NCLT papers, valuation report (30 Jun 2022) — see the governance review artifact"),
    ("Product History", "Annual reports 2009-10 to 2016-17 (quantitative details, notes on sale of products and material consumed); registered valuer's report dated 12 Sep 2022 (unit-wise earning track record)"),
    ("Quarterly results Sep 2026", "Results for quarter ended 30-09-2026 (company website / BSE)"),
    ("Ashland Life Sciences", "investor.ashland.com/node/36896 and /node/36706 (Q4 and Q3 FY2025 results)"),
    ("Evonik", "evonik.com press releases: Q3 2025, Q4 2025, Q2 2026"),
    ("Ideal Cures", "tofler.in/ideal-cures-private-limited/company/U24239MH1988PTC048150"),
    ("Caveat", "Some company PDFs were scanned and read by OCR. Check any figure you rely on against the original filing on BSE.")]:
    put(wsrc, f"A{r}", a, bold=True); put(wsrc, f"B{r}", b); wsrc[f"B{r}"].alignment = wrap; r += 1
widths(wsrc, {"A": 34, "B": 120})

for w in wb.worksheets:
    w.sheet_properties.tabColor = {"Decision": "1F3864", "Inputs": "FFC000", "Scorecard": "FFC000", "Red Flags": "C00000", "Questions": "C00000"}.get(w.title, "70AD47" if w.title in ("Products", "Product History") else "A6A6A6")
wb.save(OUT)
print("saved", OUT)
