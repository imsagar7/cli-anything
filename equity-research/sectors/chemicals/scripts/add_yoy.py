import sys
from collections import Counter
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment

path = sys.argv[1]
wb = load_workbook(path)
src = wb["Annual Sales"]
for n in ("Annual Sales YoY %", "Sales Growth Stability"):
    if n in wb.sheetnames: del wb[n]
hdr = [c.value for c in src[1]]
last = src.max_row
codes = [src.cell(row=r, column=2).value for r in range(2, last + 1)]
dups = [c for c, k in Counter(codes).items() if k > 1]
assert not dups, dups
fy_cols = [i + 1 for i, h in enumerate(hdr) if isinstance(h, str) and h.startswith("FY")]   # E..Y
LASTFY = CL(fy_cols[-1])  # Y = FY2026
RNG = lambda col: f"'Annual Sales'!${col}$2:${col}${last}"

HDR = Font(bold=True, color="FFFFFF"); FILL = PatternFill("solid", fgColor="1F4E78")
BLUE = Font(color="0000FF"); GREEN = Font(color="008000"); BOLD = Font(bold=True); NOTE = Font(italic=True, color="595959", size=9)
YEL = PatternFill("solid", fgColor="FFFF00")

# ---------------- Sheet 1: YoY % ----------------
idx = wb.sheetnames.index("Annual Sales") + 1
ws = wb.create_sheet("Annual Sales YoY %", idx)
help_col = len(fy_cols) + 5 + 1  # one blank column after the FY columns
HC = CL(help_col)
ws.append(hdr[:4] + hdr[4:4 + len(fy_cols)] + [None, "Row in Annual Sales (helper)"])
for r in range(2, last + 1):
    for c in range(1, 5):
        ws.cell(row=r, column=c, value=src.cell(row=r, column=c).value)
    ws[f"{HC}{r}"] = f"=MATCH($B{r},'Annual Sales'!$B$2:$B${last},0)"
    ws[f"{HC}{r}"].font = Font(color="808080")
    for j, col in enumerate(fy_cols):
        L = CL(col)
        if j == 0:
            continue  # first year has no prior year
        P = CL(col - 1)
        cur, prev = f"INDEX({RNG(L)},${HC}{r})", f"INDEX({RNG(P)},${HC}{r})"
        cell = ws[f"{L}{r}"]
        cell.value = f'=IF(AND(ISNUMBER({cur}),ISNUMBER({prev})),IF({prev}>0,{cur}/{prev}-1,""),"")'
        cell.number_format = '0.0%;-0.0%;0.0%'
        cell.font = GREEN
for c in range(1, help_col + 1):
    cell = ws.cell(row=1, column=c)
    if cell.value is not None:
        cell.font = HDR; cell.fill = FILL; cell.alignment = Alignment(horizontal="center", wrap_text=True)
ws.freeze_panes = "E2"
for k, w in {"A": 26, "B": 14, "C": 24, "D": 13}.items(): ws.column_dimensions[k].width = w
for col in fy_cols: ws.column_dimensions[CL(col)].width = 9
ws.column_dimensions[HC].width = 12
ws.auto_filter.ref = f"A1:{CL(fy_cols[-1])}{last}"
grid = f"{CL(fy_cols[1])}2:{LASTFY}{last}"
ws.conditional_formatting.add(grid, ColorScaleRule(start_type="num", start_value=-0.3, start_color="F8696B",
                                                   mid_type="num", mid_value=0, mid_color="FFFFFF",
                                                   end_type="num", end_value=0.3, end_color="63BE7B"))
ws[f"{CL(fy_cols[0])}1"].comment = Comment("No prior year in the data, so no growth figure.", "Model")
ws["A1"].comment = Comment("YoY % = this year's sales / last year's sales - 1, pulled from 'Annual Sales'. Blank when either year is missing or last year's sales were zero or negative. TTM is left out because it overlaps FY2026. Rows look up their company by Code, so the sheet can be sorted or filtered safely.", "Model")

# ---------------- Sheet 2: Stability ----------------
st = wb.create_sheet("Sales Growth Stability", idx + 1)
st["A1"] = "Sales growth stability: how steadily has each company grown?"; st["A1"].font = Font(bold=True, size=14, color="1F4E78")
st["A2"] = ("Measured on year-on-year sales growth over the last N fiscal years ending FY2026 (from 'Annual Sales YoY %'). "
            "Main number = Consistency ratio = average growth ÷ volatility (standard deviation of growth). Higher = faster AND steadier growth.")
st["A2"].font = NOTE
settings = [
    ("Years of growth to measure (N, window ends FY2026)", 10, "0", "B4"),
    ("Minimum years of data needed for a score", 5, "0", "B5"),
    ("'Fast' means average growth of at least", 0.10, "0%", "B6"),
    ("'Steady' means volatility (SD) of at most", 0.12, "0%", "B7"),
    ("…and growth in at least this share of years", 0.80, "0%", "B8"),
]
for i, (lab, v, fmt, cell) in enumerate(settings):
    r = 4 + i
    st[f"A{r}"] = lab
    st[cell] = v; st[cell].font = BLUE; st[cell].fill = YEL; st[cell].number_format = fmt
dvN = DataValidation(type="whole", operator="between", formula1="3", formula2=str(len(fy_cols) - 1)); st.add_data_validation(dvN); dvN.add("B4")
dvM = DataValidation(type="whole", operator="between", formula1="2", formula2=str(len(fy_cols) - 1)); st.add_data_validation(dvM); dvM.add("B5")
st["C4"] = f"Max {len(fy_cols) - 1}. Most companies have data from FY2015, so 10–11 is the practical maximum."; st["C4"].font = NOTE
st["C5"] = "Companies with fewer years show 'Not enough data'."; st["C5"].font = NOTE
st["C6"] = "These three thresholds only drive the Profile label; change them to suit you."; st["C6"].font = NOTE

H0 = 10
cols = ["Company", "Code", "Sub-industry", "Basis", "Years of data", "Sales CAGR over window", "Average YoY growth",
        "Median YoY growth", "Volatility (SD of YoY growth)", "Consistency ratio (avg ÷ SD)", "Share of years with growth",
        "Worst year", "Best year", "Consistency rank (1 = steadiest)", "Profile", "Row (helper)", "Sales-row (helper)"]
for j, h in enumerate(cols, 1):
    c = st.cell(row=H0, column=j, value=h); c.font = HDR; c.fill = FILL; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
st.row_dimensions[H0].height = 45
r0, r1 = H0 + 1, H0 + (last - 1)
YOY = "'Annual Sales YoY %'"
for i in range(last - 1):
    r = r0 + i
    for c in range(1, 5):
        st.cell(row=r, column=c, value=src.cell(row=2 + i, column=c).value)
    st[f"P{r}"] = f"=MATCH($B{r},{YOY}!$B$2:$B${last},0)"
    st[f"Q{r}"] = f"=MATCH($B{r},'Annual Sales'!$B$2:$B${last},0)"
    W = f"OFFSET({YOY}!${LASTFY}$1,$P{r},1-$B$4,1,$B$4)"
    end = f"INDEX('Annual Sales'!${LASTFY}$2:${LASTFY}${last},$Q{r})"
    start = f"INDEX(OFFSET('Annual Sales'!${LASTFY}$2:${LASTFY}${last},0,-$B$4),$Q{r})"
    f = {
        "E": f"=COUNT({W})",
        "F": f'=IF(AND(ISNUMBER({end}),ISNUMBER({start})),IF(AND({end}>0,{start}>0),({end}/{start})^(1/$B$4)-1,""),"")',
        "G": f'=IF(E{r}<$B$5,"",AVERAGE({W}))',
        "H": f'=IF(E{r}<$B$5,"",MEDIAN({W}))',
        "I": f'=IF(E{r}<$B$5,"",STDEV({W}))',
        "J": f'=IF(OR(G{r}="",I{r}=""),"",IF(I{r}=0,"",G{r}/I{r}))',
        "K": f'=IF(E{r}<$B$5,"",COUNTIF({W},">0")/E{r})',
        "L": f'=IF(E{r}<$B$5,"",MIN({W}))',
        "M": f'=IF(E{r}<$B$5,"",MAX({W}))',
        "N": f'=IF(J{r}="","",RANK(J{r},$J${r0}:$J${r1}))',
        "O": (f'=IF(G{r}="","Not enough data",IF(G{r}<=0,"Shrinking",IF(G{r}>=$B$6,'
              f'IF(AND(I{r}<=$B$7,K{r}>=$B$8),"Fast and steady","Fast but volatile"),'
              f'IF(AND(I{r}<=$B$7,K{r}>=$B$8),"Slow but steady","Slow and volatile"))))'),
    }
    fmts = {"E": "0", "F": "0.0%;-0.0%;0.0%", "G": "0.0%;-0.0%;0.0%", "H": "0.0%;-0.0%;0.0%", "I": "0.0%",
            "J": "0.00;-0.00;0.00", "K": "0%", "L": "0.0%;-0.0%;0.0%", "M": "0.0%;-0.0%;0.0%", "N": "0", "O": "@"}
    for k, v in f.items():
        st[f"{k}{r}"] = v; st[f"{k}{r}"].number_format = fmts[k]
        st[f"{k}{r}"].font = GREEN if k in ("E", "F", "G", "H", "I", "K", "L", "M") else Font(color="000000")
    for k in "PQ": st[f"{k}{r}"].font = Font(color="808080")
st.freeze_panes = f"E{r0}"
for k, w in {"A": 26, "B": 14, "C": 22, "D": 13, "E": 8, "F": 11, "G": 11, "H": 11, "I": 12, "J": 12, "K": 11,
             "L": 10, "M": 10, "N": 11, "O": 18, "P": 9, "Q": 9}.items():
    st.column_dimensions[k].width = w
st.column_dimensions["A"].width = 46  # also holds the settings labels
st.auto_filter.ref = f"A{H0}:O{r1}"
st.conditional_formatting.add(f"J{r0}:J{r1}", ColorScaleRule(start_type="num", start_value=0, start_color="F8696B",
                                                              mid_type="num", mid_value=1, mid_color="FFEB84",
                                                              end_type="num", end_value=3, end_color="63BE7B"))
for lab, color in [("Fast and steady", "C6EFCE"), ("Slow but steady", "DDEBF7"), ("Fast but volatile", "FFEB9C"),
                   ("Slow and volatile", "FCE4D6"), ("Shrinking", "F8CBAD")]:
    st.conditional_formatting.add(f"O{r0}:O{r1}", CellIsRule(operator="equal", formula=[f'"{lab}"'], fill=PatternFill("solid", fgColor=color)))
st.conditional_formatting.add(f"I{r0}:I{r1}", ColorScaleRule(start_type="num", start_value=0.05, start_color="63BE7B",
                                                              mid_type="num", mid_value=0.2, mid_color="FFEB84",
                                                              end_type="num", end_value=0.5, end_color="F8696B"))
notes = {
    "F": "Compound annual growth from N years before FY2026 to FY2026. Blank if either end is missing (e.g. no FY2026 results yet).",
    "G": "Simple average of the yearly growth rates. One freak year (e.g. +300% from a tiny base) can pull it up — compare with the median.",
    "H": "Middle growth rate: less affected by one-off spikes.",
    "I": "Standard deviation of yearly growth. Lower = steadier. Roughly: under 10% very steady, 10–20% normal for chemicals, over 30% erratic.",
    "J": "Average growth ÷ volatility. Rough guide: above 1.5 = consistent compounder; 0.5–1.5 = grows but bumpy; below 0.5 = erratic or flat. Same idea as a Sharpe ratio, applied to sales growth.",
    "K": "Share of years in which sales grew.",
    "L": "Worst single year: shows how bad a downturn got.",
    "N": "Rank of the consistency ratio among all companies with a score.",
    "O": "Driven by the thresholds in B6:B8.",
}
for k, t in notes.items(): st[f"{k}{H0}"].comment = Comment(t, "Model")
st.column_dimensions["P"].hidden = True; st.column_dimensions["Q"].hidden = True

# README notes
rd = wb["README"]
n = rd.max_row
for t in ["",
          "Annual Sales YoY % (added 11 Dec 2026): year-on-year sales growth for every company and year, calculated by formula from 'Annual Sales'.",
          "Sales Growth Stability (added 11 Dec 2026): for each company over the last N years — CAGR, average and median growth, volatility (SD), consistency ratio (average ÷ SD), share of up-years, worst and best year, rank and a profile label. Change N and the thresholds in the yellow cells.",
          "Both new sheets look up companies by Code, so they can be sorted and filtered safely."]:
    n += 1; rd.cell(row=n, column=1, value=t)
wb.save(path)
print("rows", last - 1, "lastFY", LASTFY)
