import json, sys
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment

path = sys.argv[1]
wb = load_workbook(path)
for n in ("Product Categories", "Category Summary"):
    if n in wb.sheetnames: del wb[n]
cats = json.load(open("categories.json")); ar = json.load(open("ar_text.json"))
src = wb["Annual Sales"]; last = src.max_row
HDR = Font(bold=True, color="FFFFFF"); FILL = PatternFill("solid", fgColor="1F4E78")
NOTE = Font(italic=True, color="595959", size=9); LINK = Font(color="0563C1", underline="single")
BASIS = {"T": "Product table (sustainability report)", "M": "Management discussion / business review",
         "P": "Partial - products named, no split", "U": "Unverified - report too vague"}
def WHYF(a):
    if a.get("status") == "no_text":
        return f"{a.get('source','BSE')} annual report is a scan with no readable text"
    if a.get("nse_tried"):
        return "No annual report found on BSE or NSE"
    return "No annual report found"

idx = wb.sheetnames.index("Sales Growth Stability") + 1
ws = wb.create_sheet("Product Categories", idx)
ws["A1"] = "Product categories from each company's latest annual report (BSE, or NSE where not on BSE)"; ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
ws["A2"] = ("Primary = largest product line by revenue where the report gives a split; otherwise the main business the report describes. "
            "Secondary = next-largest line, where there is one. Screener data was NOT used.")
ws["A3"] = ("Evidence: 'Product table' = BRSR product/service list with % of turnover (most reliable). 'Management discussion' = company's own description, no % split. "
            "'Unverified' = report too vague; any hint in the notes comes from the company name only and is not checked.")
for c in ("A2", "A3"): ws[c].font = NOTE
H = 5
cols = ["Company", "Code", "Primary category", "Secondary category", "Evidence", "What the annual report says",
        "Report year", "Annual report"]
for j, h in enumerate(cols, 1):
    c = ws.cell(row=H, column=j, value=h); c.font = HDR; c.fill = FILL
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
for i in range(2, last + 1):
    r = H + i - 1
    name, code = src.cell(row=i, column=1).value, src.cell(row=i, column=2).value
    a = ar.get(str(code), {}); k = cats.get(str(code))
    ws.cell(row=r, column=1, value=name); ws.cell(row=r, column=2, value=code)
    if k:
        ws.cell(row=r, column=3, value=k["primary"]); ws.cell(row=r, column=4, value=k["secondary"] or None)
        ws.cell(row=r, column=5, value=BASIS[k["basis"]]); ws.cell(row=r, column=6, value=k["note"])
    else:
        ws.cell(row=r, column=3, value="No annual report found")
        ws.cell(row=r, column=5, value=WHYF(a))
    ws.cell(row=r, column=7, value=int(a["year"]) if str(a.get("year", "")).isdigit() else None)
    if a.get("pdf"):
        c = ws.cell(row=r, column=8, value=f"Open PDF ({a.get('source','BSE')})"); c.hyperlink = a["pdf"]; c.font = LINK
end = H + last - 1
for k_, w in {"A": 26, "B": 13, "C": 34, "D": 34, "E": 30, "F": 80, "G": 9, "H": 12}.items():
    ws.column_dimensions[k_].width = w
for r in range(H + 1, end + 1):
    ws.cell(row=r, column=6).alignment = Alignment(wrap_text=False)
ws.freeze_panes = f"C{H+1}"; ws.auto_filter.ref = f"A{H}:H{end}"
ws.conditional_formatting.add(f"A{H+1}:H{end}", FormulaRule(formula=[f'OR($C{H+1}="Unverified",$C{H+1}="No annual report found")'],
                                                           fill=PatternFill("solid", fgColor="F2F2F2"), font=Font(color="808080")))
ws.conditional_formatting.add(f"E{H+1}:E{end}", FormulaRule(formula=[f'LEFT($E{H+1},7)="Product"'], fill=PatternFill("solid", fgColor="C6EFCE")))

# link category into the stability sheet
st = wb["Sales Growth Stability"]
st["R10"] = "Product category"; st["R10"].font = HDR; st["R10"].fill = FILL
st["R10"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
st["R10"].comment = Comment("From 'Product Categories' (primary category, from the annual report).", "Model")
for r in range(11, 11 + last - 1):
    st[f"R{r}"] = f"=INDEX('Product Categories'!$C${H+1}:$C${end},MATCH($B{r},'Product Categories'!$B${H+1}:$B${end},0))"
    st[f"R{r}"].font = Font(color="008000")
st.column_dimensions["R"].width = 30
st.auto_filter.ref = f"A10:R{10 + last - 1}"

# summary sheet
sm = wb.create_sheet("Category Summary", idx + 1)
sm["A1"] = "Growth stability by product category"; sm["A1"].font = Font(bold=True, size=14, color="1F4E78")
sm["A2"] = ("Averages are over companies in the category that have a stability score (window and thresholds set on 'Sales Growth Stability'). "
            "Small categories (under 5 scored companies) are not reliable."); sm["A2"].font = NOTE
hd = ["Primary category", "Companies", "With a stability score", "Avg YoY growth", "Avg volatility (SD)",
      "Avg consistency ratio", "Fast and steady", "Slow but steady", "Fast but volatile", "Slow and volatile", "Shrinking"]
for j, h in enumerate(hd, 1):
    c = sm.cell(row=4, column=j, value=h); c.font = HDR; c.fill = FILL; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
order = [c for c, _ in sorted({v["primary"]: 0 for v in cats.values()}.items())]
special = ["Trading", "Non-chemical / inactive", "Unverified"]
order = [c for c in order if c not in special] + special + ["No annual report found"]
S = "'Sales Growth Stability'"; rng = lambda col: f"{S}!${col}$11:${col}${10 + last - 1}"
for i, cname in enumerate(order):
    r = 5 + i
    sm.cell(row=r, column=1, value=cname)
    sm.cell(row=r, column=2, value=f"=COUNTIF('Product Categories'!$C${H+1}:$C${end},A{r})")
    sm.cell(row=r, column=3, value=f'=COUNTIFS({rng("R")},A{r},{rng("J")},">-1000")')
    for col, src_col, fmt in [(4, "G", "0.0%"), (5, "I", "0.0%"), (6, "J", "0.00")]:
        c = sm.cell(row=r, column=col, value=f'=IF(C{r}=0,"",AVERAGEIFS({rng(src_col)},{rng("R")},A{r},{rng("J")},">-1000"))')
        c.number_format = fmt
    for j, lab in enumerate(["Fast and steady", "Slow but steady", "Fast but volatile", "Slow and volatile", "Shrinking"]):
        sm.cell(row=r, column=7 + j, value=f'=COUNTIFS({rng("R")},A{r},{rng("O")},"{lab}")')
tr = 5 + len(order)
sm.cell(row=tr, column=1, value="Total").font = Font(bold=True)
for col in "BCGHIJK":
    sm[f"{col}{tr}"] = f"=SUM({col}5:{col}{tr-1})"; sm[f"{col}{tr}"].font = Font(bold=True)
sm.column_dimensions["A"].width = 44
for col in "BCDEFGHIJK": sm.column_dimensions[col].width = 12
sm.row_dimensions[4].height = 45; sm.freeze_panes = "B5"

rd = wb["README"]; n = rd.max_row
for t in ["Product Categories (added 11 Dec 2026): primary and secondary product category for each company, read from its latest annual report on BSE (NSE for NSE-only companies) (product/turnover table where available). Screener data not used.",
          "Category Summary (added 11 Dec 2026): count of companies per category and their average sales growth, volatility and consistency ratio."]:
    n += 1; rd.cell(row=n, column=1, value=t)
wb.save(path)
print("done", len(order), "categories")
