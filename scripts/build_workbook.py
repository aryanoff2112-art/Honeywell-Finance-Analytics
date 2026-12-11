"""
Builds dashboard/Honeywell_Finance_Dashboard.xlsx.
All data is SYNTHETIC (see generate_data.py). Analysis cells are live Excel formulas.
Usage: python build_workbook.py [--preview]
"""
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

import generate_data as gd

ROOT = gd.ROOT
PREVIEW = "--preview" in sys.argv

NAVY, RED, LGREY, MGREY = "1F2A44", "C8102E", "F2F2F2", "D9D9D9"
BLUE, GREEN = "0000FF", "008000"
INR = '#,##0;(#,##0);"-"'
LAKH = '#,##0.0;(#,##0.0);"-"'
PCT = '0.0%;(0.0%);"-"'
DATEF = "dd-mmm-yyyy"
thin = Side(style="thin", color=MGREY)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def put(ws, ref, v=None, nf=None, b=False, color="000000", fill=None, h=None, wrap=False,
        size=10, italic=False, border=False):
    c = ws[ref]
    if v is not None:
        c.value = v
    c.font = Font(name="Arial", size=size, bold=b, italic=italic, color=color)
    if nf:
        c.number_format = nf
    if fill:
        c.fill = PatternFill("solid", start_color=fill, end_color=fill)
    if h or wrap:
        c.alignment = Alignment(horizontal=h, vertical="center", wrap_text=wrap)
    if border:
        c.border = BOX
    return c


def header(ws, row, labels, col=1, fill=NAVY):
    for i, t in enumerate(labels):
        put(ws, f"{L(col + i)}{row}", t, b=True, color="FFFFFF", fill=fill, h="center", wrap=True)
    ws.row_dimensions[row].height = 32


def title(ws, text, sub=None):
    put(ws, "A1", text, b=True, size=14, color=NAVY)
    if sub:
        put(ws, "A2", sub, italic=True, color="595959")


def widths(ws, d):
    for k, v in d.items():
        ws.column_dimensions[k].width = v


raw_df, clean_df, exc_df, budget_df, maps, log = gd.build()
NC, NB, NR, NE = len(clean_df), len(budget_df), len(raw_df), len(exc_df)
CL_LAST, BD_LAST = NC + 1, NB + 1
_k0 = set(zip(budget_df["Month No"], budget_df["Segment"], budget_df["Department"], budget_df["Category"]))
N_UNBUD = sum((d.month, sg_, dp_, ct_) not in _k0 for d, sg_, dp_, ct_ in
              zip(clean_df["Date"], clean_df["Segment"], clean_df["Department"], clean_df["Category"]))
UB_TOTAL_ROW = 10 + N_UNBUD

# range helpers ------------------------------------------------------------
cr = lambda c: f"Clean_Transactions!${c}$2:${c}${CL_LAST}"
br = lambda c: f"Budget_Data!${c}$2:${c}${BD_LAST}"
ELAPSED = "Assumptions!$B$5"
REMAIN = "Assumptions!$B$6"
DIV = "Assumptions!$B$12"


def sb(seg, dept, cat, mon):   # budget SUMIFS
    return (f"SUMIFS({br('F')},{br('C')},{seg},{br('D')},{dept},{br('E')},{cat},{br('A')},{mon})")


def sa(seg, dept, cat, mon):   # actual SUMIFS
    return (f"SUMIFS({cr('I')},{cr('E')},{seg},{cr('F')},{dept},{cr('G')},{cat},{cr('C')},{mon})")


wb = Workbook()
names = ["Read_Me", "Dashboard", "Assumptions", "Cost_Centre_Summary", "Monthly_Summary",
         "Segment_Summary", "Category_Summary", "Forecast", "Reconciliation_Tests",
         "Clean_Transactions", "Budget_Data", "Raw_Transactions", "Exceptions",
         "Unbudgeted_Spend", "Data_Quality_Log", "Mappings", "Dash_Calc"]
ws0 = wb.active
ws0.title = names[0]
S = {names[0]: ws0}
for n in names[1:]:
    S[n] = wb.create_sheet(n)
for n in ("Clean_Transactions", "Budget_Data", "Raw_Transactions", "Exceptions"):
    S[n].sheet_properties.tabColor = "7F7F7F"
S["Dashboard"].sheet_properties.tabColor = RED
S["Dash_Calc"].sheet_properties.tabColor = "BFBFBF"

# ===================================================================== Mappings
m = S["Mappings"]
title(m, "Mappings & master lists", "Lookup tables used by formulas and by the Power Query cleaning steps. Blue = editable inputs.")
header(m, 3, ["Cost Centre ID", "Segment", "Department", "Segment Code", "Lookup Key"], 1)
for i, r in enumerate(maps["cost_centres"]):
    rr = 4 + i
    put(m, f"A{rr}", r["Cost Centre ID"], color=BLUE)
    put(m, f"B{rr}", r["Segment"], color=BLUE)
    put(m, f"C{rr}", r["Department"], color=BLUE)
    put(m, f"D{rr}", r["Segment Code"], color=BLUE)
    put(m, f"E{rr}", f'=B{rr}&"|"&C{rr}')
header(m, 3, ["Department (master)"], 7)
for i, d in enumerate(maps["departments"]):
    put(m, f"G{4 + i}", d, color=BLUE)
header(m, 3, ["Segment (master)", "Code"], 9)
for i, (s, c) in enumerate(maps["segments"]):
    put(m, f"I{4 + i}", s, color=BLUE)
    put(m, f"J{4 + i}", c, color=BLUE)
header(m, 3, ["Expense Category (master)"], 12)
for i, c in enumerate(maps["categories"]):
    put(m, f"L{4 + i}", c, color=BLUE)
for col, key, lbl in (("O", "dept_alias", "Department alias"), ("R", "cat_alias", "Category alias"),
                      ("U", "seg_alias", "Segment alias")):
    header(m, 3, [lbl + " (lower-case)", "Standard name"], ord(col) - 64)
    for i, (a, s) in enumerate(maps[key]):
        put(m, f"{col}{4 + i}", a, color=BLUE)
        put(m, f"{L(ord(col) - 63)}{4 + i}", s, color=BLUE)
widths(m, {"A": 15, "B": 34, "C": 17, "D": 9, "E": 40, "G": 20, "I": 34, "J": 7, "L": 26,
           "O": 26, "P": 20, "R": 26, "S": 26, "U": 32, "V": 34})
m.freeze_panes = "A4"
CC_FIRST, CC_LAST = 4, 3 + len(maps["cost_centres"])      # 4..21

# ===================================================================== Assumptions
a = S["Assumptions"]
title(a, "Assumptions & scenario levers", "Blue cells are inputs - change them and every sheet recalculates.")
header(a, 3, ["Parameter", "Value", "Notes"])
rows = [
    (4, "Financial year", "2026", "Simulated FY (calendar year).", "@", True),
    (5, "Months of actuals loaded", 9, "Jan-Sep actuals in the transaction table. Increase when new months are added.", "0", True),
    (6, "Remaining months", "=12-B5", "Months still to be forecast.", "0", False),
    (7, "Best case - run-rate adjustment", -0.10, "Remaining-month spend = YTD monthly average x (1 + this adjustment). Assumes cost-control actions.", "0%", True),
    (8, "Base case - run-rate adjustment", 0.0, "Spending continues at the YTD monthly average (simple run-rate).", "0%", True),
    (9, "Worst case - run-rate adjustment", 0.10, "Spending rises above the YTD average (e.g. price inflation, project overruns).", "0%", True),
    (10, "'Watch' threshold (budget utilisation)", 0.95, "Cost centres at or above this utilisation (but not over budget) are flagged 'Watch'.", "0%", True),
    (11, "Outlier rule - standard deviations above category mean", 3, "Transactions above mean + N x SD of their category are flagged 'Review'.", "0.0", True),
    (12, "Dashboard display divisor", 100000, "100,000 = amounts shown in Rs lakh on the Dashboard. Chart titles assume lakh.", "#,##0", True),
]
for r_, p_, v_, n_, nf, inp in rows:
    put(a, f"A{r_}", p_)
    put(a, f"B{r_}", v_, nf=nf, color=BLUE if inp else "000000", fill="FFFF99" if inp else None, border=True, h="center")
    put(a, f"C{r_}", n_, wrap=True)
put(a, "A14", "Scenario definitions", b=True, color=NAVY)
put(a, "A15", "Forecast formula (all scenarios)", b=True)
put(a, "B15", "Forecast = Actual to date + (YTD monthly average x Remaining months x (1 + scenario adjustment))")
put(a, "A16", "Best case", b=True)
put(a, "B16", "Spending falls versus run-rate by the adjustment in B7 for all remaining months.")
put(a, "A17", "Base case", b=True)
put(a, "B17", "Spending continues at the current run-rate (adjustment in B8, default 0%).")
put(a, "A18", "Worst case", b=True)
put(a, "B18", "Spending rises versus run-rate by the adjustment in B9 for all remaining months.")
put(a, "A20", "Known simplifications", b=True, color=NAVY)
for i, t in enumerate(["No seasonality is applied to the forecast (quarter-end months are slightly higher in the synthetic data).",
                       "Budgets are monthly and flat by Segment x Department x Category.",
                       "All figures are synthetic Rs amounts - not Honeywell financial data."]):
    put(a, f"A{21 + i}", "- " + t)
widths(a, {"A": 52, "B": 16, "C": 90})

# ===================================================================== Raw_Transactions
rw = S["Raw_Transactions"]
cols = list(raw_df.columns)
header(rw, 1, cols)
for i, r in enumerate(raw_df.itertuples(index=False), start=2):
    for j, v in enumerate(r, start=1):
        if v is not None and not (isinstance(v, float) and v != v):
            c = rw.cell(row=i, column=j, value=v)
        else:
            c = rw.cell(row=i, column=j)
        c.font = Font(name="Arial", size=10, color=BLUE)
        if isinstance(v, datetime):
            c.number_format = DATEF
        elif j == 7 and isinstance(v, (int, float)):
            c.number_format = '#,##0;-#,##0'
rw.add_table(Table(displayName="tblRaw", ref=f"A1:G{NR + 1}",
                   tableStyleInfo=TableStyleInfo(name="TableStyleLight1", showRowStripes=True)))
widths(rw, {"A": 14, "B": 16, "C": 34, "D": 22, "E": 26, "F": 13, "G": 15})
rw.freeze_panes = "A2"

# ===================================================================== Exceptions
ex = S["Exceptions"]
header(ex, 1, list(exc_df.columns))
for i, r in enumerate(exc_df.itertuples(index=False), start=2):
    for j, v in enumerate(r, start=1):
        c = ex.cell(row=i, column=j, value=None if (isinstance(v, float) and v != v) else v)
        c.font = Font(name="Arial", size=10)
ex.add_table(Table(displayName="tblExceptions", ref=f"A1:H{NE + 1}",
                   tableStyleInfo=TableStyleInfo(name="TableStyleLight1", showRowStripes=True)))
widths(ex, {"A": 14, "B": 14, "C": 30, "D": 20, "E": 24, "F": 13, "G": 15, "H": 70})
ex.freeze_panes = "A2"

# ===================================================================== Budget_Data
bd = S["Budget_Data"]
header(bd, 1, ["Month No", "Month", "Segment", "Department", "Category", "Budget (Rs)"])
for i, r in enumerate(budget_df.itertuples(index=False), start=2):
    for j, v in enumerate(r, start=1):
        c = bd.cell(row=i, column=j, value=v)
        c.font = Font(name="Arial", size=10, color=BLUE)
        if j == 6:
            c.number_format = INR
bd.add_table(Table(displayName="tblBudget", ref=f"A1:F{NB + 1}",
                   tableStyleInfo=TableStyleInfo(name="TableStyleLight1", showRowStripes=True)))
widths(bd, {"A": 10, "B": 8, "C": 34, "D": 17, "E": 26, "F": 14})
bd.freeze_panes = "A2"

# ===================================================================== Clean_Transactions
cl = S["Clean_Transactions"]
header(cl, 1, ["Transaction ID", "Date", "Month No", "Month", "Segment", "Department", "Category",
               "Vendor", "Actual (Rs)", "Cost Centre ID", "Budget Line Exists", "Outlier Flag"])
f_plain = Font(name="Arial", size=10)
f_blue = Font(name="Arial", size=10, color=BLUE)
for i, r in enumerate(clean_df.itertuples(index=False), start=2):
    tid, dt, seg, dept, cat, vend, act = r
    vals = [(1, tid), (2, dt), (3, f"=MONTH(B{i})"), (4, f'=TEXT(B{i},"mmm")'), (5, seg), (6, dept),
            (7, cat), (8, vend), (9, act),
            (10, f"=INDEX(Mappings!$A${CC_FIRST}:$A${CC_LAST},MATCH(E{i}&\"|\"&F{i},Mappings!$E${CC_FIRST}:$E${CC_LAST},0))"),
            (11, f'=IF(COUNTIFS({br("A")},C{i},{br("C")},E{i},{br("D")},F{i},{br("E")},G{i})>0,"Yes","No")'),
            (12, f'=IF(I{i}>INDEX(Category_Summary!$K$5:$K$12,MATCH(G{i},Category_Summary!$A$5:$A$12,0)),"Review","")')]
    for j, v in vals:
        c = cl.cell(row=i, column=j, value=v)
        c.font = f_blue if j in (1, 2, 5, 6, 7, 8, 9) else f_plain
        if j == 2:
            c.number_format = DATEF
        elif j == 9:
            c.number_format = INR
cl.add_table(Table(displayName="tblClean", ref=f"A1:L{CL_LAST}",
                   tableStyleInfo=TableStyleInfo(name="TableStyleLight1", showRowStripes=True)))
widths(cl, {"A": 14, "B": 13, "C": 9, "D": 8, "E": 34, "F": 17, "G": 26, "H": 12, "I": 14, "J": 14, "K": 12, "L": 11})
cl.freeze_panes = "A2"
cl.conditional_formatting.add(f"L2:L{CL_LAST}", CellIsRule(operator="equal", formula=['"Review"'],
                              fill=PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")))
cl.conditional_formatting.add(f"K2:K{CL_LAST}", CellIsRule(operator="equal", formula=['"No"'],
                              fill=PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C")))

# ===================================================================== Monthly_Summary
ms = S["Monthly_Summary"]
title(ms, "Monthly budget vs actual (all segments)", "Amounts in Rs. Variance = Actual - Budget (positive = overspend = unfavourable).")
header(ms, 4, ["Month", "Month No", "Budget", "Actual", "Variance", "Variance %", "Budget Remaining",
               "Utilisation", "Cumulative Budget", "Cumulative Actual", "MoM Change %"])
for i in range(12):
    r = 5 + i
    put(ms, f"A{r}", gd.MONTHS[i])
    put(ms, f"B{r}", i + 1, color=BLUE)
    put(ms, f"C{r}", f"=SUMIFS({br('F')},{br('A')},B{r})", INR)
    put(ms, f"D{r}", f"=SUMIFS({cr('I')},{cr('C')},B{r})", INR)
    put(ms, f"E{r}", f'=IF(B{r}<={ELAPSED},D{r}-C{r},"")', INR)
    put(ms, f"F{r}", f'=IF(B{r}<={ELAPSED},IFERROR((D{r}-C{r})/C{r},0),"")', PCT)
    put(ms, f"G{r}", f'=IF(B{r}<={ELAPSED},C{r}-D{r},"")', INR)
    put(ms, f"H{r}", f'=IF(B{r}<={ELAPSED},IFERROR(D{r}/C{r},0),"")', PCT)
    put(ms, f"I{r}", f"=SUM(C$5:C{r})", INR)
    put(ms, f"J{r}", f'=IF(B{r}<={ELAPSED},SUM(D$5:D{r}),"")', INR)
    put(ms, f"K{r}", f'=IF(AND(B{r}>1,B{r}<={ELAPSED}),IFERROR(D{r}/D{r - 1}-1,0),"")' if i else '=""', PCT)
put(ms, "A17", "YTD", b=True, fill=LGREY)
put(ms, "B17", None, fill=LGREY)
put(ms, "C17", f'=SUMIFS(C5:C16,B5:B16,"<="&{ELAPSED})', INR, b=True, fill=LGREY)
put(ms, "D17", "=SUM(D5:D16)", INR, b=True, fill=LGREY)
put(ms, "E17", "=D17-C17", INR, b=True, fill=LGREY)
put(ms, "F17", "=IFERROR(E17/C17,0)", PCT, b=True, fill=LGREY)
put(ms, "G17", "=C17-D17", INR, b=True, fill=LGREY)
put(ms, "H17", "=IFERROR(D17/C17,0)", PCT, b=True, fill=LGREY)
put(ms, "A18", "Full-year budget", b=True, fill=LGREY)
put(ms, "C18", "=SUM(C5:C16)", INR, b=True, fill=LGREY)
widths(ms, {"A": 16, "B": 9, "C": 15, "D": 15, "E": 14, "F": 11, "G": 16, "H": 11, "I": 17, "J": 17, "K": 13})
ms.conditional_formatting.add("E5:F16", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name="Arial", color="C00000")))
ms.freeze_panes = "A5"

# ===================================================================== Segment_Summary
sg = S["Segment_Summary"]
title(sg, "Segment-wise financial analysis (year to date)", "YTD = months 1 to 'Months of actuals loaded' (Assumptions!B5).")
header(sg, 4, ["Segment", "YTD Budget", "YTD Actual", "Variance", "Variance %", "Budget Remaining (YTD)",
               "Utilisation", "Share of Actual", "Annual Budget"])
for i in range(3):
    r = 5 + i
    put(sg, f"A{r}", f"=Mappings!I{4 + i}", color=GREEN)
    put(sg, f"B{r}", f'=SUMIFS({br("F")},{br("C")},A{r},{br("A")},"<="&{ELAPSED})', INR)
    put(sg, f"C{r}", f'=SUMIFS({cr("I")},{cr("E")},A{r},{cr("C")},"<="&{ELAPSED})', INR)
    put(sg, f"D{r}", f"=C{r}-B{r}", INR)
    put(sg, f"E{r}", f"=IFERROR(D{r}/B{r},0)", PCT)
    put(sg, f"F{r}", f"=B{r}-C{r}", INR)
    put(sg, f"G{r}", f"=IFERROR(C{r}/B{r},0)", PCT)
    put(sg, f"H{r}", f"=IFERROR(C{r}/C$8,0)", PCT)
    put(sg, f"I{r}", f'=SUMIFS({br("F")},{br("C")},A{r})', INR)
put(sg, "A8", "Total", b=True, fill=LGREY)
for col in "BCDFI":
    put(sg, f"{col}8", f"=SUM({col}5:{col}7)", INR, b=True, fill=LGREY)
put(sg, "E8", "=IFERROR(D8/B8,0)", PCT, b=True, fill=LGREY)
put(sg, "G8", "=IFERROR(C8/B8,0)", PCT, b=True, fill=LGREY)
put(sg, "H8", "=SUM(H5:H7)", PCT, b=True, fill=LGREY)
widths(sg, {"A": 36, "B": 16, "C": 16, "D": 15, "E": 11, "F": 20, "G": 11, "H": 13, "I": 16})
sg.conditional_formatting.add("D5:E7", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name="Arial", color="C00000")))

# ===================================================================== Category_Summary
cs = S["Category_Summary"]
title(cs, "Expense category analysis (year to date)",
      "Columns H-K hold the outlier statistics used by Clean_Transactions!L. Last/Prior 3M use the latest loaded month.")
header(cs, 4, ["Category", "YTD Budget", "YTD Actual", "Variance", "Variance %", "Utilisation", "Share of Actual",
               "Txn Count", "Avg Txn (Rs)", "Std Dev (Rs)", "Outlier Limit (Rs)",
               "Last 3M Actual", "Prior 3M Actual", "3M Change %"])
for i in range(8):
    r = 5 + i
    put(cs, f"A{r}", f"=Mappings!L{4 + i}", color=GREEN)
    put(cs, f"B{r}", f'=SUMIFS({br("F")},{br("E")},A{r},{br("A")},"<="&{ELAPSED})', INR)
    put(cs, f"C{r}", f'=SUMIFS({cr("I")},{cr("G")},A{r},{cr("C")},"<="&{ELAPSED})', INR)
    put(cs, f"D{r}", f"=C{r}-B{r}", INR)
    put(cs, f"E{r}", f"=IFERROR(D{r}/B{r},0)", PCT)
    put(cs, f"F{r}", f"=IFERROR(C{r}/B{r},0)", PCT)
    put(cs, f"G{r}", f"=IFERROR(C{r}/C$13,0)", PCT)
    put(cs, f"H{r}", f'=COUNTIFS({cr("G")},A{r})', "#,##0")
    put(cs, f"I{r}", f'=IFERROR(AVERAGEIFS({cr("I")},{cr("G")},A{r}),0)', INR)
    put(cs, f"J{r}", f'=IFERROR(SQRT(MAX(0,(SUMPRODUCT(({cr("G")}=A{r})*{cr("I")}^2)-H{r}*I{r}^2)/(H{r}-1))),0)', INR)
    put(cs, f"K{r}", f"=I{r}+Assumptions!$B$11*J{r}", INR)
    put(cs, f"L{r}", f'=SUMIFS({cr("I")},{cr("G")},A{r},{cr("C")},">="&({ELAPSED}-2),{cr("C")},"<="&{ELAPSED})', INR)
    put(cs, f"M{r}", f'=SUMIFS({cr("I")},{cr("G")},A{r},{cr("C")},">="&({ELAPSED}-5),{cr("C")},"<="&({ELAPSED}-3))', INR)
    put(cs, f"N{r}", f"=IFERROR(L{r}/M{r}-1,0)", PCT)
put(cs, "A13", "Total", b=True, fill=LGREY)
for col in "BCDHLM":
    put(cs, f"{col}13", f"=SUM({col}5:{col}12)", INR if col != "H" else "#,##0", b=True, fill=LGREY)
put(cs, "E13", "=IFERROR(D13/B13,0)", PCT, b=True, fill=LGREY)
put(cs, "F13", "=IFERROR(C13/B13,0)", PCT, b=True, fill=LGREY)
put(cs, "G13", "=SUM(G5:G12)", PCT, b=True, fill=LGREY)
put(cs, "N13", "=IFERROR(L13/M13-1,0)", PCT, b=True, fill=LGREY)
widths(cs, {"A": 28, "B": 15, "C": 15, "D": 14, "E": 11, "F": 11, "G": 12, "H": 9, "I": 13, "J": 13, "K": 15, "L": 15, "M": 15, "N": 12})
cs.conditional_formatting.add("D5:E12", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name="Arial", color="C00000")))
cs.conditional_formatting.add("N5:N12", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name="Arial", color="C00000")))

# ===================================================================== Cost_Centre_Summary
cc = S["Cost_Centre_Summary"]
title(cc, "Cost centre analysis - budget vs actual and forecast",
      "Cost centre = Segment x Department. Forecast = YTD actual + YTD monthly average x remaining months x (1 + scenario adjustment).")
header(cc, 4, ["Cost Centre", "Segment", "Department", "YTD Budget", "YTD Actual", "Variance", "Variance %",
               "Budget Remaining (YTD)", "Utilisation", "Status", "Overspend Rank", "Last 3M Actual",
               "Prior 3M Actual", "3M Change %", "Outlier Txns", "Annual Budget", "Avg Monthly Actual",
               "Forecast - Best", "Forecast - Base", "Forecast - Worst", "Base vs Annual Budget",
               "Base vs Budget %"])
for i in range(18):
    r, mr = 5 + i, CC_FIRST + i
    put(cc, f"A{r}", f"=Mappings!A{mr}", color=GREEN)
    put(cc, f"B{r}", f"=Mappings!B{mr}", color=GREEN)
    put(cc, f"C{r}", f"=Mappings!C{mr}", color=GREEN)
    put(cc, f"D{r}", f'=SUMIFS({br("F")},{br("C")},B{r},{br("D")},C{r},{br("A")},"<="&{ELAPSED})', INR)
    put(cc, f"E{r}", f'=SUMIFS({cr("I")},{cr("E")},B{r},{cr("F")},C{r},{cr("C")},"<="&{ELAPSED})', INR)
    put(cc, f"F{r}", f"=E{r}-D{r}", INR)
    put(cc, f"G{r}", f"=IFERROR(F{r}/D{r},0)", PCT)
    put(cc, f"H{r}", f"=D{r}-E{r}", INR)
    put(cc, f"I{r}", f"=IFERROR(E{r}/D{r},0)", PCT)
    put(cc, f"J{r}", f'=IF(F{r}>0,"Over budget",IF(I{r}>=Assumptions!$B$10,"Watch","Within budget"))')
    put(cc, f"K{r}", f'=IF(F{r}>0,COUNTIF($F$5:$F$22,">"&F{r})+1,"")', "0", h="center")
    put(cc, f"L{r}", f'=SUMIFS({cr("I")},{cr("E")},B{r},{cr("F")},C{r},{cr("C")},">="&({ELAPSED}-2),{cr("C")},"<="&{ELAPSED})', INR)
    put(cc, f"M{r}", f'=SUMIFS({cr("I")},{cr("E")},B{r},{cr("F")},C{r},{cr("C")},">="&({ELAPSED}-5),{cr("C")},"<="&({ELAPSED}-3))', INR)
    put(cc, f"N{r}", f"=IFERROR(L{r}/M{r}-1,0)", PCT)
    put(cc, f"O{r}", f'=COUNTIFS({cr("J")},A{r},{cr("L")},"Review")', "0", h="center")
    put(cc, f"P{r}", f'=SUMIFS({br("F")},{br("C")},B{r},{br("D")},C{r})', INR)
    put(cc, f"Q{r}", f"=IFERROR(E{r}/{ELAPSED},0)", INR)
    put(cc, f"R{r}", f"=E{r}+Q{r}*{REMAIN}*(1+Assumptions!$B$7)", INR)
    put(cc, f"S{r}", f"=E{r}+Q{r}*{REMAIN}*(1+Assumptions!$B$8)", INR)
    put(cc, f"T{r}", f"=E{r}+Q{r}*{REMAIN}*(1+Assumptions!$B$9)", INR)
    put(cc, f"U{r}", f"=S{r}-P{r}", INR)
    put(cc, f"V{r}", f"=IFERROR(U{r}/P{r},0)", PCT)
put(cc, "A23", "Total", b=True, fill=LGREY)
for col in "BC":
    put(cc, f"{col}23", None, fill=LGREY)
for col in "DEFHLMOPQRSTU":
    put(cc, f"{col}23", f"=SUM({col}5:{col}22)", INR if col != "O" else "0", b=True, fill=LGREY)
put(cc, "G23", "=IFERROR(F23/D23,0)", PCT, b=True, fill=LGREY)
put(cc, "I23", "=IFERROR(E23/D23,0)", PCT, b=True, fill=LGREY)
put(cc, "N23", "=IFERROR(L23/M23-1,0)", PCT, b=True, fill=LGREY)
put(cc, "V23", "=IFERROR(U23/P23,0)", PCT, b=True, fill=LGREY)
for col in "JK":
    put(cc, f"{col}23", None, fill=LGREY)
widths(cc, {"A": 12, "B": 34, "C": 16, "D": 14, "E": 14, "F": 13, "G": 10, "H": 15, "I": 11, "J": 14, "K": 10,
            "L": 14, "M": 14, "N": 10, "O": 9, "P": 15, "Q": 15, "R": 15, "S": 15, "T": 15, "U": 15, "V": 11})
cc.freeze_panes = "D5"
cc.conditional_formatting.add("J5:J22", CellIsRule(operator="equal", formula=['"Over budget"'], fill=PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE"), font=Font(name="Arial", color="9C0006")))
cc.conditional_formatting.add("J5:J22", CellIsRule(operator="equal", formula=['"Watch"'], fill=PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C"), font=Font(name="Arial", color="7F6000")))
cc.conditional_formatting.add("J5:J22", CellIsRule(operator="equal", formula=['"Within budget"'], fill=PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE"), font=Font(name="Arial", color="006100")))
cc.conditional_formatting.add("F5:G22", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name="Arial", color="C00000")))
cc.conditional_formatting.add("N5:N22", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name="Arial", color="C00000")))
cc.conditional_formatting.add("I5:I22", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1.5, color="5B9BD5"))

# ===================================================================== Forecast
fc = S["Forecast"]
title(fc, "Year-end forecast - three scenarios",
      "Forecast = Actual to date + YTD monthly average x Remaining months x (1 + adjustment). Levers live on Assumptions.")
header(fc, 4, ["Segment", "YTD Actual", "Avg Monthly Actual", "Remaining Months", "Annual Budget",
               "Forecast - Best", "Forecast - Base", "Forecast - Worst", "Base vs Budget", "Base vs Budget %"])
for i in range(3):
    r = 5 + i
    put(fc, f"A{r}", f"=Mappings!I{4 + i}", color=GREEN)
    put(fc, f"B{r}", f"=SUMIFS(Cost_Centre_Summary!$E$5:$E$22,Cost_Centre_Summary!$B$5:$B$22,A{r})", INR)
    put(fc, f"C{r}", f"=IFERROR(B{r}/{ELAPSED},0)", INR)
    put(fc, f"D{r}", f"={REMAIN}", "0", color=GREEN)
    put(fc, f"E{r}", f"=SUMIFS(Cost_Centre_Summary!$P$5:$P$22,Cost_Centre_Summary!$B$5:$B$22,A{r})", INR)
    put(fc, f"F{r}", f"=B{r}+C{r}*D{r}*(1+Assumptions!$B$7)", INR)
    put(fc, f"G{r}", f"=B{r}+C{r}*D{r}*(1+Assumptions!$B$8)", INR)
    put(fc, f"H{r}", f"=B{r}+C{r}*D{r}*(1+Assumptions!$B$9)", INR)
    put(fc, f"I{r}", f"=G{r}-E{r}", INR)
    put(fc, f"J{r}", f"=IFERROR(I{r}/E{r},0)", PCT)
put(fc, "A8", "Total", b=True, fill=LGREY)
for col in "BCEFGHI":
    put(fc, f"{col}8", f"=SUM({col}5:{col}7)", INR, b=True, fill=LGREY)
put(fc, "D8", f"={REMAIN}", "0", b=True, fill=LGREY)
put(fc, "J8", "=IFERROR(I8/E8,0)", PCT, b=True, fill=LGREY)
put(fc, "A10", "Scenario assumptions", b=True, color=NAVY)
header(fc, 11, ["Scenario", "Run-rate adjustment", "Description"])
for i, (n_, ref_, d_) in enumerate([("Best case", "B7", "Remaining-month spend falls below the YTD monthly average."),
                                    ("Base case", "B8", "Remaining-month spend equals the YTD monthly average."),
                                    ("Worst case", "B9", "Remaining-month spend rises above the YTD monthly average.")]):
    put(fc, f"A{12 + i}", n_, b=True)
    put(fc, f"B{12 + i}", f"=Assumptions!{ref_}", "0%;-0%;0%", color=GREEN, h="center")
    put(fc, f"C{12 + i}", d_)
put(fc, "A16", "Limitations: simple run-rate, no seasonality, flat monthly budgets, synthetic data.", italic=True, color="595959")
widths(fc, {"A": 36, "B": 18, "C": 20, "D": 16, "E": 16, "F": 16, "G": 16, "H": 16, "I": 16, "J": 15})
fc.conditional_formatting.add("I5:J8", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name="Arial", color="C00000")))

# ===================================================================== Dash_Calc
dc = S["Dash_Calc"]
title(dc, "Dashboard calculation engine (do not edit)",
      "Feeds the Dashboard KPIs and charts. Each chart ignores the filter on its own axis so comparisons stay visible.")
put(dc, "A3", "Segments", b=True); put(dc, "C3", "Departments", b=True)
put(dc, "E3", "Categories", b=True); put(dc, "G3", "Period", b=True)
put(dc, "A4", "All"); put(dc, "C4", "All"); put(dc, "E4", "All"); put(dc, "G4", "All (YTD)")
for i in range(3):
    put(dc, f"A{5 + i}", f"=Mappings!I{4 + i}", color=GREEN)
for i in range(6):
    put(dc, f"C{5 + i}", f"=Mappings!G{4 + i}", color=GREEN)
for i in range(8):
    put(dc, f"E{5 + i}", f"=Mappings!L{4 + i}", color=GREEN)
for i, mn in enumerate(gd.MONTHS):
    put(dc, f"G{5 + i}", mn)

put(dc, "A19", "Criteria", b=True, color=NAVY)
crit = [(20, "Segment criterion", '=IF(Dashboard!$C$4="All","*",Dashboard!$C$4)'),
        (21, "Department criterion", '=IF(Dashboard!$H$4="All","*",Dashboard!$H$4)'),
        (22, "Category criterion", '=IF(Dashboard!$C$5="All","*",Dashboard!$C$5)'),
        (23, "Period criterion", f'=IF(Dashboard!$H$5="All (YTD)","<="&{ELAPSED},"="&MATCH(Dashboard!$H$5,$G$5:$G$16,0))'),
        (24, "Wildcard (ignore filter)", "*")]
for r_, lbl, f_ in crit:
    put(dc, f"A{r_}", lbl)
    put(dc, f"B{r_}", f_)
S_, D_, C_, P_, W_ = "$B$20", "$B$21", "$B$22", "$B$23", "$B$24"

put(dc, "A26", "KPIs (Rs lakh, selected filters + period)", b=True, color=NAVY)
kp = [(27, "Total Budget", f"={sb(S_, D_, C_, P_)}/{DIV}"),
      (28, "Actual Spending", f"={sa(S_, D_, C_, P_)}/{DIV}"),
      (29, "Budget Remaining", "=B27-B28"),
      (30, "Budget Utilization", "=IFERROR(B28/B27,0)"),
      (31, "Expense Variance", "=B28-B27"),
      (32, "Variance %", "=IFERROR(B31/B27,0)"),
      (33, "Forecasted Annual Spending (base)", "=B112")]
for r_, lbl, f_ in kp:
    put(dc, f"A{r_}", lbl)
    put(dc, f"B{r_}", f_, PCT if r_ in (30, 32) else LAKH)

hdr_r = 37
put(dc, "A36", "Monthly table (Segment/Department/Category filters apply; period filter ignored)", b=True, color=NAVY)
header(dc, hdr_r, ["Month", "Month No", "Budget", "Actual", "3M Moving Avg"])
for i in range(12):
    r = 38 + i
    put(dc, f"A{r}", f"=G{5 + i}")
    put(dc, f"B{r}", i + 1)
    put(dc, f"C{r}", f"={sb(S_, D_, C_, f'$B{r}')}/{DIV}", LAKH)
    put(dc, f"D{r}", f"=IF($B{r}<={ELAPSED},{sa(S_, D_, C_, f'$B{r}')}/{DIV},0)", LAKH)
    start = max(38, r - 2)
    put(dc, f"E{r}", f"=IF($B{r}<={ELAPSED},AVERAGE(D{start}:D{r}),0)", LAKH)

put(dc, "A52", "Segment table (segment filter ignored)", b=True, color=NAVY)
header(dc, 53, ["Segment", "Budget", "Actual"])
for i in range(3):
    r = 54 + i
    put(dc, f"A{r}", f"=Mappings!I{4 + i}", color=GREEN)
    put(dc, f"B{r}", f"={sb(f'$A{r}', D_, C_, P_)}/{DIV}", LAKH)
    put(dc, f"C{r}", f"={sa(f'$A{r}', D_, C_, P_)}/{DIV}", LAKH)

put(dc, "A59", "Category table (category filter ignored)", b=True, color=NAVY)
header(dc, 60, ["Category", "Budget", "Actual"])
for i in range(8):
    r = 61 + i
    put(dc, f"A{r}", f"=Mappings!L{4 + i}", color=GREEN)
    put(dc, f"B{r}", f"={sb(S_, D_, f'$A{r}', P_)}/{DIV}", LAKH)
    put(dc, f"C{r}", f"={sa(S_, D_, f'$A{r}', P_)}/{DIV}", LAKH)

put(dc, "A71", "Cost centre table (category + period filters apply; segment/department select which cost centres are included)", b=True, color=NAVY)
header(dc, 72, ["Cost Centre", "Segment", "Department", "Budget", "Actual", "Variance", "Rank helper", "Label"])
for i in range(18):
    r, mr = 73 + i, CC_FIRST + i
    put(dc, f"A{r}", f"=Mappings!A{mr}", color=GREEN)
    put(dc, f"B{r}", f"=Mappings!B{mr}", color=GREEN)
    put(dc, f"C{r}", f"=Mappings!C{mr}", color=GREEN)
    inc = f'(OR(Dashboard!$C$4="All",Dashboard!$C$4=B{r})*OR(Dashboard!$H$4="All",Dashboard!$H$4=C{r}))'
    put(dc, f"D{r}", f"={inc}*{sb(f'$B{r}', f'$C{r}', C_, P_)}/{DIV}", LAKH)
    put(dc, f"E{r}", f"={inc}*{sa(f'$B{r}', f'$C{r}', C_, P_)}/{DIV}", LAKH)
    put(dc, f"F{r}", f"=E{r}-D{r}", LAKH)
    put(dc, f"G{r}", f"=F{r}+ROW()/1000000", "0.000000")
    put(dc, f"H{r}", f'=C{r}&" | "&Mappings!D{mr}')

put(dc, "A93", "Top 10 cost centres exceeding budget", b=True, color=NAVY)
header(dc, 94, ["Rank", "Rank value", "Cost Centre", "Overspend (Rs lakh)"])
for i in range(10):
    r = 95 + i
    put(dc, f"A{r}", i + 1)
    put(dc, f"B{r}", f"=LARGE($G$73:$G$90,A{r})", "0.000000")
    put(dc, f"D{r}", f"=MAX(0,INDEX($F$73:$F$90,MATCH(B{r},$G$73:$G$90,0)))", LAKH)
    put(dc, f"C{r}", f'=IF(D{r}>0,INDEX($H$73:$H$90,MATCH(B{r},$G$73:$G$90,0)),"-")')

put(dc, "A107", "Forecast block (segment/department/category filters apply; period ignored)", b=True, color=NAVY)
header(dc, 109, ["Item", "Rs lakh"])
put(dc, "A110", "Annual Budget")
put(dc, "B110", f'={sb(S_, D_, C_, chr(34) + ">=1" + chr(34))}/{DIV}', LAKH)
put(dc, "A111", "Best case")
put(dc, "B111", f"=IFERROR((B115+B116*{REMAIN}*(1+Assumptions!$B$7))/{DIV},0)", LAKH)
put(dc, "A112", "Base case")
put(dc, "B112", f"=IFERROR((B115+B116*{REMAIN}*(1+Assumptions!$B$8))/{DIV},0)", LAKH)
put(dc, "A113", "Worst case")
put(dc, "B113", f"=IFERROR((B115+B116*{REMAIN}*(1+Assumptions!$B$9))/{DIV},0)", LAKH)
put(dc, "A115", "YTD actual (Rs)")
put(dc, "B115", f'={sa(S_, D_, C_, chr(34) + "<=" + chr(34) + "&" + ELAPSED)}', INR)
put(dc, "A116", "YTD monthly average (Rs)")
put(dc, "B116", f"=IFERROR(B115/{ELAPSED},0)", INR)
widths(dc, {"A": 34, "B": 24, "C": 22, "D": 20, "E": 16, "F": 14, "G": 14, "H": 30})

# ===================================================================== Dashboard
d = S["Dashboard"]
d.sheet_view.showGridLines = False
widths(d, {"A": 2})
for c_ in range(2, 20):
    d.column_dimensions[L(c_)].width = 10.5
d.merge_cells("B1:S2")
put(d, "B1", "Honeywell Operations - Finance & Budget Forecasting Dashboard", b=True, size=18, color="FFFFFF", fill=NAVY, h="left")
for r_ in (1, 2):
    for c_ in range(2, 20):
        d.cell(row=r_, column=c_).fill = PatternFill("solid", start_color=NAVY, end_color=NAVY)
d.merge_cells("B3:S3")
put(d, "B3", "SIMULATED internal reporting on SYNTHETIC data - not actual Honeywell financials  |  FY2026 (Jan-Sep actuals)  |  Amounts in Rs lakh",
    italic=True, size=9, color="595959")

sel = [("B4", "C4", "D4", "E4", "Segment", "All", "=Dash_Calc!$A$4:$A$7"),
       ("G4", "H4", "I4", "J4", "Department", "All", "=Dash_Calc!$C$4:$C$10"),
       ("B5", "C5", "D5", "E5", "Category", "All", "=Dash_Calc!$E$4:$E$12"),
       ("G5", "H5", "I5", "J5", "Period", "All (YTD)", "=Dash_Calc!$G$4:$G$16")]
for lab, c1, c2, c3, text, default, rng in sel:
    put(d, lab, text, b=True, color=NAVY, h="right")
    d.merge_cells(f"{c1}:{c3}")
    put(d, c1, default, b=True, color=BLUE, fill="FFFF99", h="center", border=True)
    for cc_ in (c2, c3):
        d[cc_].fill = PatternFill("solid", start_color="FFFF99", end_color="FFFF99")
    dv = DataValidation(type="list", formula1=rng, allow_blank=False, showDropDown=False)
    dv.error, dv.errorTitle = "Pick a value from the list", "Invalid selection"
    d.add_data_validation(dv)
    dv.add(c1)
d.merge_cells("L4:S5")
put(d, "L4", "Use the yellow drop-downs to filter. KPIs respond to all four filters; each chart ignores the filter on its own axis. "
             "Select 'All' to clear a filter.", italic=True, size=9, color="595959", wrap=True)

cards = [("Total Budget (Rs lakh)", "=Dash_Calc!B27", LAKH, '="Period: "&Dashboard!$H$5'),
         ("Actual Spending (Rs lakh)", "=Dash_Calc!B28", LAKH, '="Seg: "&Dashboard!$C$4&" | Dept: "&Dashboard!$H$4'),
         ("Budget Remaining (Rs lakh)", "=Dash_Calc!B29", LAKH, '=IF(Dash_Calc!B29<0,"Over budget","Within budget")'),
         ("Budget Utilization", "=Dash_Calc!B30", "0.0%", f'=IF(Dash_Calc!B30>1,"Above 100%",IF(Dash_Calc!B30>=Assumptions!$B$10,"Watch","On track"))'),
         ("Expense Variance (Rs lakh)", "=Dash_Calc!B31", LAKH, '=IF(Dash_Calc!B31>0,"Unfavourable (overspend)",IF(Dash_Calc!B31<0,"Favourable (underspend)","On budget"))&" | "&TEXT(Dash_Calc!B32,"0.0%")'),
         ("Forecasted Annual Spend (Rs lakh)", "=Dash_Calc!B33", LAKH, '="Base case vs FY budget: "&TEXT(IFERROR(Dash_Calc!B112/Dash_Calc!B110-1,0),"+0.0%;-0.0%")')]
for i, (lbl, f_, nf, sub) in enumerate(cards):
    c0 = 2 + 3 * i
    a_, z_ = L(c0), L(c0 + 2)
    for rr in (7, 8, 9):
        d.merge_cells(f"{a_}{rr}:{z_}{rr}")
    put(d, f"{a_}7", lbl, b=True, size=9, color="FFFFFF", fill=NAVY, h="center")
    put(d, f"{a_}8", f_, nf, b=True, size=20, color=NAVY, fill=LGREY, h="center")
    put(d, f"{a_}9", sub, italic=True, size=8, color="595959", fill=LGREY, h="center")
    for rr, fl in ((7, NAVY), (8, LGREY), (9, LGREY)):
        for k in range(3):
            d.cell(row=rr, column=c0 + k).fill = PatternFill("solid", start_color=fl, end_color=fl)
d.row_dimensions[7].height = 20
d.row_dimensions[8].height = 36
d.row_dimensions[9].height = 16
red = Font(name="Arial", size=20, bold=True, color="C00000")
grn = Font(name="Arial", size=20, bold=True, color="00803C")
d.conditional_formatting.add("H8", CellIsRule(operator="lessThan", formula=["0"], font=red))
d.conditional_formatting.add("N8", CellIsRule(operator="greaterThan", formula=["0"], font=red))
d.conditional_formatting.add("N8", CellIsRule(operator="lessThan", formula=["0"], font=grn))
d.conditional_formatting.add("K8", FormulaRule(formula=["K8>1"], font=red))


def finish(ch, ttl, ytitle=None, legend=True):
    ch.title = ttl
    ch.title.overlay = False
    ch.roundedCorners = False
    ch.width, ch.height = 18.2, 8.2
    if legend:
        ch.legend.position = "b"
        ch.legend.overlay = False
    else:
        ch.legend = None
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.y_axis.number_format = "#,##0"
    if ytitle:
        ch.y_axis.title = ytitle
        ch.y_axis.title.overlay = False


def color(series, hexc, line=False):
    if line:
        series.graphicalProperties.line.solidFill = hexc
        series.graphicalProperties.line.width = 28000
        series.smooth = False
    else:
        series.graphicalProperties.solidFill = hexc
        series.graphicalProperties.line.solidFill = hexc


GREY_, RED_ = "A6A6A6", RED
# 1 monthly budget vs actual
c1 = BarChart(); c1.type = "col"; c1.grouping = "clustered"
c1.add_data(Reference(dc, min_col=3, max_col=4, min_row=37, max_row=49), titles_from_data=True)
c1.set_categories(Reference(dc, min_col=1, min_row=38, max_row=49))
color(c1.series[0], GREY_); color(c1.series[1], RED_)
finish(c1, "1. Monthly Budget vs Actual Spending", "Rs lakh")
d.add_chart(c1, "B12")
# 2 segments
c2 = BarChart(); c2.type = "col"; c2.grouping = "clustered"
c2.add_data(Reference(dc, min_col=2, max_col=3, min_row=53, max_row=56), titles_from_data=True)
c2.set_categories(Reference(dc, min_col=1, min_row=54, max_row=56))
color(c2.series[0], GREY_); color(c2.series[1], NAVY)
finish(c2, "2. Expenses by Business Segment", "Rs lakh")
d.add_chart(c2, "K12")
# 3 trend
c3 = LineChart()
c3.add_data(Reference(dc, min_col=4, max_col=5, min_row=37, max_row=46), titles_from_data=True)
c3.set_categories(Reference(dc, min_col=1, min_row=38, max_row=46))
color(c3.series[0], RED_, line=True); color(c3.series[1], "595959", line=True)
c3.series[0].marker.symbol = "circle"; c3.series[0].marker.size = 6
c3.series[0].marker.graphicalProperties.solidFill = RED_
c3.series[1].graphicalProperties.line.dashStyle = "dash"
finish(c3, "3. Monthly Spending Trend (actual months)", "Rs lakh")
d.add_chart(c3, "B29")
# 4 category
c4 = BarChart(); c4.type = "bar"; c4.grouping = "clustered"
c4.add_data(Reference(dc, min_col=2, max_col=3, min_row=60, max_row=68), titles_from_data=True)
c4.set_categories(Reference(dc, min_col=1, min_row=61, max_row=68))
color(c4.series[0], GREY_); color(c4.series[1], RED_)
c4.x_axis.scaling.orientation = "maxMin"
finish(c4, "4. Expense Breakdown by Category", "Rs lakh")
d.add_chart(c4, "K29")
# 5 top 10
c5 = BarChart(); c5.type = "bar"; c5.grouping = "clustered"
c5.add_data(Reference(dc, min_col=4, min_row=94, max_row=104), titles_from_data=True)
c5.set_categories(Reference(dc, min_col=3, min_row=95, max_row=104))
color(c5.series[0], RED_)
c5.x_axis.scaling.orientation = "maxMin"
finish(c5, "5. Top 10 Cost Centres Exceeding Budget", "Overspend, Rs lakh", legend=False)
d.add_chart(c5, "B46")
# 6 forecast vs budget
c6 = BarChart(); c6.type = "col"; c6.grouping = "clustered"
c6.add_data(Reference(dc, min_col=2, min_row=109, max_row=113), titles_from_data=True)
c6.set_categories(Reference(dc, min_col=1, min_row=110, max_row=113))
s6 = c6.series[0]
color(s6, GREY_)
for idx, colr in enumerate([GREY_, "00803C", "2F5597", RED_]):
    pt = DataPoint(idx=idx)
    pt.graphicalProperties.solidFill = colr
    pt.graphicalProperties.line.solidFill = colr
    s6.dPt.append(pt)
finish(c6, "6. Forecasted vs Budgeted Annual Expenses", "Rs lakh", legend=False)
c6.y_axis.scaling.min = 0
d.add_chart(c6, "K46")

put(d, "B63", "Notes: Variance = Actual - Budget (positive = overspend = unfavourable). Forecast = YTD actual + YTD monthly average x remaining months x (1 + scenario adjustment) "
              "- see Assumptions. Trend chart covers the 9 loaded months; extend its range if you load more months.", italic=True, size=8, color="595959", wrap=True)
d.merge_cells("B63:S64")
put(d, "B65", f'="Includes "&TEXT(Unbudgeted_Spend!$B$4/{DIV},"#,##0.0")&" Rs lakh of unbudgeted spend (no budget line) - see Unbudgeted_Spend sheet."', italic=True, size=8, color="C00000")
d.page_setup.orientation = "landscape"
d.page_setup.fitToWidth = 1
d.page_setup.fitToHeight = 1
d.sheet_properties.pageSetUpPr.fitToPage = True

# ===================================================================== Reconciliation_Tests
rt = S["Reconciliation_Tests"]
title(rt, "Reconciliation & data-integrity tests", "Every test is a live formula. PASS/FAIL compares Expected with Actual (tolerance Rs 0.5).")
header(rt, 5, ["#", "Test", "Expected", "Actual", "Difference", "Status"])
YTD_CLEAN = f'SUMIFS({cr("I")},{cr("C")},"<="&{ELAPSED})'
tests = [
    ("Raw rows = clean rows + excluded rows", f"=COUNTA(Raw_Transactions!$A$2:$A${NR + 1})",
     f"=COUNTA({cr('A')})+COUNTA(Exceptions!$A$2:$A${NE + 1})"),
    ("Monthly_Summary actual total = clean transaction total", f"=SUM({cr('I')})", "=Monthly_Summary!D17"),
    ("Segment_Summary YTD actual = clean YTD total", f"={YTD_CLEAN}", "=Segment_Summary!C8"),
    ("Category_Summary YTD actual = clean YTD total", f"={YTD_CLEAN}", "=Category_Summary!C13"),
    ("Cost_Centre_Summary YTD actual = clean YTD total", f"={YTD_CLEAN}", "=Cost_Centre_Summary!E23"),
    ("Forecast sheet YTD actual = clean YTD total", f"={YTD_CLEAN}", "=Forecast!B8"),
    ("Budget_Data total = Monthly_Summary full-year budget", f"=SUM({br('F')})", "=Monthly_Summary!C18"),
    ("Budget_Data total = Cost_Centre_Summary annual budget", f"=SUM({br('F')})", "=Cost_Centre_Summary!P23"),
    ("Dashboard actual KPI (all filters 'All') = clean YTD total (Rs lakh)", f"={YTD_CLEAN}/{DIV}", "=Dash_Calc!B28"),
    ("Dashboard: Budget Remaining + Actual - Budget = 0", "=0", "=ROUND(Dash_Calc!B29+Dash_Calc!B28-Dash_Calc!B27,6)"),
    ("Duplicate Transaction IDs in clean table", "=0", f"=SUMPRODUCT(--(COUNTIF({cr('A')},{cr('A')})>1))"),
    ("Blank segment / department / category cells in clean table", "=0",
     f"=COUNTBLANK(Clean_Transactions!$E$2:$G${CL_LAST})"),
    ("Zero or negative actuals in clean table", "=0", f'=COUNTIF({cr("I")},"<=0")'),
    ("Clean rows with a category not in the master list", "=0",
     f"=SUMPRODUCT(--(COUNTIF(Mappings!$L$4:$L$11,{cr('G')})=0))"),
    ("Clean rows with a department not in the master list", "=0",
     f"=SUMPRODUCT(--(COUNTIF(Mappings!$G$4:$G$9,{cr('F')})=0))"),
    ("Clean rows with no matching budget line (disclosed on Unbudgeted_Spend)", "=0", f'=COUNTIF({cr("K")},"No")'),
    ("Cost centres over budget (information - not an error)", "=0", '=COUNTIF(Cost_Centre_Summary!$J$5:$J$22,"Over budget")'),
    ("Unbudgeted_Spend listed total = unbudgeted amount in clean table (Rs)", f'=SUMIFS({cr("I")},{cr("K")},"No")', f"=Unbudgeted_Spend!F{UB_TOTAL_ROW}"),
]
for i, (t, e, ac) in enumerate(tests):
    r = 6 + i
    put(rt, f"A{r}", i + 1, h="center")
    put(rt, f"B{r}", t, wrap=True)
    put(rt, f"C{r}", e, "#,##0.00")
    put(rt, f"D{r}", ac, "#,##0.00")
    put(rt, f"E{r}", f"=D{r}-C{r}", "#,##0.00;(#,##0.00);-")
    if i == 8:
        put(rt, f"F{r}", f'=IF(AND(Dashboard!$C$4="All",Dashboard!$H$4="All",Dashboard!$C$5="All",Dashboard!$H$5="All (YTD)"),IF(ABS(E{r})<0.0001,"PASS","FAIL"),"N/A - filters active")', h="center", b=True)
    elif i == 15:
        put(rt, f"F{r}", f'=IF(D{r}=0,"PASS","INFO - disclosed")', h="center", b=True)
    elif i == 16:
        put(rt, f"F{r}", f'=IF(D{r}=0,"PASS","INFO")', h="center", b=True)
    else:
        put(rt, f"F{r}", f'=IF(ABS(E{r})<0.5,"PASS","FAIL")', h="center", b=True)
last_t = 5 + len(tests)
put(rt, "A3", "Overall:", b=True)
put(rt, "B3", f'=IF(COUNTIF(F6:F{last_t},"FAIL")=0,"NO FAILURES (see REVIEW / INFO rows)","FAILURES PRESENT")', b=True, color=NAVY)
widths(rt, {"A": 5, "B": 70, "C": 18, "D": 18, "E": 14, "F": 20})
rng_ = f"F6:F{last_t}"
rt.conditional_formatting.add(rng_, CellIsRule(operator="equal", formula=['"PASS"'], fill=PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")))
rt.conditional_formatting.add(rng_, CellIsRule(operator="equal", formula=['"FAIL"'], fill=PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")))
rt.conditional_formatting.add(rng_, CellIsRule(operator="equal", formula=['"REVIEW"'], fill=PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C")))
rt.conditional_formatting.add(rng_, CellIsRule(operator="equal", formula=['"INFO"'], fill=PatternFill("solid", start_color="DDEBF7", end_color="DDEBF7")))


# ===================================================================== Unbudgeted_Spend
ub = S["Unbudgeted_Spend"]
title(ub, "Unbudgeted spend - transactions with no matching budget line",
      "Actuals with no Segment x Department x Category x Month budget line. They count as overspend (budget = 0) and are disclosed here.")
put(ub, "A4", "Unbudgeted actual spend (Rs)", b=True)
put(ub, "B4", f'=SUMIFS({cr("I")},{cr("K")},"No")', INR)
put(ub, "A5", "Total YTD variance (Cost_Centre_Summary)")
put(ub, "B5", "=Cost_Centre_Summary!F23", INR, color=GREEN)
put(ub, "A6", "YTD variance on budgeted lines only")
put(ub, "B6", "=B5-B4", INR)
put(ub, "A7", "Unbudgeted spend as % of YTD actual")
put(ub, "B7", "=IFERROR(B4/Cost_Centre_Summary!E23,0)", PCT)
header(ub, 9, ["Transaction ID", "Date", "Segment", "Department", "Category", "Actual (Rs)"])
_cm = clean_df.assign(m=[d.month for d in clean_df["Date"]])
_keys = set(zip(budget_df["Month No"], budget_df["Segment"], budget_df["Department"], budget_df["Category"]))
_um = _cm[[(r.m, r.Segment, r.Department, r.Category) not in _keys for r in _cm.itertuples()]]
for i, r in enumerate(_um.itertuples(), start=10):
    put(ub, f"A{i}", r._1, color=BLUE)
    put(ub, f"B{i}", r.Date, DATEF, color=BLUE)
    put(ub, f"C{i}", r.Segment, color=BLUE)
    put(ub, f"D{i}", r.Department, color=BLUE)
    put(ub, f"E{i}", r.Category, color=BLUE)
    put(ub, f"F{i}", int(r.Actual), INR, color=BLUE)
UB_LAST = 9 + len(_um)
put(ub, f"A{UB_LAST + 1}", "Listed total", b=True, fill=LGREY)
put(ub, f"F{UB_LAST + 1}", f"=SUM(F10:F{UB_LAST})", INR, b=True, fill=LGREY)
put(ub, f"A{UB_LAST + 3}", "Treatment: kept in actuals (the money was spent) and flagged. Resolve by adding the budget lines or reclassifying the spend.", italic=True, color="595959")
widths(ub, {"A": 44, "B": 14, "C": 34, "D": 17, "E": 24, "F": 14})

# ===================================================================== Data_Quality_Log
dq = S["Data_Quality_Log"]
title(dq, "Data-quality log - raw extract to clean table",
      "Counts were produced by scripts/generate_data.py, which mirrors the Power Query steps in powerquery/clean_transactions.m.")
header(dq, 4, ["Issue", "Rule applied", "Rows affected", "Treatment"])
R, F_ = log["reasons"], log["fixes"]
dq_rows = [
    ("Exact duplicate transactions", "Remove rows identical in every column (first kept)", R.get("Exact duplicate of an earlier row (removed)", 0), "Removed -> Exceptions"),
    ("Same Transaction ID, different values", "Keep first occurrence by raw order", R.get("Duplicate Transaction ID with different values (first occurrence kept)", 0), "Later rows removed -> Exceptions (needs source-system review)"),
    ("Missing department", "Blank or N/A department cannot be mapped", R.get("Missing department", 0), "Excluded -> Exceptions"),
    ("Invalid expense category", "Category not in master list or alias table", R.get("Invalid expense category", 0), "Excluded -> Exceptions"),
    ("Negative amounts", "Amount <= 0 held for review (could be credit notes)", R.get("Negative or zero amount (held for review)", 0), "Excluded -> Exceptions"),
    ("Missing amounts", "Blank or non-numeric amount", R.get("Missing or non-numeric amount", 0), "Excluded -> Exceptions"),
    ("Dates stored as text (3 formats)", "Parse dd-mm-yyyy, yyyy/mm/dd, 'Mon dd, yyyy'", F_["date_text"], "Converted to real dates (kept rows)"),
    ("Non-standard department names", "Trim, lower-case, map via alias table", F_["dept_nonstd"], "Standardised (kept rows)"),
    ("Non-standard category names", "Trim, lower-case, map via alias table", F_["cat_nonstd"], "Standardised (kept rows)"),
    ("Non-standard segment names", "Trim, lower-case, map via alias table", F_["seg_nonstd"], "Standardised (kept rows)"),
    ("Amounts stored as text (Rs symbol / commas / decimals)", "Strip symbols, convert to number", F_["amount_text"], "Converted to numbers (kept rows)"),
    ("Budget lines deliberately missing", "; ".join(log["missing_budget"]), len(log["missing_budget"]), "Left missing to test the 'missing monthly budget' check (Reconciliation_Tests)"),
]
for i, (a1, b1, c1_, d1) in enumerate(dq_rows):
    r = 5 + i
    put(dq, f"A{r}", a1, wrap=True); put(dq, f"B{r}", b1, wrap=True)
    put(dq, f"C{r}", c1_, "#,##0", h="center"); put(dq, f"D{r}", d1, wrap=True)
rr = 5 + len(dq_rows) + 1
put(dq, f"A{rr}", "Raw rows", b=True); put(dq, f"C{rr}", log["raw_rows"], "#,##0", h="center")
put(dq, f"A{rr + 1}", "Excluded rows", b=True); put(dq, f"C{rr + 1}", log["exc_rows"], "#,##0", h="center")
put(dq, f"A{rr + 2}", "Clean rows", b=True); put(dq, f"C{rr + 2}", log["clean_rows"], "#,##0", h="center")
widths(dq, {"A": 46, "B": 62, "C": 14, "D": 62})

# ===================================================================== Read_Me
rm = S["Read_Me"]
rm.sheet_view.showGridLines = False
put(rm, "A1", "Honeywell Operations Finance & Budget Forecasting Dashboard", b=True, size=16, color=NAVY)
put(rm, "A2", "SYNTHETIC DATA: every transaction, budget and vendor in this workbook is simulated. Only the three business-segment names come from public Honeywell information. Nothing here is actual Honeywell financial data.", b=True, color=RED, wrap=True)
rm.merge_cells("A2:C2"); rm.row_dimensions[2].height = 32
guide = [("Dashboard", "Interactive KPIs + 6 charts. Use the yellow drop-downs (Segment, Department, Category, Period)."),
         ("Assumptions", "All levers: months of actuals, scenario adjustments, thresholds."),
         ("Cost_Centre_Summary", "Budget vs actual, status flags, overspend rank, 3-month trend, outlier count and 3-scenario forecast per cost centre."),
         ("Monthly_Summary / Segment_Summary / Category_Summary", "Unfiltered analysis tables (formulas)."),
         ("Forecast", "Segment-level best / base / worst year-end forecast."),
         ("Reconciliation_Tests", "Live checks that totals tie out and data rules hold."),
         ("Clean_Transactions", "Cleaned reporting table (output of the Power Query steps). Formula columns: Month No, Month, Cost Centre, Budget Line Exists, Outlier Flag."),
         ("Budget_Data", "Monthly budget by Segment x Department x Category (Jan-Dec)."),
         ("Raw_Transactions / Exceptions", "Messy source extract, and the rows removed during cleaning with reasons."),
         ("Data_Quality_Log / Mappings", "What was fixed, and the lookup tables used."),
         ("Dash_Calc", "Calculation engine behind the Dashboard (leave as is).")]
header(rm, 4, ["Sheet", "What it contains"])
for i, (s_, t_) in enumerate(guide):
    put(rm, f"A{5 + i}", s_, b=True, wrap=True)
    put(rm, f"B{5 + i}", t_, wrap=True)
r0 = 5 + len(guide) + 1
put(rm, f"A{r0}", "Conventions", b=True, color=NAVY)
put(rm, f"A{r0 + 1}", "Blue text", color=BLUE); put(rm, f"B{r0 + 1}", "Hard-coded input / source data")
put(rm, f"A{r0 + 2}", "Black text"); put(rm, f"B{r0 + 2}", "Formula")
put(rm, f"A{r0 + 3}", "Green text", color=GREEN); put(rm, f"B{r0 + 3}", "Direct link to another sheet")
put(rm, f"A{r0 + 4}", "Yellow fill"); rm[f"A{r0 + 4}"].fill = PatternFill("solid", start_color="FFFF99", end_color="FFFF99")
put(rm, f"B{r0 + 4}", "Cells you are meant to change")
put(rm, f"A{r0 + 6}", "Variance sign", b=True, color=NAVY)
put(rm, f"B{r0 + 6}", "Variance = Actual - Budget. For expenses, positive = overspend = unfavourable.")
put(rm, f"A{r0 + 8}", "Slicers", b=True, color=NAVY)
put(rm, f"B{r0 + 8}", "openpyxl cannot create PivotTable slicers. The Dashboard uses data-validation drop-downs. To add true slicers: Insert > PivotTable from tblClean, "
                      "then PivotTable Analyze > Insert Slicer (see documentation/methodology.md).", wrap=True)
rm.row_dimensions[r0 + 8].height = 44
put(rm, f"A{r0 + 9}", "Power Query", b=True, color=NAVY)
put(rm, f"B{r0 + 9}", "Clean_Transactions holds the cleaned output as values. powerquery/clean_transactions.m recreates it from Raw_Transactions (tblRaw) inside Excel.", wrap=True)
rm.row_dimensions[r0 + 9].height = 32
widths(rm, {"A": 44, "B": 110, "C": 4})

# ===================================================================== save
if PREVIEW:
    for n, w in S.items():
        if n != "Dashboard":
            w.sheet_state = "hidden"
    out = Path("/home/claude/preview.xlsx")
else:
    out = ROOT / "dashboard" / "Honeywell_Finance_Dashboard.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)
wb.active = 1
wb.save(out)
print("saved", out)
