"""Builds reports/Financial_Analysis_Report.pdf from the recalculated workbook (synthetic data)."""
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle, KeepTogether)

ROOT = Path(__file__).resolve().parents[1]
wb = load_workbook(ROOT / "dashboard" / "Honeywell_Finance_Dashboard.xlsx", data_only=True)
CR = 1e7
cr = lambda x: f"{x / CR:,.2f}"
pc = lambda x: f"{x * 100:+.1f}%"
NAVY, RED = "#1F2A44", "#C8102E"

ms, sg, cs, cc, fc, ub = (wb[n] for n in ("Monthly_Summary", "Segment_Summary", "Category_Summary",
                                           "Cost_Centre_Summary", "Forecast", "Unbudgeted_Spend"))
months = [(ms[f"A{r}"].value, ms[f"C{r}"].value, ms[f"D{r}"].value) for r in range(5, 14)]
ytd_b, ytd_a = ms["C17"].value, ms["D17"].value
ann_b = ms["C18"].value
segs = [[sg.cell(r, c).value for c in range(1, 10)] for r in range(5, 9)]
cats = [[cs.cell(r, c).value for c in (1, 2, 3, 4, 5, 12, 13, 14)] for r in range(5, 13)]
ccs = [[cc.cell(r, c).value for c in (1, 4, 5, 6, 7, 10, 14, 15, 16, 19)] for r in range(5, 23)]
fcs = [[fc.cell(r, c).value for c in range(1, 11)] for r in range(5, 9)]
unb = ub["B4"].value
best, base, worst = fcs[3][5], fcs[3][6], fcs[3][7]
remain_budget = ann_b - ytd_a
run_rate_remaining = fcs[3][2] * fcs[3][3]
needed_change = remain_budget / run_rate_remaining - 1
over = sorted([r for r in ccs if r[3] > 0], key=lambda r: -r[3])
n_over = len(over)

# ---------------------------------------------------------------- charts
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 8})
fig, ax = plt.subplots(figsize=(7.2, 2.7))
x = range(len(months))
ax.bar([i - .2 for i in x], [m[1] / CR for m in months], .4, color="#A6A6A6", label="Budget")
ax.bar([i + .2 for i in x], [m[2] / CR for m in months], .4, color=RED, label="Actual")
ax.set_xticks(list(x)); ax.set_xticklabels([m[0] for m in months]); ax.set_ylabel("Rs crore")
ax.legend(frameon=False, ncol=2); ax.spines[["top", "right"]].set_visible(False)
ax.set_title("Monthly budget vs actual (synthetic data)", loc="left", color=NAVY, fontsize=9)
fig.tight_layout(); fig.savefig("/home/claude/rep/c1.png", dpi=200); plt.close(fig)

fig, ax = plt.subplots(figsize=(7.2, 3.0))
top = over[:8][::-1]
ax.barh([r[0] for r in top], [r[3] / CR for r in top], color=RED)
for i, r in enumerate(top):
    ax.text(r[3] / CR + .01, i, f"{pc(r[4])}", va="center", fontsize=7)
ax.set_xlabel("Overspend, Rs crore (label = variance %)"); ax.spines[["top", "right"]].set_visible(False)
ax.set_title("Largest cost-centre overspends, year to date", loc="left", color=NAVY, fontsize=9)
fig.tight_layout(); fig.savefig("/home/claude/rep/c2.png", dpi=200); plt.close(fig)

fig, ax = plt.subplots(figsize=(7.2, 2.6))
labs = ["Annual budget", "Best", "Base", "Worst"]
vals = [ann_b, best, base, worst]
ax.bar(labs, [v / CR for v in vals], color=["#A6A6A6", "#00803C", "#2F5597", RED])
for i, v in enumerate(vals):
    ax.text(i, v / CR + .3, f"{v / CR:,.1f}", ha="center", fontsize=8)
ax.set_ylim(0, max(vals) / CR * 1.15); ax.set_ylabel("Rs crore"); ax.spines[["top", "right"]].set_visible(False)
ax.set_title("Full-year forecast vs budget", loc="left", color=NAVY, fontsize=9)
fig.tight_layout(); fig.savefig("/home/claude/rep/c3.png", dpi=200); plt.close(fig)

# ---------------------------------------------------------------- document
ss = getSampleStyleSheet()
H1 = ParagraphStyle("H1", parent=ss["Heading1"], fontName="Helvetica-Bold", fontSize=15, textColor=colors.HexColor(NAVY), spaceAfter=6)
H2 = ParagraphStyle("H2", parent=ss["Heading2"], fontName="Helvetica-Bold", fontSize=11.5, textColor=colors.HexColor(NAVY), spaceBefore=10, spaceAfter=4)
B = ParagraphStyle("B", parent=ss["BodyText"], fontName="Helvetica", fontSize=9.2, leading=13)
SM = ParagraphStyle("SM", parent=B, fontSize=7.8, leading=10, textColor=colors.HexColor("#595959"))
BUL = ParagraphStyle("BUL", parent=B, leftIndent=12, bulletIndent=2)


def tbl(data, widths, align_right_from=1):
    t = Table(data, colWidths=widths, repeatRows=1)
    t.setStyle(TableStyle([
        ("FONT", (0, 0), (-1, -1), "Helvetica", 8), ("FONT", (0, 0), (-1, 0), "Helvetica-Bold", 8),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("ALIGN", (align_right_from, 0), (-1, -1), "RIGHT"), ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F2F2")]),
        ("GRID", (0, 0), (-1, -1), .25, colors.HexColor("#D9D9D9")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    return t


def bullets(items):
    return [Paragraph(t, BUL, bulletText="•") for t in items]


def footer(c, d):
    c.saveState(); c.setFont("Helvetica", 7); c.setFillColor(colors.HexColor("#595959"))
    c.drawString(2 * cm, 1.1 * cm, "SIMULATED analysis on SYNTHETIC data - not actual Honeywell financial results.")
    c.drawRightString(A4[0] - 2 * cm, 1.1 * cm, f"Page {d.page}"); c.restoreState()


doc = SimpleDocTemplate(str(ROOT / "reports" / "Financial_Analysis_Report.pdf"), pagesize=A4,
                        leftMargin=2 * cm, rightMargin=2 * cm, topMargin=1.8 * cm, bottomMargin=1.8 * cm,
                        title="Financial Analysis Report - Operations Budget vs Actual (synthetic)", author="Portfolio project")
S = []
S += [Paragraph("Operations Finance &amp; Budget Forecasting - Financial Analysis Report", H1),
      Paragraph("Period: January-September 2026 actuals (simulated financial year). All amounts in Rs crore unless stated. "
                "<b>Every figure comes from a synthetic dataset built for this portfolio project; none are Honeywell results.</b> "
                "Only the three business-segment names come from public company information.", B),
      Paragraph("1. Executive summary", H2)]
S += bullets([
    f"Year-to-date actual spend is Rs {cr(ytd_a)} crore against a budget of Rs {cr(ytd_b)} crore: an overspend of Rs {cr(ytd_a - ytd_b)} crore ({pc((ytd_a - ytd_b) / ytd_b)}), utilisation {ytd_a / ytd_b:.1%}.",
    f"{n_over} of 18 cost centres are over budget. Process Automation and Technology (PAT) accounts for Rs {cr(segs[1][3])} crore of the overspend ({pc(segs[1][4])}); Industrial Automation is slightly under budget ({pc(segs[2][4])}).",
    f"Employee expenses drive the category overspend (Rs {cr(cats[0][3])} crore, {pc(cats[0][4])}); raw materials are the largest underspend (Rs {cr(-cats[1][3])} crore under).",
    f"The base-case full-year forecast is Rs {cr(base)} crore versus an annual budget of Rs {cr(ann_b)} crore ({pc(base / ann_b - 1)}). Even the best case ({pc(best / ann_b - 1)}) finishes above budget.",
    f"To land exactly on the annual budget, spend in the remaining three months would have to run about {abs(needed_change):.0%} below the current run rate.",
])
S += [Paragraph("2. Scope, data and method", H2),
      Paragraph("1,072 raw transaction rows were cleaned to 1,022 (50 removed: 25 exact duplicates, 7 invalid categories, 6 missing departments, 5 negative amounts, 4 missing amounts, 3 repeated IDs with conflicting values); every removed row and its reason is on the Exceptions sheet. "
                "Budgets are held separately by Segment x Department x Category x Month. Variance = Actual - Budget (positive = overspend = unfavourable). "
                f"Forecast = actual to date + YTD monthly average x remaining months x (1 + scenario adjustment), with adjustments of -10% / 0% / +10%.", B),
      Paragraph("3. Overall financial performance", H2), Image("/home/claude/rep/c1.png", width=15 * cm, height=5.6 * cm)]
big = sorted(months, key=lambda m: -(m[2] - m[1]))
S += [Paragraph(f"Spending is lumpy rather than trending. The largest monthly overruns were {big[0][0]} ({pc((big[0][2] - big[0][1]) / big[0][1])}) and {big[1][0]} ({pc((big[1][2] - big[1][1]) / big[1][1])}); "
                f"{sum(1 for m in months if m[2] < m[1])} of 9 months were under budget. The synthetic data includes mild quarter-end uplift, so this pattern is an artefact of how it was built and should not be generalised. "
                "In a real review the first question would be whether the peaks are timing (accruals, invoicing) or genuine run-rate increases.", B)]
rows = [["Segment", "YTD budget", "YTD actual", "Variance", "Var %", "Share of actual"]]
for r in segs:
    rows.append([r[0] if r[0] != "Process Automation and Technology" else "Process Autom. & Technology", cr(r[1]), cr(r[2]), cr(r[3]), pc(r[4]), f"{r[7]:.1%}"])
S += [Spacer(1, 4), tbl(rows, [5.2 * cm, 2.4 * cm, 2.4 * cm, 2.2 * cm, 1.8 * cm, 2.6 * cm])]

S += [Paragraph("4. Departments and cost centres with the largest overspend", H2), Image("/home/claude/rep/c2.png", width=15 * cm, height=6.25 * cm)]
rows = [["Cost centre", "YTD budget", "YTD actual", "Variance", "Var %", "Last 3M vs prior 3M"]]
for r in over[:6]:
    rows.append([r[0], cr(r[1]), cr(r[2]), cr(r[3]), pc(r[4]), pc(r[6])])
S += [tbl(rows, [3 * cm, 2.6 * cm, 2.6 * cm, 2.4 * cm, 2.2 * cm, 3.4 * cm])]
S += [Spacer(1, 4)] + bullets([
    f"The top four overspenders (PAT R&amp;D, PAT IT, PAT Operations, PAT HR) are all in one segment and together overspend by Rs {cr(sum(r[3] for r in over[:4]))} crore, which exceeds the net total variance of Rs {cr(ytd_a - ytd_b)} crore because underspends in other cost centres offset part of it.",
    f"PAT IT is the most concerning pattern: {pc(over[1][4])} over budget and its latest three months are {pc(over[1][6])} above the prior three. PAT R&amp;D is the largest overrun in value, but its latest three months are below the prior three ({pc(over[0][6])}), so the overrun may be easing.",
    "The data contains vendors, categories and dates but no purchase-order or project information, so <b>causes cannot be established from this dataset</b>; the above are patterns to investigate, not conclusions.",
])
S += [Paragraph("5. Expense categories driving variance", H2)]
rows = [["Category", "YTD budget", "YTD actual", "Variance", "Var %", "Last 3M vs prior 3M"]]
for r in sorted(cats, key=lambda r: -abs(r[3])):
    rows.append([r[0], cr(r[1]), cr(r[2]), cr(r[3]), pc(r[4]), pc(r[7])])
S += [tbl(rows, [4.6 * cm, 2.4 * cm, 2.4 * cm, 2.2 * cm, 1.8 * cm, 3.2 * cm])]
rm = [r for r in cats if r[0] == "Raw materials"][0]
S += [Spacer(1, 4)] + bullets([
    f"Employee expenses are over budget by {pc(cats[0][4])} and are 54% of all spend, so a small percentage move here outweighs everything else.",
    f"Raw materials are under budget overall, but spending in the latest three months is {pc(rm[7])} above the prior three: the underspend may be reversing.",
    f"Administrative expenses are {pc(cats[7][4])} over budget but small in value (Rs {cr(cats[7][3])} crore).",
])
S += [PageBreak(), Paragraph("6. Forecast results", H2), Image("/home/claude/rep/c3.png", width=15 * cm, height=5.4 * cm)]
rows = [["Scenario", "Adjustment to run rate", "Full-year forecast", "vs annual budget"],
        ["Best", "-10%", cr(best), pc(best / ann_b - 1)], ["Base", "0%", cr(base), pc(base / ann_b - 1)], ["Worst", "+10%", cr(worst), pc(worst / ann_b - 1)]]
S += [tbl(rows, [3 * cm, 4.2 * cm, 4 * cm, 4 * cm]), Spacer(1, 4),
      Paragraph("Assumptions: remaining months spend at the YTD monthly average adjusted by the scenario percentage; no seasonality; budgets flat by month; no price or volume drivers. "
                "The run-rate is a baseline, not a prediction of what management will do.", B)]
S += [Paragraph("7. Data-quality and control findings", H2)] + bullets([
    f"Two transactions (T0517, T0654; Rs {unb / 1e5:,.1f} lakh in total) had no matching budget line. They are kept in actuals, count as overspend, and are listed on the Unbudgeted_Spend sheet so budgeted-line variance can be seen separately (Rs {cr(ytd_a - ytd_b - unb)} crore).",
    "Negative amounts were held for review rather than netted as credit notes; a real process would confirm with the ledger owner.",
    "Reconciliation_Tests confirms every summary ties to the clean transaction table.",
])
S += [Paragraph("8. Recommendations (for discussion)", H2)] + bullets([
    "Review PAT first: confirm drivers for IT and R&amp;D overruns and whether a reforecast or budget transfer is appropriate.",
    "Set a monthly threshold alert (for example variance above 10% for two consecutive months) using the Status and 3-month trend columns.",
    "Break employee expenses into headcount, overtime and contractor cost to find what is driving the largest category overrun.",
    "Close the budget gaps for the two unbudgeted lines or reclassify the spend, and add a control that blocks posting without a budget line.",
    "Track raw-material spend closely: the underspend is being eroded by recent months.",
    f"Treat the Rs {cr(base - ann_b)} crore base-case overrun as the planning number and request action plans if the best case is still above budget.",
])
S += [Paragraph("9. Limitations", H2)] + bullets([
    "Synthetic data: findings describe the simulation and demonstrate method; they say nothing about Honeywell.",
    "Overspend was deliberately built into a few cost centres when generating the data, so the concentration in PAT is by design.",
    "Simple run-rate forecast, no seasonality, flat budgets, nine months of history.",
    "Dashboard filters are drop-downs rather than PivotTable slicers; the Power Query script has not been run in Excel by the author.",
])
S += [PageBreak(), Paragraph("Appendix - dashboard", H2), Image(str(ROOT / "reports" / "dashboard_screenshot.png"), width=17 * cm, height=17 * cm * 831 / 872)]
doc.build(S, onFirstPage=footer, onLaterPages=footer)
print("ok")
