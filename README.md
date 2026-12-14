# Honeywell's inspired Operations Finance & Budget Forecasting Dashboard

> **All transaction, budget and vendor data in this project is synthetic.** Only the three business-segment names come from public Honeywell information, Nothing here is actual Honeywell financial data.

## Project overview
An Excel-based financial reporting system that a finance team could use to:- monitor departmental spend, compare actuals with budgets, flag cost overruns and forecast year-end expenditure. Built as a portfolio project for a finance internship.

## Business problem
Each month the finance team needs to know: Are departments over budget? Which segment spends most? Which categories are rising? How much budget is left? What will year-end spend look like? Which cost centres need attention?

## Tools and technologies
Microsoft Excel (formulas: SUMIFS, COUNTIFS, INDEX/MATCH, IFERROR, SUMPRODUCT; conditional formatting; data validation; charts), Power Query (cleaning script in `powerquery/`), Python (openpyxl/pandas) for synthetic data generation and workbook assembly.

## Dataset description
~1,070 raw transaction rows (1,022 after cleaning) across 3 segments x 6 departments (18 cost centres) x 8 expense categories, Jan-Sep 2026 actuals; monthly budgets for Jan-Dec by Segment x Department x Category. The raw extract deliberately contains duplicates, text dates, inconsistent names, invalid categories, negative and missing amounts. See `documentation/data_dictionary.md`.

## Financial formulas
| Measure | Formula |
|---|---|
| Variance | `Actual - Budget` (positive = overspend = unfavourable) |
| Variance % | `IFERROR((Actual - Budget) / Budget, 0)` |
| Budget remaining | `Budget - Actual` |
| Budget utilisation | `IFERROR(Actual / Budget, 0)` |
| Forecast | `Actual to date + YTD monthly average x Remaining months x (1 + scenario adjustment)` |

## Dashboard screenshot
![Dashboard](reports/dashboard_screenshot.png)

(Rendered from LibreOffice; appearance in Excel may differ slightly.)

## Key findings
Full write-up: `reports/Financial_Analysis_Report.pdf`. Headlines from the synthetic dataset (seed 2026):
- YTD actual is Rs 70.51 crore vs budget Rs 67.11 crore (+5.1%); 13 of 18 cost centres are over budget.
- Process Automation and Technology contributes most of the overspend (cost centres R&D, IT, Operations, HR). The concentration is by design: overspend was seeded in a few cost centres when generating the data.
- Employee expenses are the largest category overrun (+16.0%).
- Base-case annual forecast Rs 94.02 crore vs budget Rs 89.61 crore (+4.9%).
- Two transactions (Rs 17.5 lakh) have no budget line; they are disclosed on the `Unbudgeted_Spend` sheet.

## Forecasting methodology
Simple run-rate with three scenarios (best -10%, base 0%, worst +10% on the remaining-month run rate); levers are on the `Assumptions` sheet. See `documentation/methodology.md`.

## Limitations
- Synthetic data; findings describe the simulation, not Honeywell.
- Run-rate forecast with no seasonality; flat monthly budgets.
- Dashboard filters are data-validation drop-downs, not PivotTable slicers (see methodology for adding slicers).
- The Power Query script (`powerquery/clean_transactions.m`) is a reference and has not been run in Excel; the clean table was produced by the Python script.
- Negative amounts are quarantined for review rather than treated as credit notes.

## Repository layout
`data/` raw + budget + mapping workbooks | `dashboard/` final workbook | `documentation/` | `powerquery/` | `reports/` (PDF report, screenshot) | `scripts/` (`generate_data.py`, `build_workbook.py`, `build_report.py`).
