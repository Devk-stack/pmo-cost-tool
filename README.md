# PMO cost tool
### Turns SAP and department cost exports into a forecast and an executive dashboard

> **Portfolio project. All data shown is made up.** Built with **Python (pandas), Excel and Power BI**.
>
> **See the dashboard:** [full PDF](docs/PMO_Executive_Dashboard.pdf) · [page images](#executive-dashboard)

## Executive summary
**The demo portfolio is heading $21.5M (5%) over its $426.0M budget, driven by 3 of 6 projects.**

1. **Two projects drive most of the overrun.** Demo Solar Valley is heading $14.1M over budget and Demo Wind Coast $12.7M.
2. **Spending is speeding up.** Monthly spend is up 14% in the last 3 months, and construction explains almost all of it.
3. **There is a clear decision to make.** Cut $3.4M a month from 3 projects, or approve $30.6M more.

**What the tool does:** combines the monthly cost files, removes duplicates, adds lookup details, forecasts each project,
and prepares the report, the PDF and the Power BI data. Rows it is unsure about go to a person to review.
In a test with 700,444 made-up rows, one run took about 33 seconds.

## Executive dashboard
Every run writes `output/Executive dashboard.pdf`, a two-page summary for leadership. The headlines and decisions are
worked out from the data, in the PDF and in Power BI. Amber marks what needs attention.

![Executive summary](docs/dashboard_1.png)
![Decisions](docs/dashboard_2.png)

## Set up
Needs Python 3.10 or newer.
```bash
python3 -m venv .venv && .venv/bin/python -m pip install -r requirements.txt
```
```bash
.venv/bin/python make_demo_data.py
```
```bash
.venv/bin/python pmo_tool.py
```
The second command fills `input/` with **made-up** data to try the tool on. The third writes `output/PMO report.xlsx`.
On a Mac you can double-click `Run tool.command` instead of the first and third.

`input/`, `output/` and all spreadsheets are ignored by Git, so cost data is not uploaded with the code. Keep it that way.

## Each month
1. Put the SAP export and department files in `input/costs/`.
2. Update the files in `input/lookups/` if codes, budgets, end dates or adjustments changed.
3. Double-click `Run tool.command`. The report opens in Excel.
4. In **Needs review**, choose Keep or Remove in the yellow column. Save, close, and run again. Decisions are remembered.
   - **No editable Excel?** Upload `output/PMO report.xlsx` to Google Drive and open it with Google Sheets. Make your
     choices, then use File > Download > Microsoft Excel. Replace `output/PMO report.xlsx` with the download, keeping
     the same name, and run again.
5. Update Power BI. [POWER_BI.md](POWER_BI.md) covers both the website and the Windows app.

If a code is missing, add it to the lookup file instead of choosing Keep. A kept row without a known WBS lands under "(Unmapped)".

## Duplicate rules
| Found | Result |
|---|---|
| Same SAP company, document, line and year, with the same details | Extra copy removed |
| Same SAP document line, but details differ | Review |
| Department row matching a SAP row on PO, WBS, vendor, date and amount | Removed |
| Same row twice in one department file | Extra copy removed |
| Same PO, WBS and month, but another detail differs | Review (rows without a SAP number only) |
| Same PO, WBS and month in two department files | Review |
| Unknown code, unreadable amount or date, future date, or no document and PO number | Review |
| Same PPA | Never treated as a duplicate |

Rows waiting for review are **not** in the totals. Summary shows how many there are and what they add up to.

## Forecast
Actual to date + average of the last 3 months x months left + adjustment.
The latest month in the data is treated as complete.

## Size and speed
Tested with 700,444 made-up rows (7 lakh): about 33 seconds and 1.3 GB of memory on an 8 GB Mac.
The report stays small because it holds monthly totals. Every clean row is in `output/powerbi/clean_costs.csv`,
and every removed row is in `output/Removed rows.csv`.

One Excel sheet holds at most 1,048,576 rows. Split larger exports into several files in `input/costs/`.
Only the first sheet of each file is read.

## Limits
- Needs review and Removed list at most 20,000 rows each in the report. Summary always counts all of them.
- One currency at a time.
- Dates such as 03/04/2026 stored as text go to review, because the order of day and month is unclear.
- Changes made to other sheets in the report are lost on the next run. Only Needs review decisions are kept.

`make_demo_data.py` recreates the made-up files and overwrites files with the same names. Do not run it on real inputs.
Tests: `.venv/bin/python -m pytest test_pmo_tool.py`
