# CERN Budget Planning & Variance Dashboard (2025–2031)

- ▶ **Live dashboard:** [cern-budget-analysis.streamlit.app](https://cern-budget-analysis.streamlit.app/)
- 📊 **Excel model:** [model/CERN_Budget_Model.xlsx](model/CERN_Budget_Model.xlsx)
- 📝 **Findings report:** [report/findings.md](report/findings.md)
- 📄 **Source documents (CERN PDFs):** [sources/](sources/)

This is a budget planning and variance analysis of CERN, built only from CERN's own published budget documents. The pipeline goes PDF → tidy CSV → Excel model with live formulas → Streamlit dashboard → short findings report.

The project follows one rule: **no invented numbers.** Every figure can be traced to a page of a CERN document. The extracted tables are reconciled against CERN's printed totals, and anything I calculated is labelled as mine.

## What it answers

- **Five-year plan.** How do revenues, expenses and the cumulative budget deficit develop from 2026 to 2031, and out to 2036?
- **Budget vs actual 2025.** Where did the 2025 out-turn differ from the Revised Budget, and why? The variances are shown by programme and by nature (materials vs personnel).
- **Cost Drivers.** Which lines explain the fall in expenses between the 2027 Draft Budget and 2031?
- **Plan evolution.** Why did the end-2026 deficit change between the Final 2026 Budget and the Revised 2026 Budget?
- **Sensitivity.** What happens to the deficit if personnel or electricity costs differ from the plan? This is my illustrative scenario, not a CERN forecast.

It also answers what CERN's documents don't say directly: what the plan **implies** for decisions. This is my analysis on CERN's figures.

- **Headroom.** How much room does the "zero deficit in 2034" target leave? It turns out to be only 5.9 MCHF a year, about 0.5% of expenses. An overspend of 6 MCHF a year moves the zero-deficit year to 2035.
- **Execution and Slippage.** In 2025, projects spent 90.4% of their budget while personnel spent 100.1%. If that pattern continues, the 2028 peak looks 31 MCHF smaller, but the money is still owed later. Underspending is delay, not saving.
- **Cost Flexibility.** Personnel and the energy line grow from 46% to 61% of expenses between 2027 and 2031. The part of the budget that can absorb a shock shrinks before FCC-ee spending is expected.
- **Funding instead of cuts.** Member States provide 86% of revenue. A 1.74% rise in their contributions from 2027 (about 21 MCHF a year) clears the deficit in 2033 instead of 2034 without cutting the programme. The tool shows this next to the equivalent spending cut, since either choice is a Council decision.
- **Rolling reforecast (Excel).** In the `Reforecast` sheet, enter new actuals (for example the 2026 out-turn) and the deficit path, peak and zero-deficit year update. This works the same for any year and for any future Medium-Term Plan.

The main results and what they mean for stakeholders are in **[report/findings.md](report/findings.md)**.

## Sources

| Short name | Document (click to open the PDF) | CERN reference |
|---|---|---|
| MTP | [Medium-Term Plan 2027–2031 and Draft Budget 2027](sources/Medium-Term%20Plan%202027%E2%80%932031%20and%20Draft%20Budget%202027.pdf) (June 2026) | CERN/SPC/1287/Rev.2 – CERN/FC/7007/Rev.2 – CERN/4002/Rev. |
| FB26 | [Final Budget 2026](sources/Final%20Budget%202026.pdf) (December 2025) | CERN/SPC/1275 – CERN/FC/6963 – CERN/3954 |
| APR | [Annual Progress Report 2025](sources/Annual%20Progress%20Report%202025.pdf) (June 2026) | CERN/SPC/1279/Rev – CERN/FC/6989/Rev – CERN/3980/Rev |
| APR-App | [Annual Progress Report 2025, Appendices](sources/Annual%20Progress%20Report%202025%20Appendices.pdf) | CERN/SPC/1279/Appendices/Rev (used for the reasons behind three 2025 variances) |

The PDFs in `sources/` are unchanged copies of CERN's publicly available documents, included so the figures can be checked easily. All rights remain with CERN.

**Page references** are the page numbers printed in the reports, as CERN cites them.

**Units and prices**
- All amounts are in MCHF. The kCHF tables in the APR were converted, and the printed value is kept next to each converted figure.
- MTP plan years are in constant 2026 prices, except energy and water, which are in 2027 prices.
- APR figures are in 2025 prices.

## Project structure

```
data/        Tidy CSVs extracted from the PDFs (one row per line item, year and measure),
             CERN's explanations of the 2025 variances, and the reconciliation reports
model/       CERN_Budget_Model.xlsx: Excel model with live formulas
dashboard/   app.py: Streamlit + Plotly dashboard (reads the CSVs only)
             decision.py: headroom, funding, slippage and cost-structure calculations
report/      findings.md: key findings, stakeholder implications, 2025 variances, deficit evolution
scripts/     Extraction, reconciliation, model build and model verification
sources/     The four CERN PDFs the figures come from
```

| Script | What it does |
|---|---|
| `scripts/pdf_table.py` | Position-based table reader. It uses pdfplumber word positions and right-aligned number columns. |
| `scripts/extract_core.py` | Extracts the core MTP, FB26 and APR tables to `data/*.csv`. It stops if an expected line is missing. |
| `scripts/extract_staff.py` | Extracts the MTP staff / materials split by activity, used as the personnel sensitivity base. |
| `scripts/reconcile.py` | Runs 618 checks of the CSVs against the PDFs and writes `data/reconciliation_report.csv`. |
| `scripts/build_model.py` | Builds the Excel model from the CSVs. |
| `scripts/verify_model.py` | Recalculates every formula outside Excel (with the `formulas` library) and tests the results. |

## Run it on your own computer

You don't need to install anything to use the project: the live dashboard runs online, and the Excel model opens in Excel. To run the dashboard locally, you need **Python 3.12 or later** (tested with 3.12 and 3.14) and Git.

**1. Download the code**
```bash
git clone https://github.com/rakibul-in/cern-budget-analysis.git
cd cern-budget-analysis
```

**2. Create a virtual environment and install the packages**

macOS / Linux:
```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```
Windows (PowerShell):
```powershell
py -m venv .venv
.venv\Scripts\pip install -r requirements.txt
```

**3. Start the dashboard.** It opens in your browser at http://localhost:8501.

macOS / Linux:
```bash
.venv/bin/streamlit run dashboard/app.py
```
Windows:
```powershell
.venv\Scripts\streamlit run dashboard/app.py
```

**Optional: rebuild everything from the PDFs.** This re-extracts every figure from the documents in `sources/`, reruns the 618 reconciliation checks, rebuilds the Excel model and verifies it. Run on macOS / Linux (on Windows, use `.venv\Scripts\python`):
```bash
.venv/bin/python scripts/extract_core.py
.venv/bin/python scripts/extract_staff.py
.venv/bin/python scripts/reconcile.py
.venv/bin/python scripts/build_model.py
.venv/bin/python scripts/verify_model.py
```

## The Excel model

The model uses these colour conventions:
- blue text for inputs from the PDFs, each with its source page;
- green text for links to another sheet;
- black text for formulas;
- yellow fill for key cells.

Subtotals are rebuilt from the lowest-level lines with formulas. CERN's printed totals are kept on `Inputs` and compared on `Checks`.

| Sheet | Content |
|---|---|
| Cover | Purpose, sheet guide, overall check status |
| Inputs | Every figure taken from the PDFs, with its source page |
| Assumptions | Tolerances, flag rule, sensitivity drivers, MTP Table f electricity costs |
| Five-Year Plan | Revenues, expenses, balances and cumulative deficit, 2026–2036 |
| Cost Drivers | Draft 2027 → 2031 change by line, ranked by size, with each line's share of the total change |
| Variance 2025 | Out-turn vs Revised Budget by programme and by nature, with flags and CERN's reasons |
| Plan Evolution | Final 2026 vs Revised 2026 Budget, plus a bridge of the end-2026 deficit |
| Sensitivity | Personnel and electricity scenario, plus a two-way grid |
| Headroom | *My analysis:* the yearly spending change allowed for each zero-deficit target year, a try-it path, the saving needed to cap the peak, and the cost structure (how much of the budget can flex) |
| Funding | *My analysis:* raise Member State or Associate Member contributions instead of cutting spending; shows the effect on the peak and zero-deficit year, and the increase needed for each target year next to the equivalent spending cut |
| Execution | *My analysis:* 2025 execution by programme and by nature, how the end-2025 estimate moved, and a slippage scenario (peak, money still owed after 2031) |
| Reforecast | *My analysis, reusable:* type actuals or new estimates for any year; the deficit path, peak and zero-deficit year update. Blank = CERN's plan |
| Charts | Four native Excel charts |
| Checks | 98 model checks against CERN's printed totals and for internal consistency |

**Flag rule for variances:** |variance %| > 5% **and** |variance| ≥ 1 MCHF, measured against the Revised Budget, as the APR does.

## The dashboard

The dashboard has five pages:
1. **Five-Year Plan**
2. **Decision Support**: stakeholder takeaways, plus tabs for Headroom, Funding, Execution and Slippage, and Cost Flexibility
3. **Budget vs Actual 2025**
4. **Cost Drivers**, including a waterfall chart
5. **What-If**, with personnel and electricity sliders

The sidebar has filters for year range and programme. Every chart has a note underneath giving its units and source pages. The dashboard reads the CSVs directly, so it does not depend on the Excel file.

## Checks and data quality

**Extraction** (`data/reconciliation_report.csv`): **617 PASS, 1 EXPLAINED, 0 FAIL** out of 618 checks. The checks test that:
- every number appears on its source page;
- sub-lines add up to their parents;
- rows add up to CERN's published totals;
- the balance arithmetic is correct;
- the APR's published variances can be recomputed;
- tables agree across documents.

The **1 EXPLAINED** extraction check is the 2025 Centralised personnel expenses line (APR p.40). Its out-turn (39,866 kCHF) is 637 kCHF below the sum of its sub-lines (40,503 kCHF). CERN explains this in footnote 2 on the same page: the out-turn includes a change in the shift-work provision.

**Model** (`Checks` sheet): **92 OK, 5 OPEN, 1 EXPLAINED.** The model has 3,217 formulas and 0 errors after recalculation.

- **The 5 OPEN checks relate to one item that I could not reconcile from the published tables alone** (see data note 1). In MTP Figure 3 (p.36), the LHC machine Staff and Materials rows add up to 10 MCHF a year less than the LHC machine subtotal for 2027–2030 (2027: 62.5 + 113.0 = 175.5; subtotal 185.5). In Figure 11 (p.57), 2027 LHC machine materials are 122,980 kCHF, 10 MCHF more than in Figure 3 (113.0). The tables don't show how these figures relate to the LS3 working allowance, so I have recorded it as open. The model uses CERN's figures unchanged.
- **The 1 EXPLAINED check** is the same Centralised personnel line as above, explained by APR footnote 2 (p.40) (data note 2).

**Tolerance.** PDF figures are rounded to 0.1 MCHF, so sums may differ by up to 0.1 MCHF per line. The MTP's 2032–2036 figures are rounded to 1 MCHF.

## Using it with new data

- **A new year of actuals (for example APR 2026):** type the out-turn into the Excel `Reforecast` sheet. Add the spending CERN says was moved to the next year. The deficit path, peak and zero-deficit year update straight away.
- **A new Medium-Term Plan:**
  1. Put the new PDF in `sources/`.
  2. Update the expected line list in `scripts/extract_core.py` if CERN renamed any lines (the script stops and names the line it cannot find).
  3. Run the rebuild commands above.

  Every sheet, check and dashboard page is rebuilt from the new figures, including Headroom, Execution and Reforecast.
- **Several years of execution:** add each new APR's execution rates to build a trend. With one year (2025), the slippage scenario is a test, not a forecast.

## Data notes

These notes explain points from my own reconciliation. None of them changes a CERN figure: the model always uses CERN's printed figures.

1. **LHC machine line, 2027–2030 (open in my reconciliation).** In MTP Figure 3 (p.36), the LS3 working allowance for Accelerators (10.0 MCHF a year in 2027–2030) is printed as its own line, and the Accelerator programme total adds up with it (2027: 185.5 + 10.0 + 77.7 + 66.2 + 63.2 = 402.6). Within the LHC machine line, the Staff and Materials rows add up to 10.0 less than the subtotal in 2027–2030 (2027: 62.5 + 113.0 = 175.5; subtotal 185.5). In Figure 11 (p.57), 2027 LHC machine materials are 122,980 kCHF, 10.0 more than in Figure 3 (113.0). The commentary (p.36) says a 40 MCHF working allowance was included over 2027–2030. I could not tell from the published tables alone how it relates to the LHC machine figures, so I have recorded it as open. The model uses CERN's figures unchanged and shows the 5 related checks as OPEN.
2. **Centralised personnel expenses, 2025 (EXPLAINED).** The out-turn (39.9 MCHF) is 0.637 MCHF below the sum of its sub-lines. APR footnote 2 (p.40) explains it: a change in the shift-work provision. The same line is 42.8 MCHF in the programme table (APR p.27). The Appendices (p.50) explain this too: the difference between standard and real staff costs is booked centrally, which creates differences between tables.
3. **High-energy frontier, 2026–2031 total (EXPLAINED).** The printed total (151.9, MTP p.43) also includes the LEP3, Linear Collider, Muon Collider line (12.7). The yearly figures add up to 139.2, which matches p.32. Also, the FCC line ends in 2027: from 2028 "High-energy frontier" is a placeholder that depends on the FCC-ee decision (MTP p.45). Read the two lines together.
4. **Personnel base is derived (my sum).** The MTP does not publish a personnel total for 2027–2031. The base used for the personnel sensitivity is my sum of CERN's Staff lines (MTP Figures 3–6a, p.36–43) plus centralised personnel and internal mobility. It is not a CERN figure.
5. **My scenarios are simplified.** Sensitivity, slippage, headroom and funding each use one flat rate for every year, with no knock-on effects (for example on revenues). The execution rates come from one year of actuals (2025), so they are evidence, not yet a trend.
6. **2026 differs between documents.** The Final Budget 2026 (December 2025) and the Revised 2026 Budget in the MTP (June 2026) are both CERN figures from different dates. The `Plan Evolution` sheet bridges them. A few lines exist in only one document and count as zero in the other.
7. **Prices.** Plan years are in constant 2026 prices (energy and water in 2027 prices); 2025 figures are in 2025 prices. No cost-variation index is applied after 2026, consistent with the MTP (p.53).

## How it was built

The project was built with AI-assisted coding: the code was written with Claude Code (Anthropic), working from my instructions. I chose the scope, the sources and the analysis rules, reviewed the results and decided how to handle every open point. All figures come from the scripts and checks in this repository, not from the AI.

## Disclaimer

This is an independent analysis of CERN's public budget documents, built for learning and demonstration. It is not produced or endorsed by CERN. Where a figure is my own calculation or scenario, it is labelled as such.
