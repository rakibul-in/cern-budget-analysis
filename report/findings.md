# CERN budget 2025–2031: key findings

**Units.** Every amount is in MCHF (million Swiss francs). The 2025 figures are in 2025 prices. MTP plan years are in constant 2026 prices, except energy and water, which are in 2027 prices (MTP p.32, footnote 1).
**Page numbers** are the numbers printed on the report pages, as CERN cites them.
**Sources**
- **MTP:** Medium-Term Plan 2027–2031 & Draft Budget 2027 (CERN/SPC/1287/Rev.2, June 2026).
- **FB26:** Final Budget 2026 (CERN/SPC/1275).
- **APR:** Annual Progress Report 2025 (CERN/SPC/1279/Rev).

Every figure below comes from the CSVs in `/data`, which were reconciled against CERN's printed totals (`data/reconciliation_report.csv`). Each figure is also in `model/CERN_Budget_Model.xlsx`, on the sheet named in brackets.

## Five key findings

**1. The 2025 underspend is in materials, not personnel, and most of it is timing, not saving.**
- The 2025 annual balance was **+39.9**, against **−36.5** in the Revised Budget. That is **76.4 better** (APR p.27; p.12).
- All of the gain came from materials: **−84.0 (−10.1%)** below the Revised Budget (APR p.38).
- Personnel was on budget: **+0.6 (+0.1%)** (APR p.40).
- The APR says that about **84 MCHF of materials spending was reprofiled to 2026 and later years** (APR p.29). Most of the 2025 gain is therefore spending moved to later years. *(Variance 2025)*

**2. The cumulative deficit peaks at −608.2 in 2028 and returns to zero in 2034.**
- The annual balance is negative in 2026–2028.
- From 2029, the amount allocated to the deficit is positive. That amount is the annual balance minus the **60.0 a year** recapitalisation of the Pension Fund.
- The deficit reaches **+47** at the end of 2034 (MTP p.32; peak and zero year stated on MTP p.16).
- Compared with last year's MTP, the end-2030 deficit is **41 MCHF worse**. "A significant fraction" of that comes from the new ERP system (MTP p.16).
- The plan already includes a **40 MCHF working allowance** for the HL-LHC machine and a **16 MCHF contingency** for the Phase 2 upgrades of ATLAS and CMS (MTP p.16). *(Five-Year Plan)*

**3. Between the Final and the Revised 2026 Budget, the end-2026 deficit improved by only 8.6, even though 2025 started 21.7 better.**
- FB26 forecast an end-2026 deficit of **−383.9** (FB26 p.14). The MTP's Revised 2026 Budget shows **−375.3** (MTP p.32).
- The bridge between the two figures:
  - +21.7 from the better 2025 opening position (−220.4 actual vs −242.1 forecast in FB26);
  - +18.7 from higher 2026 revenues (1,444.5 → 1,463.2);
  - −31.7 from higher 2026 expenses (1,526.3 → 1,558.0);
  - −0.1 from rounding.
- CERN does not publish a line-by-line reconciliation between the two budgets. The only change it explains is **+2 MCHF** for the FCC public debate (MTP p.45). *(Plan Evolution)*

**4. Expenses fall 21.8% between 2027 and 2031 as LS3 projects finish. Revenues fall only 4.7%.**
- Expenses go from **1,548.0 to 1,210.2 (−337.8)**. Revenues go from **1,436.9 to 1,370.0 (−66.9)** (MTP p.28, p.32).
- The largest falls:
  - HL-LHC upgrade **−118.8** (118.9 → 0.1). CERN expects HL-LHC to be completed by 2030 (MTP p.16).
  - Accelerator programme **−115.0**. This includes the LS3 working allowance line (10.0 a year in 2027–2030), which ends after 2030 (MTP p.36).
  - LHC detector upgrades Phase 2 **−50.7**.
  - Neutrino Platform **−33.1**.
- FCC drops to zero after 2027 (−60.9). It is replaced by a "High-energy frontier" **placeholder of 34.8**, which depends on the FCC-ee decision (MTP p.45). Read the two lines together. *(Cost Drivers)*

**5. Energy is the largest growing cost, and electricity and personnel are the main sensitivities.**
- The energy, water and centralised-misc. line rises from **75.6 to 166.7 (+91.1)** between 2027 and 2031 (MTP p.32).
- Electricity cost is low during LS3: **33.9 in 2027** and **41.2 in 2028**. It then returns to **119.0 in 2031** (MTP Table f, p.22). The MTP links the 2027–2029 reduction to "the reduction of energy consumption during LS3" (MTP p.34).
- **My illustrative scenario (not a CERN forecast):** +1% personnel cost and +10% electricity cost in 2027–2031.
  - Personnel adds **30.5**: 1% of my derived personnel base of 3,046.0, README data note 4.
  - Electricity adds **39.0**: 10% of 390.1.
  - The end-2031 deficit moves from **−404.9 to about −474.4**.
  - Per percentage point, personnel is the bigger lever (about 600 a year vs 34–119 a year for electricity). Electricity is more volatile. *(Sensitivity)*

## What this means for stakeholders (my analysis)

CERN's documents state the plan. The analysis below asks what the plan implies: how much room it leaves, how realistic its spending profile is, and how flexible the budget is.

All figures are my calculations on CERN's printed numbers. The tools are on the **Decision Support** page of the dashboard and on the Excel sheets **Headroom**, **Funding**, **Execution** and **Reforecast**.

> The Excel sheets recalculate from CERN's rounded lines, so their results can differ by up to about 0.4 MCHF from the dashboard, which starts from CERN's printed totals.

**A. The 2034 target has a thin margin.** *(Headroom)*
- The plan ends 2034 at **+47.0** (MTP p.32). Spread over 2027–2034, that is **5.9 MCHF a year**, or about **0.5% of yearly expenses** (average 1,270).
- An overspend of **6 MCHF a year** from 2027 moves the zero-deficit year from 2034 to **2035**. That is about 1% of the personnel cost.
- Other targets:
  - Reaching zero one year earlier, by 2033, would need a saving of **21.4 MCHF every year**.
  - Accepting 2035 would allow **+24.0 MCHF a year**.
- *Use:* before approving a new recurring cost, check it against this margin.

**B. Underspending is mostly delay, not saving.** *(Execution)*
- In 2025, scientific projects spent **90.4%** of their Revised Budget. Materials spent 89.9%, but personnel spent **100.1%** (APR p.27, p.38, p.40).
- The end-2025 deficit estimate improved with each new estimate, by **101.0 MCHF** in total: −321.4 → −296.9 → −242.1 → −220.4.
- **Slippage scenario:** suppose projects keep spending at the 2025 rate and the unspent amount is spent the following year.
  - The 2028 peak looks **31 MCHF smaller** (−577 instead of −608).
  - The end-2031 deficit looks 13 MCHF better, but **all 13 MCHF is still owed after 2031**.
- *Use:* don't treat a good year as money free for new commitments. Plan cash and the peak on realistic execution, and keep the full cost in the long-term plan.

**C. The budget becomes more rigid after LS3.** *(Headroom, section E)*
- Personnel (my derived base) and the energy line make up **45.7% of expenses in 2027 and 61.2% in 2031**.
- The rest, mainly materials and projects, falls from **840 to 470 MCHF** (MTP p.32, p.36–43).
- Personnel is hard to change within a year: 2025 execution was 100.1%. Energy rises as the accelerators restart (MTP p.34).
- *Use:* the room to absorb a shock shrinks just as FCC-ee investment is expected to begin, around 2033–34 (MTP p.16). This argues for keeping an explicit contingency rather than relying on project underspend.

**D. Keep the plan current with a rolling reforecast.** *(Excel: Reforecast)*
- Enter each new out-turn or estimate, and any spending moved to the next year. The deficit path, the peak and the zero-deficit year recalculate.
- Example: 2026 expenses come in 60 under budget and 50 of that is moved to 2027. The end-2026 deficit improves by 60, but from 2027 the improvement is only 10.
- The same pipeline rebuilds everything from a new Medium-Term Plan.

**E. Funding is the alternative to cutting the programme.** *(Funding)*
- Member States provide **86% of revenues** (1,232.2 MCHF a year in the plan, MTP p.28).
- To clear the deficit in **2033** instead of 2034 without cutting anything, their contributions would need to rise by **1.74% from 2027**, about **21.4 MCHF a year**. That is the same amount as a yearly spending cut of 21.4 MCHF (1.7% of expenses).
- Other targets: 2032 would need **+3.84%** (47.3 MCHF a year); 2031 would need **+6.57%** (81.0 MCHF a year).
- Associate Members provide only about 3% of revenues (47.9 MCHF in 2027), so even +10% from them adds about 4.8 MCHF a year.
- *Use:* present funding and cuts side by side, as the price of the same result. Contributions follow a national-income scale and are indexed each year under the "corridor principle" (FB26 cover page), so any increase is a Council decision. Enlargement is another route: Slovenia paid a 4.1 MCHF special contribution on joining in 2025 (APR p.25).

**Peak cap (an extra tool):** to keep the peak deficit above −550, CERN would need about **58 MCHF of savings by 2028**, or about 29 MCHF a year in 2027–2028. The −550 limit is my illustrative setting.

## 2025 variances: Out-Turn vs Revised Budget (APR p.24, p.27)

Lines are listed where |variance| ≥ 1 MCHF and |%| > 5%, plus the totals.

| Line | Revised | Out-turn | Var. | % | Reason given by CERN |
|---|---:|---:|---:|---:|---|
| **Revenues (total)** | 1,445.3 | 1,438.3 | −7.0 | −0.5% | |
| Additional contributions | 16.6 | 6.1 | −10.5 | −63.4% | Delayed in-kind contributions to the HFM programme, lower Host Lab contributions, postponed Neutrino Platform work. Offset in expenses (p.25) |
| Special contributions to HL-LHC | 12.7 | 6.1 | −6.6 | −52.2% | Delays in external collaborations (Japanese D1 magnets, US crab cavities) (p.25) |
| Other revenues | 72.1 | 81.3 | +9.2 | +12.7% | Sales and misc. +7.6 (including materials recharged to third parties), financial revenues +2.1 (p.26) |
| Slovenia (+4.1) / Candidates (−4.6) | | | | | A change of heading: Slovenia became a Member State on 23 June 2025 (p.25) |
| **Expenses (total)** | 1,481.8 | 1,398.4 | −83.4 | −5.6% | About 84 MCHF of materials reprofiled to 2026+ (p.29) |
| Accelerator programme | 328.5 | 304.7 | −23.8 | −7.3% | Delays in consolidation (North Area, LHC, PS, electrical network) and in the LHC RF upgrade (p.28) |
| Experiments and research programme | 186.6 | 173.8 | −12.8 | −6.8% | Lower grid spending; support services had inflows above their expenses (p.28) |
| HL-LHC upgrade | 130.4 | 119.9 | −10.5 | −8.0% | Delays found at the Nov 2025 Cost & Schedule Review (cryogenics, RF, infrastructure) (p.28–29) |
| Site facilities | 94.3 | 85.2 | −9.1 | −9.7% | Building work reprofiled (Buildings 100 and 777, site security, heating plant) (p.28) |
| Accelerator technologies and R&D | 49.6 | 40.5 | −9.1 | −18.4% | HFM in-kind delays; two buildings shifted to later years (p.29) |
| Future Circular Collider | 50.3 | 43.2 | −7.0 | −14.0% | Geological-investigation contracts and recruitment delayed (p.29) |
| Computing R&D, support for external facilities | 22.8 | 18.3 | −4.4 | −19.4% | Hardware purchases postponed (NGT, QTI) (p.29) |
| Interest, bank and financial expenses, in-kind | 2.7 | 7.0 | +4.3 | +156.7% | Unrealised FX loss on EUR/USD holdings (p.28) |
| Centralised personnel expenses | 38.9 | 42.8 | +4.0 | +10.2% | Higher paid-leave provision (p.28) |
| Internal mobility, third-party personnel | 21.1 | 24.6 | +3.5 | +16.6% | Personnel 'paid but not available', 4.5 with no budget, less the unused internal mobility fund (−0.9) (Appendices p.50) |
| **Annual balance** | −36.5 | 39.9 | +76.4 | | Lower spending in scientific projects and consolidation (p.12, p.29) |

**By nature (APR p.38, p.40):**
- Materials: 831.7 → 747.7 (**−84.0, −10.1%**).
- Personnel: 650.1 → 650.7 (**+0.6, +0.1%**).
- The two add up to the programme total of 1,398.4 (check F).

## Cumulative deficit: how it has evolved

| Point in time | Cumulative deficit | Source |
|---|---:|---|
| End-2024 (actual) | −200.3 | APR p.27 |
| End-2025 in the Final 2025 Budget / Revised 2025 Budget | −321.4 / −296.9 | APR p.27 |
| End-2025, probable (as assumed in FB26) | −242.1 | FB26 p.14 |
| **End-2025, actual out-turn** | **−220.4** | APR p.27; MTP p.32 |
| End-2026 in the Final 2026 Budget | −383.9 | FB26 p.14 |
| End-2026, Revised 2026 Budget | −375.3 | MTP p.32 |

**MTP forward path (MTP p.32):**

| Year | 2026 | 2027 | 2028 | 2029 | 2030 | 2031 | 2032 | 2033 | 2034 | 2035 | 2036 |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Allocated to deficit | −154.8 | −171.1 | −61.9 | +10.6 | +92.9 | +99.8 | +121 | +135 | +196 | +170 | +156 |
| Cumulative (31 Dec) | −375.3 | −546.3 | **−608.2** | −597.6 | −504.7 | −404.9 | −284 | −150 | **+47** | +216 | +372 |

**How to read it:**
- Each expected end-2025 figure was better than the one before it: −321.4 → −296.9 → −242.1 → −220.4. Most of the improvement is reprofiled spending (finding 1), so it shifts the deficit path rather than removing it.
- The deficit still grows by about 388 MCHF from end-2025 to its 2028 peak.
- The figures for 2032–2036 are printed rounded to 1 MCHF.

## Limits of this analysis

- The 2025 variance is measured against the **Revised** Budget only, as the APR does.
- The model uses CERN's printed figures unchanged. One item stays open in my reconciliation: in MTP Figure 3 (p.36), the LHC machine Staff and Materials rows add up to 10.0 a year less than the LHC machine subtotal in 2027–2030, and Figure 11 (p.57) shows 2027 LHC machine materials 10.0 higher. I could not tell from the published tables alone how this relates to the LS3 working allowance, so I have recorded it as open (README data note 1).
- The personnel base is **my sum of CERN lines**, not a CERN figure. The sensitivity ignores knock-on effects on revenues and reprofiling (README data notes 4 and 5).
- No cost-variation index is applied to plan years after 2026 (MTP p.53).
- The execution rates come from **one year of actuals** (2025). They are evidence, not yet a trend; each new APR should be added.
- The slippage scenario applies one rate to the Scientific projects line only, with revenues unchanged. Some in-kind revenues also slip with projects (APR p.25).
