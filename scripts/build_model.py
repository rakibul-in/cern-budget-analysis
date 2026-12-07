"""Stage 3: build model/CERN_Budget_Model.xlsx from the clean CSVs in data/.

Run:  .venv/bin/python scripts/build_model.py

Design rules
  * Inputs sheet  = every figure taken from the PDFs (blue), with its source page.
  * Other sheets  = formulas only. Links to another sheet are green, calculations black.
  * Subtotals are recalculated with formulas from the lowest-level lines; CERN's
    printed totals are kept on Inputs and compared on the Checks sheet.
  * All money in MCHF. Plan years in 2026 prices (energy and water in 2027 prices).
"""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import FormulaRule, CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as COL

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
OUT = ROOT / "model" / "CERN_Budget_Model.xlsx"

# ----------------------------------------------------------------- styles
F = "Arial"
BLUE = "0000FF"
GREEN = "008000"
BLACK = "000000"
GREY = "595959"
NUM = '#,##0.0;-#,##0.0;"-"'
NUM3 = '#,##0.000;-#,##0.000;"-"'
PCT = '0.0%;-0.0%;"-"'
PCT2 = '0.00%;-0.00%;"-"'
EUR = '#,##0.0'
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
SECTION_FILL = PatternFill("solid", fgColor="D9E1F2")
SUB_FILL = PatternFill("solid", fgColor="F2F2F2")
KEY_FILL = PatternFill("solid", fgColor="FFFF00")
FLAG_FILL = PatternFill("solid", fgColor="FCE4D6")
OPEN_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
TOP_BORDER = Border(top=Side(style="thin", color="000000"))


def font(color=BLACK, bold=False, italic=False, size=10):
    return Font(name=F, size=size, color=color, bold=bold, italic=italic)


def put(ws, ref, value, color=BLACK, fmt=None, bold=False, italic=False, fill=None, indent=0,
        align=None, wrap=False, size=10):
    c = ws[ref]
    c.value = value
    c.font = font(color, bold, italic, size)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if indent or align or wrap:
        c.alignment = Alignment(indent=indent, horizontal=align, wrap_text=wrap, vertical="top" if wrap else None)
    return c


def title(ws, text, subtitle):
    put(ws, "A1", text, bold=True, size=14)
    put(ws, "A2", subtitle, color=GREY, italic=True)


def header_row(ws, row, labels, start_col=1):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=start_col + i, value=lab)
        c.font = Font(name=F, size=10, bold=True, color="FFFFFF")
        c.fill = HEAD_FILL
        c.alignment = Alignment(horizontal="center" if i else "left", vertical="center", wrap_text=True)


def section(ws, row, text, ncols):
    for col in range(1, ncols + 1):
        ws.cell(row=row, column=col).fill = SECTION_FILL
    put(ws, f"A{row}", text, bold=True, fill=SECTION_FILL)


def link(sheet, ref):
    """Absolute cross-sheet reference, quoted when the name has spaces."""
    col = "".join(ch for ch in ref if ch.isalpha())
    row = "".join(ch for ch in ref if ch.isdigit())
    name = f"'{sheet}'" if (" " in sheet or "-" in sheet) else sheet
    return f"{name}!${col}${row}"


# ----------------------------------------------------------------- data
def csv(name):
    """Load a CSV. Pages shown in the model are the numbers printed on the report pages, so source_page
    (the PDF viewer page) is replaced by printed_page here. Cover pages have no printed number."""
    d = pd.read_csv(DATA / name)
    if "printed_page" in d:
        d["source_page"] = d["printed_page"]
    return d


rev = csv("revenues_plan.csv")
exp = csv("expenses_plan.csv")
bal = csv("balance_plan.csv")
tot = csv("mtp_published_row_totals.csv")
apr = csv("variance_2025_programme.csv")
nat = csv("variance_2025_nature.csv")
fb = csv("budget_2026_final.csv")
drv = csv("drivers.csv")
stf = csv("mtp_activity_staff_materials.csv")

YEARS = list(range(2026, 2037))
PLAN = list(range(2026, 2032))


def ordered_lines(df, group_cols=()):
    keys = list(group_cols) + ["row_order"]
    d = df.sort_values(keys).drop_duplicates(keys)
    return d[list(group_cols) + ["line_item", "parent", "level", "source_page"]].fillna({"parent": ""}).to_dict("records")


def has_children(lines, name):
    return any(l["parent"] == name for l in lines)


def value(df, **kw):
    q = df
    for k, v in kw.items():
        q = q[q[k] == v]
    return None if q.empty else float(q.value.iloc[0])


REF = {}  # key -> "Inputs!$E$10"

wb = Workbook()
wb.remove(wb.active)
cover = wb.create_sheet("Cover")
inp = wb.create_sheet("Inputs")
asm = wb.create_sheet("Assumptions")
fyp = wb.create_sheet("Five-Year Plan")
cdw = wb.create_sheet("Cost Drivers")
var = wb.create_sheet("Variance 2025")
evo = wb.create_sheet("Plan Evolution")
sen = wb.create_sheet("Sensitivity")
cha = wb.create_sheet("Charts")
chk = wb.create_sheet("Checks")

# =================================================================== INPUTS
title(inp, "Inputs: figures taken from CERN documents",
      "Blue = typed in from the PDF (via data/*.csv). Every row shows the page number printed in the report. MCHF unless stated. "
      "Do not edit: all other sheets link here.")
inp.column_dimensions["A"].width = 58
inp.column_dimensions["B"].width = 30
inp.column_dimensions["C"].width = 16
inp.column_dimensions["D"].width = 8
for c in range(5, 18):
    inp.column_dimensions[COL(c)].width = 11
r = 4


def block_head(row, text, source, labels):
    section(inp, row, text, 4 + len(labels))
    put(inp, f"A{row + 1}", source, color=GREY, italic=True)
    header_row(inp, row + 2, ["Line item", "Parent line", "Role", "Page"] + labels)
    return row + 3


def line_cells(row, line, role, page):
    put(inp, f"A{row}", line["line_item"], indent=int(line.get("level", 0) or 0),
        bold=role.startswith("Subtotal") or role == "Total")
    put(inp, f"B{row}", line.get("parent", ""), color=GREY)
    put(inp, f"C{row}", role, color=GREY)
    put(inp, f"D{row}", int(page), color=BLUE, align="center")


# ---- Block 1 & 2: MTP revenues / expenses
for blk, df, src, label in [
    ("mtp_rev", rev, "MTP Figure 1: Anticipated revenues, p.28", "A. MTP 2027-2031: revenues by source"),
    ("mtp_exp", exp, "MTP Figure 2: Estimated expenses and budget balances, p.32. "
                     "Energy and water in 2027 prices.", "B. MTP 2027-2031: expenses by programme"),
]:
    labels = [str(y) for y in YEARS] + ["CERN total 2026-2031", "CERN total 2026-2036"]
    r = block_head(r, label, src + " | 2026 = Revised Budget, 2027 = Draft Budget, 2028+ = plan. "
                   "2032-2036 rounded to 1 MCHF. 2026 prices.", labels)
    lines = ordered_lines(df)
    for ln in lines:
        role = "Subtotal (CERN)" if has_children(lines, ln["line_item"]) else "Leaf"
        line_cells(r, ln, role, ln["source_page"])
        for i, y in enumerate(YEARS):
            v = value(df, line_item=ln["line_item"], year=y)
            if v is not None:
                put(inp, f"{COL(5 + i)}{r}", v, BLUE, NUM)
            REF[(blk, ln["line_item"], y)] = link("Inputs", f"{COL(5 + i)}{r}")
        for j, colname in enumerate(["Total 2026-2031", "Total 2026-2036"]):
            t = tot[(tot.line_item == ln["line_item"]) & (tot.column == colname) &
                    (tot.source_page == ln["source_page"])]
            if not t.empty:
                put(inp, f"{COL(16 + j)}{r}", float(t.published_value.iloc[0]), BLUE, NUM)
        r += 1
    r += 1

# ---- Block 3: MTP balance
r = block_head(r, "C. MTP 2027-2031: budget balance (as printed by CERN)",
               "MTP Figure 2, p.32. Used for the Pension Fund line and for checks.",
               [str(y) for y in YEARS])
for name in ["Annual balance", "Recapitalisation Pension Fund", "Annual balance allocated to budget deficit",
             "Cumulative budget balance (31 Dec)"]:
    line_cells(r, {"line_item": name, "parent": "", "level": 0}, "Printed by CERN", 32)
    for i, y in enumerate(YEARS):
        v = value(bal, line_item=name, year=y)
        if v is not None:
            put(inp, f"{COL(5 + i)}{r}", v, BLUE, NUM)
        REF[("mtp_bal", name, y)] = link("Inputs", f"{COL(5 + i)}{r}")
    r += 1
r += 1

# ---- Block 4: opening balances
r = block_head(r, "D. Opening cumulative budget deficit", "Cumulative budget balance at 31 December, per CERN Financial Statements.",
               ["Value"])
for key, name, v, page, note in [
    ("open_2024", "Cumulative budget deficit at 31/12/2024", -200.3, 27,
     "APR p.27 footnote 2 (Financial Statements 2024, CERN/FC/6899 p.21)"),
    ("open_2025", "Cumulative budget deficit at 31/12/2025 (MTP opening balance)", -220.4, 32,
     "MTP p.32 footnote 3 (Financial Statements 2025, CERN/FC/7008 p.23)"),
]:
    line_cells(r, {"line_item": name, "parent": "", "level": 0}, "Printed by CERN", page)
    put(inp, f"E{r}", v, BLUE, NUM)
    put(inp, f"F{r}", note, GREY, italic=True)
    REF[key] = link("Inputs", f"E{r}")
    r += 1
r += 1

# ---- Block 5: APR 2025 by programme
APR_COLS = [("Final Budget", NUM), ("Revised Budget", NUM), ("Out-Turn", NUM),
            ("Variance vs Revised (published)", NUM), ("Variance vs Revised % (published)", PCT)]
r = block_head(r, "E. APR 2025: Revised Budget vs Out-Turn, by programme",
               "APR Figure 2 (Total Revenues, p.24) and Figure 3 (Total Expenses by Activity and Balance, p.27). "
               "2025 prices. % columns stored as fractions.",
               ["Final Budget 2025", "Revised Budget 2025", "Out-Turn 2025", "Variance (CERN)", "Variance % (CERN)"])
apr_lines = {}
for sec in ["Revenues", "Expenses", "Balance"]:
    put(inp, f"A{r}", sec, bold=True, italic=True, fill=SUB_FILL)
    r += 1
    d = apr[apr.section == sec]
    lines = ordered_lines(d)
    apr_lines[sec] = lines
    for ln in lines:
        role = "Subtotal (CERN)" if has_children(lines, ln["line_item"]) else ("Printed by CERN" if sec == "Balance" else "Leaf")
        line_cells(r, ln, role, ln["source_page"])
        for i, (m, fmt) in enumerate(APR_COLS):
            v = value(d, line_item=ln["line_item"], measure=m)
            if v is not None:
                put(inp, f"{COL(5 + i)}{r}", v / 100 if fmt == PCT else v, BLUE, fmt)
            REF[("apr", sec, ln["line_item"], m)] = link("Inputs", f"{COL(5 + i)}{r}")
        r += 1
r += 1

# ---- Block 6: APR 2025 by nature
NAT_COLS = [("Final Budget", None), ("Revised Budget", None), ("Out-Turn", None),
            ("Budget usage (published)", PCT), ("Variance vs Revised (published)", None),
            ("Variance vs Revised % (published)", PCT)]
r = block_head(r, "F. APR 2025: Revised Budget vs Out-Turn, by nature",
               "APR Figure 9 (materials, p.38) and Figure 11 (personnel, p.40): published in kCHF, shown here in MCHF "
               "(kCHF / 1,000, full precision). Figure 13 (energy, p.43): published in MCHF. 2025 prices.",
               ["Final Budget 2025", "Revised Budget 2025", "Out-Turn 2025", "Usage % (CERN)",
                "Variance (CERN)", "Variance % (CERN)"])
nat_lines = {}
for cat in nat.category.unique():
    put(inp, f"A{r}", cat, bold=True, italic=True, fill=SUB_FILL)
    r += 1
    d = nat[nat.category == cat]
    lines = ordered_lines(d)
    nat_lines[cat] = lines
    kchf = d.unit_as_published.eq("kCHF").any()
    for ln in lines:
        role = "Subtotal (CERN)" if has_children(lines, ln["line_item"]) else "Leaf"
        line_cells(r, ln, role, ln["source_page"])
        for i, (m, fmt) in enumerate(NAT_COLS):
            v = value(d, line_item=ln["line_item"], measure=m)
            f_ = fmt or (NUM3 if kchf else NUM)
            if v is not None:
                put(inp, f"{COL(5 + i)}{r}", v / 100 if fmt == PCT else v, BLUE, f_)
            REF[("nat", cat, ln["line_item"], m)] = link("Inputs", f"{COL(5 + i)}{r}")
        r += 1
r += 1

# ---- Block 7: Final Budget 2026
r = block_head(r, "G. Final Budget 2026 (for the Plan Evolution sheet)",
               "FB26 Figure 2 (revenues, p.10) and Figure 3 (expenses and balances, p.14). "
               "2025 Probable in 2025 prices; Final 2026 in 2026 prices.",
               ["2025 Probable", "Final Budget 2026", "Variation % (CERN)"])
FB_COLS = [("Probable (FB26)", NUM), ("Final Budget", NUM), ("Variation vs 2025 Probable % (published)", PCT2)]
for sec in ["Revenues", "Expenses", "Balance"]:
    put(inp, f"A{r}", sec, bold=True, italic=True, fill=SUB_FILL)
    r += 1
    d = fb[(fb.section == sec) & (fb.measure != "Actual (opening balance)")]
    lines = ordered_lines(d)
    for ln in lines:
        role = "Subtotal (CERN)" if has_children(lines, ln["line_item"]) else ("Printed by CERN" if sec == "Balance" else "Leaf")
        line_cells(r, ln, role, ln["source_page"])
        for i, (m, fmt) in enumerate(FB_COLS):
            v = value(d, line_item=ln["line_item"], measure=m)
            if v is not None:
                put(inp, f"{COL(5 + i)}{r}", v / 100 if fmt == PCT2 else v, BLUE, fmt)
            REF[("fb", sec, ln["line_item"], m)] = link("Inputs", f"{COL(5 + i)}{r}")
        r += 1
r += 1

# ---- Block 8: personnel base lines (derived sensitivity base)
s = stf[stf.year.isin([str(y) for y in PLAN] + ["Total 2026-2031"])].copy()
r = block_head(r, "H. MTP staff lines used for the personnel sensitivity base (DERIVED total, not a CERN figure)",
               "MTP Figures 3, 4, 5, 6a (p.36, 38, 40, 43): every 'Staff' row, plus Centralised personnel expenses and "
               "Personnel internal mobility (p.40). README data note 4.",
               [str(y) for y in PLAN] + ["CERN row total 2026-2031"])
base_rows = s[s.in_personnel_base].drop_duplicates(["programme", "activity", "row_type"])
staff_first = r
for _, b in base_rows.iterrows():
    name = f"{b.activity} - Staff" if b.row_type == "Staff" else b.activity
    line_cells(r, {"line_item": name, "parent": b.programme, "level": 1}, "Leaf (staff)" if b.row_type == "Staff" else "Leaf (centralised)", b.source_page)
    g = s[(s.programme == b.programme) & (s.activity == b.activity) & (s.row_type == b.row_type)]
    for i, y in enumerate(PLAN):
        q = g[g.year == str(y)]
        if not q.empty:
            put(inp, f"{COL(5 + i)}{r}", float(q.value.iloc[0]), BLUE, NUM)
    q = g[g.year == "Total 2026-2031"]
    if not q.empty:
        put(inp, f"K{r}", float(q.value.iloc[0]), BLUE, NUM)
    r += 1
staff_last = r - 1
REF["staff_range"] = (staff_first, staff_last)
r += 1

# ---- Block 9: Accelerator programme activity lines (open point, README data note 1)
r = block_head(r, "I. MTP Figure 3: Accelerator programme activity lines (reconciliation, README data note 1)",
               "MTP Figure 3, p.36. The LS3 working allowance is printed as its own activity line. Open in my "
               "reconciliation: LHC machine Staff + Materials vs its subtotal, 2027-2030 (README data note 1).",
               [str(y) for y in PLAN])
acc = s[(s.programme == "Accelerator programme") & (s.row_type == "Total")]
for act in ["Accelerator programme", "LHC machine", "LS3 working allowance for Accelerators", "SPS complex",
            "PS complex", "Accelerator support"]:
    role = "Total (CERN)" if act == "Accelerator programme" else "Activity"
    line_cells(r, {"line_item": act, "parent": "" if role.startswith("Total") else "Accelerator programme",
                   "level": 0 if role.startswith("Total") else 1}, role, 36)
    for i, y in enumerate(PLAN):
        q = acc[(acc.activity == act) & (acc.year == str(y))]
        if not q.empty:
            put(inp, f"{COL(5 + i)}{r}", float(q.value.iloc[0]), BLUE, NUM)
        REF[("acc", act, y)] = link("Inputs", f"{COL(5 + i)}{r}")
    r += 1
    if act == "LHC machine":   # its Staff and Materials rows, for the open point (README data note 1)
        for rt in ("Staff", "Materials"):
            line_cells(r, {"line_item": f"LHC machine: {rt}", "parent": "LHC machine", "level": 2}, "Sub-line", 36)
            for i, y in enumerate(PLAN):
                q = s[(s.programme == "Accelerator programme") & (s.activity == act) & (s.row_type == rt)
                      & (s.year == str(y))]
                if not q.empty:
                    put(inp, f"{COL(5 + i)}{r}", float(q.value.iloc[0]), BLUE, NUM)
                REF[("acc_lhc", rt, y)] = link("Inputs", f"{COL(5 + i)}{r}")
            r += 1
line_cells(r, {"line_item": "Memo: LHC machine materials 2027, MTP Figure 11 (published 122,980 kCHF)", "parent": "",
               "level": 1}, "Printed by CERN", 57)
put(inp, f"{COL(5 + PLAN.index(2027))}{r}", 122.98, BLUE, NUM)
inp[f"{COL(5 + PLAN.index(2027))}{r}"].comment = Comment("Source: MTP Figure 11, p.57: LHC machine 2027 Draft Budget "
                                                         "materials 122,980 kCHF (converted to MCHF)", "model")
REF["fig11_lhc_mat_2027"] = link("Inputs", f"{COL(5 + PLAN.index(2027))}{r}")
r += 1
inp.freeze_panes = "E4"

# =================================================================== ASSUMPTIONS
title(asm, "Assumptions and drivers",
      "Section A: CERN figures from the documents. Section B: model settings (my choices). "
      "Section C: my own illustrative scenario drivers, NOT CERN's.")
asm.column_dimensions["A"].width = 62
asm.column_dimensions["B"].width = 10
for c in range(3, 14):
    asm.column_dimensions[COL(c)].width = 10
asm.column_dimensions["N"].width = 48
YCOL = {y: COL(3 + i) for i, y in enumerate(YEARS)}  # C..M = 2026..2036
A = {}
r = 4
section(asm, r, "A. CERN figures taken from the documents", 14)
r += 1
header_row(asm, r, ["Driver", "Unit"] + [str(y) for y in YEARS] + ["Source"])
r += 1
put(asm, f"A{r}", "Opening cumulative budget deficit at 31/12/2025")
put(asm, f"B{r}", "MCHF", GREY)
put(asm, f"C{r}", "=" + REF["open_2025"], GREEN, NUM)
put(asm, f"N{r}", "MTP p.32 footnote 3; equals APR 2025 out-turn (APR p.27)", GREY, italic=True)
A["opening"] = link("Assumptions", f"C{r}")
r += 1
put(asm, f"A{r}", "Recapitalisation of the Pension Fund (per year)")
put(asm, f"B{r}", "MCHF", GREY)
for y in YEARS:
    put(asm, f"{YCOL[y]}{r}", "=" + REF[("mtp_bal", "Recapitalisation Pension Fund", y)], GREEN, NUM)
    A[("pension", y)] = link("Assumptions", f"{YCOL[y]}{r}")
put(asm, f"N{r}", "MTP p.32 (-60.0 every year)", GREY, italic=True)
r += 1
put(asm, f"A{r}", "Price basis of plan years: constant 2026 prices (energy and water: 2027 prices). "
                  "No cost-variation index is applied after 2026 (MTP p.32 fn 1, p.53).", GREY, italic=True)
r += 2
put(asm, f"A{r}", "2026 indexation and cost-variation indices (for reference; not applied to plan years)", bold=True)
r += 1
cvi = drv[drv.driver.str.startswith(("Indexation", "Cost-variation"))]
for _, d in cvi.iterrows():
    put(asm, f"A{r}", d.driver)
    put(asm, f"B{r}", "%", GREY)
    put(asm, f"C{r}", float(d.value) / 100, BLUE, PCT2)
    put(asm, f"N{r}", (f"FB26 p.{int(d.source_page)}" if pd.notna(d.source_page) else "FB26 cover page") + f" ({d.source_table}). {d.note}", GREY, italic=True)
    asm[f"C{r}"].comment = Comment("Source: Final Budget 2026, " + (f"p.{int(d.source_page)}" if pd.notna(d.source_page) else "cover page"), "model")
    r += 1
r += 1
put(asm, f"A{r}", "Electricity tariffs and cost (MTP Table f, p.22) - CERN's own assumptions", bold=True)
r += 1
for name in drv[drv.driver.str.startswith("Electricity")].driver.unique():
    d = drv[drv.driver == name]
    unit = d.unit.iloc[0]
    put(asm, f"A{r}", name.replace("Electricity: ", ""), indent=1)
    put(asm, f"B{r}", unit, GREY)
    for _, x in d.iterrows():
        put(asm, f"{YCOL[int(x.year)]}{r}", float(x.value), BLUE, EUR if unit != "MCHF" else NUM)
    put(asm, f"N{r}", "MTP p.22 Table f" + (" (65 EUR/MWh from 2029)" if "Market" in name else ""), GREY, italic=True)
    if unit == "MCHF":
        for y in YEARS:
            A[("elec", y)] = link("Assumptions", f"{YCOL[y]}{r}")
    r += 1
r += 1
section(asm, r, "B. Model settings (my choices)", 14)
r += 1
header_row(asm, r, ["Setting", "Unit", "Value"] + [""] * 10 + ["Why"])
r += 1
for key, label, unit, v, fmt, why in [
    ("thr_pct", "Variance flag: percentage threshold", "%", 0.05, PCT, "Highlight variances above +/-5%"),
    ("thr_abs", "Variance flag: minimum size", "MCHF", 1.0, NUM, "Ignore very small lines (e.g. SHiP 0.9 MCHF)"),
    ("tol_plan", "Check tolerance, 2026-2031 lines and totals", "MCHF", 0.5, NUM, "Rounding: each printed figure is rounded to 0.1"),
    ("tol_outlook", "Check tolerance, 2032-2036 (rounded to 1 MCHF)", "MCHF", 3.0, NUM, "2032+ figures are rounded to 1 MCHF"),
    ("tol_cum", "Check tolerance, cumulative deficit 2026-2031", "MCHF", 1.0, NUM, "Rounding differences add up year after year"),
    ("tol_cum_outlook", "Check tolerance, cumulative deficit 2032-2036", "MCHF", 6.0, NUM, "Five years of figures rounded to 1 MCHF add up"),
]:
    put(asm, f"A{r}", label)
    put(asm, f"B{r}", unit, GREY)
    put(asm, f"C{r}", v, BLUE, fmt, fill=KEY_FILL)
    put(asm, f"N{r}", why, GREY, italic=True)
    A[key] = link("Assumptions", f"C{r}")
    r += 1
r += 1
section(asm, r, "C. My illustrative scenario drivers (NOT CERN's) - used on the Sensitivity sheet", 14)
r += 1
header_row(asm, r, ["Scenario driver", "Unit", "Value"] + [""] * 10 + ["Base it applies to"])
r += 1
for key, label, why in [
    ("scn_pers", "Change in personnel costs, every plan year",
     "Derived personnel base: MTP staff rows + centralised personnel (Inputs block H)"),
    ("scn_energy", "Change in electricity cost, every plan year", "MTP Table f total electricity cost (row above)"),
]:
    put(asm, f"A{r}", label)
    put(asm, f"B{r}", "%", GREY)
    put(asm, f"C{r}", 0.0, BLUE, PCT, fill=KEY_FILL)
    put(asm, f"N{r}", why, GREY, italic=True)
    A[key] = link("Assumptions", f"C{r}")
    r += 1
asm.freeze_panes = "C4"

# =================================================================== FIVE-YEAR PLAN
title(fyp, "Five-Year Plan 2027-2031 (MTP)",
      "MCHF, 2026 prices. 2026 = Revised Budget (base year); 2027 = Draft Budget; 2028-2031 = plan. "
      "Subtotals recalculated from CERN's lowest-level lines. Source: MTP p.28 and p.32.")
FY = {2026: "C"} | {y: COL(4 + i) for i, y in enumerate(range(2027, 2032))} | {y: COL(11 + i) for i, y in enumerate(range(2032, 2037))}
TOTCOL = "I"
fyp.column_dimensions["A"].width = 62
fyp.column_dimensions["B"].width = 8
for c in "CDEFGHI":
    fyp.column_dimensions[c].width = 11
fyp.column_dimensions["J"].width = 3
for c in "KLMNO":
    fyp.column_dimensions[c].width = 9
fyp.sheet_properties.outlinePr.summaryBelow = False

HDR = 4
header_row(fyp, HDR, ["MCHF", "Page", "Rev. 2026", "2027", "2028", "2029", "2030", "2031", "Total 2027-2031"])
header_row(fyp, HDR, ["Outlook 2032", "2033", "2034", "2035", "2036"], start_col=11)
put(fyp, "K3", "Outlook (CERN, rounded to 1 MCHF; not in totals)", GREY, italic=True)

# detail sections are written first (rows reserved for the summary on top)
SUM_START = 6
summary_rows = {}
DET_START = 24


def write_detail(start, lines, blk, label, page):
    section(fyp, start, label, 15)
    rows = {}
    rr = start + 1
    for ln in lines:
        rows[ln["line_item"]] = rr
        rr += 1
    for ln in lines:
        rr = rows[ln["line_item"]]
        lvl = int(ln["level"])
        kids = [l["line_item"] for l in lines if l["parent"] == ln["line_item"]]
        put(fyp, f"A{rr}", ln["line_item"], indent=lvl, bold=bool(kids))
        put(fyp, f"B{rr}", page, BLUE, align="center")
        for y in YEARS:
            colr = FY[y]
            if kids:
                put(fyp, f"{colr}{rr}", "=" + "+".join(f"{colr}{rows[k]}" for k in kids), BLACK, NUM, bold=True)
            else:
                put(fyp, f"{colr}{rr}", "=" + REF[(blk, ln["line_item"], y)], GREEN, NUM)
        put(fyp, f"{TOTCOL}{rr}", f"=SUM(D{rr}:H{rr})", BLACK, NUM, bold=bool(kids))
        if lvl >= 1:
            fyp.row_dimensions[rr].outlineLevel = min(lvl, 2)
    return rows, start + 1 + len(lines)


rev_rows, nxt = write_detail(DET_START, ordered_lines(rev), "mtp_rev", "Revenues detail (MTP Figure 1, p.28)", 28)
exp_rows, nxt = write_detail(nxt + 1, ordered_lines(exp), "mtp_exp",
                             "Expenses detail (MTP Figure 2, p.32; energy and water in 2027 prices)", 32)

# summary block
r = SUM_START - 1
section(fyp, r, "Summary", 15)
r += 1
items = [
    ("Revenues", lambda y, c: f"={c}{rev_rows['Revenues']}", BLACK, True),
    ("Expenses", lambda y, c: f"={c}{exp_rows['Expenses']}", BLACK, True),
    ("Annual balance (revenues - expenses)", lambda y, c: f"={c}{SUM_START}-{c}{SUM_START + 1}", BLACK, True),
    ("Recapitalisation of the Pension Fund", lambda y, c: "=" + A[("pension", y)], GREEN, False),
    ("Annual balance allocated to budget deficit", lambda y, c: f"={c}{SUM_START + 2}+{c}{SUM_START + 3}", BLACK, True),
]
for i, (lab, f_, colr, bold) in enumerate(items):
    rr = SUM_START + i
    summary_rows[lab] = rr
    put(fyp, f"A{rr}", lab, bold=bold)
    for y in YEARS:
        put(fyp, f"{FY[y]}{rr}", f_(y, FY[y]), colr, NUM, bold=bold)
    put(fyp, f"{TOTCOL}{rr}", f"=SUM(D{rr}:H{rr})", BLACK, NUM, bold=bold)
CUM = SUM_START + len(items)
summary_rows["Cumulative"] = CUM
put(fyp, f"A{CUM}", "Cumulative budget deficit at 31 December", bold=True)
prev = None
for y in YEARS:
    c = FY[y]
    alloc = f"{c}{summary_rows['Annual balance allocated to budget deficit']}"
    f_ = f"={A['opening']}+{alloc}" if prev is None else f"={prev}{CUM}+{alloc}"
    put(fyp, f"{c}{CUM}", f_, BLACK if prev else GREEN, NUM, bold=True)
    prev = c
put(fyp, f"B{CUM}", "", GREY)
for col in "ACDEFGHI":
    fyp[f"{col}{CUM}"].border = TOP_BORDER
put(fyp, f"A{CUM + 1}", "Opening balance at 31/12/2025: -220.4 MCHF (Assumptions). Rev. 2026 column builds on it.",
    GREY, italic=True)

# year-on-year change
r = CUM + 3
section(fyp, r, "Year-on-year change", 15)
r += 1
yoy_rows = {}
for lab, src_row in [("Revenues", summary_rows["Revenues"]), ("Expenses", summary_rows["Expenses"]),
                     ("Annual balance", summary_rows["Annual balance (revenues - expenses)"]),
                     ("Cumulative budget deficit", CUM)]:
    put(fyp, f"A{r}", f"{lab}: change vs previous year (MCHF)")
    put(fyp, f"A{r + 1}", f"{lab}: change vs previous year (%)", GREY)
    yoy_rows[lab] = r
    prev = None
    for y in YEARS:
        c = FY[y]
        if prev:
            put(fyp, f"{c}{r}", f"={c}{src_row}-{prev}{src_row}", BLACK, NUM)
            if lab in ("Revenues", "Expenses"):
                put(fyp, f"{c}{r + 1}", f"=IF({prev}{src_row}=0,\"\",{c}{r}/ABS({prev}{src_row}))", BLACK, PCT)
            else:
                put(fyp, f"{c}{r + 1}", "n/a", GREY, align="right")
        prev = c
    r += 2
put(fyp, f"A{r}", "% change is not meaningful for a balance that changes sign, so it is shown as n/a.", GREY, italic=True)
fyp.freeze_panes = "C5"

# =================================================================== VARIANCE 2025
title(var, "Variance analysis 2025: Out-Turn vs Revised Budget",
      "MCHF, 2025 prices. Variance and variance % are CERN's published figures (Out-Turn - Revised Budget). Flag: |variance %| > 5% AND "
      "|variance| >= 1 MCHF (Assumptions). F / U = my label for the effect on the budget balance (not a CERN classification). Source: APR 2025.")
for col, w in zip("ABCDEFGHIJ", [58, 12, 12, 12, 11, 11, 8, 8, 8, 120]):
    var.column_dimensions[col].width = w
header_row(var, 4, ["Line item", "Revised Budget 2025", "Out-Turn 2025", "Variance (MCHF, CERN)", "Variance % (CERN)",
                    "Budget usage %", "F / U", "Flag", "Page", "Comment (from the APR's own explanations)"])
var.sheet_properties.outlinePr.summaryBelow = False

COMMENTS = {(c.block, c.line_item): c.comment for c in csv("variance_2025_comments.csv").itertuples()}

VR = {}  # (block, line) -> row
# Lines where CERN's printed figure is used instead of the sum of its sub-lines, because the
# document says the sub-lines do not add up (APR p.40 footnote 2: -0.637 MCHF shift-work provision)
USE_PRINTED = {("Personnel", "Centralised personnel expenses")}
r = 5


def write_var_section(r, label, lines, refkey, sign, balance=False, fmt=NUM):
    """sign=+1: higher out-turn is favourable (revenues); -1: lower is favourable (expenses)."""
    section(var, r, label, 10)
    r += 1
    rows = {}
    for i, ln in enumerate(lines):
        rows[ln["line_item"]] = r + i
    for ln in lines:
        rr = rows[ln["line_item"]]
        name = ln["line_item"]
        kids = [l["line_item"] for l in lines if l["parent"] == name]
        lvl = int(ln["level"])
        put(var, f"A{rr}", name, indent=lvl, bold=bool(kids) or lvl == 0)
        for col, m in (("B", "Revised Budget"), ("C", "Out-Turn")):
            if kids and (refkey[-1], name) not in USE_PRINTED:
                put(var, f"{col}{rr}", "=" + "+".join(f"{col}{rows[k]}" for k in kids), BLACK, fmt, bold=True)
            else:
                put(var, f"{col}{rr}", "=" + REF[refkey + (name, m)], GREEN, fmt)
        pv = REF[refkey + (name, "Variance vs Revised (published)")]   # CERN's published variance; Out-Turn - Revised only where none is printed
        put(var, f"D{rr}", f"=IF(ISBLANK({pv}),C{rr}-B{rr},{pv})", GREEN, fmt, bold=bool(kids))
        if balance:
            put(var, f"E{rr}", "n/a", GREY, align="right")
            put(var, f"F{rr}", "n/a", GREY, align="right")
            put(var, f"H{rr}", False, GREY, align="center")
        else:
            pp = REF[refkey + (name, "Variance vs Revised % (published)")]
            put(var, f"E{rr}", f"=IF(ISBLANK({pp}),IF(B{rr}=0,\"\",D{rr}/ABS(B{rr})),{pp})", GREEN, PCT)
            put(var, f"F{rr}", f"=IF(B{rr}=0,\"\",C{rr}/B{rr})", BLACK, PCT)
            put(var, f"H{rr}", f"=IF(ISNUMBER(E{rr}),AND(ABS(E{rr})>{A['thr_pct']},ABS(D{rr})>={A['thr_abs']}),FALSE)",
                BLACK, align="center")
        good, bad = ('"F"', '"U"') if sign > 0 else ('"U"', '"F"')
        put(var, f"G{rr}", f"=IF(ROUND(D{rr},3)>0,{good},IF(ROUND(D{rr},3)<0,{bad},\"\"))", BLACK, align="center")
        put(var, f"J{rr}", COMMENTS.get((refkey[-1], name), ""), wrap=False)
        put(var, f"I{rr}", int(ln["source_page"]), BLUE, align="center")
        if lvl >= 2:
            var.row_dimensions[rr].outlineLevel = min(lvl - 1, 2)
        VR[(refkey[-1], name)] = rr
    return r + len(lines) + 1


r = write_var_section(r, "A. Revenues by source (APR Figure 2, p.24)", apr_lines["Revenues"], ("apr", "Revenues"), +1)
r = write_var_section(r, "B. Expenses by programme (APR Figure 3, p.27)", apr_lines["Expenses"], ("apr", "Expenses"), -1)

# C. balance, recalculated
section(var, r, "C. Budget balance (recalculated; APR Figure 3, p.27)", 10)
r += 1
bal_rows = {}
for name in ["Annual balance", "Recapitalisation Pension Fund", "Annual balance allocated to budget deficit",
             "Cumulative budget balance (31 Dec)"]:
    bal_rows[name] = r
    VR[("Balance", name)] = r
    put(var, f"A{r}", name, bold=name != "Recapitalisation Pension Fund")
    for col in "BC":
        if name == "Annual balance":
            f_ = f"={col}{VR[('Revenues', 'Revenues')]}-{col}{VR[('Expenses', 'Expenses')]}"
            put(var, f"{col}{r}", f_, BLACK, NUM, bold=True)
        elif name == "Recapitalisation Pension Fund":
            m = "Revised Budget" if col == "B" else "Out-Turn"
            put(var, f"{col}{r}", "=" + REF[("apr", "Balance", name, m)], GREEN, NUM)
        elif name.startswith("Annual balance allocated"):
            put(var, f"{col}{r}", f"={col}{bal_rows['Annual balance']}+{col}{bal_rows['Recapitalisation Pension Fund']}",
                BLACK, NUM, bold=True)
        else:
            put(var, f"{col}{r}", f"={REF['open_2024']}+{col}{bal_rows['Annual balance allocated to budget deficit']}",
                BLACK, NUM, bold=True)
    pv = REF[("apr", "Balance", name, "Variance vs Revised (published)")]
    put(var, f"D{r}", f"=IF(ISBLANK({pv}),C{r}-B{r},{pv})", GREEN, NUM, bold=True)
    put(var, f"E{r}", "n/a", GREY, align="right")
    put(var, f"F{r}", "n/a", GREY, align="right")
    put(var, f"G{r}", f"=IF(ROUND(D{r},3)>0,\"F\",IF(ROUND(D{r},3)<0,\"U\",\"\"))", BLACK, align="center")
    put(var, f"H{r}", "n/a", GREY, align="center")
    put(var, f"J{r}", COMMENTS.get(("Balance", name), ""))
    put(var, f"I{r}", 27, BLUE, align="center")
    r += 1
put(var, f"A{r}", "Cumulative balance = end-2024 deficit (-200.3, APR p.27) + allocated balance. % not meaningful for balances.",
    GREY, italic=True)
r += 2
r = write_var_section(r, "D. Materials expenses by nature (APR Figure 9, p.38; published in kCHF)",
                      nat_lines["Materials"], ("nat", "Materials"), -1, fmt=NUM)
r = write_var_section(r, "E. Personnel expenses by nature (APR Figure 11, p.40; published in kCHF)",
                      nat_lines["Personnel"], ("nat", "Personnel"), -1, fmt=NUM)
ENERGY = "Energy and water (memo: part of materials)"
r = write_var_section(r, "F. Memo: energy and water (APR Figure 13, p.43; already inside materials)",
                      nat_lines[ENERGY], ("nat", ENERGY), -1, fmt=NUM)
put(var, f"A{r}", "Note: in D and E the CERN sub-lines are in kCHF; one decimal is shown here. Centralised personnel "
                  "expenses out-turn differs from its sub-lines by -0.637 MCHF (APR p.40 footnote 2).", GREY, italic=True)
VAR_LAST = r
var.conditional_formatting.add(f"A5:J{VAR_LAST}", FormulaRule(formula=["$H5=TRUE"], fill=FLAG_FILL))
var.conditional_formatting.add(f"G5:G{VAR_LAST}", CellIsRule(operator="equal", formula=['"U"'], font=Font(name=F, color="C00000", bold=True)))
var.conditional_formatting.add(f"G5:G{VAR_LAST}", CellIsRule(operator="equal", formula=['"F"'], font=Font(name=F, color="00803C", bold=True)))
var.freeze_panes = "B5"

# =================================================================== COST DRIVERS
from openpyxl.chart import Series
FYS_NAME = "Five-Year Plan"
title(cdw, "Cost drivers: 2027 Draft Budget to 2031",
      "MCHF, constant 2026 prices (so changes are real, not inflation). Which expense lines explain the change in "
      "total expenses between the 2027 Draft Budget and 2031? Source: MTP Figure 2, p.32 (via Five-Year Plan).")
for col, w in zip("ABCDEFGHIJK", [62, 11, 11, 11, 11, 11, 12, 9, 3, 9, 90]):
    cdw.column_dimensions[col].width = w
CD_HDR = ["Expense line (MCHF)", "Draft 2027", "Plan 2031", "Change", "Change %", "Avg annual %",
          "Share of total change", "Rank"]
exp_lines = ordered_lines(exp)
leaves = [l for l in exp_lines if not has_children(exp_lines, l["line_item"])]
groups = [l for l in exp_lines if has_children(exp_lines, l["line_item"]) and 1 <= int(l["level"]) <= 2]
CD_NOTES = {
    "HL-LHC upgrade": "MTP Figure 6a (p.43): 127.2 in the Revised 2026 Budget, 0.1 in 2031. MTP p.16: the plan foresees "
                      "completion of HL-LHC and the major ATLAS/CMS upgrades by 2030.",
    "Future Circular Collider": "Line stops after 2027. MTP p.45: from 2028 the High-Energy Frontier line is a placeholder that "
                                "depends on the FCC-ee decision. Read FCC and High-energy frontier together (Future colliders "
                                "studies subtotal in table B).",
    "High-energy frontier": "Placeholder from 2028 that depends on the outcome of the FCC-ee decision (MTP p.45). It replaces "
                            "the FCC line, so its increase is not new spending on top of FCC.",
    "LHC detector upgrades (Phase 2) and R&D":"Includes the 16 MCHF contingency for the ATLAS/CMS Phase 2 upgrades over 2027-2030 (MTP p.16).",
    "Accelerator programme": "Includes the LS3 working allowance line, 10.0 a year in 2027-2030 (MTP p.36), which ends after 2030; see README data note 1.",
    "Energy, water, helium and nitrogen, insurance, postal, misc.": "Electricity cost in MTP Table f (p.22): 33.9 MCHF in 2027, 119.0 MCHF in 2031 "
                                                                    "(2027 prices). Energy lines are in 2027 prices.",
}

r = 4
section(cdw, r, "A. Totals", 8)
r += 1
header_row(cdw, r, CD_HDR[:6])
r += 1
CDT = {}
for lab, src in [("Revenues", summary_rows["Revenues"]), ("Expenses", summary_rows["Expenses"]),
                 ("Annual balance (revenues - expenses)", summary_rows["Annual balance (revenues - expenses)"])]:
    CDT[lab] = r
    put(cdw, f"A{r}", lab, bold=True)
    put(cdw, f"B{r}", "=" + link(FYS_NAME, f"D{src}"), GREEN, NUM)
    put(cdw, f"C{r}", "=" + link(FYS_NAME, f"H{src}"), GREEN, NUM)
    put(cdw, f"D{r}", f"=C{r}-B{r}", BLACK, NUM, bold=True)
    if lab.startswith("Annual"):
        put(cdw, f"E{r}", "n/a", GREY, align="right")
        put(cdw, f"F{r}", "n/a", GREY, align="right")
    else:
        put(cdw, f"E{r}", f"=IF(B{r}=0,\"\",D{r}/ABS(B{r}))", BLACK, PCT)
        put(cdw, f"F{r}", f"=IF(B{r}<=0,\"\",(C{r}/B{r})^(1/4)-1)", BLACK, PCT)
    r += 1
TOTAL_CHG = f"$D${CDT['Expenses']}"
r += 1

section(cdw, r, "B. Expenses by group (CERN subtotals, recalculated on the Five-Year Plan)", 8)
r += 1
header_row(cdw, r, CD_HDR[:7])
r += 1
for g in groups:
    put(cdw, f"A{r}", g["line_item"], indent=int(g["level"]) - 1, bold=int(g["level"]) == 1)
    put(cdw, f"B{r}", "=" + link(FYS_NAME, f"D{exp_rows[g['line_item']]}"), GREEN, NUM)
    put(cdw, f"C{r}", "=" + link(FYS_NAME, f"H{exp_rows[g['line_item']]}"), GREEN, NUM)
    put(cdw, f"D{r}", f"=C{r}-B{r}", BLACK, NUM)
    put(cdw, f"E{r}", f"=IF(B{r}=0,\"\",D{r}/ABS(B{r}))", BLACK, PCT)
    put(cdw, f"F{r}", f"=IF(OR(B{r}<=0,C{r}<=0),\"\",(C{r}/B{r})^(1/4)-1)", BLACK, PCT)
    put(cdw, f"G{r}", f"=IF({TOTAL_CHG}=0,\"\",D{r}/{TOTAL_CHG})", BLACK, PCT)
    r += 1
r += 1

section(cdw, r, "C. Expenses by lowest-level line, ranked by size of change (1 = largest change, up or down)", 11)
r += 1
header_row(cdw, r, CD_HDR + ["", "|Change|", "Note (cited)"])
r += 1
CD_FIRST = r
for l in leaves:
    put(cdw, f"A{r}", l["line_item"])
    put(cdw, f"B{r}", "=" + link(FYS_NAME, f"D{exp_rows[l['line_item']]}"), GREEN, NUM)
    put(cdw, f"C{r}", "=" + link(FYS_NAME, f"H{exp_rows[l['line_item']]}"), GREEN, NUM)
    put(cdw, f"D{r}", f"=C{r}-B{r}", BLACK, NUM)
    put(cdw, f"E{r}", f"=IF(B{r}=0,\"\",D{r}/ABS(B{r}))", BLACK, PCT)
    put(cdw, f"F{r}", f"=IF(OR(B{r}<=0,C{r}<=0),\"\",(C{r}/B{r})^(1/4)-1)", BLACK, PCT)
    put(cdw, f"G{r}", f"=IF({TOTAL_CHG}=0,\"\",D{r}/{TOTAL_CHG})", BLACK, PCT)
    put(cdw, f"J{r}", f"=ABS(D{r})", GREY, NUM)
    put(cdw, f"K{r}", CD_NOTES.get(l["line_item"], ""), GREY, italic=True)
    r += 1
CD_LAST = r - 1
for rr in range(CD_FIRST, CD_LAST + 1):
    put(cdw, f"H{rr}", f"=COUNTIF($J${CD_FIRST}:$J${CD_LAST},\">\"&J{rr})+1", BLACK, align="center")
put(cdw, f"A{r}", "Sum of lowest-level lines (must equal total expenses change)", bold=True)
for col in "BCD":
    put(cdw, f"{col}{r}", f"=SUM({col}{CD_FIRST}:{col}{CD_LAST})", BLACK, NUM, bold=True)
    cdw[f"{col}{r}"].border = TOP_BORDER
put(cdw, f"G{r}", f"=SUM(G{CD_FIRST}:G{CD_LAST})", BLACK, PCT, bold=True)
CD_SUM = r
r += 2
for txt in [
    "How to read: total expenses fall between 2027 and 2031, so a positive 'share of total change' means the line falls "
    "and helps the reduction; a negative share means the line grows against the trend.",
    "Avg annual % = (2031 / 2027)^(1/4) - 1, shown only when both years are positive. Rank uses |change| (helper column J).",
    "Ranking is mine; the figures are CERN's (MTP p.32). Lines are the lowest level CERN prints in Figure 2.",
]:
    put(cdw, f"A{r}", txt, GREY, italic=True)
    r += 1
cdw.conditional_formatting.add(f"A{CD_FIRST}:H{CD_LAST}", FormulaRule(formula=[f"$H{CD_FIRST}<=5"], fill=FLAG_FILL))
put(cdw, f"K{CD_FIRST - 2}", "Orange = top 5 by size of change", GREY, italic=True)
cdw.freeze_panes = "B4"

# =================================================================== PLAN EVOLUTION
title(evo, "Plan evolution: Final Budget 2026 (Dec 2025) vs Revised Budget 2026 (MTP, June 2026)",
      "MCHF, 2026 prices. Change = Revised - Final. Sources: FB26 p.10 (revenues) and p.14 (expenses, balance); "
      "MTP p.28 and p.32. CERN does not publish a line-by-line explanation of this revision.")
for col, w in zip("ABCDEFGH", [62, 13, 13, 11, 10, 18, 14, 90]):
    evo.column_dimensions[col].width = w
header_row(evo, 4, ["Line item (MCHF)", "Final Budget 2026 (FB26)", "Revised Budget 2026 (MTP)", "Change",
                    "Change %", "Line appears in", "Pages (FB26 / MTP)", "Comment (cited)"])
evo.sheet_properties.outlinePr.summaryBelow = False
EVO_COMMENTS = {
    "Future colliders studies": "Sub-lines were restructured between the documents (FB26: CLIC, Alternative collider option, FCC, "
                                "Muon colliders; MTP: FCC, LEP3/Linear/Muon Collider, High-energy frontier). Compare the subtotal. "
                                "MTP p.45: 2 MCHF added to the revised 2026 FCC budget for the public debate in the Host States.",
    "Future Circular Collider": "MTP p.45: an additional 2 MCHF allocated in the revised budget for 2026 (public debate in the Host States).",
    "Artificial Intelligence Initiative": "New line in the MTP; not in FB26 Figure 3.",
}


def union_lines(mtp_df, fb_df):
    m = ordered_lines(mtp_df)
    f = ordered_lines(fb_df)
    names_m = {l["line_item"] for l in m}
    names_f = {l["line_item"] for l in f}
    out = [dict(l, where="Both" if l["line_item"] in names_f else "MTP only") for l in m]
    for l in f:
        if l["line_item"] in names_m:
            continue
        idx = max(i for i, x in enumerate(out) if x["line_item"] == l["parent"] or x["parent"] == l["parent"])
        out.insert(idx + 1, dict(l, where="FB26 only"))
    return out


EVO = {}
r = 5
for sec, mdf, blk, fbp, mp in [("Revenues", rev, "mtp_rev", 10, 28), ("Expenses", exp, "mtp_exp", 14, 32)]:
    section(evo, r, f"{'A' if sec == 'Revenues' else 'B'}. {sec}", 8)
    r += 1
    lines = union_lines(mdf, fb[(fb.section == sec) & (fb.measure == "Final Budget")])
    rows_ = {l["line_item"]: r + i for i, l in enumerate(lines)}
    for l in lines:
        rr = rows_[l["line_item"]]
        name = l["line_item"]
        kids = [x["line_item"] for x in lines if x["parent"] == name]
        lvl = int(l["level"])
        put(evo, f"A{rr}", name, indent=lvl, bold=bool(kids))
        if kids:
            for col in "BC":
                put(evo, f"{col}{rr}", "=" + "+".join(f"{col}{rows_[k]}" for k in kids), BLACK, NUM, bold=True)
        else:
            if l["where"] != "MTP only":
                put(evo, f"B{rr}", "=" + REF[("fb", sec, name, "Final Budget")], GREEN, NUM)
            if l["where"] != "FB26 only":
                put(evo, f"C{rr}", "=" + REF[(blk, name, 2026)], GREEN, NUM)
        put(evo, f"D{rr}", f"=C{rr}-B{rr}", BLACK, NUM, bold=bool(kids))
        put(evo, f"E{rr}", f"=IF(B{rr}=0,\"\",D{rr}/ABS(B{rr}))", BLACK, PCT)
        put(evo, f"F{rr}", l["where"], GREY if l["where"] == "Both" else BLACK, align="center")
        put(evo, f"G{rr}", f"{fbp if l['where'] != 'MTP only' else '-'} / {mp if l['where'] != 'FB26 only' else '-'}",
            GREY, align="center")
        put(evo, f"H{rr}", EVO_COMMENTS.get(name, ""), GREY, italic=True)
        if lvl >= 2:
            evo.row_dimensions[rr].outlineLevel = min(lvl - 1, 2)
        EVO[(sec, name)] = rr
    r += len(lines) + 1

# balance and bridge
section(evo, r, "C. Annual balance 2026", 8)
r += 1
EVO_BAL = {}
for name in ["Annual balance", "Recapitalisation Pension Fund", "Annual balance allocated to budget deficit"]:
    EVO_BAL[name] = r
    put(evo, f"A{r}", name, bold=name != "Recapitalisation Pension Fund")
    if name == "Annual balance":
        for col in "BC":
            put(evo, f"{col}{r}", f"={col}{EVO[('Revenues', 'Revenues')]}-{col}{EVO[('Expenses', 'Expenses')]}", BLACK, NUM, bold=True)
    elif name == "Recapitalisation Pension Fund":
        put(evo, f"B{r}", "=" + REF[("fb", "Balance", name, "Final Budget")], GREEN, NUM)
        put(evo, f"C{r}", "=" + A[("pension", 2026)], GREEN, NUM)
    else:
        for col in "BC":
            put(evo, f"{col}{r}", f"={col}{EVO_BAL['Annual balance']}+{col}{EVO_BAL['Recapitalisation Pension Fund']}",
                BLACK, NUM, bold=True)
    put(evo, f"D{r}", f"=C{r}-B{r}", BLACK, NUM, bold=True)
    put(evo, f"G{r}", "18 / 36", GREY, align="center")
    r += 1
r += 1
section(evo, r, "D. Bridge: cumulative budget deficit at 31/12/2026, FB26 (-383.9) to MTP (-375.3)", 8)
r += 1
header_row(evo, r, ["Step", "MCHF", "", "", "", "", "Source", "Explanation"])
r += 1
BR = {}
bridge = [
    ("start", "Cumulative deficit end-2026, Final Budget 2026 (printed)", "=" + REF[("fb", "Balance", "Cumulative budget balance (31 Dec)", "Final Budget")],
     GREEN, "FB26 p.14", "Built on the 2025 probable deficit of -242.1 (FB26 p.14)."),
    ("open", "+ Better 2025 starting point: actual end-2025 deficit vs FB26 probable",
     f"={REF['open_2025']}-{REF[('fb', 'Balance', 'Cumulative budget balance (31 Dec)', 'Probable (FB26)')]}",
     GREEN, "MTP p.32 fn 3; FB26 p.14", "Actual -220.4 (Financial Statements 2025) vs probable -242.1. APR p.12: the 2025 out-turn was "
     "better than expected, mainly lower expenses on scientific projects and consolidation."),
    ("rev", "+ Revision of 2026 revenues", f"=D{EVO[('Revenues', 'Revenues')]}", BLACK, "Section A", "Revised 2026 minus Final 2026."),
    ("exp", "- Revision of 2026 expenses (higher expenses = negative)", f"=-D{EVO[('Expenses', 'Expenses')]}", BLACK, "Section B",
     "Revised 2026 minus Final 2026, sign reversed."),
    ("pen", "+ Change in Pension Fund recapitalisation", f"=D{EVO_BAL['Recapitalisation Pension Fund']}", BLACK, "Section C",
     "-60.0 in both documents."),
]
for key, lab, f_, colr, src, why in bridge:
    BR[key] = r
    put(evo, f"A{r}", lab, bold=key == "start")
    put(evo, f"B{r}", f_, colr, NUM, bold=key == "start")
    put(evo, f"G{r}", src, GREY, align="center")
    put(evo, f"H{r}", why, GREY, italic=True)
    r += 1
BR["end"] = r
put(evo, f"A{r}", "Result: cumulative deficit end-2026, Revised Budget (calculated)", bold=True)
put(evo, f"B{r}", f"=SUM(B{BR['start']}:B{r - 1})", BLACK, NUM, bold=True)
evo[f"B{r}"].border = TOP_BORDER
r += 1
BR["printed"] = r
put(evo, f"A{r}", "Cumulative deficit end-2026, Revised Budget (printed by CERN)")
put(evo, f"B{r}", "=" + REF[("mtp_bal", "Cumulative budget balance (31 Dec)", 2026)], GREEN, NUM)
put(evo, f"G{r}", "MTP p.32", GREY, align="center")
r += 1
put(evo, f"A{r}", "Difference (rounding)", GREY)
put(evo, f"B{r}", f"=B{BR['end']}-B{BR['printed']}", BLACK, NUM)
r += 2
put(evo, f"A{r}", "Note: FB26 'Final Budget 2026' and MTP 'Revised Budget 2026' are both in 2026 prices. Lines marked "
                  "'FB26 only' or 'MTP only' are blank in the other document and count as zero.", GREY, italic=True)
evo.freeze_panes = "B5"

# =================================================================== SENSITIVITY
title(sen, "Sensitivity: MY ILLUSTRATIVE SCENARIO - not a CERN figure or forecast",
      "Change the two yellow drivers on the Assumptions sheet (section C). The scenario is applied to 2027-2031 only; "
      "Rev. 2026 is unchanged. MCHF, 2026 prices (electricity in 2027 prices).")
for col, w in zip("ABCDEFGHI", [62, 11, 11, 11, 11, 11, 11, 11, 14]):
    sen.column_dimensions[col].width = w
sen.column_dimensions["J"].width = 70
SY = {2026: "C"} | {y: COL(4 + i) for i, y in enumerate(range(2027, 2032))}
r = 4
section(sen, r, "A. Scenario drivers (linked from Assumptions C - change them there)", 10)
r += 1
put(sen, f"A{r}", "Change in personnel costs, every plan year 2027-2031")
put(sen, f"C{r}", "=" + A["scn_pers"], GREEN, PCT, fill=KEY_FILL)
S_PERS = f"$C${r}"
r += 1
put(sen, f"A{r}", "Change in electricity cost, every plan year 2027-2031")
put(sen, f"C{r}", "=" + A["scn_energy"], GREEN, PCT, fill=KEY_FILL)
S_EN = f"$C${r}"
r += 2
section(sen, r, "B. Cost bases the drivers apply to", 10)
r += 1
header_row(sen, r, ["MCHF", "", "Rev. 2026", "2027", "2028", "2029", "2030", "2031", "Total 2027-2031", "Source"])
r += 1
SB = {}
sf, sl = REF["staff_range"]
SB["pers"] = r
put(sen, f"A{r}", "Personnel base (DERIVED: my sum of CERN staff lines + centralised personnel)")
for y, c in SY.items():
    ic = COL(5 + PLAN.index(y))
    put(sen, f"{c}{r}", f"=SUM(Inputs!${ic}${sf}:${ic}${sl})", GREEN, NUM)
put(sen, f"J{r}", "Inputs block H: MTP Figs 3-6a, p.36-43 (README data note 4)", GREY, italic=True)
r += 1
SB["elec"] = r
put(sen, f"A{r}", "Total electricity cost (CERN, MTP Table f)")
for y, c in SY.items():
    put(sen, f"{c}{r}", "=" + A[("elec", y)], GREEN, NUM)
put(sen, f"J{r}", "MTP p.22 Table f (2027 prices)", GREY, italic=True)
r += 1
for k in ("pers", "elec"):
    put(sen, f"I{SB[k]}", f"=SUM(D{SB[k]}:H{SB[k]})", BLACK, NUM)
r += 1
section(sen, r, "C. Effect on expenses and on the cumulative budget deficit", 10)
r += 1
header_row(sen, r, ["MCHF", "", "Rev. 2026", "2027", "2028", "2029", "2030", "2031", "Total 2027-2031", "Note"])
r += 1
SR = {}
rows_spec = [
    ("pi", "Extra personnel cost (base x driver)", lambda y, c: "=0" if y == 2026 else f"={c}{SB['pers']}*{S_PERS}"),
    ("ei", "Extra electricity cost (base x driver)", lambda y, c: "=0" if y == 2026 else f"={c}{SB['elec']}*{S_EN}"),
    ("ti", "Total extra expenses", lambda y, c: f"={c}{SR['pi']}+{c}{SR['ei']}"),
    ("ba", "Annual balance allocated to deficit: CERN plan", lambda y, c: "=" + link(FYS_NAME, f"{FY[y]}{summary_rows['Annual balance allocated to budget deficit']}")),
    ("sa", "Annual balance allocated to deficit: my scenario", lambda y, c: f"={c}{SR['ba']}-{c}{SR['ti']}"),
    ("bc", "Cumulative budget deficit: CERN plan", lambda y, c: "=" + link(FYS_NAME, f"{FY[y]}{CUM}")),
    ("sc", "Cumulative budget deficit: my scenario",
     lambda y, c: f"={c}{SR['bc']}" if y == 2026 else f"={COL(ord(c) - 65)}{SR['sc']}+{c}{SR['sa']}"),
    ("dc", "Scenario minus plan (negative = deeper deficit)", lambda y, c: f"={c}{SR['sc']}-{c}{SR['bc']}"),
]
for key, lab, fn in rows_spec:
    SR[key] = r
    bold = key in ("ti", "sc", "dc")
    put(sen, f"A{r}", lab, bold=bold)
    for y, c in SY.items():
        f_ = fn(y, c)
        put(sen, f"{c}{r}", f_, GREEN if "!" in f_ else BLACK, NUM, bold=bold)
    if key in ("pi", "ei", "ti", "ba", "sa"):
        put(sen, f"I{r}", f"=SUM(D{r}:H{r})", BLACK, NUM, bold=bold)
    r += 1
put(sen, f"J{SR['sc']}", "Starts from the plan's end-2026 deficit", GREY, italic=True)
r += 1
section(sen, r, "D. Key results", 10)
r += 1
header_row(sen, r, ["Result", "", "CERN plan", "My scenario", "Difference"])
r += 1
KR = {}
for key, lab, fb_, fs_ in [
    ("c31", "Cumulative deficit at end-2031", f"=H{SR['bc']}", f"=H{SR['sc']}"),
    ("pk", "Peak cumulative deficit 2026-2031 (most negative)", f"=MIN(C{SR['bc']}:H{SR['bc']})", f"=MIN(C{SR['sc']}:H{SR['sc']})"),
]:
    KR[key] = r
    put(sen, f"A{r}", lab, bold=True)
    put(sen, f"C{r}", fb_, BLACK, NUM, bold=True)
    put(sen, f"D{r}", fs_, BLACK, NUM, bold=True)
    put(sen, f"E{r}", f"=D{r}-C{r}", BLACK, NUM)
    r += 1
put(sen, f"A{r}", "Year of the peak")
YH = SR["pi"] - 1  # header row with the year labels
put(sen, f"C{r}", f"=INDEX($C${YH}:$H${YH},1,MATCH(C{KR['pk']},C{SR['bc']}:H{SR['bc']},0))", BLACK, align="right")
put(sen, f"D{r}", f"=INDEX($C${YH}:$H${YH},1,MATCH(D{KR['pk']},C{SR['sc']}:H{SR['sc']},0))", BLACK, align="right")
KR["pky"] = r
r += 2
section(sen, r, "E. Grid: cumulative deficit at end-2031 for combinations of the two drivers (my illustrative values)", 10)
r += 1
put(sen, f"A{r}", "Rows: personnel cost change. Columns: electricity cost change. Blue axis values can be edited.", GREY, italic=True)
r += 1
GRID_HDR = r
put(sen, f"B{r}", "Pers. \\ Elec.", GREY, align="center")
E_STEPS = [-0.20, -0.10, 0.0, 0.10, 0.20, 0.30]
P_STEPS = [-0.02, -0.01, 0.0, 0.01, 0.02, 0.03]
for j, e in enumerate(E_STEPS):
    put(sen, f"{COL(3 + j)}{r}", e, BLUE, PCT, bold=True, align="center")
r += 1
GRID_FIRST = r
for i, p_ in enumerate(P_STEPS):
    put(sen, f"B{r}", p_, BLUE, PCT, bold=True, align="center")
    for j in range(len(E_STEPS)):
        c = COL(3 + j)
        put(sen, f"{c}{r}", f"=$H${SR['bc']}-$B{r}*$I${SB['pers']}-{c}${GRID_HDR}*$I${SB['elec']}", BLACK, NUM)
    r += 1
GRID_LAST = r - 1
GRID_ZERO = f"{COL(3 + E_STEPS.index(0.0))}{GRID_FIRST + P_STEPS.index(0.0)}"
sen.conditional_formatting.add(f"C{GRID_FIRST}:H{GRID_LAST}",
                               ColorScaleRule(start_type="min", start_color="F8CBAD", end_type="max", end_color="C6EFCE"))
r += 1
for txt in [
    "Formula: end-2031 deficit = CERN plan - personnel % x personnel base 2027-2031 - electricity % x electricity cost 2027-2031.",
    "Simplifications (mine): one flat % for every year; no knock-on effects (e.g. no change to revenues, contributions or "
    "reprofiling); the personnel base is my derived sum, not a CERN total; Table f covers electricity only (not water, helium, nitrogen).",
    "The cell at 0% / 0% equals CERN's plan (checked on the Checks sheet).",
]:
    put(sen, f"A{r}", txt, GREY, italic=True)
    r += 1
sen.freeze_panes = "B4"
# =================================================================== DECISION SUPPORT (my analysis)
# Three sheets that go beyond CERN's tables. Everything is a live formula on CERN's figures;
# the yellow cells are my illustrative settings, not CERN figures.
hdr = wb.create_sheet("Headroom", wb.sheetnames.index("Charts"))
exe = wb.create_sheet("Execution", wb.sheetnames.index("Charts"))
rfc = wb.create_sheet("Reforecast", wb.sheetnames.index("Charts"))
HY = {y: COL(3 + i) for i, y in enumerate(YEARS)}          # C..M = 2026..2036
LASTC = HY[2036]
ENERGY_LINE = "Energy, water, helium and nitrogen, insurance, postal, misc."


def fy(y, row):
    """Link to a Five-Year Plan cell for year y."""
    return "=" + link(FYS_NAME, f"{FY[y]}{row}")


def year_header(ws, row, first="MCHF", years=YEARS, extra=()):
    header_row(ws, row, [first, ""] + [year_label_x(y) for y in years] + list(extra))


def year_label_x(y):
    return {2026: "Rev. 2026", 2027: "2027"}.get(y, f"{y}*" if y >= 2032 else str(y))


def widths(ws, first=62, n=11, w=10, note=None):
    ws.column_dimensions["A"].width = first
    ws.column_dimensions["B"].width = 4
    for i in range(n):
        ws.column_dimensions[COL(3 + i)].width = w
    if note:
        ws.column_dimensions[COL(3 + n)].width = note


# ------------------------------------------------------------------ HEADROOM
title(hdr, "Headroom: how much room does the zero-deficit target leave? (my analysis)",
      "MCHF, 2026 prices. Built on CERN's plan (Five-Year Plan sheet). * = outlook years, rounded to 1 MCHF by CERN. "
      "Yellow cells are my illustrative settings, not CERN figures.")
widths(hdr, note=70)
r = 4
section(hdr, r, "A. CERN plan (linked)", 14)
r += 1
year_header(hdr, r)
r += 1
H = {}
for key, lab, row in [("exp", "Expenses", summary_rows["Expenses"]), ("cum", "Cumulative budget deficit at 31 December", CUM)]:
    H[key] = r
    put(hdr, f"A{r}", lab, bold=key == "cum")
    for y in YEARS:
        put(hdr, f"{HY[y]}{r}", fy(y, row), GREEN, NUM, bold=key == "cum")
    r += 1
H["n"] = r
put(hdr, f"A{r}", "Years of change counted from 2027 (n)", GREY)
for y in YEARS:
    put(hdr, f"{HY[y]}{r}", f"={y}-2026", GREY, "0")
r += 1
put(hdr, f"A{r}", "Zero-deficit year in CERN's plan", bold=True)
put(hdr, f"C{r}", f'=IF(COUNTIF(C{H["cum"]}:{LASTC}{H["cum"]},"<0")>=11,"not by 2036",2026+COUNTIF(C{H["cum"]}:{LASTC}{H["cum"]},"<0"))',
    BLACK, "0", bold=True)
put(hdr, f"D{r}", "Counts the years still in deficit; valid because once repaid the deficit stays repaid in these paths. "
                  "CERN states 2034 (MTP p.16).", GREY, italic=True)
H["zero"] = r
r += 2

section(hdr, r, "B. Flat change in yearly spending (from 2027) that still reaches zero by a target year", 14)
r += 1
header_row(hdr, r, ["Target: zero deficit by end of", "", "Cum. deficit in plan", "Years (n)", "Allowed per year",
                    "% of avg expenses", "% of personnel"])
r += 1
put(hdr, f"N{r - 1}", "How to read", GREY, bold=True)
H["tgt_first"] = r
pers_avg = f"AVERAGE(Sensitivity!$D${SB['pers']}:$H${SB['pers']})"
for t in range(2031, 2037):
    c = HY[t]
    put(hdr, f"A{r}", t, BLUE, "0", align="left")
    put(hdr, f"C{r}", f"={c}{H['cum']}", BLACK, NUM)
    put(hdr, f"D{r}", f"={c}{H['n']}", BLACK, "0")
    put(hdr, f"E{r}", f"=C{r}/D{r}", BLACK, NUM, bold=True)
    put(hdr, f"F{r}", f"=E{r}/AVERAGE($D${H['exp']}:{c}{H['exp']})", BLACK, PCT)
    put(hdr, f"G{r}", f"=E{r}/{pers_avg}", BLACK, PCT)
    if t == 2034:
        for col in "ACDEFG":
            hdr[f"{col}{r}"].fill = KEY_FILL
    r += 1
H["tgt_last"] = r - 1
put(hdr, f"N{H['tgt_first']}", "Positive = room to spend more every year; negative = saving needed every year.", GREY, italic=True)
put(hdr, f"N{H['tgt_first'] + 1}", "% of personnel uses my derived personnel base, average 2027-2031 (Sensitivity).", GREY, italic=True)
put(hdr, f"N{H['tgt_first'] + 3}", "2034 = CERN's own target year (MTP p.16).", GREY, italic=True)
r += 1

section(hdr, r, "C. Try it: a flat extra amount every year from 2027 (negative = a saving)", 14)
r += 1
put(hdr, f"A{r}", "Extra spending per year from 2027 (my setting)")
put(hdr, f"C{r}", 10.0, BLUE, NUM, fill=KEY_FILL)
H["x"] = f"$C${r}"
r += 1
year_header(hdr, r)
r += 1
H["path"] = r
put(hdr, f"A{r}", "Cumulative deficit with the extra spending", bold=True)
for y in YEARS:
    put(hdr, f"{HY[y]}{r}", f"={HY[y]}{H['cum']}-{H['x']}*{HY[y]}{H['n']}", BLACK, NUM, bold=True)
r += 1
put(hdr, f"A{r}", "Difference from CERN's plan")
for y in YEARS:
    put(hdr, f"{HY[y]}{r}", f"={HY[y]}{H['path']}-{HY[y]}{H['cum']}", BLACK, NUM)
r += 1
put(hdr, f"A{r}", "Zero-deficit year with the extra spending", bold=True)
put(hdr, f"C{r}", f'=IF(COUNTIF(C{H["path"]}:{LASTC}{H["path"]},"<0")>=11,"not by 2036",2026+COUNTIF(C{H["path"]}:{LASTC}{H["path"]},"<0"))',
    BLACK, "0", bold=True, fill=KEY_FILL)
H["zero_x"] = r
r += 1
put(hdr, f"A{r}", "Peak deficit 2026-2031 with the extra spending")
put(hdr, f"C{r}", f"=MIN(C{H['path']}:H{H['path']})", BLACK, NUM)
r += 2

section(hdr, r, "D. Peak limit: saving needed to keep the peak deficit above a chosen floor", 14)
r += 1
put(hdr, f"A{r}", "Chosen floor for the peak deficit (my setting)")
put(hdr, f"C{r}", -550.0, BLUE, NUM, fill=KEY_FILL)
H["floor"] = f"$C${r}"
r += 1
put(hdr, f"A{r}", "Peak in CERN's plan (2026-2031)")
put(hdr, f"C{r}", f"=MIN(C{H['cum']}:H{H['cum']})", BLACK, NUM)
H["pk"] = f"C{r}"
r += 1
put(hdr, f"A{r}", "Year of the peak")
put(hdr, f"C{r}", f"=2025+MATCH({H['pk']},C{H['cum']}:H{H['cum']},0)", BLACK, "0")
H["pky"] = f"C{r}"
r += 1
put(hdr, f"A{r}", "Total saving needed by the peak year", bold=True)
put(hdr, f"C{r}", f"=MAX(0,{H['floor']}-{H['pk']})", BLACK, NUM, bold=True)
H["need"] = f"C{r}"
r += 1
put(hdr, f"A{r}", "Saving needed per year, 2027 to the peak year", bold=True)
put(hdr, f"C{r}", f"=IF({H['pky']}<=2026,0,{H['need']}/({H['pky']}-2026))", BLACK, NUM, bold=True, fill=KEY_FILL)
r += 2

section(hdr, r, "E. How much of the budget can flex? Cost structure 2026-2031", 14)
r += 1
header_row(hdr, r, ["MCHF", "", "Rev. 2026", "2027", "2028", "2029", "2030", "2031"])
r += 1
F_ = {}
SYC = {2026: "C"} | {y: COL(4 + i) for i, y in enumerate(range(2027, 2032))}
spec = [
    ("exp", "Total expenses", lambda y: fy(y, summary_rows["Expenses"]), True),
    ("pers", "Personnel (DERIVED: my sum of CERN staff lines, see Sensitivity)", lambda y: "=" + link("Sensitivity", f"{SYC[y]}{SB['pers']}"), False),
    ("en", "Energy, water, helium, nitrogen, insurance, postal, misc. (CERN line)", lambda y: fy(y, exp_rows[ENERGY_LINE]), False),
    ("oth", "Everything else (materials, projects, internal taxation)", lambda y: f"={SYC[y]}{F_['exp']}-{SYC[y]}{F_['pers']}-{SYC[y]}{F_['en']}", True),
]
for key, lab, fn, bold in spec:
    F_[key] = r
    put(hdr, f"A{r}", lab, bold=bold)
    for y in PLAN:
        f_ = fn(y)
        put(hdr, f"{SYC[y]}{r}", f_, GREEN if "!" in f_ else BLACK, NUM, bold=bold)
    r += 1
for key, lab in [("pers", "Personnel share of expenses"), ("en", "Energy line share of expenses"),
                 ("oth", "Everything else: share of expenses")]:
    put(hdr, f"A{r}", lab, bold=key == "oth")
    for y in PLAN:
        put(hdr, f"{SYC[y]}{r}", f"={SYC[y]}{F_[key]}/{SYC[y]}{F_['exp']}", BLACK, PCT, bold=key == "oth")
    F_[key + "%"] = r
    r += 1
put(hdr, f"A{r}", "Memo: Scientific projects line (CERN)")
for y in PLAN:
    put(hdr, f"{SYC[y]}{r}", fy(y, exp_rows["Scientific projects"]), GREEN, NUM)
r += 1
for txt in [
    "Reading: personnel and the energy line are hard to cut at short notice. As LS3 projects finish, they become a larger "
    "share of a smaller budget, so the part that can absorb a shock shrinks.",
    "The personnel base is my sum of CERN lines (README data note 4). The energy line includes insurance and postal charges; "
    "electricity alone is MTP Table f (Assumptions).",
]:
    put(hdr, f"A{r}", txt, GREY, italic=True)
    r += 1
hdr.freeze_panes = "C4"

# ------------------------------------------------------------------ EXECUTION
title(exe, "Execution: how much of the budget is actually spent, and what that means for the plan (my analysis)",
      "Part A-B: CERN figures (APR 2025, FB26, MTP). Part C: my slippage scenario on CERN's plan; yellow cells are my settings.")
widths(exe, n=9, w=12, note=60)
r = 4
section(exe, r, "A. Budget execution 2025 = Out-Turn / Revised Budget (APR p.27, p.38, p.40)", 12)
r += 1
header_row(exe, r, ["Expense group", "", "Revised 2025", "Out-Turn 2025", "Unspent", "Execution %"])
r += 1
EX = {}
for blk, name, ind in [("Expenses", "Expenses", 0), ("Expenses", "Running of scientific programmes and support", 1),
                       ("Expenses", "Scientific programmes", 2), ("Expenses", "Infrastructure and services", 2),
                       ("Expenses", "Scientific projects", 1), ("Expenses", "LHC upgrades", 2),
                       ("Expenses", "Future colliders studies", 2), ("Expenses", "Accelerator technologies and R&D", 2),
                       ("Expenses", "Scientific diversity projects", 2),
                       ("Materials", "Total materials", 0), ("Personnel", "Total personnel", 0)]:
    vr = VR[(blk, name)]
    EX[name] = r
    put(exe, f"A{r}", name if blk == "Expenses" else f"By nature: {name.lower()}", indent=ind, bold=ind == 0)
    put(exe, f"C{r}", "=" + link("Variance 2025", f"B{vr}"), GREEN, NUM)
    put(exe, f"D{r}", "=" + link("Variance 2025", f"C{vr}"), GREEN, NUM)
    put(exe, f"E{r}", "=-" + link("Variance 2025", f"D{vr}"), GREEN, NUM)   # CERN's published variance
    put(exe, f"F{r}", f"=D{r}/C{r}", BLACK, PCT, bold=True)
    r += 1
put(exe, f"A{r}", "Personnel is spent almost exactly as budgeted; the gap is in materials and above all in projects. "
                  "APR p.29: about 84 MCHF of materials was reprofiled to 2026 and later.", GREY, italic=True)
r += 2
section(exe, r, "B. How the expected end-2025 cumulative deficit moved as the year went on", 12)
r += 1
header_row(exe, r, ["Estimate of the end-2025 deficit", "", "MCHF", "Change", "Source"])
r += 1
first = r
for lab, ref, src in [
    ("Final Budget 2025", REF[("apr", "Balance", "Cumulative budget balance (31 Dec)", "Final Budget")], "APR p.27"),
    ("Revised Budget 2025", REF[("apr", "Balance", "Cumulative budget balance (31 Dec)", "Revised Budget")], "APR p.27"),
    ("2025 Probable (in the Final Budget 2026)", REF[("fb", "Balance", "Cumulative budget balance (31 Dec)", "Probable (FB26)")], "FB26 p.14"),
    ("Out-Turn (actual)", REF[("apr", "Balance", "Cumulative budget balance (31 Dec)", "Out-Turn")], "APR p.27"),
]:
    put(exe, f"A{r}", lab)
    put(exe, f"C{r}", "=" + ref, GREEN, NUM)
    if r > first:
        put(exe, f"D{r}", f"=C{r}-C{r - 1}", BLACK, NUM)
    put(exe, f"E{r}", src, GREY, italic=True)
    r += 1
put(exe, f"A{r}", "Total improvement from the first to the final estimate", bold=True)
put(exe, f"C{r}", f"=C{r - 1}-C{first}", BLACK, NUM, bold=True)
r += 1
put(exe, f"A{r}", "Each estimate was better than the one before: spending lands later than planned. Only one year of "
                  "actuals is used here, so this is evidence, not yet a trend.", GREY, italic=True)
r += 2

section(exe, r, "C. Slippage scenario on the plan: projects spend only part of their budget, the rest moves to next year", 12)
r += 1
put(exe, f"A{r}", "Execution rate of the Scientific projects line (default = 2025 actual, from A)")
put(exe, f"C{r}", f"=F{EX['Scientific projects']}", GREEN, PCT, fill=KEY_FILL)
EXR = f"$C${r}"
put(exe, f"D{r}", "Overwrite with your own % to test another rate", GREY, italic=True)
r += 1
put(exe, f"A{r}", "Share of the unspent amount that is still spent the next year (my setting)")
put(exe, f"C{r}", 1.0, BLUE, PCT, fill=KEY_FILL)
SHR = f"$C${r}"
put(exe, f"D{r}", "100% = pure delay (APR: reprofiled); below 100% = part becomes a real saving", GREY, italic=True)
r += 2
header_row(exe, r, ["MCHF", "", "Rev. 2026", "2027", "2028", "2029", "2030", "2031", "Total 2027-2031"])
r += 1
S = {}
spec = [
    ("plan", "Scientific projects: CERN plan", lambda y, c, p: fy(y, exp_rows["Scientific projects"])),
    ("due", "Due this year (plan + carried in from last year)", lambda y, c, p: f"={c}{S['plan']}+{p}{S['carry']}" if p != "C" else f"={c}{S['plan']}"),
    ("spend", "Spent (due x execution rate)", lambda y, c, p: f"={c}{S['due']}*{EXR}"),
    ("carry", "Carried to next year", lambda y, c, p: f"=({c}{S['due']}-{c}{S['spend']})*{SHR}"),
    ("save", "Real saving (not spent at all)", lambda y, c, p: f"={c}{S['due']}-{c}{S['spend']}-{c}{S['carry']}"),
    ("cum_p", "Cumulative deficit: CERN plan", lambda y, c, p: fy(y, CUM)),
    ("cum_r", "Cumulative deficit: with slippage", lambda y, c, p: f"={p}{S['cum_r']}+({c}{S['cum_p']}-{p}{S['cum_p']})+({c}{S['plan']}-{c}{S['spend']})"),
    ("dif", "Difference (positive = deficit looks smaller)", lambda y, c, p: f"={c}{S['cum_r']}-{c}{S['cum_p']}"),
]
for i, (key, *_) in enumerate(spec):
    S[key] = r + i
for key, lab, fn in spec:
    rr = S[key]
    bold = key in ("cum_r", "carry", "dif")
    put(exe, f"A{rr}", lab, bold=bold)
    if key == "cum_p":
        put(exe, f"C{rr}", fy(2026, CUM), GREEN, NUM)
    if key == "cum_r":
        put(exe, f"C{rr}", f"=C{S['cum_p']}", BLACK, NUM, bold=True)
    if key == "dif":
        put(exe, f"C{rr}", f"=C{S['cum_r']}-C{S['cum_p']}", BLACK, NUM)
    for y in range(2027, 2032):
        c, p = SYC[y], SYC[y - 1]
        f_ = fn(y, c, p)
        put(exe, f"{c}{rr}", f_, GREEN if "!" in f_ else BLACK, NUM, bold=bold)
    if key in ("plan", "spend", "save"):
        put(exe, f"I{rr}", f"=SUM(D{rr}:H{rr})", BLACK, NUM)
# 2027 'due' has nothing carried in from 2026 (scenario starts in 2027)
put(exe, f"D{S['due']}", f"=D{S['plan']}", BLACK, NUM)
r = S["dif"] + 2
section(exe, r, "D. Key results of the slippage scenario", 12)
r += 1
header_row(exe, r, ["Result", "", "CERN plan", "With slippage", "Difference"])
r += 1
SK = {}
for key, lab, a_, b_ in [
    ("pk", "Peak cumulative deficit 2026-2031", f"=MIN(C{S['cum_p']}:H{S['cum_p']})", f"=MIN(C{S['cum_r']}:H{S['cum_r']})"),
    ("e31", "Cumulative deficit at end-2031", f"=H{S['cum_p']}", f"=H{S['cum_r']}"),
]:
    SK[key] = r
    put(exe, f"A{r}", lab, bold=True)
    put(exe, f"C{r}", a_, BLACK, NUM, bold=True)
    put(exe, f"D{r}", b_, BLACK, NUM, bold=True)
    put(exe, f"E{r}", f"=D{r}-C{r}", BLACK, NUM)
    r += 1
put(exe, f"A{r}", "Project spending still owed after 2031 (carried forward)", bold=True)
put(exe, f"D{r}", f"=H{S['carry']}", BLACK, NUM, bold=True, fill=KEY_FILL)
SK["owed"] = r
r += 1
put(exe, f"A{r}", "Real savings 2027-2031")
put(exe, f"D{r}", f"=I{S['save']}", BLACK, NUM)
SK["save"] = r
r += 2
for txt in [
    "Reading: with 100% carried forward, every franc that makes the deficit look smaller at end-2031 is still owed after 2031 "
    "(the two cells above are equal). Slippage lowers and delays the peak; it does not reduce the cost.",
    "Simplifications (mine): one execution rate for every year; applied to the Scientific projects line only; "
    "revenues unchanged (some in-kind revenues also slip with projects, APR p.25).",
]:
    put(exe, f"A{r}", txt, GREY, italic=True)
    r += 1
exe.freeze_panes = "C4"

# ------------------------------------------------------------------ REFORECAST
title(rfc, "Reforecast: update the deficit path with new actuals or estimates (reusable)",
      "Type actual or estimated revenues and expenses in the yellow rows (leave blank to keep CERN's plan). "
      "Example: when the APR 2026 is published, enter the 2026 out-turn in column C. MCHF.")
widths(rfc, note=60)
r = 4
section(rfc, r, "A. CERN plan (linked)", 14)
r += 1
year_header(rfc, r)
r += 1
RF = {}
for key, lab, row in [("rp", "Revenues: plan", summary_rows["Revenues"]), ("ep", "Expenses: plan", summary_rows["Expenses"]),
                      ("cp", "Cumulative deficit: plan", CUM)]:
    RF[key] = r
    put(rfc, f"A{r}", lab, bold=key == "cp")
    for y in YEARS:
        put(rfc, f"{HY[y]}{r}", fy(y, row), GREEN, NUM, bold=key == "cp")
    r += 1
r += 1
section(rfc, r, "B. New information (yellow, blue = typed in; leave blank to use the plan)", 14)
r += 1
year_header(rfc, r)
r += 1
for key, lab in [("ra", "Revenues: actual or new estimate"), ("ea", "Expenses: actual or new estimate"),
                 ("mv", "Spending moved from this year to the next year")]:
    RF[key] = r
    put(rfc, f"A{r}", lab)
    for y in YEARS:
        put(rfc, f"{HY[y]}{r}", None, BLUE, NUM, fill=KEY_FILL)
    r += 1
put(rfc, f"A{r}", "Example: 2026 expenses come in 60 below plan and 50 of it is reprofiled -> type the 2026 out-turn in "
                  "'Expenses: actual' and 50 in 'moved' under 2026; the 2027 expenses rise by 50 automatically.",
    GREY, italic=True)
r += 2
section(rfc, r, "C. Reforecast", 14)
r += 1
year_header(rfc, r)
r += 1
RF["ru"] = r
put(rfc, f"A{r}", "Revenues used")
for y in YEARS:
    c = HY[y]
    put(rfc, f"{c}{r}", f"=IF(ISBLANK({c}{RF['ra']}),{c}{RF['rp']},{c}{RF['ra']})", BLACK, NUM)
r += 1
RF["eu"] = r
put(rfc, f"A{r}", "Expenses used (incl. spending moved in from the year before)")
for i, y in enumerate(YEARS):
    c = HY[y]
    moved_in = f"+N({HY[YEARS[i - 1]]}{RF['mv']})" if i else ""
    put(rfc, f"{c}{r}", f"=IF(ISBLANK({c}{RF['ea']}),{c}{RF['ep']},{c}{RF['ea']}){moved_in}", BLACK, NUM)
r += 1
RF["ch"] = r
put(rfc, f"A{r}", "Change to the annual balance vs plan")
for y in YEARS:
    c = HY[y]
    put(rfc, f"{c}{r}", f"=({c}{RF['ru']}-{c}{RF['rp']})-({c}{RF['eu']}-{c}{RF['ep']})", BLACK, NUM)
r += 1
RF["cr"] = r
put(rfc, f"A{r}", "Cumulative deficit: reforecast", bold=True)
for i, y in enumerate(YEARS):
    c = HY[y]
    put(rfc, f"{c}{r}", f"={c}{RF['cp']}+SUM($C${RF['ch']}:{c}{RF['ch']})", BLACK, NUM, bold=True)
r += 1
RF["df"] = r
put(rfc, f"A{r}", "Reforecast minus plan")
for y in YEARS:
    c = HY[y]
    put(rfc, f"{c}{r}", f"={c}{RF['cr']}-{c}{RF['cp']}", BLACK, NUM)
r += 2
section(rfc, r, "D. Key results", 14)
r += 1
header_row(rfc, r, ["Result", "", "Plan", "Reforecast", "Difference"])
r += 1
for lab, a_, b_ in [
    ("Peak cumulative deficit 2026-2031", f"=MIN(C{RF['cp']}:H{RF['cp']})", f"=MIN(C{RF['cr']}:H{RF['cr']})"),
    ("Cumulative deficit at end-2031", f"=H{RF['cp']}", f"=H{RF['cr']}"),
]:
    put(rfc, f"A{r}", lab, bold=True)
    put(rfc, f"C{r}", a_, BLACK, NUM, bold=True)
    put(rfc, f"D{r}", b_, BLACK, NUM, bold=True)
    put(rfc, f"E{r}", f"=D{r}-C{r}", BLACK, NUM)
    r += 1
put(rfc, f"A{r}", "Zero-deficit year", bold=True)
for col, row in (("C", RF["cp"]), ("D", RF["cr"])):
    put(rfc, f"{col}{r}", f'=IF(COUNTIF(C{row}:{LASTC}{row},"<0")>=11,"not by 2036",2026+COUNTIF(C{row}:{LASTC}{row},"<0"))',
        BLACK, "0", bold=True)
RF["zero"] = r
r += 2
for txt in [
    "How to reuse with a new Medium-Term Plan: re-run scripts/extract_core.py and build_model.py on the new PDFs; "
    "this sheet, Headroom and Execution rebuild from the new figures.",
    "Outlook years (2032-2036, *) are rounded to 1 MCHF by CERN. Prices as in the plan (constant 2026 prices).",
]:
    put(rfc, f"A{r}", txt, GREY, italic=True)
    r += 1
rfc.freeze_panes = "C4"

# ------------------------------------------------------------------ FUNDING (my analysis)
fnd = wb.create_sheet("Funding", wb.sheetnames.index("Headroom") + 1)
title(fnd, "Funding lever: protect the programme by raising contributions instead of cutting spending (my analysis)",
      "MCHF, constant 2026 prices. The plan's contribution lines already include yearly indexation; the % here is on top of it. "
      "Contribution levels are decided by the CERN Council, not by the Organization. Yellow cells are my settings.")
widths(fnd, note=60)
MS_LINE, AMS_LINE = "Member States' contributions", "Associate Member States' contributions"
r = 4
section(fnd, r, "A. CERN plan (linked)", 14)
r += 1
year_header(fnd, r)
r += 1
FD = {}
for key, lab, row in [("ms", "Member States' contributions", rev_rows[MS_LINE]),
                      ("ams", "Associate Member States' contributions", rev_rows[AMS_LINE]),
                      ("rev", "Total revenues", summary_rows["Revenues"]),
                      ("exp", "Total expenses", summary_rows["Expenses"]),
                      ("cum", "Cumulative budget deficit: CERN plan", CUM)]:
    FD[key] = r
    put(fnd, f"A{r}", lab, bold=key == "cum")
    for y in YEARS:
        put(fnd, f"{HY[y]}{r}", fy(y, row), GREEN, NUM, bold=key == "cum")
    r += 1
put(fnd, f"A{r}", "Member States' share of total revenues")
for y in YEARS:
    put(fnd, f"{HY[y]}{r}", f"={HY[y]}{FD['ms']}/{HY[y]}{FD['rev']}", BLACK, PCT)
FD["share"] = r
r += 2

section(fnd, r, "B. Try it: raise contributions from 2027 (my settings)", 14)
r += 1
put(fnd, f"A{r}", "Increase in Member States' contributions, every year from 2027")
put(fnd, f"C{r}", 0.02, BLUE, PCT2, fill=KEY_FILL)
FMS = f"$C${r}"
r += 1
put(fnd, f"A{r}", "Increase in Associate Member States' contributions, every year from 2027")
put(fnd, f"C{r}", 0.0, BLUE, PCT2, fill=KEY_FILL)
FAMS = f"$C${r}"
r += 2
year_header(fnd, r)
r += 1
FD["extra"] = r
put(fnd, f"A{r}", "Extra revenue", bold=True)
for y in YEARS:
    c = HY[y]
    put(fnd, f"{c}{r}", "=0" if y == 2026 else f"={c}{FD['ms']}*{FMS}+{c}{FD['ams']}*{FAMS}", BLACK, NUM, bold=True)
r += 1
FD["path"] = r
put(fnd, f"A{r}", "Cumulative budget deficit: with extra funding", bold=True)
for y in YEARS:
    c = HY[y]
    put(fnd, f"{c}{r}", f"={c}{FD['cum']}+SUM($C${FD['extra']}:{c}{FD['extra']})", BLACK, NUM, bold=True)
r += 1
put(fnd, f"A{r}", "Difference from CERN's plan")
for y in YEARS:
    put(fnd, f"{HY[y]}{r}", f"={HY[y]}{FD['path']}-{HY[y]}{FD['cum']}", BLACK, NUM)
r += 2
header_row(fnd, r, ["Result", "", "CERN plan", "With funding", "Difference"])
r += 1
for lab, a_, b_ in [
    ("Peak cumulative deficit 2026-2031", f"=MIN(C{FD['cum']}:H{FD['cum']})", f"=MIN(C{FD['path']}:H{FD['path']})"),
    ("Cumulative deficit at end-2031", f"=H{FD['cum']}", f"=H{FD['path']}"),
    ("Extra revenue per year (2027)", "=0", f"=D{FD['extra']}"),
]:
    put(fnd, f"A{r}", lab, bold=True)
    put(fnd, f"C{r}", a_, BLACK, NUM, bold=True)
    put(fnd, f"D{r}", b_, BLACK, NUM, bold=True)
    put(fnd, f"E{r}", f"=D{r}-C{r}", BLACK, NUM)
    r += 1
put(fnd, f"A{r}", "Zero-deficit year", bold=True)
for col, row in (("C", FD["cum"]), ("D", FD["path"])):
    put(fnd, f"{col}{r}", f'=IF(COUNTIF(C{row}:{LASTC}{row},"<0")>=11,"not by 2036",2026+COUNTIF(C{row}:{LASTC}{row},"<0"))',
        BLACK, "0", bold=True, fill=KEY_FILL if col == "D" else None)
FD["zero"] = r
r += 2

section(fnd, r, "C. Increase in Member States' contributions needed to clear the deficit by a target year", 14)
r += 1
header_row(fnd, r, ["Target: zero deficit by end of", "", "Cum. deficit in plan", "MS contributions 2027-target",
                    "Increase needed", "Extra per year (2027)", "Same effect as a yearly spending cut of", "% of avg expenses"])
r += 1
FD["req_first"] = r
for t in range(2031, 2037):
    c = HY[t]
    put(fnd, f"A{r}", t, BLUE, "0", align="left")
    put(fnd, f"C{r}", f"={c}{FD['cum']}", BLACK, NUM)
    put(fnd, f"D{r}", f"=SUM($D${FD['ms']}:{c}{FD['ms']})", BLACK, NUM)
    put(fnd, f"E{r}", f"=MAX(0,-C{r})/D{r}", BLACK, PCT2, bold=True)
    put(fnd, f"F{r}", f"=E{r}*$D${FD['ms']}", BLACK, NUM)
    put(fnd, f"G{r}", f"=MAX(0,-C{r})/({t}-2026)", BLACK, NUM)
    put(fnd, f"H{r}", f"=G{r}/AVERAGE($D${FD['exp']}:{c}{FD['exp']})", BLACK, PCT)
    if t == 2033:
        for col in "ACDEFGH":
            fnd[f"{col}{r}"].fill = KEY_FILL
    r += 1
FD["req_2033"] = FD["req_first"] + 2
r += 1
for txt in [
    "Reading: the same amount of money can come from either side. A contribution increase protects projects but is paid by "
    "Member States' governments; a spending cut is paid by the programme. 0% from 2034 on: the plan already reaches zero.",
    "Context: contributions follow a scale based on national income and are indexed each year under the 'corridor principle' "
    "(FB26 cover page); any change is a Council decision. New members also add revenue: Slovenia's special contribution on "
    "accession was 4.1 MCHF (APR p.25).",
    "Associate Members provide about 3% of revenues (MTP p.28), so they are a small lever on their own.",
]:
    put(fnd, f"A{r}", txt, GREY, italic=True)
    r += 1
fnd.freeze_panes = "C4"

# =================================================================== CHARTS
title(cha, "Charts", "All charts read live cells from the other sheets. MCHF.")
cha.column_dimensions["A"].width = 40
for c in "BCDEFG":
    cha.column_dimensions[c].width = 11


def style_chart(ch, ttl, ytitle):
    ch.title = ttl
    ch.y_axis.title = ytitle
    ch.roundedCorners = False
    ch.legend.position = "b"
    ch.legend.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.y_axis.majorGridlines = None
    ch.height, ch.width = 8.5, 17
    return ch


# 1. revenues vs expenses
c1 = style_chart(BarChart(), "Revenues vs expenses, 2026-2031 (MTP p.28, p.32)", "MCHF")
c1.type = "col"
for rr in (summary_rows["Revenues"], summary_rows["Expenses"]):
    sr_ = Series(Reference(fyp, min_col=3, max_col=8, min_row=rr), title=fyp[f"A{rr}"].value)
    c1.series.append(sr_)
c1.set_categories(Reference(fyp, min_col=3, max_col=8, min_row=HDR))
c1.y_axis.scaling.min = 1000
c1.series[0].graphicalProperties.solidFill = "1F3864"
c1.series[1].graphicalProperties.solidFill = "C00000"
cha.add_chart(c1, "A4")

# 2. cumulative deficit plan vs scenario
c2 = style_chart(LineChart(), "Cumulative budget deficit: CERN plan vs my scenario", "MCHF")
for rr in (SR["bc"], SR["sc"]):
    sr_ = Series(Reference(sen, min_col=3, max_col=8, min_row=rr), title=sen[f"A{rr}"].value.split(": ")[1])
    c2.series.append(sr_)
c2.set_categories(Reference(sen, min_col=3, max_col=8, min_row=SR["pi"] - 1))
c2.series[0].graphicalProperties.line.solidFill = "1F3864"
c2.series[0].graphicalProperties.line.width = 28000
c2.series[1].graphicalProperties.line.solidFill = "C00000"
c2.series[1].graphicalProperties.line.dashStyle = "dash"
cha.add_chart(c2, "J4")

# 3. 2025 variance by programme (helper table)
r = 24
section(cha, r, "Helper: 2025 expense variance by programme (links to Variance 2025, column D)", 3)
r += 1
header_row(cha, r, ["Programme (expenses)", "Variance 2025"])
r += 1
VH_FIRST = r
var_lines = [l["line_item"] for l in apr_lines["Expenses"] if int(l["level"]) == 3 or
             (int(l["level"]) == 2 and not has_children(apr_lines["Expenses"], l["line_item"]))]
for name in var_lines:
    put(cha, f"A{r}", name)
    put(cha, f"B{r}", "=" + link("Variance 2025", f"D{VR[('Expenses', name)]}"), GREEN, NUM)
    r += 1
VH_LAST = r - 1
c3 = style_chart(BarChart(), "Expenses 2025: Out-Turn minus Revised Budget (APR p.27)", "MCHF (negative = underspend)")
c3.type = "bar"
c3.add_data(Reference(cha, min_col=2, min_row=VH_FIRST - 1, max_row=VH_LAST), titles_from_data=True)
c3.set_categories(Reference(cha, min_col=1, min_row=VH_FIRST, max_row=VH_LAST))
c3.legend = None
c3.height = 11
c3.series[0].graphicalProperties.solidFill = "1F3864"
cha.add_chart(c3, "D24")

# 4. cost drivers
c4 = style_chart(BarChart(), "Change in expenses by line, 2027 Draft to 2031 (MTP p.32)", "MCHF")
c4.type = "bar"
c4.add_data(Reference(cdw, min_col=4, min_row=CD_FIRST - 1, max_row=CD_LAST), titles_from_data=True)
c4.set_categories(Reference(cdw, min_col=1, min_row=CD_FIRST, max_row=CD_LAST))
c4.legend = None
c4.height, c4.width = 14, 20
c4.series[0].graphicalProperties.solidFill = "2E75B6"
cha.add_chart(c4, f"A{VH_LAST + 4}")

# =================================================================== CHECKS
title(chk, "Checks: reconciliation to CERN's printed figures",
      "Each row compares a model figure with the figure CERN printed. Result TRUE = difference within tolerance. "
      "Status OPEN = an item I could not reconcile from the published tables alone (README data notes); CERN's figures are used unchanged.")
for col, w in zip("ABCDEFGHI", [5, 70, 12, 12, 11, 10, 9, 16, 60]):
    chk.column_dimensions[col].width = w
put(chk, "B4", "All checks OK (no status 'CHECK')", bold=True)
put(chk, "B5", "Number of checks / OK / OPEN or EXPLAINED / CHECK", GREY)
header_row(chk, 7, ["#", "Check", "Model", "CERN printed", "Difference", "Tolerance", "Result", "Status", "Source / note"])
r = 8
n = 0


def add_check(desc, model_f, ref_f, tol_f, note, open_point=False, status_text=None):
    global r, n
    n += 1
    put(chk, f"A{r}", n, GREY, align="center")
    put(chk, f"B{r}", desc)
    put(chk, f"C{r}", model_f, GREEN, NUM)
    put(chk, f"D{r}", ref_f, GREEN, NUM)
    put(chk, f"E{r}", f"=C{r}-D{r}", BLACK, NUM)
    put(chk, f"F{r}", tol_f, GREEN, NUM)
    put(chk, f"G{r}", f"=ABS(E{r})<=F{r}+0.0001", BLACK, align="center")
    status = f'"{status_text}"' if status_text else ('"OPEN (note 1)"' if open_point else '"CHECK"')
    put(chk, f"H{r}", f'=IF(G{r},"OK",{status})', BLACK, align="center")
    put(chk, f"I{r}", note, GREY, italic=True)
    r += 1


def chk_section(text):
    global r
    section(chk, r, text, 9)
    r += 1


FYS = "Five-Year Plan"
VS = "Variance 2025"
chk_section("1. Five-Year Plan: recalculated totals vs CERN's printed totals (MTP p.28, p.32)")
for lab, rows_, blk, top in [("Revenues", rev_rows, "mtp_rev", "Revenues"), ("Expenses", exp_rows, "mtp_exp", "Expenses")]:
    for y in YEARS:
        tol = A["tol_plan"] if y <= 2031 else A["tol_outlook"]
        add_check(f"{lab} {y}: sum of lowest-level lines = CERN total", "=" + link(FYS, f"{FY[y]}{rows_[top]}"),
                  "=" + REF[(blk, top, y)], "=" + tol, f"MTP p.{28 if lab == 'Revenues' else 32}")
for y in YEARS:
    tol = A["tol_plan"] if y <= 2031 else A["tol_outlook"]
    add_check(f"Annual balance {y}: model = CERN printed",
              "=" + link(FYS, f"{FY[y]}{summary_rows['Annual balance (revenues - expenses)']}"),
              "=" + REF[("mtp_bal", "Annual balance", y)], "=" + tol, "MTP p.32")
for y in YEARS:
    tol = A["tol_cum"] if y <= 2031 else A["tol_cum_outlook"]
    add_check(f"Cumulative deficit {y}: model = CERN printed", "=" + link(FYS, f"{FY[y]}{CUM}"),
              "=" + REF[("mtp_bal", "Cumulative budget balance (31 Dec)", y)], "=" + tol,
              "MTP p.32; rounding differences accumulate")
add_check("MTP opening deficit (31/12/2025) = APR 2025 out-turn cumulative deficit", "=" + REF["open_2025"],
          "=" + REF[("apr", "Balance", "Cumulative budget balance (31 Dec)", "Out-Turn")], "=0",
          "MTP p.32 footnote 3 vs APR p.27")

chk_section("2. Variance 2025: recalculated totals and variances vs CERN's printed figures (APR p.24, p.27)")
for sec, top in [("Revenues", "Revenues"), ("Expenses", "Expenses")]:
    for col, m in (("B", "Revised Budget"), ("C", "Out-Turn")):
        add_check(f"{sec} 2025 {m}: sum of lines = CERN total", "=" + link(VS, f"{col}{VR[(sec, top)]}"),
                  "=" + REF[("apr", sec, top, m)], "=" + A["tol_plan"], f"APR p.{24 if sec == 'Revenues' else 27}")
    add_check(f"{sec} 2025: model variance = CERN variance", "=" + link(VS, f"D{VR[(sec, top)]}"),
              "=" + REF[("apr", sec, top, "Variance vs Revised (published)")], "=" + A["tol_plan"], "APR")
for name in ["Annual balance", "Annual balance allocated to budget deficit", "Cumulative budget balance (31 Dec)"]:
    for col, m in (("B", "Revised Budget"), ("C", "Out-Turn")):
        add_check(f"{name} 2025 {m}: model = CERN printed", "=" + link(VS, f"{col}{VR[('Balance', name)]}"),
                  "=" + REF[("apr", "Balance", name, m)], "=" + A["tol_plan"], "APR p.27")

chk_section("3. Expenses by nature 2025 (APR p.38, p.40)")
for cat, top in [("Materials", "Total materials"), ("Personnel", "Total personnel")]:
    for col, m in (("B", "Revised Budget"), ("C", "Out-Turn")):
        add_check(f"{top} 2025 {m}: sum of lines = CERN total", "=" + link(VS, f"{col}{VR[(cat, top)]}"),
                  "=" + REF[("nat", cat, top, m)], "=0.01", f"APR p.{38 if cat == 'Materials' else 40}")
cpe = VR[("Personnel", "Centralised personnel expenses")]
kids = [l["line_item"] for l in nat_lines["Personnel"] if l["parent"] == "Centralised personnel expenses"]
for col, m in (("B", "Revised Budget"), ("C", "Out-Turn")):
    add_check(f"Centralised personnel expenses 2025 {m}: sum of sub-lines = CERN printed line",
              "=" + "+".join(link(VS, f"{col}{VR[('Personnel', k)]}") for k in kids), "=" + link(VS, f"{col}{cpe}"),
              "=0.01", "APR p.40 footnote 2: out-turn includes -0.637 MCHF shift-work provision; model uses CERN's line",
              status_text="EXPLAINED (fn 2)")
for col, m in (("B", "Revised Budget"), ("C", "Out-Turn")):
    add_check(f"Materials + personnel (by nature) = total expenses (by programme), {m}",
              f"={link(VS, f'{col}{VR[(chr(77) + 'aterials', 'Total materials')]}')}+{link(VS, f'{col}{VR[('Personnel', 'Total personnel')]}')}",
              "=" + REF[("apr", "Expenses", "Expenses", m)], "=" + A["tol_plan"], "APR p.38 + p.40 vs p.27")

chk_section("4. MTP Figure 3: Accelerator programme activity lines (open point, README data note 1)")
for y in PLAN:
    acts = ["LHC machine", "LS3 working allowance for Accelerators", "SPS complex", "PS complex", "Accelerator support"]
    add_check(f"Accelerator programme {y}: sum of the five activity lines (incl. LS3 working allowance line) = CERN total",
              "=" + "+".join(REF[("acc", a, y)] for a in acts), "=" + REF[("acc", "Accelerator programme", y)],
              "=" + A["tol_plan"], "MTP p.36: the programme total adds up")
    add_check(f"LHC machine {y}: Staff + Materials = LHC machine subtotal",
              "=" + REF[("acc_lhc", "Staff", y)] + "+" + REF[("acc_lhc", "Materials", y)], "=" + REF[("acc", "LHC machine", y)],
              "=" + A["tol_plan"], "MTP p.36; open in my reconciliation (README data note 1)",
              open_point=True)
    add_check(f"Accelerator programme {y}: Figure 3 total = Figure 2 line used in the plan",
              "=" + REF[("acc", "Accelerator programme", y)], "=" + REF[("mtp_exp", "Accelerator programme", y)],
              "=0.05", "MTP p.36 vs p.32")
add_check("LHC machine materials 2027: Figure 3 = Figure 11", "=" + REF[("acc_lhc", "Materials", 2027)],
          "=" + REF["fig11_lhc_mat_2027"], "=" + A["tol_plan"],
          "MTP p.36 (113.0) and p.57 (122,980 kCHF); open in my reconciliation", open_point=True)
chk_section("5. Plan Evolution, Cost Drivers and Sensitivity (FB26 p.10, p.14; MTP p.28, p.32)")
for sec in ("Revenues", "Expenses"):
    add_check(f"FB26 {sec} 2026: sum of lines = CERN printed total", "=" + link("Plan Evolution", f"B{EVO[(sec, sec)]}"),
              "=" + REF[("fb", sec, sec, "Final Budget")], "=" + A["tol_plan"], f"FB26 p.{10 if sec == 'Revenues' else 14}")
    add_check(f"MTP Revised 2026 {sec} on Plan Evolution = Five-Year Plan", "=" + link("Plan Evolution", f"C{EVO[(sec, sec)]}"),
              "=" + link(FYS, f"C{summary_rows[sec]}"), "=0.001", "Same source, two sheets")
for name in ("Annual balance", "Annual balance allocated to budget deficit"):
    add_check(f"FB26 {name} 2026: model = CERN printed", "=" + link("Plan Evolution", f"B{EVO_BAL[name]}"),
              "=" + REF[("fb", "Balance", name, "Final Budget")], "=" + A["tol_plan"], "FB26 p.14")
add_check("Bridge: FB26 end-2026 deficit + revisions = MTP printed end-2026 deficit",
          "=" + link("Plan Evolution", f"B{BR['end']}"), "=" + REF[("mtp_bal", "Cumulative budget balance (31 Dec)", 2026)],
          "=" + A["tol_cum"], "FB26 p.14 to MTP p.32")
add_check("Cost Drivers: sum of line changes 2027-2031 = change in total expenses",
          "=" + link("Cost Drivers", f"D{CD_SUM}"), "=" + link("Cost Drivers", f"D{CDT['Expenses']}"), "=0.001",
          "Internal consistency")
add_check("Sensitivity: grid at 0% / 0% = CERN plan end-2031 deficit",
          "=" + link("Sensitivity", GRID_ZERO), "=" + link(FYS, f"H{CUM}"), "=0.001", "Internal consistency")
chk_section("6. Decision-support sheets: Headroom, Execution, Funding (my analysis on CERN figures)")
add_check("Headroom: zero-deficit year in the model = year stated by CERN (2034)",
          "=" + link("Headroom", f"C{H['zero']}"), "=2034", "=0", "MTP p.16: 'reach a zero deficit in 2034'")
add_check("Execution: CERN's published unspent amount = Revised Budget - Out-Turn (sums of lines)",
          "=" + link("Execution", f"E{EX['Expenses']}"),
          "=" + link("Execution", f"C{EX['Expenses']}") + "-" + link("Execution", f"D{EX['Expenses']}"), "=" + A["tol_plan"],
          "APR p.27; differs only by rounding")
add_check("Slippage: plan minus actual project spend 2027-2031 = spending still owed + real savings",
          "=" + link("Execution", f"I{S['plan']}") + "-" + link("Execution", f"I{S['spend']}"),
          "=" + link("Execution", f"D{SK['owed']}") + "+" + link("Execution", f"D{SK['save']}"), "=0.001",
          "Money is conserved: nothing disappears in the scenario")
add_check("Slippage: change in end-2031 deficit = spending still owed + real savings",
          "=" + link("Execution", f"E{SK['e31']}"),
          "=" + link("Execution", f"D{SK['owed']}") + "+" + link("Execution", f"D{SK['save']}"), "=0.001",
          "Internal consistency")
add_check("Funding: the increase needed for 2033, applied, brings the end-2033 deficit to zero",
          "=" + link("Funding", f"C{FD['req_2033']}") + "+" + link("Funding", f"E{FD['req_2033']}") + "*" + link("Funding", f"D{FD['req_2033']}"),
          "=0", "=0.001", "Internal consistency")
LAST = r - 1
put(chk, "C4", f'=COUNTIF(H8:H{LAST},"CHECK")=0', BLACK, bold=True, align="center")
put(chk, "C5", f'=COUNT(A8:A{LAST})', BLACK, align="center")
put(chk, "D5", f'=COUNTIF(H8:H{LAST},"OK")', BLACK, align="center")
put(chk, "E5", f'=COUNTIF(H8:H{LAST},"OPEN*")+COUNTIF(H8:H{LAST},"EXPLAINED*")', BLACK, align="center")
put(chk, "F5", f'=COUNTIF(H8:H{LAST},"CHECK")', BLACK, align="center")
chk.conditional_formatting.add(f"H8:H{LAST}", CellIsRule(operator="equal", formula=['"CHECK"'],
                               fill=PatternFill("solid", fgColor="FFC7CE")))
chk.conditional_formatting.add(f"H8:H{LAST}", FormulaRule(formula=['OR(LEFT(H8,4)="OPEN",LEFT(H8,9)="EXPLAINED")'], fill=OPEN_FILL))
chk.conditional_formatting.add(f"H8:H{LAST}", CellIsRule(operator="equal", formula=['"OK"'],
                               fill=PatternFill("solid", fgColor="C6EFCE")))
chk.freeze_panes = "C8"

# =================================================================== COVER
cover.column_dimensions["A"].width = 3
cover.column_dimensions["B"].width = 30
cover.column_dimensions["C"].width = 110
put(cover, "B2", "CERN Budget Planning & Variance Analysis Model 2025-2031", bold=True, size=16)
put(cover, "B3", "Personal learning project built from CERN's published financial documents. "
                 "All amounts in MCHF (millions of Swiss francs).", GREY, italic=True)
rows = [
    ("Purpose", "Rebuild CERN's Medium-Term Plan 2027-2031 as a live FP&A model, analyse the 2025 budget out-turn against "
                "the Revised Budget, and reconcile every figure to the printed documents."),
    ("Checks status", "=IF(Checks!$C$4,\"All checks OK (\"&Checks!$E$5&\" OPEN or EXPLAINED items in my reconciliation, see Checks)\",\"Some checks need attention: see Checks sheet\")"),
    ("", ""),
    ("SOURCES", ""),
    ("MTP", "Medium-Term Plan for the period 2027-2031 and Draft Budget 2027 - CERN/SPC/1287/Rev.2, CERN/FC/7007/Rev.2, CERN/4002/Rev. (June 2026)"),
    ("FB26", "Final Budget 2026 - CERN/SPC/1275, CERN/FC/6963, CERN/3954 (December 2025)"),
    ("APR", "Annual Progress Report 2025 - CERN/SPC/1279/Rev, CERN/FC/6989/Rev, CERN/3980/Rev (June 2026)"),
    ("Page numbers", "Every page reference is the page number printed on the report page (as CERN cites it)."),
    ("", ""),
    ("SHEETS", ""),
    ("Inputs", "All figures typed in from the PDFs (blue), with page numbers. Nothing is calculated here."),
    ("Assumptions", "A: CERN drivers from the documents. B: model settings (flag thresholds, tolerances). C: my illustrative scenario drivers (not CERN's)."),
    ("Five-Year Plan", "Revenues, expenses, annual balance, Pension Fund, cumulative deficit 2026-2031 + outlook 2032-2036, year-on-year change. Detail rows grouped (+/- buttons)."),
    ("Variance 2025", "Out-Turn vs Revised Budget 2025 by programme and by nature, variance MCHF and %, flag (>5% and >=1 MCHF), comments citing the APR."),
    ("Checks", "Reconciliation of model figures to CERN's printed totals: TRUE/FALSE, with OPEN points explained in the README data notes."),
    ("Cost Drivers", "Which expense lines drive the change from the 2027 Draft Budget to 2031: change in MCHF and %, share of the total change, rank."),
    ("Plan Evolution", "Final Budget 2026 (Dec 2025) vs Revised Budget 2026 (MTP, June 2026) by line, and a bridge of the end-2026 cumulative deficit from -383.9 to -375.3."),
    ("Sensitivity", "MY illustrative scenario (not CERN's): change personnel and electricity costs on Assumptions C and see the effect on the cumulative deficit."),
    ("Charts", "Revenues vs expenses, cumulative deficit (plan vs my scenario), 2025 variances by programme, 2027-2031 cost drivers."),
    ("", ""),
    ("DECISION SUPPORT", "My analysis on CERN's figures (yellow cells are my settings):"),
    ("Headroom", "How much room the zero-deficit-by-2034 target leaves: allowed yearly change in spending for each target year, a try-it path, the saving needed to cap the peak, and how much of the budget can flex."),
    ("Execution", "2025 budget execution by programme and nature, how the end-2025 estimate moved, and a slippage scenario: what happens to the peak and to money still owed if projects keep under-spending."),
    ("Funding", "The alternative to cuts: raise Member State / Associate Member contributions and see the peak and zero-deficit year; the increase needed for each target year, next to the equivalent spending cut."),
    ("Reforecast", "Type new actuals or estimates (e.g. the 2026 out-turn) and the deficit path, peak and zero year update. Blank = CERN's plan."),
    ("", ""),
    ("COLOUR CODE", ""),
    ("Blue text", "Figure typed in from a CERN document, or a setting you may change"),
    ("Black text", "Formula calculated on this sheet"),
    ("Green text", "Formula linking to another sheet"),
    ("Yellow fill", "Key setting or scenario driver you can change (Assumptions B and C)"),
    ("Orange row fill", "Variance flagged: more than +/-5% and at least 1 MCHF (Variance 2025)"),
    ("", ""),
    ("IMPORTANT NOTES", ""),
    ("Prices", "Plan years are in constant 2026 prices (energy and water in 2027 prices). 2025 figures are in 2025 prices. Do not add the two."),
    ("Rounding", "Subtotals are recalculated from CERN's rounded lines, so they can differ from the printed totals by a few tenths; see Checks."),
    ("Open item", "MTP Figure 3 (p.36): in 2027-2030 the LHC machine Staff + Materials rows add up to 10.0 less than the LHC machine subtotal; Figure 11 (p.57) shows 2027 LHC machine materials 10.0 higher. I could not tell from the published tables alone how this relates to the LS3 working allowance, so it is recorded as open. CERN's figures are used unchanged (README data note 1)."),
    ("Derived figures", "The personnel base for the sensitivity is my sum of CERN's staff lines, not a CERN figure (README data note 4)."),
    ("Scenarios", "Anything on the Sensitivity sheet is my own illustrative scenario, not CERN's."),
]
rr = 5
for k, v in rows:
    put(cover, f"B{rr}", k, bold=k.isupper() or k in ("Purpose", "Checks status"))
    if k == "Blue text":
        put(cover, f"C{rr}", v, BLUE)
    elif k == "Green text":
        put(cover, f"C{rr}", v, GREEN)
    elif k == "Yellow fill":
        put(cover, f"C{rr}", v, fill=KEY_FILL)
    elif k == "Orange row fill":
        put(cover, f"C{rr}", v, fill=FLAG_FILL)
    elif k == "Checks status":
        put(cover, f"C{rr}", v, GREEN, bold=True)
    else:
        put(cover, f"C{rr}", v, wrap=True)
    rr += 1

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.calculation.fullCalcOnLoad = True
OUT.parent.mkdir(exist_ok=True)
wb.save(OUT)
print(f"saved {OUT.relative_to(ROOT)}  | checks rows: {n}")
