"""Recalculate model/CERN_Budget_Model.xlsx outside Excel and test the results.

LibreOffice is not installed, so the pure-Python 'formulas' engine computes every
formula. Then we check: no formula errors, key results match the CSVs extracted
from the PDFs, and the Checks sheet status.

Run:  .venv/bin/python scripts/verify_model.py
"""
from pathlib import Path
import shutil
import tempfile

import formulas
import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
MODEL = ROOT / "model" / "CERN_Budget_Model.xlsx"
DATA = ROOT / "data"

tmp = Path(tempfile.mkdtemp())
src = tmp / "model.xlsx"
shutil.copy(MODEL, src)
xl = formulas.ExcelModel().loads(str(src)).finish()
sol = xl.calculate()
xl.write(dirpath=str(tmp / "out"))
calc_file = next((tmp / "out").glob("*.xlsx")) if list((tmp / "out").glob("*.xlsx")) else next((tmp / "out").rglob("*.XLSX"))
wb = load_workbook(calc_file, data_only=True)
wbf = load_workbook(MODEL)  # formulas, to know which cells are formulas

ERR = ("#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!")
n_formulas, errors = 0, []
for ws in wbf.worksheets:
    wsv = wb[ws.title.upper()] if ws.title.upper() in wb.sheetnames else wb[ws.title]
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_formulas += 1
                v = wsv[c.coordinate].value
                if isinstance(v, str) and v.strip() in ERR:
                    errors.append(f"{ws.title}!{c.coordinate}: {v}  <- {c.value[:80]}")
print(f"formulas: {n_formulas}, errors: {len(errors)}")
for e in errors[:20]:
    print("  ", e)


def sheet(name):
    return wb[name.upper()] if name.upper() in wb.sheetnames else wb[name]


fyp, var, chk = sheet("Five-Year Plan"), sheet("Variance 2025"), sheet("Checks")
fyp_f = wbf["Five-Year Plan"]

# --- Five-Year Plan summary vs CERN printed
bal = pd.read_csv(DATA / "balance_plan.csv")
rev = pd.read_csv(DATA / "revenues_plan.csv")
exp = pd.read_csv(DATA / "expenses_plan.csv")
cols = {2026: "C", 2027: "D", 2028: "E", 2029: "F", 2030: "G", 2031: "H", 2032: "K", 2033: "L", 2034: "M", 2035: "N", 2036: "O"}
labels = {fyp_f[f"A{r}"].value: r for r in range(1, 25) if fyp_f[f"A{r}"].value}
print("\nFive-Year Plan (model vs CERN printed):")
rows = []
for lab, df, item in [("Revenues", rev, "Revenues"), ("Expenses", exp, "Expenses"),
                      ("Annual balance (revenues - expenses)", bal, "Annual balance"),
                      ("Annual balance allocated to budget deficit", bal, "Annual balance allocated to budget deficit"),
                      ("Cumulative budget deficit at 31 December", bal, "Cumulative budget balance (31 Dec)")]:
    r = labels[lab]
    for y, c in cols.items():
        m = fyp[f"{c}{r}"].value
        p = df[(df.line_item == item) & (df.year == y)].value.iloc[0]
        rows.append(dict(line=item, year=y, model=round(float(m), 2), cern=p, diff=round(float(m) - p, 2)))
t = pd.DataFrame(rows)
print(t.pivot(index="line", columns="year", values="diff").to_string())
print("Model cumulative deficit:", t[t.line.str.startswith("Cumulative")].set_index("year").model.to_dict())

# --- Checks sheet
st = [chk[f"H{r}"].value for r in range(8, chk.max_row + 1) if chk[f"A{r}"].value is not None]
print("\nChecks:", pd.Series(st).value_counts().to_dict(), "| all OK cell:", chk["C4"].value)
for r in range(8, chk.max_row + 1):
    if chk[f"H{r}"].value not in (None, "OK"):
        print(f"  {chk[f'B{r}'].value} | model {chk[f'C{r}'].value} vs {chk[f'D{r}'].value} -> {chk[f'H{r}'].value}")

# --- flagged variances
print("\nFlagged variance lines:")
for r in range(5, var.max_row + 1):
    if var[f"H{r}"].value is True:
        print(f"  {var[f'A{r}'].value[:55]:55s} rev {var[f'B{r}'].value:9.3f} out {var[f'C{r}'].value:9.3f} "
              f"var {var[f'D{r}'].value:8.3f} {var[f'E{r}'].value:7.1%} {var[f'G{r}'].value}")
print("\nCover status:", sheet("Cover")["C6"].value)

# --- Cost Drivers: lowest-level lines ranked
cd = sheet("Cost Drivers")
print("\nCost Drivers (2027 -> 2031), top by size of change:")
lines = []
for r in range(1, cd.max_row + 1):
    if isinstance(cd[f"H{r}"].value, (int, float)) and cd[f"B{r}"].value is not None:
        lines.append((cd[f"H{r}"].value, cd[f"A{r}"].value, cd[f"B{r}"].value, cd[f"C{r}"].value, cd[f"D{r}"].value, cd[f"G{r}"].value))
for rk, a, b, c, d, g in sorted(lines)[:8]:
    print(f"  {int(rk):2d}. {a[:50]:50s} {b:7.1f} -> {c:7.1f}  {d:+7.1f}  share {g:6.1%}")
for r in range(6, 9):
    if cd[f"A{r}"].value:
        print(f"  {cd[f'A{r}'].value}: {cd[f'B{r}'].value:.1f} -> {cd[f'C{r}'].value:.1f} ({cd[f'D{r}'].value:+.1f})")

# --- Plan Evolution: lines with a change, and the bridge
ev = sheet("Plan Evolution")
print("\nPlan Evolution (Final 2026 -> Revised 2026), lines with |change| >= 1:")
for r in range(5, ev.max_row + 1):
    d = ev[f"D{r}"].value
    if isinstance(d, (int, float)) and abs(d) >= 1 and ev[f"A{r}"].value:
        print(f"  {ev[f'A{r}'].value[:55]:55s} {ev[f'B{r}'].value or 0:8.1f} {ev[f'C{r}'].value or 0:8.1f} {d:+7.1f}  {ev[f'F{r}'].value or ''}")
print("Bridge:")
for r in range(5, ev.max_row + 1):
    a = ev[f"A{r}"].value
    if a and (a.startswith(("Cumulative deficit end-2026", "+ ", "- ", "Result", "Difference"))):
        print(f"  {a[:75]:75s} {ev[f'B{r}'].value:8.1f}")

# --- Sensitivity (drivers as saved)
se = sheet("Sensitivity")
print("\nSensitivity:")
for r in range(4, se.max_row + 1):
    a = se[f"A{r}"].value
    if a and (a.startswith(("Personnel base", "Total electricity", "Cumulative deficit at end", "Peak", "Year of"))):
        vals = [se[f"{c}{r}"].value for c in "CDEFGHI"]
        print(f"  {a[:60]:60s}", [round(v, 1) if isinstance(v, float) else v for v in vals])

# --- Decision support sheets (my analysis): print every labelled row with numbers
for name in ("Headroom", "Funding", "Execution", "Reforecast"):
    ws = sheet(name)
    print(f"\n{name}:")
    for r in range(4, ws.max_row + 1):
        a = ws[f"A{r}"].value
        vals = [ws.cell(row=r, column=c).value for c in range(3, 14)]
        if a is not None and any(isinstance(v, (int, float)) for v in vals):
            out = [round(v, 3) if isinstance(v, float) and abs(v) < 2 else (round(v, 1) if isinstance(v, float) else v)
                   for v in vals]
            while out and out[-1] is None:
                out.pop()
            print(f"  {str(a)[:58]:58s}", out)
shutil.rmtree(tmp)

