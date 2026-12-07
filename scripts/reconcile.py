"""Stage 2 checks: reconcile the extracted CSVs against the PDFs' own totals.

Run:  .venv/bin/python scripts/reconcile.py
Writes data/reconciliation_report.csv (one row per check, PASS/FAIL).

Checks
  A. Every extracted number appears, as printed, in the text of its source page.
  B. Sub-lines add up to their parent line (within rounding tolerance).
  C. MTP: 2026-2031 and 2026-2036 rows add up to the published row totals.
  D. Balance arithmetic: revenues - expenses = annual balance, etc.
  E. APR: published variance = out-turn - revised budget; % = variance / revised.
  F. Cross-table / cross-document links.
"""
from pathlib import Path
import re

import pandas as pd
import pdfplumber
import sys

sys.path.insert(0, str(Path(__file__).parent))
from pdf_table import locate  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
results = []


# Differences that the source documents themselves explain (checked by hand)
EXPLAINED = {
    "Centralised personnel expenses = sum of 2 sub-lines | {'measure': 'Out-Turn'}":
        "APR p.40 footnote 2: out-turn includes -637 kCHF change in shift-work provision, "
        "so it does not equal the sum of its sub-categories",
}


def check(group, name, expected, actual, tol, source, note=""):
    ok = expected is not None and actual is not None and abs(expected - actual) <= tol + 1e-9
    result = "PASS" if ok else "FAIL"
    if not ok and name in EXPLAINED:
        result, note = "EXPLAINED", EXPLAINED[name]
    results.append(dict(group=group, check=name, expected=round(expected, 3) if expected is not None else None,
                        actual=round(actual, 3) if actual is not None else None,
                        difference=round(actual - expected, 3) if expected is not None and actual is not None else None,
                        tolerance=round(tol, 3), result=result, source=source, note=note))


def load(name):
    return pd.read_csv(DATA / name)


rev = load("revenues_plan.csv")
exp = load("expenses_plan.csv")
bal = load("balance_plan.csv")
tot = load("mtp_published_row_totals.csv")
var = load("variance_2025_programme.csv")
nat = load("variance_2025_nature.csv")
fb = load("budget_2026_final.csv")

# ---------------------------------------------------------------- A. text presence
_page_cache = {}
# Rows printed with spaced-out characters in the PDF (e.g. "S e rv ic e c o n t ra c t s")
LETTER_SPACED = {"Service contracts", "Temporary labour", "Annual balance", "Recapitalisation Pension Fund",
                 "Annual balance allocated to budget deficit"}


def page_text(doc, page):
    key = (doc, page)
    if key not in _page_cache:
        with pdfplumber.open(locate(f"{doc}.pdf")) as pdf:
            t = pdf.pages[page - 1].extract_text(x_tolerance=3) or ""
        _page_cache[key] = re.sub(r"\s+", "", t)
    return _page_cache[key]


def as_printed(v, unit, precision):
    if unit == "kCHF" or precision == "1" or precision == 1:
        s = f"{v:.0f}"
    elif unit == "%":
        s = f"{v:.1f}" if abs(v - round(v, 1)) < 1e-9 else f"{v:.2f}"
    else:
        s = f"{v:.1f}"
    return s


for name, df in [("revenues_plan", rev), ("expenses_plan", exp), ("balance_plan", bal),
                 ("variance_2025_programme", var), ("variance_2025_nature", nat), ("budget_2026_final", fb)]:
    missing = []
    for _, r in df.iterrows():
        txt = page_text(r.source_document, int(r.source_page))
        s = as_printed(r.value_as_published, r.unit_as_published, r.get("precision", ""))
        if s not in txt and s.replace(".00", ".0") not in txt:
            missing.append(f"{r.line_item}/{r.year}/{r.measure}={s}")
    spaced = [m for m in missing if m.split("/")[0] in LETTER_SPACED]
    other = [m for m in missing if m not in spaced]
    results.append(dict(group="A. Value found on source page", check=name, expected=len(df) - len(spaced),
                        actual=len(df) - len(missing), difference=-len(other), tolerance=0,
                        result="PASS" if not other else "FAIL", source="all pages of this file",
                        note=("; ".join(other[:10]) or "") + (f" | {len(spaced)} values on letter-spaced rows "
                              "not searchable as text; verified by sum/balance checks B and D" if spaced else "")))

# ---------------------------------------------------------------- B. children sum to parent


def child_sums(df, group, keys, tol_per_line):
    vals = df[df.unit == "MCHF"]
    for k, g in vals.groupby(keys):
        for parent in g.parent.dropna().unique():
            if not parent:
                continue
            kids = g[g.parent == parent]
            par = g[g.line_item == parent]
            if par.empty:
                continue
            exp_v = float(par.value.iloc[0])
            act = float(kids.value.sum())
            tol = max(tol_per_line * (len(kids) + 1) / 2, tol_per_line)
            src = f"{par.source_document.iloc[0]} p.{int(par.printed_page.iloc[0])}"
            check(group, f"{parent} = sum of {len(kids)} sub-lines | {dict(zip(keys, k if isinstance(k, tuple) else (k,)))}",
                  exp_v, act, tol, src)


child_sums(rev[rev.year <= 2031], "B. Sub-lines = parent (MTP revenues)", ["year"], 0.1)
child_sums(rev[rev.year > 2031], "B. Sub-lines = parent (MTP revenues 2032+)", ["year"], 1.0)
child_sums(exp[exp.year <= 2031], "B. Sub-lines = parent (MTP expenses)", ["year"], 0.1)
child_sums(exp[exp.year > 2031], "B. Sub-lines = parent (MTP expenses 2032+)", ["year"], 1.0)
for sec in ["Revenues", "Expenses"]:
    d = var[(var.section == sec) & var.measure.isin(["Final Budget", "Revised Budget", "Out-Turn"])]
    child_sums(d, f"B. Sub-lines = parent (APR 2025 {sec.lower()})", ["measure"], 0.1)
    d = fb[(fb.section == sec) & fb.measure.isin(["Probable (FB26)", "Final Budget"])]
    child_sums(d, f"B. Sub-lines = parent (FB26 {sec.lower()})", ["measure"], 0.1)
for cat in nat.category.unique():
    d = nat[(nat.category == cat) & nat.measure.isin(["Final Budget", "Revised Budget", "Out-Turn"])]
    unit_tol = 0.01 if d.unit_as_published.iloc[0] == "kCHF" else 0.1  # 10 kCHF = 0.01 MCHF
    child_sums(d, f"B. Sub-lines = parent (APR 2025 {cat.split(' (')[0].lower()})", ["measure"], unit_tol)

# ---------------------------------------------------------------- C. MTP published row totals
for _, t in tot.iterrows():
    df = rev if "revenues" in t.source_table.lower() else exp
    yrs = range(2026, 2032) if t.column == "Total 2026-2031" else range(2026, 2037)
    s = df[(df.line_item == t.line_item) & (df.year.isin(yrs))].value.sum()
    tol = 1.0 if t.column == "Total 2026-2031" else 3.0
    check("C. MTP row total", f"{t.line_item} | {t.column}", t.published_value, s, tol,
          f"MTP p.{int(t.printed_page)}", "totals rounded to 1 MCHF; 2032+ years also rounded to 1 MCHF")

# ---------------------------------------------------------------- D. balance arithmetic


def v(df, item, **kw):
    q = df[df.line_item == item]
    for k, val in kw.items():
        q = q[q[k] == val]
    return float(q.value.iloc[0]) if len(q) else None


for y in range(2026, 2037):
    tol = 0.1 if y <= 2031 else 1.5
    R, E = v(rev, "Revenues", year=y), v(exp, "Expenses", year=y)
    AB = v(bal, "Annual balance", year=y)
    PF = v(bal, "Recapitalisation Pension Fund", year=y)
    AL = v(bal, "Annual balance allocated to budget deficit", year=y)
    C, Cp = v(bal, "Cumulative budget balance (31 Dec)", year=y), v(bal, "Cumulative budget balance (31 Dec)", year=y - 1)
    check("D. Balance (MTP)", f"{y}: revenues - expenses = annual balance", AB, R - E, tol, "MTP p.28, p.32")
    check("D. Balance (MTP)", f"{y}: annual balance + pension recapitalisation = allocated to deficit", AL, AB + PF, tol, "MTP p.32")
    check("D. Balance (MTP)", f"{y}: previous cumulative + allocated = cumulative", C, Cp + AL, tol, "MTP p.32")

for m in ["Final Budget", "Revised Budget", "Out-Turn"]:
    R = v(var, "Revenues", measure=m); E = v(var, "Expenses", measure=m)
    AB = v(var, "Annual balance", measure=m); PF = v(var, "Recapitalisation Pension Fund", measure=m)
    AL = v(var, "Annual balance allocated to budget deficit", measure=m)
    C = v(var, "Cumulative budget balance (31 Dec)", measure=m)
    check("D. Balance (APR 2025)", f"{m}: revenues - expenses = annual balance", AB, R - E, 0.1, "APR p.24, p.27")
    check("D. Balance (APR 2025)", f"{m}: annual balance + pension = allocated", AL, AB + PF, 0.1, "APR p.27")
    check("D. Balance (APR 2025)", f"{m}: -200.3 (end-2024) + allocated = cumulative", C, -200.3 + AL, 0.1, "APR p.27")

for m, yr in [("Probable (FB26)", 2025), ("Final Budget", 2026)]:
    R = v(fb, "Revenues", measure=m); E = v(fb, "Expenses", measure=m)
    AB = v(fb, "Annual balance", measure=m); PF = v(fb, "Recapitalisation Pension Fund", measure=m)
    AL = v(fb, "Annual balance allocated to budget deficit", measure=m)
    check("D. Balance (FB26)", f"{m}: revenues - expenses = annual balance", AB, R - E, 0.1, "FB26 p.10, p.14")
    check("D. Balance (FB26)", f"{m}: annual balance + pension = allocated", AL, AB + PF, 0.1, "FB26 p.14")
C25 = v(fb, "Cumulative budget balance (31 Dec)", measure="Probable (FB26)")
C26 = v(fb, "Cumulative budget balance (31 Dec)", measure="Final Budget")
check("D. Balance (FB26)", "-200.3 (end-2024) + 2025 allocated = end-2025 cumulative", C25,
      -200.3 + v(fb, "Annual balance allocated to budget deficit", measure="Probable (FB26)"), 0.1, "FB26 p.14")
check("D. Balance (FB26)", "end-2025 cumulative + 2026 allocated = end-2026 cumulative", C26,
      C25 + v(fb, "Annual balance allocated to budget deficit", measure="Final Budget"), 0.1, "FB26 p.14")

# ---------------------------------------------------------------- E. APR published variances
for df, label in [(var, "programme"), (nat, "nature")]:
    keys = ["line_item", "printed_page"] + (["section"] if "section" in df else ["category"])
    for k, g in df.groupby(keys):
        rv = g[g.measure == "Revised Budget"].value
        ot = g[g.measure == "Out-Turn"].value
        pv = g[g.measure == "Variance vs Revised (published)"].value
        pp = g[g.measure == "Variance vs Revised % (published)"].value
        r_ = float(rv.iloc[0]) if len(rv) else 0.0
        o_ = float(ot.iloc[0]) if len(ot) else 0.0
        unit = g.unit_as_published.iloc[0]
        tol = 0.0015 if unit == "kCHF" else 0.15  # kCHF tables: 1.5 kCHF in MCHF
        if len(pv):
            check(f"E. APR variance ({label})", f"{k[0]} (p.{k[1]}): out-turn - revised = published variance",
                  float(pv.iloc[0]), o_ - r_, tol, f"APR p.{k[1]}")
        if len(pp) and r_:
            check(f"E. APR variance % ({label})", f"{k[0]} (p.{k[1]}): variance / revised = published %",
                  float(pp.iloc[0]), (o_ - r_) / r_ * 100,
                  (0.1 if unit == "MCHF" else 0.001) / abs(r_) * 100 + 0.1, f"APR p.{k[1]}",
                  "CERN computes % on unrounded figures; tolerance = rounding of the variance / revised budget")

# ---------------------------------------------------------------- F. cross-table links
for m in ["Final Budget", "Revised Budget", "Out-Turn"]:
    tm = v(nat, "Total materials", measure=m)
    tp = v(nat, "Total personnel", measure=m)
    check("F. Cross-table", f"APR {m}: total materials + total personnel (by nature) = total expenses (by programme)",
          v(var, "Expenses", measure=m), tm + tp, 0.1, "APR p.38 + p.40 vs p.27")
check("F. Cross-document", "MTP opening cumulative deficit (end-2025) = APR 2025 out-turn cumulative",
      v(var, "Cumulative budget balance (31 Dec)", measure="Out-Turn"),
      v(bal, "Cumulative budget balance (31 Dec)", year=2025), 0.0, "MTP p.32 vs APR p.27")
check("F. Cross-document", "MTP revenues 2026 (Revised) - FB26 revenues 2026 (Final): restatement, info only",
      v(fb, "Revenues", measure="Final Budget"), v(rev, "Revenues", year=2026), 1e9, "MTP p.28 vs FB26 p.10",
      "Not expected to match: MTP shows the June 2026 Revised Budget")

report = pd.DataFrame(results)
report.to_csv(DATA / "reconciliation_report.csv", index=False)
summary = report.groupby("group").result.value_counts().unstack(fill_value=0)
print(summary.to_string())
fails = report[report.result == "FAIL"]
print(f"\nTOTAL: {len(report)} checks, {len(fails)} FAIL")
if len(fails):
    pd.set_option("display.width", 250, "display.max_colwidth", 120)
    print(fails[["group", "check", "expected", "actual", "difference", "tolerance", "note"]].to_string())
