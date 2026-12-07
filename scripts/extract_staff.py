"""Stage 2b: MTP staff / materials split by activity (Figures 3, 4, 5, 6a).

Purpose: base for the personnel sensitivity (the MTP publishes no personnel total, so it is derived from staff lines).
The MTP does NOT publish a personnel total for 2027-2031; any total built from
this file is a DERIVED figure (my sum of CERN's lines), not a CERN figure.

Run:  .venv/bin/python scripts/extract_staff.py
Writes data/mtp_activity_staff_materials.csv and prints reconciliation + coverage.
"""
from pathlib import Path
import sys

import pandas as pd

sys.path.insert(0, str(Path(__file__).parent))
from pdf_table import read_table, norm, to_number  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
MTP = "Medium-Term Plan 2027–2031 and Draft Budget 2027.pdf"
YEARS = [2026, 2027, 2028, 2029, 2030, 2031]

FIGURES = [
    # (pdf page, figure title, programme total line, column right edges)
    (40, "Figure 3: Accelerator programme", "Accelerator programme", [374, 431, 488, 545, 602, 659, 718]),
    (42, "Figure 4: Experiments and research programme", "Experiments and research programme", [373, 429, 485, 542, 598, 654, 713]),
    (44, "Figure 5: Infrastructure and services", "Infrastructure and services", [374, 430, 486, 543, 599, 655, 714]),
    (47, "Figure 6a: Scientific projects", "Scientific projects", [375, 431, 487, 544, 600, 656, 715]),
]

# Leaf lines that CERN does not split into Staff / Materials
UNSPLIT = {
    "LS3 working allowance for Accelerators": "LS3 working allowance (own activity line, not split)",
    "LS3 contingency for Experiments": "LS3 contingency (separate line, not split)",
    "Centralised personnel expenses": "Centralised: personnel",
    "Internal taxation": "Centralised: personnel",
    "Personnel internal mobility": "Centralised: personnel",
    "Personnel paid from third-party accounts": "Centralised: personnel",
    "Energy and water": "Centralised: materials",
    "Helium": "Centralised: materials",
    "Nitrogen": "Centralised: materials",
    "Insurance, postal charges, miscellaneous": "Centralised: materials",
    "Interest, bank and financial expenses": "Centralised: materials",
    "In-kind": "Centralised: materials",
}


# Sub-lines printed at activity level that belong to another activity. None: in MTP Figure 3 (p.36)
# the LS3 working allowance is its own bold activity line, and the programme total adds up with it
# counted as a separate activity (2027: 185.5 + 10.0 + 77.7 + 66.2 + 63.2 = 402.6).
PART_OF = {}

# Personnel sensitivity base (decision 2026-12-03): Staff rows + centralised personnel
# expenses + personnel internal mobility. Internal taxation and personnel paid from
# third-party accounts are excluded: each is offset by an equal revenue line.
PERSONNEL_BASE_LINES = {"Centralised personnel expenses", "Personnel internal mobility"}

# Points that do not reconcile in CERN's printed tables (checked against the rendered page)
OPEN = {
    "LHC machine 20": "MTP p.36 (Figure 3): in 2027-2030 the LHC machine Staff + Materials rows add up to 10.0 less "
        "than the LHC machine subtotal (2027: 62.5 + 113.0 = 175.5; subtotal 185.5). MTP p.57 (Figure 11) shows 2027 LHC "
        "machine materials of 122,980 kCHF (Figure 3: 113.0). Open in my reconciliation: I could not tell from the "
        "published tables alone how this relates to the LS3 working allowance (README data note 1).",
}
EXPLAINED = {
    "High-energy frontier /": "MTP p.43: the printed 'Total 2026-2031' of High-energy frontier (151.9 / 110.1 / 41.8) "
                              "includes the LEP3, Linear Collider, Muon Collider line (12.7 / 4.3 / 8.4); "
                              "the yearly figures add up to 139.2 / 105.8 / 33.4.",
}


def parse_figure(page, title, total_name, edges):
    rows = read_table(MTP, page, edges, label_x=(0, 340), y_range=(110, 720))
    # keep the rows from the programme total line down to the "% of total revenues" line
    start = next(i for i, r in enumerate(rows) if norm(r["label"]).startswith(norm(total_name)))
    rows = rows[start:]
    end = next((i for i, r in enumerate(rows) if r["label"].startswith("%")), len(rows))
    rows = rows[:end]

    recs, current = [], None
    for i, r in enumerate(rows):
        lab = r["label"]
        kind = lab if lab in ("Staff", "Materials") else None
        if kind is None:
            nxt = rows[i + 1]["label"] if i + 1 < len(rows) else ""
            if i == 0:
                role = "Programme total"
            elif nxt in ("Staff", "Materials"):
                role = "Activity (split)"
            elif lab in UNSPLIT:
                role = UNSPLIT[lab]
            else:
                role = "Group subtotal"
            if lab not in PART_OF:
                current = lab
            row_type, activity = "Total", lab
        else:
            role, row_type, activity = "Split line", kind, current
        for ci, val in r["values"].items():
            col = "Total 2026-2031" if ci == 6 else YEARS[ci]
            recs.append({
                "programme": total_name, "activity": activity, "part_of": PART_OF.get(activity, ""),
                "row_type": row_type, "role": role,
                "in_personnel_base": row_type == "Staff" or activity in PERSONNEL_BASE_LINES and row_type == "Total",
                "year": col, "value": to_number(val), "unit": "MCHF",
                "price_basis": "2026 prices", "source_document": MTP.replace(".pdf", ""),
                "source_page": page, "printed_page": page - 4 if page > 4 else None, "source_table": title,
            })
    return recs


def main():
    recs = []
    for f in FIGURES:
        recs += parse_figure(*f)
    df = pd.DataFrame(recs)
    df["note"] = ""
    df.to_csv(DATA / "mtp_activity_staff_materials.csv", index=False)
    print(f"mtp_activity_staff_materials.csv  {len(df)} rows\n")

    y = df[df.year.isin(YEARS)].copy()
    y["year"] = y.year.astype(int)
    checks = []

    def chk(name, exp, act, tol):
        ok = abs(act - exp) <= tol + 1e-9
        note = ""
        if not ok:
            for status, table in (("EXPLAINED", EXPLAINED), ("OPEN", OPEN)):
                for key, why in table.items():
                    if key in name:
                        ok, note = status, why
        checks.append(dict(check=name, expected=round(exp, 2), actual=round(act, 2), diff=round(act - exp, 2),
                           result=ok if isinstance(ok, str) else ("PASS" if ok else "FAIL"), note=note))

    # 1. Staff + Materials (+ sub-lines that are part of it) = activity total
    for (prog, act, yr), g in y[y.role.isin(["Activity (split)", "Split line"])].groupby(["programme", "activity", "year"]):
        tot = g[g.row_type == "Total"].value.sum()
        parts = g[g.row_type.isin(["Staff", "Materials"])].value.sum()
        sub = y[(y.part_of == act) & (y.year == yr) & (y.row_type == "Total")].value.sum()
        label = "staff + materials" + (" + allowance" if (y.part_of == act).any() else "")
        chk(f"{act} {yr}: {label} = activity", tot, parts + sub, 0.1)
    # 2. Printed activity lines = programme total, and programme total = MTP p.32
    exp36 = pd.read_csv(DATA / "expenses_plan.csv")
    leaves = y[(y.row_type == "Total") & ~y.role.isin(["Programme total", "Group subtotal"]) & (y.part_of == "")]
    for (prog, yr), g in leaves.groupby(["programme", "year"]):
        pt = y[(y.programme == prog) & (y.role == "Programme total") & (y.year == yr)].value.sum()
        chk(f"{prog} {yr}: sum of activity lines = programme total", pt, g.value.sum(), 0.1 * max(1, len(g)) / 2)
        p36 = exp36[(exp36.line_item == prog) & (exp36.year == yr)].value.sum()
        chk(f"{prog} {yr}: figure total = MTP p.32 line", p36, pt, 0.05)
    # 3. Row totals (published Total 2026-2031)
    t = df[df.year == "Total 2026-2031"]
    for _, r in t.iterrows():
        s = y[(y.programme == r.programme) & (y.activity == r.activity) & (y.row_type == r.row_type)].value.sum()
        chk(f"{r.activity} / {r.row_type}: 2026-2031 = published total", r.value, s, 0.35)

    rep = pd.DataFrame(checks)
    rep.to_csv(DATA / "mtp_staff_reconciliation.csv", index=False)
    print(rep.result.value_counts().to_string())
    if (rep.result == "FAIL").any():
        print(rep[rep.result == "FAIL"].to_string())

    # Coverage summary
    cov = y.copy()
    cov["bucket"] = cov.row_type.where(cov.row_type.isin(["Staff", "Materials"]), cov.role)
    cov = cov[cov.bucket.isin(["Staff", "Materials"] + sorted(set(UNSPLIT.values())))]
    piv = cov.pivot_table(index="bucket", columns="year", values="value", aggfunc="sum").round(1)
    piv.loc["TOTAL bottom-up"] = piv.sum().round(1)
    e = exp36[(exp36.line_item == "Expenses") & exp36.year.isin(YEARS)].set_index("year").value
    piv.loc["MTP p.32 expenses (printed)"] = e
    piv.loc["Difference (printed - bottom-up)"] = (e - piv.loc["TOTAL bottom-up"]).round(1)
    base = y[y.in_personnel_base].groupby("year").value.sum().round(1)
    piv.loc["PERSONNEL SENSITIVITY BASE (derived)"] = base
    print("\nCoverage (MCHF):\n", piv.to_string())
    print("\nMTP p.32 expenses:", exp36[(exp36.line_item == "Expenses") & exp36.year.isin(YEARS)]
          .set_index("year").value.to_dict())


if __name__ == "__main__":
    main()
