"""Decision-support calculations on CERN's plan (my analysis, not CERN figures).

Pure functions: pandas Series in (indexed by year), results out. The same logic is
built with live formulas in the Excel model (sheets Headroom, Funding, Execution),
so the dashboard and the workbook can be checked against each other.

Every function works on whatever plan is passed in, so a new Medium-Term Plan or a new
year of actuals only needs new CSVs, not new code.
"""
import pandas as pd

BASE_YEAR = 2026          # Revised Budget year; scenarios start the year after


def years_from_base(y):
    return y - BASE_YEAR


# ------------------------------------------------------------------ 1. headroom
def allowed_per_year(cum: pd.Series, target: int) -> float:
    """Flat yearly change in spending (from 2027) that still reaches a zero deficit at the end of `target`.
    Positive = room to spend more each year; negative = saving needed each year."""
    return float(cum[target]) / years_from_base(target)


def flat_path(cum: pd.Series, extra_per_year: float) -> pd.Series:
    """Cumulative deficit if spending is `extra_per_year` higher every year from 2027 (negative = saving)."""
    n = pd.Series([max(0, years_from_base(y)) for y in cum.index], index=cum.index)
    return cum - extra_per_year * n


def zero_year(path: pd.Series):
    """First year after the peak in which the cumulative deficit is back at zero or above; None if never."""
    after = path.loc[path.idxmin():]
    ok = after[after >= 0]
    return int(ok.index[0]) if len(ok) else None


# ------------------------------------------------------------------ 2. execution / slippage
def execution_rates(apr: pd.DataFrame, nat: pd.DataFrame) -> pd.DataFrame:
    """2025 budget execution = Out-Turn / Revised Budget, for CERN's main expense groups and by nature."""
    rows = []
    for name in ["Expenses", "Running of scientific programmes and support", "Scientific programmes",
                 "Infrastructure and services", "Scientific projects", "LHC upgrades", "Future colliders studies",
                 "Accelerator technologies and R&D", "Scientific diversity projects"]:
        s = apr[(apr.section == "Expenses") & (apr.line_item == name)].set_index("measure").value
        rows.append(dict(group="By programme", line=name, revised=s["Revised Budget"], outturn=s["Out-Turn"]))
    for cat, name in [("Materials", "Total materials"), ("Personnel", "Total personnel")]:
        s = nat[(nat.category == cat) & (nat.line_item == name)].set_index("measure").value
        rows.append(dict(group="By nature", line=name, revised=s["Revised Budget"], outturn=s["Out-Turn"]))
    t = pd.DataFrame(rows)
    t["execution"] = t.outturn / t.revised
    t["unspent"] = t.revised - t.outturn
    return t


def slippage(plan_spend: pd.Series, cum: pd.Series, rate: float, reprofiled_share: float = 1.0,
             start: int = 2027) -> pd.DataFrame:
    """Spend only `rate` of what is due each year; `reprofiled_share` of the unspent part is due again next year
    (the rest is a real saving). Returns spend, carry-forward and the cumulative deficit, from `start`."""
    carry, gap, out = 0.0, 0.0, []
    for y in [y for y in plan_spend.index if y >= start]:
        due = plan_spend[y] + carry
        spend = rate * due
        unspent = due - spend
        carry = reprofiled_share * unspent
        saving = unspent - carry
        gap += plan_spend[y] - spend
        out.append(dict(year=y, plan=plan_spend[y], due=due, spend=spend, carry=carry, saving=saving,
                        cum_plan=cum[y], cum_realistic=cum[y] + gap))
    return pd.DataFrame(out).set_index("year")


# ------------------------------------------------------------------ 3. flexibility of the cost base
def cost_structure(expenses: pd.Series, personnel: pd.Series, energy_line: pd.Series) -> pd.DataFrame:
    """Split total expenses into personnel (derived base), the energy/centralised line, and everything else."""
    t = pd.DataFrame({"Expenses": expenses, "Personnel (derived)": personnel, "Energy and centralised misc.": energy_line})
    t["Other (materials, projects, internal taxation)"] = t.Expenses - t["Personnel (derived)"] - t["Energy and centralised misc."]
    for c in t.columns[1:]:
        t[f"{c} %"] = t[c] / t.Expenses
    return t


# ------------------------------------------------------------------ 5. funding lever
def funding_extra(contributions: dict, pcts: dict, start: int = 2027) -> pd.Series:
    """Extra revenue per year if each contribution line rises by its % from `start` (constant 2026 prices).
    contributions: {name: Series by year}; pcts: {name: fraction, e.g. 0.02 for +2%}."""
    out = None
    for name, s in contributions.items():
        extra = (s * pcts.get(name, 0.0)).where(s.index >= start, 0.0)
        out = extra if out is None else out + extra
    return out


def funded_path(cum: pd.Series, extra_per_year: pd.Series) -> pd.Series:
    """Cumulative deficit when the extra revenue is added year by year."""
    return cum + extra_per_year.reindex(cum.index).fillna(0.0).cumsum()


def required_increase(cum: pd.Series, base: pd.Series, target: int, start: int = 2027) -> float:
    """Flat % rise in `base` (from `start`) that brings the cumulative balance to zero at the end of `target`."""
    need = max(0.0, -float(cum[target]))
    return need / float(base.loc[start:target].sum())
