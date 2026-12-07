"""CERN Budget Planning & Variance dashboard.

Reads ONLY the CSV files in data/ (extracted from CERN's published documents).
Run from the project folder:  streamlit run dashboard/app.py
"""
import base64
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import decision as dec

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
LOGO = ROOT / "logo.png"

# ------------------------------------------------------------------ style
BLUE, ORANGE, RED = "#257de0", "#f47230", "#ec4647"           # categorical 1, 2; diverging warm pole
SERIES = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
TEXT, TEXT2, GRID = "#191919", "#666666", "#ececec"
FONT = "Arial, Helvetica, sans-serif"

MTP = "Medium-Term Plan 2027-2031 and Draft Budget 2027 (CERN/SPC/1287/Rev.2 - CERN/FC/7007/Rev.2 - CERN/4002/Rev.)"
APR = "Annual Progress Report 2025 (CERN/SPC/1279/Rev - CERN/FC/6989/Rev - CERN/3980/Rev)"

st.set_page_config(page_title="CERN Budget Dashboard", page_icon=str(LOGO) if LOGO.exists() else "📊", layout="wide")
LOGO_B64 = base64.b64encode(LOGO.read_bytes()).decode() if LOGO.exists() else ""
st.markdown(f"""
<style>
  html, body, [class*="css"] {{ font-family: {FONT}; }}
  .block-container {{ padding-top: 3.2rem; max-width: 1300px; }}
  h1 {{ font-size: 1.7rem !important; color: #1F3864; }}
  h3 {{ font-size: 1.1rem !important; margin-top: 1.2rem; }}
  .kpis {{ display: grid; gap: 12px; margin: 0.4rem 0 0.7rem 0; }}
  @media (max-width: 1100px) {{ .kpis {{ grid-template-columns: repeat(2, 1fr) !important; }} }}
  .kpi {{ min-height: 108px; box-sizing: border-box; gap: 6px; background: #ffffff; border: 1px solid #d5dbe5;
          border-top: 3px solid #1F3864; border-radius: 4px; padding: 10px 16px;
          display: flex; flex-direction: column; justify-content: space-between; }}
  .kpi .l {{ font-size: 0.78rem; color: {TEXT2}; line-height: 1.2; }}
  .kpi .v {{ font-size: 1.5rem; font-weight: 600; color: {TEXT}; line-height: 1.2; }}
  .kpi .n {{ font-size: 0.78rem; color: {TEXT2}; line-height: 1.2; min-height: 1em; }}
  [data-testid="stSidebarLogo"], img.stLogo {{ height: 3.4rem !important; max-height: 3.4rem !important; width: auto; }}
  [data-testid="stHeaderLogo"] {{ height: 2.4rem !important; max-height: 2.4rem !important; width: auto; }}
  [data-testid="stSidebarLogo"], [data-testid="stHeaderLogo"] {{ cursor: pointer; }}
  [data-testid="stSidebarCollapseButton"], [data-testid="stExpandSidebarButton"] {{ display: none !important; }}
  [data-testid="stSidebarHeader"] {{ padding-top: 1.2rem; padding-bottom: 0.6rem; height: auto; }}
  .topbar {{ display: flex; align-items: center; gap: 16px; padding: 0 0 12px 0; margin-bottom: 0.6rem;
             border-bottom: 1px solid #d5dbe5; }}
  .topbar img {{ height: 52px; width: auto; }}
  .topbar .t1 {{ font-size: 1.05rem; font-weight: 600; color: #1F3864; line-height: 1.25; }}
  .topbar .t2 {{ font-size: 0.78rem; color: {TEXT2}; line-height: 1.3; }}
  .side-brand {{ display: flex; align-items: center; gap: 10px; margin: 0.2rem 0 0.4rem 0; }}
  .side-brand img {{ height: 34px; width: auto; }}
  .side-brand span {{ font-weight: 600; color: #1F3864; font-size: 1rem; line-height: 1.2; }}
  .box {{ border: 1px solid #d5dbe5; border-left: 4px solid #1F3864; border-radius: 4px; padding: 12px 18px;
          margin: 0.3rem 0 1.2rem 0; background: #fafbfd; }}
  .box ol {{ margin: 0.3rem 0 0 1.1rem; padding: 0; }} .box li {{ margin-bottom: 0.35rem; }}
  .src {{ font-size: 0.78rem; color: {TEXT2}; margin: -0.4rem 0 1.4rem 0; line-height: 1.35; }}
  .banner {{ background: #fff4e5; border-left: 4px solid {ORANGE}; padding: 10px 14px; border-radius: 4px; margin-bottom: 1rem; }}
</style>""", unsafe_allow_html=True)


def source_note(units, source):
    """Units and source line printed under every chart."""
    st.markdown(f'<div class="src"><b>Units:</b> {units}<br><b>Source:</b> {source}</div>', unsafe_allow_html=True)


def base_layout(fig, height=380, yaxis_title="MCHF", legend=True):
    fig.update_layout(
        height=height, margin=dict(l=10, r=10, t=30, b=10), font=dict(family=FONT, size=12, color=TEXT),
        plot_bgcolor="white", paper_bgcolor="white", showlegend=legend, hovermode="closest",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0, title=None),
        hoverlabel=dict(bgcolor="white", font=dict(family=FONT, size=12, color=TEXT), bordercolor="#cccccc"),
    )
    fig.update_yaxes(title=yaxis_title, gridcolor=GRID, zerolinecolor="#999999", zerolinewidth=1,
                     tickformat=",.0f", title_font=dict(color=TEXT2))
    fig.update_xaxes(showgrid=False, linecolor="#cccccc", title=None, type="category")
    return fig


def fmt(v, d=1):
    return f"{v:,.{d}f}"


def sgn(v, d=1):
    return f"{v:+,.{d}f}"


def kpis(cards):
    """Row of equal-size KPI cards: (label, value, note). Every card has the same three lines."""
    html = "".join(f'<div class="kpi"><div class="l">{l}</div><div class="v">{v}</div><div class="n">{n or "&nbsp;"}</div></div>'
                   for l, v, n in cards)
    st.markdown(f'<div class="kpis" style="grid-template-columns: repeat({len(cards)}, 1fr);">{html}</div>',
                unsafe_allow_html=True)


# ------------------------------------------------------------------ data (CSV only)
@st.cache_data
def load(stamp=None):
    """Read the CSVs. `stamp` changes when any data file changes, so edited data is picked up without a restart."""
    d = {n: pd.read_csv(DATA / f"{n}.csv") for n in [
        "revenues_plan", "expenses_plan", "balance_plan", "variance_2025_programme", "variance_2025_nature",
        "variance_2025_comments", "drivers", "mtp_activity_staff_materials", "budget_2026_final"]}
    for k in ("revenues_plan", "expenses_plan"):
        d[k]["parent"] = d[k]["parent"].fillna("")
    return d


D = load(tuple(f.stat().st_mtime for f in sorted(DATA.glob("*.csv"))))
rev, exp, bal = D["revenues_plan"], D["expenses_plan"], D["balance_plan"]
apr, nat, com = D["variance_2025_programme"], D["variance_2025_nature"], D["variance_2025_comments"]
drv, stf, fbd = D["drivers"], D["mtp_activity_staff_materials"], D["budget_2026_final"]
YEARS = sorted(exp.year.unique())


def tree(df):
    lines = df.sort_values("row_order").drop_duplicates("line_item")[["line_item", "parent", "level"]]
    lines["parent"] = lines["parent"].fillna("")
    kids = set(lines.parent)
    lines["leaf"] = ~lines.line_item.isin(kids)
    return lines


EXP_TREE = tree(exp)
PARENT = dict(zip(EXP_TREE.line_item, EXP_TREE.parent))


def ancestors(line):
    out = []
    while line:
        out.append(line)
        line = PARENT.get(line, "")
    return out


# programme options: CERN's main expense headings (level 3) + level-2 lines without sub-lines
PROGRAMMES = EXP_TREE[(EXP_TREE.level == 3) | ((EXP_TREE.level == 2) & EXP_TREE.leaf)].line_item.tolist()
PROG_COLOR = {p: SERIES[i % len(SERIES)] for i, p in enumerate(PROGRAMMES)}  # colour follows the entity

# ------------------------------------------------------------------ sidebar filters
if LOGO.exists():
    st.logo(str(LOGO), size="large", icon_image=str(LOGO))
    st.sidebar.markdown('<div class="side-brand"><span>Budget Planning &amp; Variance Dashboard</span></div>',
                        unsafe_allow_html=True)
else:
    st.sidebar.markdown("### CERN Budget Dashboard")
st.sidebar.caption("Independent analysis built only from CERN's published documents; not produced or endorsed by CERN. "
                   "All amounts in MCHF.")
yr = st.sidebar.slider("Years (Plan Pages)", int(min(YEARS)), int(max(YEARS)), (2026, 2031),
                       help="2026 = Revised Budget, 2027 = Draft Budget, 2028-2031 = plan, 2032-2036 = outlook rounded to 1 MCHF.")
SEL_YEARS = [y for y in YEARS if yr[0] <= y <= yr[1]]
SEL_PROG = st.sidebar.multiselect("Programmes / Expense Headings", PROGRAMMES,
                                  default=["Accelerator programme", "Experiments and research programme",
                                           "HL-LHC upgrade", "General infrastructure and services"],
                                  help="Used on the Five-Year Plan, Budget vs Actual and Cost Drivers pages.")
st.sidebar.markdown("---")
st.sidebar.caption("Sources: CERN Medium-Term Plan 2027-2031 & Draft Budget 2027 (June 2026); Final Budget 2026 (December 2025); "
                   "Annual Progress Report 2025 (June 2026). "
                   "Page numbers are the numbers printed on the report pages.")


def year_label(y):
    return {2026: "2026 Rev.", 2027: "2027 Draft"}.get(y, f"{y}*" if y >= 2032 else str(y))


# ================================================================== PAGE 1
def page_plan():
    st.title("Five-Year Plan 2027-2031")
    st.caption("CERN's Medium-Term Plan: revenues, expenses and the cumulative budget deficit. "
               "* = outlook years 2032-2036, rounded to 1 MCHF by CERN.")

    def series(df, item):
        return df[df.line_item == item].set_index("year").value

    R, E = series(rev, "Revenues"), series(exp, "Expenses")
    CUMS = series(bal[bal.year >= 2026], "Cumulative budget balance (31 Dec)")
    ALLOC = series(bal, "Annual balance allocated to budget deficit")
    peak_y = CUMS.loc[2026:2031].idxmin()
    zero_y = CUMS[CUMS >= 0].index.min()

    kpis([
        ("Draft Budget 2027: expenses", f"{fmt(E[2027])} MCHF", f"{sgn(E[2027] - E[2026])} vs Revised 2026"),
        ("Draft Budget 2027: revenues", f"{fmt(R[2027])} MCHF", f"{sgn(R[2027] - R[2026])} vs Revised 2026"),
        ("Peak cumulative deficit", f"{fmt(CUMS[peak_y])} MCHF", f"reached in {peak_y}"),
        ("Cumulative deficit end-2031", f"{fmt(CUMS[2031])} MCHF",
         f"back above zero in {zero_y}" if pd.notna(zero_y) else "not back to zero by 2036"),
    ])
    source_note("MCHF, 2026 prices", f"{MTP}, Figure 2, p.32.")

    ys = SEL_YEARS
    x = [year_label(y) for y in ys]
    op = [0.55 if y >= 2032 else 1 for y in ys]

    st.markdown("### Revenues vs Expenses")
    fig = go.Figure()
    for name, s, col in (("Revenues", R, BLUE), ("Expenses", E, ORANGE)):
        fig.add_bar(x=x, y=[s[y] for y in ys], name=name, marker=dict(color=col, opacity=op, cornerradius=4),
                    hovertemplate=f"<b>{name}</b> %{{x}}<br>%{{y:,.1f}} MCHF<extra></extra>")
    fig.update_layout(barmode="group", bargap=0.25, bargroupgap=0.08)
    st.plotly_chart(base_layout(fig), width="stretch")
    source_note("MCHF, 2026 prices (energy and water in 2027 prices)",
                f"{MTP}: revenues Figure 1, p.28; expenses Figure 2, p.32.")

    left, right = st.columns(2)
    with left:
        st.markdown("### Annual Balance Allocated to the Deficit")
        vals = [ALLOC[y] for y in ys]
        fig = go.Figure(go.Bar(x=x, y=vals, marker=dict(color=[BLUE if v >= 0 else RED for v in vals], opacity=op,
                                                        cornerradius=4),
                               hovertemplate="%{x}: %{y:,.1f} MCHF<extra></extra>"))
        st.plotly_chart(base_layout(fig, 330, legend=False), width="stretch")
        source_note("MCHF, 2026 prices. Revenues - expenses - 60 MCHF/yr Pension Fund recapitalisation. "
                    "Blue = surplus, red = deficit.", f"{MTP}, Figure 2, p.32.")
    with right:
        st.markdown("### Cumulative Budget Deficit at 31 December")
        fig = go.Figure(go.Scatter(x=x, y=[CUMS[y] for y in ys], mode="lines+markers",
                                   line=dict(color=BLUE, width=2), marker=dict(size=8),
                                   hovertemplate="%{x}: %{y:,.1f} MCHF<extra></extra>"))
        if peak_y in ys:
            fig.add_annotation(x=ys.index(peak_y), y=CUMS[peak_y], text=f"Peak {fmt(CUMS[peak_y])}",
                               showarrow=True, arrowhead=0, ay=30, font=dict(size=11, color=TEXT))
        fig.add_hline(y=0, line_color="#999999", line_width=1)
        st.plotly_chart(base_layout(fig, 330, legend=False), width="stretch")
        source_note("MCHF. Starts from -220.4 at end-2025 (Financial Statements 2025).",
                    f"{MTP}, Figure 2 and footnote 3, p.32. MTP p.16: peak 608.2 MCHF in 2028, zero deficit in 2034.")

    st.markdown("### Expenses by Programme")
    if not SEL_PROG:
        st.info("Choose one or more programmes in the sidebar.")
    else:
        fig = go.Figure()
        for p in SEL_PROG[:8]:
            s = exp[exp.line_item == p].set_index("year").value
            fig.add_scatter(x=x, y=[s.get(y, 0.0) for y in ys], name=p, mode="lines+markers",
                            line=dict(color=PROG_COLOR[p], width=2), marker=dict(size=8),
                            hovertemplate=f"<b>{p}</b><br>%{{x}}: %{{y:,.1f}} MCHF<extra></extra>")
        st.plotly_chart(base_layout(fig, 400), width="stretch")
        if len(SEL_PROG) > 8:
            st.caption("Only the first 8 selected programmes are drawn.")
        source_note("MCHF, 2026 prices. A blank year in CERN's table is shown as 0.",
                    f"{MTP}, Figure 2, p.32.")

    with st.expander("Data Table"):
        t = pd.DataFrame({"Revenues": R, "Expenses": E, "Annual balance": series(bal, "Annual balance"),
                          "Pension Fund": series(bal, "Recapitalisation Pension Fund"),
                          "Allocated to deficit": ALLOC, "Cumulative deficit": CUMS}).loc[ys]
        t.index = [year_label(y) for y in t.index]
        st.dataframe(t.style.format("{:,.1f}"), width="stretch")
        source_note("MCHF", f"{MTP}, p.28 and p.32.")


# ================================================================== PAGE 2
VIEWS = {
    "Expenses by Programme": ("prog", "Expenses", -1, "Figure 3, p.27"),
    "Revenues by Source": ("prog", "Revenues", +1, "Figure 2, p.24"),
    "Materials Expenses by Nature": ("nat", "Materials", -1, "Figure 9, p.38, published in kCHF"),
    "Personnel Expenses by Nature": ("nat", "Personnel", -1, "Figure 11, p.40, published in kCHF"),
    "Energy and Water (Memo)": ("nat", "Energy and water (memo: part of materials)", -1, "Figure 13, p.43"),
}
THR_PCT, THR_ABS = 0.05, 1.0
PUB_VAR, PUB_PCT = "Variance vs Revised (published)", "Variance vs Revised % (published)"


def variance_table(kind, key, sign):
    src = apr[apr.section == key] if kind == "prog" else nat[nat.category == key]
    lines = tree(src)
    piv = src.pivot_table(index="line_item", columns="measure", values="value", aggfunc="first")
    page = src.drop_duplicates("line_item").set_index("line_item").printed_page
    t = lines.merge(piv[["Revised Budget", "Out-Turn"]], left_on="line_item", right_index=True)
    # CERN's published variance (MCHF and %), as printed in the APR. Only where CERN prints none
    # (e.g. the Pension Fund line) is it calculated as Out-Turn - Revised Budget.
    pub = piv.get(PUB_VAR, pd.Series(dtype=float)).reindex(t.line_item).values
    pub_pct = piv.get(PUB_PCT, pd.Series(dtype=float)).reindex(t.line_item).values / 100
    calc = (t["Out-Turn"].fillna(0) - t["Revised Budget"].fillna(0)).values
    t["Variance"] = pd.Series(pub, index=t.index).fillna(pd.Series(calc, index=t.index))
    calc_pct = t.Variance / t["Revised Budget"].abs().where(t["Revised Budget"] != 0)
    t["Variance %"] = pd.Series(pub_pct, index=t.index).fillna(calc_pct)
    t["F/U"] = (t.Variance * sign).apply(lambda v: "F" if v > 0.0005 else ("U" if v < -0.0005 else ""))
    t["Flag"] = (t["Variance %"].abs() > THR_PCT) & (t.Variance.abs() >= THR_ABS)
    cm = com[com.block == key].set_index("line_item").comment
    t["Comment (APR)"] = t.line_item.map(cm).fillna("")
    t["Page"] = t.line_item.map(page)
    return t


def page_variance():
    st.title("Budget vs Actual 2025")
    st.caption("Out-Turn 2025 compared with the Revised Budget 2025, as CERN reports it; variances are CERN's "
               "published figures. "
               f"Flag = variance above ±{THR_PCT:.0%} and at least {THR_ABS:.0f} MCHF. "
               "F / U (favourable / unfavourable) is my label, not a CERN classification: it shows the effect on the "
               "budget balance (lower spending or higher revenue = F). The year filter does not apply here (2025 only).")

    e = apr[(apr.section == "Expenses") & (apr.line_item == "Expenses")].set_index("measure").value
    r = apr[(apr.section == "Revenues") & (apr.line_item == "Revenues")].set_index("measure").value
    b = apr[(apr.section == "Balance") & (apr.line_item == "Annual balance")].set_index("measure").value
    cb = apr[(apr.section == "Balance") & (apr.line_item == "Cumulative budget balance (31 Dec)")].set_index("measure").value
    kpis([   # variances as published by CERN (APR p.27)
        ("Expenses 2025: Out-Turn", f"{fmt(e['Out-Turn'])} MCHF",
         f"{sgn(e[PUB_VAR])} ({e[PUB_PCT] / 100:+.1%}) vs Revised"),
        ("Revenues 2025: Out-Turn", f"{fmt(r['Out-Turn'])} MCHF",
         f"{sgn(r[PUB_VAR])} ({r[PUB_PCT] / 100:+.1%}) vs Revised"),
        ("Annual balance 2025", f"{fmt(b['Out-Turn'])} MCHF", f"{sgn(b[PUB_VAR])} vs Revised"),
        ("Cumulative deficit end-2025", f"{fmt(cb['Out-Turn'])} MCHF", f"{sgn(cb[PUB_VAR])} vs Revised"),
    ])
    source_note("MCHF, 2025 prices", f"{APR}, Figures 2 and 3, p.24 and p.27. APR p.29: about 84 MCHF of materials "
                                     "expenses were reprofiled to 2026 and later years.")

    view = st.radio("View", list(VIEWS), horizontal=True)
    kind, key, sign, fig_ref = VIEWS[view]
    t = variance_table(kind, key, sign)
    leaves = t[t.leaf].copy()
    if view == "Expenses by Programme" and SEL_PROG:
        only = st.toggle("Only the programmes selected in the sidebar", value=False)
        if only:
            leaves = leaves[leaves.line_item.apply(lambda l: any(a in SEL_PROG for a in ancestors(l)) or l in SEL_PROG)]

    st.markdown(f"### Variance by Line: {view}")
    leaves = leaves.sort_values("Variance")
    colors = [BLUE if fu == "F" else (RED if fu == "U" else "#bbbbbb") for fu in leaves["F/U"]]
    text = [f"{v:+,.1f}" if fl else "" for v, fl in zip(leaves.Variance, leaves.Flag)]
    fig = go.Figure(go.Bar(
        y=leaves.line_item, x=leaves.Variance, orientation="h", showlegend=False, marker=dict(color=colors, cornerradius=4),
        text=text, textposition="outside", cliponaxis=False, textfont=dict(color=TEXT, size=11),
        customdata=leaves[["Revised Budget", "Out-Turn", "Variance %", "F/U", "Page"]].fillna(0).values,
        hovertemplate="<b>%{y}</b><br>Revised %{customdata[0]:,.1f} · Out-Turn %{customdata[1]:,.1f}"
                      "<br>Variance %{x:+,.1f} MCHF (%{customdata[2]:.1%}) %{customdata[3]}"
                      "<br>APR p.%{customdata[4]}<extra></extra>"))
    for name, col in (("Favourable", BLUE), ("Unfavourable", RED)):
        fig.add_bar(x=[None], y=[None], name=name, marker_color=col, showlegend=True)
    base_layout(fig, max(320, 26 * len(leaves) + 80), yaxis_title=None)
    fig.update_xaxes(type="linear", showgrid=True)
    fig.update_yaxes(type="category")
    lo_, hi_ = min(0, leaves.Variance.min()), max(0, leaves.Variance.max())
    pad = (hi_ - lo_) * 0.12 or 1
    fig.update_xaxes(range=[lo_ - pad, hi_ + pad])
    fig.update_xaxes(title="Out-Turn minus Revised Budget (MCHF)", gridcolor=GRID, zerolinecolor="#666666",
                     tickformat=",.0f")
    fig.update_yaxes(gridcolor="rgba(0,0,0,0)", tickformat=None)
    st.plotly_chart(fig, width="stretch")
    source_note("MCHF, 2025 prices. Labels shown only for flagged lines. Lowest-level lines, which add up to the total.",
                f"{APR}, {fig_ref}.")

    st.markdown("### Flagged Lines and CERN's Explanations")
    show = t[t.Flag][["line_item", "Revised Budget", "Out-Turn", "Variance", "Variance %", "F/U", "Page"]]
    st.dataframe(show.rename(columns={"line_item": "Line"}).style.format(
        {"Revised Budget": "{:,.1f}", "Out-Turn": "{:,.1f}", "Variance": "{:+,.1f}", "Variance %": "{:+.1%}"}),
        width="stretch", hide_index=True)
    for _, row in t[t.Flag & (t["Comment (APR)"] != "")].iterrows():
        fu = "favourable" if row["F/U"] == "F" else "unfavourable"
        st.markdown(f"- **{row.line_item}** ({row.Variance:+,.1f} MCHF, {fu}): {row['Comment (APR)']}")
    source_note("MCHF, 2025 prices. Comments are my summaries of the APR's own explanations, with the APR page.",
                f"{APR}, {fig_ref}; comments: APR p.12, 25-29, 38, 41, 43 (data/variance_2025_comments.csv).")
    if view == "Personnel Expenses by Nature":
        st.caption("APR p.40 footnote 2: the Centralised personnel expenses out-turn (39.9) includes a -0.637 MCHF "
                   "shift-work provision, so its sub-lines add up to 40.5.")
    with st.expander("All Lines"):
        st.dataframe(t.drop(columns=["leaf"]).rename(columns={"line_item": "Line"}), width="stretch",
                     hide_index=True)


# ================================================================== PAGE 3
def page_drivers():
    st.title("Cost Drivers")
    st.caption("Which expense lines explain the change in total expenses between two plan years? "
               "Constant 2026 prices, so the changes are real, not inflation.")
    opts = [y for y in YEARS if y <= 2031]
    c1, c2, _ = st.columns([1, 1, 3])
    y0 = c1.selectbox("From", opts, index=opts.index(2027), format_func=year_label)
    y1 = c2.selectbox("To", opts, index=opts.index(2031), format_func=year_label)
    if y1 <= y0:
        st.warning("Choose a 'To' year after the 'From' year.")
        return

    lv = EXP_TREE[EXP_TREE.leaf].line_item
    piv = exp[exp.line_item.isin(lv)].pivot_table(index="line_item", columns="year", values="value").reindex(lv).fillna(0.0)
    t = pd.DataFrame({"From": piv[y0], "To": piv[y1]})
    t["Change"] = t.To - t.From
    tot = exp[exp.line_item == "Expenses"].set_index("year").value
    total_change = tot[y1] - tot[y0]
    t["Share of total change"] = t.Change / total_change
    t["Rank"] = t.Change.abs().rank(ascending=False, method="min").astype(int)
    t = t.sort_values("Rank")

    kpis([
        (f"Total expenses {year_label(y0)}", f"{fmt(tot[y0])} MCHF", "CERN printed total"),
        (f"Total expenses {year_label(y1)}", f"{fmt(tot[y1])} MCHF", "CERN printed total"),
        ("Change", f"{sgn(total_change)} MCHF", f"{total_change / tot[y0]:+.1%} in constant 2026 prices"),
    ])
    source_note("MCHF, 2026 prices", f"{MTP}, Figure 2, p.32.")

    st.markdown(f"### Bridge of Total Expenses, {year_label(y0)} to {year_label(y1)}")
    n = st.slider("Lines shown separately in the bridge", 3, 12, 6)
    top = t.head(n)
    other = t.Change.sum() - top.Change.sum()
    rounding = total_change - t.Change.sum()   # CERN prints rounded lines and totals separately
    names = [f"Expenses {year_label(y0)}"] + top.index.tolist() + ["All other lines"]
    vals = [tot[y0]] + top.Change.tolist() + [other]
    if abs(rounding) >= 0.05:
        names.append("Rounding in CERN's table")
        vals.append(rounding)
    names.append(f"Expenses {year_label(y1)}")
    vals.append(tot[y1])
    meas = ["absolute"] + ["relative"] * (len(vals) - 2) + ["total"]
    fig = go.Figure(go.Waterfall(
        x=names, y=vals, measure=meas, connector=dict(line=dict(color="#cccccc", width=1)),
        increasing=dict(marker=dict(color=RED)), decreasing=dict(marker=dict(color=BLUE)),
        totals=dict(marker=dict(color="#5b6b82")), text=[f"{v:+,.1f}" if m == "relative" else f"{v:,.1f}"
                                                         for v, m in zip(vals, meas)],
        textposition="outside", cliponaxis=False,
        hovertemplate="<b>%{x}</b><br>%{y:,.1f} MCHF<extra></extra>"))
    base_layout(fig, 460, legend=False)
    lo = min(tot[y0], tot[y1]) - abs(total_change) * 0.6
    fig.update_yaxes(range=[max(0, lo), max(tot[y0], tot[y1]) + abs(total_change) * 0.35])
    fig.update_xaxes(tickangle=-30)
    st.plotly_chart(fig, width="stretch")
    source_note("MCHF, 2026 prices. Blue = expenses fall, red = expenses rise, grey = totals. The y-axis does not start "
                "at zero, to make the steps readable. Start and end are CERN's printed totals; lines are CERN's rounded "
                "lines, so a small rounding step may appear.", f"{MTP}, Figure 2, p.32.")

    st.markdown("### Change by Expense Line")
    sel = t.copy()
    if SEL_PROG:
        only = st.toggle("Only lines under the programmes selected in the sidebar", value=False)
        if only:
            sel = sel[[any(a in SEL_PROG for a in ancestors(l)) for l in sel.index]]
    sel = sel.sort_values("Change")
    fig = go.Figure(go.Bar(
        y=sel.index, x=sel.Change, orientation="h",
        marker=dict(color=[BLUE if v < 0 else RED for v in sel.Change], cornerradius=4),
        customdata=sel[["From", "To", "Share of total change", "Rank"]].values,
        hovertemplate="<b>%{y}</b><br>%{customdata[0]:,.1f} → %{customdata[1]:,.1f} (%{x:+,.1f} MCHF)"
                      "<br>Share of total change %{customdata[2]:.1%} · rank %{customdata[3]}<extra></extra>"))
    base_layout(fig, max(320, 24 * len(sel) + 60), yaxis_title=None, legend=False)
    fig.update_xaxes(type="linear", showgrid=True)
    fig.update_yaxes(type="category")
    fig.update_xaxes(title="Change (MCHF)", gridcolor=GRID, zerolinecolor="#666666", tickformat=",.0f")
    fig.update_yaxes(gridcolor="rgba(0,0,0,0)", tickformat=None)
    st.plotly_chart(fig, width="stretch")
    source_note("MCHF, 2026 prices. Lowest-level lines of CERN's Figure 2; they add up to total expenses. "
                "A blank year counts as 0.", f"{MTP}, Figure 2, p.32.")
    st.info("Read **Future Circular Collider** and **High-energy frontier** together: the FCC line ends in 2027 and from "
            "2028 'High-Energy Frontier' is a placeholder that depends on the FCC-ee decision (MTP p.45). "
            "The 2027-2030 figures include a 40 MCHF HL-LHC machine working allowance and a 16 MCHF contingency for the "
            "ATLAS/CMS Phase 2 upgrades (MTP p.16).")
    with st.expander("Table"):
        st.dataframe(t.style.format({"From": "{:,.1f}", "To": "{:,.1f}", "Change": "{:+,.1f}",
                                     "Share of total change": "{:.1%}"}), width="stretch")


# ================================================================== PAGE 4
def page_whatif():
    st.title("What-If: Personnel and Electricity Costs")
    st.markdown('<div class="banner"><b>My illustrative scenario, not a CERN forecast.</b> One flat percentage per '
                'driver, applied to every year from 2027 to 2031; the Revised 2026 Budget is unchanged. No knock-on '
                'effects (revenues, reprofiling) are modelled.</div>', unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    p = c1.slider("Change in personnel costs", -3.0, 5.0, 0.0, 0.5, format="%+.1f%%") / 100
    e = c2.slider("Change in electricity cost", -30, 50, 0, 5, format="%+d%%") / 100

    ys = list(range(2026, 2032))
    pb = stf[stf.in_personnel_base & stf.year.isin([str(y) for y in ys])].assign(year=lambda d: d.year.astype(int)) \
        .groupby("year").value.sum().reindex(ys)
    el = drv[drv.driver == "Electricity: Total electricity cost"].assign(year=lambda d: d.year.astype(int)) \
        .set_index("year").value.reindex(ys)
    cum = bal[(bal.line_item == "Cumulative budget balance (31 Dec)") & bal.year.isin(ys)].set_index("year").value.reindex(ys)
    on = pd.Series([0 if y == 2026 else 1 for y in ys], index=ys)
    imp_p, imp_e = pb * p * on, el * e * on
    scen = cum - (imp_p + imp_e).cumsum()

    kpis([
        ("End-2031 deficit: CERN plan", f"{fmt(cum[2031])} MCHF", "MTP p.32"),
        ("End-2031 deficit: my scenario", f"{fmt(scen[2031])} MCHF", f"{sgn(scen[2031] - cum[2031])} vs plan"),
        ("Peak deficit: CERN plan", f"{fmt(cum.min())} MCHF", f"reached in {cum.idxmin()}"),
        ("Peak deficit: my scenario", f"{fmt(scen.min())} MCHF",
         f"reached in {scen.idxmin()}, {sgn(scen.min() - cum.min())} vs plan"),
    ])
    source_note("MCHF", f"CERN plan: {MTP}, Figure 2, p.32. Scenario: my calculation.")

    x = [year_label(y) for y in ys]
    st.markdown("### Cumulative Budget Deficit: CERN Plan vs My Scenario")
    fig = go.Figure()
    fig.add_scatter(x=x, y=cum, name="CERN plan", mode="lines+markers", line=dict(color=BLUE, width=2),
                    marker=dict(size=8), hovertemplate="CERN plan %{x}: %{y:,.1f} MCHF<extra></extra>")
    fig.add_scatter(x=x, y=scen, name="My scenario", mode="lines+markers", line=dict(color=ORANGE, width=2, dash="dash"),
                    marker=dict(size=8, symbol="diamond"), hovertemplate="My scenario %{x}: %{y:,.1f} MCHF<extra></extra>")
    for name, s, col, ay in (("CERN plan", cum, BLUE, -18), ("My scenario", scen, ORANGE, 18)):
        fig.add_annotation(x=len(x) - 1, y=s.iloc[-1], text=f"{name} {fmt(s.iloc[-1])}", showarrow=False, xanchor="left",
                           xshift=8, yshift=ay if p or e else (-10 if name == "CERN plan" else 10),
                           font=dict(size=11, color=TEXT))
    base_layout(fig, 400)
    fig.update_layout(hovermode="x unified", margin=dict(r=140))
    st.plotly_chart(fig, width="stretch")
    source_note("MCHF; plan in 2026 prices, electricity in 2027 prices",
                f"Plan: {MTP}, Figure 2, p.32. Personnel base: my sum of the Staff rows of Figures 3, 4, 5, 6a "
                "(p.36, 38, 40, 43) + Centralised personnel expenses + Personnel internal mobility (p.40). "
                "Electricity: MTP Table f, p.22.")

    st.markdown("### Extra Cost per Year in My Scenario")
    fig = go.Figure()
    fig.add_bar(x=x, y=imp_p, name="Personnel", marker=dict(color=BLUE, cornerradius=4),
                hovertemplate="Personnel %{x}: %{y:+,.1f} MCHF<extra></extra>")
    fig.add_bar(x=x, y=imp_e, name="Electricity", marker=dict(color=ORANGE, cornerradius=4),
                hovertemplate="Electricity %{x}: %{y:+,.1f} MCHF<extra></extra>")
    fig.update_layout(barmode="relative", bargap=0.35)
    fig.update_traces(marker_line=dict(color="white", width=2))
    st.plotly_chart(base_layout(fig, 320), width="stretch")
    source_note("MCHF. Extra cost = base x your percentage (positive = more spending = deeper deficit).",
                "My calculation on CERN's figures: MTP p.22, p.36-43.")

    with st.expander("Bases and Results Table"):
        t = pd.DataFrame({"Personnel base (derived)": pb, "Electricity cost (Table f)": el,
                          "Extra personnel": imp_p, "Extra electricity": imp_e,
                          "Cumulative deficit: CERN plan": cum, "Cumulative deficit: my scenario": scen})
        t.index = x
        st.dataframe(t.style.format("{:,.1f}"), width="stretch")
        source_note("MCHF", "MTP p.22, p.32, p.36-43. The personnel base is my derived sum, not a CERN total.")


# ================================================================== PAGE: DECISION SUPPORT
def page_decision():
    st.title("Decision Support: What the Plan Implies")
    st.caption("My analysis built on CERN's published figures. CERN prints the plan; these pages ask how much room it "
               "leaves, how realistic its spending profile is, and how flexible the cost base is. "
               "Settings marked 'my setting' are illustrative, not CERN's.")

    def s(df, item, ys=None):
        x = df[df.line_item == item].set_index("year").value
        return x.reindex(ys) if ys is not None else x

    ALLY = list(range(2026, 2037))
    PY = list(range(2026, 2032))
    cum = s(bal, "Cumulative budget balance (31 Dec)", ALLY)
    R, E = s(rev, "Revenues", ALLY), s(exp, "Expenses", ALLY)
    proj = s(exp, "Scientific projects", PY)
    energy = s(exp, "Energy, water, helium and nitrogen, insurance, postal, misc.", PY)
    pb = stf[stf.in_personnel_base & stf.year.isin([str(y) for y in PY])].assign(year=lambda d: d.year.astype(int)) \
        .groupby("year").value.sum().reindex(PY)
    ex = dec.execution_rates(apr, nat)
    rate_proj = float(ex.loc[ex.line == "Scientific projects", "execution"].iloc[0])
    rate_pers = float(ex.loc[ex.line == "Total personnel", "execution"].iloc[0])
    margin, n34 = float(cum[2034]), 2034 - dec.BASE_YEAR
    avg_e = float(E.loc[2027:2034].mean())
    sl0 = dec.slippage(proj, cum.loc[PY], rate_proj, 1.0)
    cs = dec.cost_structure(E.loc[PY], pb, energy)
    MS = s(rev, "Member States' contributions", ALLY)
    AMS = s(rev, "Associate Member States' contributions", ALLY)
    need33 = dec.required_increase(cum, MS, 2033)
    rigid = lambda y: cs.loc[y, "Personnel (derived) %"] + cs.loc[y, "Energy and centralised misc. %"]

    st.markdown(
        '<div class="box"><b>What This Means for CERN\'s Stakeholders</b> (my reading of CERN\'s figures)<ol>'
        f'<li><b>The 2034 target has a thin margin.</b> The plan ends 2034 at {sgn(margin)} MCHF. Spread over 2027-2034 '
        f'that is {fmt(margin / n34)} MCHF a year, about {margin / n34 / avg_e:.1%} of yearly expenses. A small, '
        'persistent overrun moves the zero-deficit year to 2035.</li>'
        f'<li><b>Underspending is mostly delay, not saving.</b> In 2025, projects spent {rate_proj:.1%} of their revised '
        f'budget while personnel spent {rate_pers:.1%}. If projects keep that pace, the 2028 peak looks '
        f'{fmt(sl0.cum_realistic.min() - sl0.cum_plan.min())} MCHF smaller, but {fmt(sl0.carry.iloc[-1])} MCHF is still '
        'owed after 2031. A better year should not be read as money free for new commitments.</li>'
        f'<li><b>The budget becomes more rigid after LS3.</b> Personnel and the energy line rise from {rigid(2027):.0%} '
        f'of expenses in 2027 to {rigid(2031):.0%} in 2031, while the flexible remainder falls from '
        f'{fmt(cs.loc[2027].iloc[3], 0)} to {fmt(cs.loc[2031].iloc[3], 0)} MCHF, just before FCC-ee spending is '
        'expected (MTP p.16).</li>'
        f'<li><b>Funding is the alternative to cuts.</b> Member States provide {MS[2027] / R[2027]:.0%} of revenues. '
        f'Raising their contributions by {need33:.2%} from 2027 (about {fmt(need33 * MS[2027])} MCHF a year) would clear the '
        'deficit in 2033 instead of 2034 without touching the programme. That is a Council decision, not a CERN '
        'management one.</li></ol></div>',
        unsafe_allow_html=True)

    t1, t5, t2, t3 = st.tabs(["Headroom", "Funding", "Execution and Slippage", "Cost Flexibility"])

    # -------------------------------------------------------------- headroom
    with t1:
        kpis([
            ("Cumulative balance end-2034 (plan)", f"{sgn(margin)} MCHF", "CERN's zero-deficit year (MTP p.16, p.32)"),
            ("Room per year, 2027-2034", f"{sgn(margin / n34)} MCHF", "flat extra spending that still reaches zero"),
            ("As a share of yearly expenses", f"{margin / n34 / avg_e:.2%}", f"average expenses {fmt(avg_e, 0)} MCHF"),
            ("As a share of personnel cost", f"{margin / n34 / pb.loc[2027:2031].mean():.1%}",
             "my derived personnel base, avg 2027-2031"),
        ])
        source_note("MCHF, 2026 prices", f"My calculation on {MTP}, Figure 2, p.32; personnel base p.36-43.")

        st.markdown("### Try It: Extra Spending (or Saving) Every Year from 2027")
        x = st.slider("Extra spending per year from 2027, MCHF (negative = saving) - my setting", -40, 40, 10, 1)
        path = dec.flat_path(cum, x)
        zy_p, zy_x = dec.zero_year(cum), dec.zero_year(path)
        kpis([
            ("Zero-deficit year: CERN plan", str(zy_p), "MTP p.16"),
            ("Zero-deficit year: with your change", str(zy_x) if zy_x else "not by 2036",
             "same year as plan" if zy_x == zy_p else ("later than plan" if (zy_x or 9999) > zy_p else "earlier than plan")),
            ("Peak deficit: with your change", f"{fmt(path.loc[:2031].min())} MCHF",
             f"{sgn(path.loc[:2031].min() - cum.loc[:2031].min())} vs plan"),
            ("Balance end-2036: with your change", f"{sgn(path[2036])} MCHF", f"{sgn(path[2036] - cum[2036])} vs plan"),
        ])
        xl = [year_label(y) for y in ALLY]
        fig = go.Figure()
        fig.add_scatter(x=xl, y=cum, name="CERN plan", mode="lines+markers", line=dict(color=BLUE, width=2),
                        marker=dict(size=8), hovertemplate="CERN plan %{x}: %{y:,.1f} MCHF<extra></extra>")
        fig.add_scatter(x=xl, y=path, name=f"With {sgn(x, 0)} MCHF a year", mode="lines+markers",
                        line=dict(color=ORANGE, width=2, dash="dash"), marker=dict(size=8, symbol="diamond"),
                        hovertemplate="With your change %{x}: %{y:,.1f} MCHF<extra></extra>")
        fig.add_hline(y=0, line_color="#999999", line_width=1)
        base_layout(fig, 380)
        fig.update_layout(hovermode="x unified")
        st.plotly_chart(fig, width="stretch")
        source_note("MCHF. * = outlook years rounded to 1 MCHF by CERN.",
                    f"Plan: {MTP}, Figure 2, p.32. Path: my calculation (plan minus your amount x years since 2026).")

        st.markdown("### Flat Yearly Change Allowed to Reach Zero by a Target Year")
        tg = pd.DataFrame({"Target year": range(2031, 2037)})
        tg["Cumulative balance in plan"] = [cum[t] for t in tg["Target year"]]
        tg["Allowed per year"] = [dec.allowed_per_year(cum, t) for t in tg["Target year"]]
        fig = go.Figure(go.Bar(
            x=[str(t) for t in tg["Target year"]], y=tg["Allowed per year"], showlegend=False,
            marker=dict(color=[BLUE if v >= 0 else RED for v in tg["Allowed per year"]], cornerradius=4),
            text=[sgn(v) for v in tg["Allowed per year"]], textposition="outside", cliponaxis=False,
            hovertemplate="Zero by end-%{x}: %{y:+,.1f} MCHF a year<extra></extra>"))
        base_layout(fig, 320, yaxis_title="MCHF per year", legend=False)
        st.plotly_chart(fig, width="stretch")
        source_note("MCHF per year from 2027. Blue = room to spend more; red = saving needed every year.",
                    "My calculation: cumulative balance at the target year in CERN's plan / years since 2026 (MTP p.32).")

        st.markdown("### Saving Needed to Keep the Peak Deficit above a Floor")
        floor = st.number_input("Floor for the peak deficit, MCHF - my setting", -700.0, -300.0, -550.0, 10.0)
        pk, pky = float(cum.loc[:2031].min()), int(cum.loc[:2031].idxmin())
        need = max(0.0, floor - pk)
        kpis([
            ("Peak in CERN's plan", f"{fmt(pk)} MCHF", f"reached in {pky}"),
            ("Saving needed by the peak year", f"{fmt(need)} MCHF", f"to stay above {fmt(floor, 0)} MCHF"),
            ("Per year, 2027 to the peak year", f"{fmt(need / (pky - dec.BASE_YEAR))} MCHF",
             f"{need / (pky - dec.BASE_YEAR) / E.loc[2027:pky].mean():.1%} of expenses in those years"),
        ])
        source_note("MCHF", "My calculation on MTP Figure 2, p.32.")

    # -------------------------------------------------------------- funding
    with t5:
        st.markdown("Instead of cutting projects, the same money can come from higher contributions. Contribution levels "
                    "are set by the CERN Council (the Member States), so this shows the **size of the ask**, not a CERN "
                    "management decision. The plan's contributions already include yearly indexation; the % below is on top.")
        c1, c2 = st.columns(2)
        pm = c1.slider("Increase in Member States' contributions from 2027 - my setting", 0.0, 6.0, 2.0, 0.25,
                       format="%.2f%%") / 100
        pa = c2.slider("Increase in Associate Member States' contributions from 2027 - my setting", 0.0, 20.0, 0.0, 1.0,
                       format="%.0f%%") / 100
        extra = dec.funding_extra({"ms": MS, "ams": AMS}, {"ms": pm, "ams": pa})
        fp = dec.funded_path(cum, extra)
        zf = dec.zero_year(fp)
        kpis([
            ("Extra revenue per year", f"{fmt(extra[2027])} MCHF",
             f"{extra[2027] / R[2027]:.1%} of 2027 revenues"),
            ("Peak deficit: with funding", f"{fmt(fp.loc[:2031].min())} MCHF",
             f"{sgn(fp.loc[:2031].min() - cum.loc[:2031].min())} vs plan"),
            ("End-2031 deficit: with funding", f"{fmt(fp[2031])} MCHF", f"{sgn(fp[2031] - cum[2031])} vs plan"),
            ("Zero-deficit year", str(zf) if zf else "not by 2036", f"plan: {dec.zero_year(cum)}"),
        ])
        xl = [year_label(y) for y in ALLY]
        fig = go.Figure()
        fig.add_scatter(x=xl, y=cum, name="CERN plan", mode="lines+markers", line=dict(color=BLUE, width=2),
                        marker=dict(size=8), hovertemplate="CERN plan %{x}: %{y:,.1f} MCHF<extra></extra>")
        fig.add_scatter(x=xl, y=fp, name="With extra funding", mode="lines+markers",
                        line=dict(color=ORANGE, width=2, dash="dash"), marker=dict(size=8, symbol="diamond"),
                        hovertemplate="With extra funding %{x}: %{y:,.1f} MCHF<extra></extra>")
        fig.add_hline(y=0, line_color="#999999", line_width=1)
        base_layout(fig, 380)
        fig.update_layout(hovermode="x unified")
        st.plotly_chart(fig, width="stretch")
        source_note("MCHF, constant 2026 prices. * = outlook years rounded to 1 MCHF by CERN.",
                    f"Plan and contribution lines: {MTP}, Figure 1, p.28, and Figure 2, p.32. Scenario: my calculation.")

        st.markdown("### What It Takes to Clear the Deficit Earlier: Funding or Cuts")
        tg = pd.DataFrame({"Target year": range(2031, 2037)})
        tg["Increase in Member States' contributions"] = [dec.required_increase(cum, MS, t) for t in tg["Target year"]]
        tg["Extra funding per year (MCHF)"] = tg["Increase in Member States' contributions"] * MS[2027]
        tg["Or: spending cut per year (MCHF)"] = [max(0.0, -cum[t]) / (t - dec.BASE_YEAR) for t in tg["Target year"]]
        tg["Cut as % of expenses"] = [c / E.loc[2027:t].mean() for c, t in zip(tg["Or: spending cut per year (MCHF)"],
                                                                                 tg["Target year"])]
        fig = go.Figure(go.Bar(
            x=[str(t) for t in tg["Target year"]], y=tg["Increase in Member States' contributions"] * 100,
            marker=dict(color=BLUE, cornerradius=4), showlegend=False,
            text=[f"{v:.2%}" if v > 0 else "already met" for v in tg["Increase in Member States' contributions"]],
            textposition="outside", cliponaxis=False,
            hovertemplate="Zero by end-%{x}: +%{y:.2f}% Member State contributions<extra></extra>"))
        base_layout(fig, 320, yaxis_title="% increase from 2027", legend=False)
        fig.update_yaxes(ticksuffix="%", tickformat=".0f")
        st.plotly_chart(fig, width="stretch")
        source_note("% increase in Member States' contributions every year from 2027 (constant 2026 prices).",
                    "My calculation: deficit at the target year in CERN's plan / Member States' contributions 2027 to "
                    "that year (MTP p.28, p.32).")
        st.dataframe(tg.style.format({"Increase in Member States' contributions": "{:.2%}",
                                      "Extra funding per year (MCHF)": "{:,.1f}",
                                      "Or: spending cut per year (MCHF)": "{:,.1f}", "Cut as % of expenses": "{:.1%}"}),
                     width="stretch", hide_index=True)
        source_note("MCHF per year from 2027. Both columns bring the same amount into the balance: one is paid by Member "
                    "States' governments, the other by the programme.", "My calculation on MTP p.28 and p.32.")
        st.markdown(
            f"- **Associate Members are a small lever:** they provide {AMS[2027] / R[2027]:.1%} of revenues "
            f"({fmt(AMS[2027])} MCHF in 2027), so even +10% adds only {fmt(AMS[2027] * 0.1)} MCHF a year.\n"
            "- **How contributions are set:** a scale based on each country's national income, indexed every year under "
            "the 'corridor principle' (FB26 cover page). Any increase above that is a Council decision.\n"
            "- **Enlargement also adds revenue:** Slovenia became a Member State in June 2025 and paid a special "
            "contribution of 4.1 MCHF (APR p.25).")

    # -------------------------------------------------------------- execution
    with t2:
        st.markdown("### How Much of the 2025 Budget Was Spent")
        exs = ex.iloc[::-1]
        fig = go.Figure(go.Bar(
            y=exs.line, x=exs.execution * 100, orientation="h", showlegend=False,
            marker=dict(color=[ORANGE if g == "By nature" else BLUE for g in exs.group], cornerradius=4),
            text=[f"{v:.1%}" for v in exs.execution], textposition="outside", cliponaxis=False,
            customdata=exs[["revised", "outturn", "unspent"]].values,
            hovertemplate="<b>%{y}</b><br>Revised %{customdata[0]:,.1f} · Out-Turn %{customdata[1]:,.1f}"
                          "<br>Unspent %{customdata[2]:,.1f} MCHF<extra></extra>"))
        fig.add_vline(x=100, line_color="#666666", line_width=1, line_dash="dot")
        base_layout(fig, 400, yaxis_title=None, legend=False)
        fig.update_xaxes(type="linear", range=[75, 106], title="Out-Turn as % of Revised Budget", showgrid=True,
                         gridcolor=GRID, ticksuffix="%")
        fig.update_yaxes(type="category", tickformat=None, gridcolor="rgba(0,0,0,0)")
        st.plotly_chart(fig, width="stretch")
        source_note("% of the Revised Budget 2025. Blue = by programme, orange = by nature. Dotted line = 100%.",
                    f"My calculation on {APR}, Figure 3 (p.27), Figures 9 and 11 (p.38, p.40).")

        st.markdown("### Each Estimate of the End-2025 Deficit Was Better than the Last")
        est = pd.Series({"Final Budget 2025": apr[(apr.line_item == "Cumulative budget balance (31 Dec)") &
                                                  (apr.measure == "Final Budget")].value.iloc[0],
                         "Revised Budget 2025": apr[(apr.line_item == "Cumulative budget balance (31 Dec)") &
                                                    (apr.measure == "Revised Budget")].value.iloc[0],
                         "2025 Probable (FB26)": fbd[(fbd.line_item == "Cumulative budget balance (31 Dec)") &
                                                     (fbd.measure == "Probable (FB26)")].value.iloc[0],
                         "Out-Turn": apr[(apr.line_item == "Cumulative budget balance (31 Dec)") &
                                         (apr.measure == "Out-Turn")].value.iloc[0]})
        fig = go.Figure(go.Bar(x=est.index, y=est.values, showlegend=False,
                               marker=dict(color=["#9fb7d9", "#6f96cc", "#4479c0", BLUE], cornerradius=4),
                               text=[fmt(v) for v in est.values], textposition="outside", cliponaxis=False,
                               hovertemplate="%{x}: %{y:,.1f} MCHF<extra></extra>"))
        base_layout(fig, 300, legend=False)
        fig.update_yaxes(range=[min(est.values) * 1.2, 0])
        st.plotly_chart(fig, width="stretch")
        source_note("MCHF, cumulative deficit at 31 December 2025, in the order the estimates were made.",
                    f"{APR}, Figure 3, p.27; Final Budget 2026 (CERN/SPC/1275), Figure 3, p.14 (Probable).")

        st.markdown("### Slippage Scenario: Projects Keep Spending Less than Planned")
        c1, c2 = st.columns(2)
        rate = c1.slider("Execution rate of the Scientific projects line - default = 2025 actual", 70.0, 100.0,
                         round(rate_proj * 100, 1), 0.5, format="%.1f%%") / 100
        share = c2.slider("Share of the unspent amount still spent the next year - my setting", 0, 100, 100, 5,
                          format="%d%%") / 100
        sl = dec.slippage(proj, cum.loc[PY], rate, share)
        kpis([
            ("Peak deficit: CERN plan", f"{fmt(sl.cum_plan.min())} MCHF", f"reached in {sl.cum_plan.idxmin()}"),
            ("Peak deficit: with slippage", f"{fmt(sl.cum_realistic.min())} MCHF",
             f"{sgn(sl.cum_realistic.min() - sl.cum_plan.min())} vs plan"),
            ("Project spending owed after 2031", f"{fmt(sl.carry.iloc[-1])} MCHF", "carried forward, still to pay"),
            ("Real savings 2027-2031", f"{fmt(sl.saving.sum())} MCHF", "only if part of the delay is never spent"),
        ])
        xl = [year_label(y) for y in PY]
        cp = [cum[2026]] + sl.cum_plan.tolist()
        cr = [cum[2026]] + sl.cum_realistic.tolist()
        fig = go.Figure()
        fig.add_scatter(x=xl, y=cp, name="CERN plan", mode="lines+markers", line=dict(color=BLUE, width=2),
                        marker=dict(size=8), hovertemplate="CERN plan %{x}: %{y:,.1f} MCHF<extra></extra>")
        fig.add_scatter(x=xl, y=cr, name="With slippage", mode="lines+markers", line=dict(color=ORANGE, width=2, dash="dash"),
                        marker=dict(size=8, symbol="diamond"), hovertemplate="With slippage %{x}: %{y:,.1f} MCHF<extra></extra>")
        base_layout(fig, 360)
        fig.update_layout(hovermode="x unified")
        st.plotly_chart(fig, width="stretch")
        source_note("MCHF, 2026 prices. Scenario starts in 2027; revenues unchanged.",
                    f"Plan: {MTP}, Figure 2, p.32 (Scientific projects line). Rate: {APR}, p.27. "
                    "Scenario: my calculation.")
        with st.expander("Scenario Table"):
            t = sl.rename(columns={"plan": "Plan", "due": "Due", "spend": "Spent", "carry": "Carried to next year",
                                   "saving": "Real saving", "cum_plan": "Cum. deficit: plan",
                                   "cum_realistic": "Cum. deficit: with slippage"})
            t.index = [year_label(y) for y in t.index]
            st.dataframe(t.style.format("{:,.1f}"), width="stretch")

    # -------------------------------------------------------------- flexibility
    with t3:
        kpis([
            ("Personnel + energy line, 2027", f"{rigid(2027):.1%}", "share of total expenses"),
            ("Personnel + energy line, 2031", f"{rigid(2031):.1%}", "share of total expenses"),
            ("Everything else, 2027", f"{fmt(cs.loc[2027].iloc[3])} MCHF", "materials, projects, internal taxation"),
            ("Everything else, 2031", f"{fmt(cs.loc[2031].iloc[3])} MCHF",
             f"{sgn(cs.loc[2031].iloc[3] - cs.loc[2027].iloc[3])} vs 2027"),
        ])
        source_note("MCHF and % of total expenses, 2026 prices",
                    f"My calculation on {MTP}, Figure 2 (p.32) and Figures 3-6a (p.36-43).")
        st.markdown("### What the Budget Is Made of, 2026-2031")
        parts = [("Personnel (derived)", BLUE), ("Energy and centralised misc.", ORANGE),
                 ("Other (materials, projects, internal taxation)", "#9aa5b5")]
        xl = [year_label(y) for y in PY]
        fig = go.Figure()
        for name, col in parts:
            fig.add_bar(x=xl, y=cs[name], name=name, marker=dict(color=col),
                        customdata=cs[f"{name} %"], hovertemplate=f"<b>{name}</b> %{{x}}<br>%{{y:,.1f}} MCHF "
                                                                  "(%{customdata:.1%})<extra></extra>")
        fig.update_layout(barmode="stack", bargap=0.35)
        fig.update_traces(marker_line=dict(color="white", width=2))
        st.plotly_chart(base_layout(fig, 400), width="stretch")
        source_note("MCHF, 2026 prices (energy in 2027 prices). Personnel = my sum of CERN staff lines + centralised "
                    "personnel + internal mobility; not a CERN total (README data note 4).",
                    f"{MTP}, Figure 2 (p.32), Figures 3-6a (p.36-43).")
        st.markdown("- Personnel is spent almost exactly as budgeted (2025: "
                    f"{rate_pers:.1%}), so it is the hardest part to adjust in-year.\n"
                    "- The energy line rises as the accelerators restart after LS3 (MTP p.34; electricity "
                    "33.9 MCHF in 2027 to 119.0 MCHF in 2031, Table f p.22).\n"
                    "- What is left to absorb a shock is mostly project and materials spending, and it shrinks "
                    "as LS3 projects end.")


pg = st.navigation([
    st.Page(page_plan, title="Five-Year Plan", icon="📈", url_path="plan", default=True),
    st.Page(page_decision, title="Decision Support", icon="🧭", url_path="decision"),
    st.Page(page_variance, title="Budget vs Actual 2025", icon="📋", url_path="variance"),
    st.Page(page_drivers, title="Cost Drivers", icon="🔍", url_path="drivers"),
    st.Page(page_whatif, title="What-If", icon="🎚️", url_path="what-if"),
])
# The logo replaces Streamlit's arrow buttons: a click on it collapses or expands the sidebar.
st.html("""<script>
if (!window.__logoToggle) {
  window.__logoToggle = true;
  document.addEventListener("click", function (e) {
    if (!e.target.closest('[data-testid="stSidebarLogo"], [data-testid="stHeaderLogo"], [data-testid="stLogoLink"]')) return;
    e.preventDefault(); e.stopPropagation();
    var expand = document.querySelector('[data-testid="stExpandSidebarButton"]');
    var collapse = document.querySelector('[data-testid="stSidebarCollapseButton"] button');
    (expand || collapse).click();
  }, true);
  new MutationObserver(function () {
    document.querySelectorAll('[data-testid="stSidebarLogo"], [data-testid="stHeaderLogo"]').forEach(function (img) {
      img.title = document.querySelector('[data-testid="stExpandSidebarButton"]') ? "Show sidebar" : "Hide sidebar";
    });
  }).observe(document.body, {childList: true, subtree: true});
}
</script>""", unsafe_allow_javascript=True)

img = f'<img src="data:image/png;base64,{LOGO_B64}" alt="CERN logo">' if LOGO_B64 else ""
st.markdown(f'<div class="topbar">{img}<div><div class="t1">Budget Planning &amp; Variance Analysis, 2025-2031</div>'
            '<div class="t2">Independent analysis of CERN\'s published budget documents (Medium-Term Plan 2027-2031, '
            'Final Budget 2026, Annual Progress Report 2025). Not an official CERN product.</div></div></div>',
            unsafe_allow_html=True)
pg.run()
