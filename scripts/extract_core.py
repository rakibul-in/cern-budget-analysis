"""Stage 2: extract the core tables from the CERN PDFs into tidy CSV files.

Run from the project folder:
    .venv/bin/python scripts/extract_core.py

Every output row carries source_document, source_page (PDF page),
printed_page (number printed on the page) and source_table.
Rows are matched against an explicit, ordered list of expected line items,
so a missing or mis-read line stops the script instead of passing silently.
"""
from pathlib import Path
import sys

import pandas as pd

sys.path.insert(0, str(Path(__file__).parent))
from pdf_table import read_table, norm, to_number, locate  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
DATA.mkdir(exist_ok=True)

MTP = "Medium-Term Plan 2027–2031 and Draft Budget 2027.pdf"
FB26 = "Final Budget 2026.pdf"
APR = "Annual Progress Report 2025.pdf"
PAGE_OFFSET = 4  # printed page = PDF page - 4 in all three documents

# ---------------------------------------------------------------------------
# Line-item structures: (canonical name, parent, level, match prefix or None)
# level 0 = grand total. The match prefix is compared after removing spaces
# and punctuation, so letter-spaced PDF text still matches.
# ---------------------------------------------------------------------------

REV_MTP = [
    ("Revenues", None, 0, "REVENUES"),
    ("Member States' contributions", "Revenues", 1, None),
    ("Associate Member States' contributions", "Revenues", 1, None),
    ("Special contributions to HL-LHC", "Revenues", 1, None),
    ("EU contributions", "Revenues", 1, None),
    ("Additional contributions", "Revenues", 1, None),
    ("HFM, FCC, AWAKE, FAIR, Host lab, Accelerators consolidation", "Additional contributions", 2, "HFM"),
    ("External contributions to the Neutrino Platform", "Additional contributions", 2, "External contributions"),
    ("Personnel paid from third-party accounts", "Revenues", 1, None),
    ("Internal taxation", "Revenues", 1, None),
    ("Knowledge transfer", "Revenues", 1, None),
    ("Other revenues", "Revenues", 1, None),
    ("Sales and miscellaneous", "Other revenues", 2, None),
    ("SCOAP3 revenues", "Other revenues", 2, None),
    ("CERN openlab revenues", "Other revenues", 2, None),
    ("Donations", "Other revenues", 2, None),
    ("Financial revenues", "Other revenues", 2, None),
    ("In-kind (theoretical interest on FIPOI loan)", "Other revenues", 2, "In-kind"),
    ("Housing fund", "Other revenues", 2, None),
]

REV_APR = [
    ("Revenues", None, 0, "REVENUES"),
    ("Member States' contributions", "Revenues", 1, None),
    ("Special membership contribution from Slovenia", "Revenues", 1, None),
    ("Candidates' for Accession contributions", "Revenues", 1, None),
    ("Associate Member States' contributions", "Revenues", 1, None),
    ("Special contributions to HL-LHC", "Revenues", 1, "Special contributions to the HL-LHC"),
    ("EU contributions", "Revenues", 1, None),
    ("Additional contributions", "Revenues", 1, None),
    ("HFM, FCC, AWAKE, FAIR, Host lab, Accelerators consolidation", "Additional contributions", 2, "HFM"),
    ("External contributions to the Neutrino Platform", "Additional contributions", 2, "External contributions"),
    ("Personnel paid from third-party accounts", "Revenues", 1, None),
    ("Internal taxation", "Revenues", 1, None),
    ("Knowledge transfer", "Revenues", 1, None),
    ("Other revenues", "Revenues", 1, None),
    ("Sales and miscellaneous", "Other revenues", 2, None),
    ("SCOAP3 revenues", "Other revenues", 2, None),
    ("CERN openlab revenues", "Other revenues", 2, "Openlab revenues"),
    ("Donations", "Other revenues", 2, None),
    ("Financial revenues", "Other revenues", 2, None),
    ("In-kind (theoretical interest on FIPOI loan)", "Other revenues", 2, "In-kind"),
    ("Housing fund", "Other revenues", 2, None),
]

REV_FB = [
    ("Revenues", None, 0, "REVENUES"),
    ("Member States' contributions", "Revenues", 1, None),
    ("Special membership contribution from Slovenia", "Revenues", 1, None),
    ("Associate Member States' contributions", "Revenues", 1, None),
    ("Special contributions to HL-LHC", "Revenues", 1, None),
    ("EU contributions", "Revenues", 1, None),
    ("Additional contributions", "Revenues", 1, None),
    ("HFM, FCC, AWAKE, FAIR, Host lab, Accelerators consolidation", "Additional contributions", 2, "HFM"),
    ("External contributions to the Neutrino Platform", "Additional contributions", 2, "External contributions"),
    ("Personnel paid from third-party accounts", "Revenues", 1, None),
    ("Internal taxation", "Revenues", 1, None),
    ("Knowledge transfer", "Revenues", 1, None),
    ("Other revenues", "Revenues", 1, None),
    ("Sales and miscellaneous", "Other revenues", 2, None),
    ("SCOAP3 revenues", "Other revenues", 2, None),
    ("CERN openlab revenues", "Other revenues", 2, None),
    ("Donations", "Other revenues", 2, None),
    ("Financial revenues", "Other revenues", 2, None),
    ("In-kind (theoretical interest on FIPOI loan)", "Other revenues", 2, "In-kind"),
    ("Housing fund", "Other revenues", 2, None),
    ("FIPOI revenues", "Other revenues", 2, None),
]

# Expense structure shared by the three documents (common top part)
_EXP_TOP = [
    ("Expenses", None, 0, "EXPENSES"),
    ("Running of scientific programmes and support", "Expenses", 1, None),
    ("Scientific programmes", "Running of scientific programmes and support", 2, None),
    ("Accelerator programme", "Scientific programmes", 3, None),
    ("Experiments and research programme", "Scientific programmes", 3, None),
    ("Infrastructure and services", "Running of scientific programmes and support", 2, None),
    ("General infrastructure and services", "Infrastructure and services", 3, "General infrastructure"),
    ("Site facilities", "Infrastructure and services", 3, "Site facilities"),
    ("Centralised expenses", "Infrastructure and services", 3, None),
    ("Centralised personnel expenses", "Centralised expenses", 4, None),
    ("Internal taxation", "Centralised expenses", 4, None),
    ("Internal mobility, personnel paid from third-party accounts", "Centralised expenses", 4, "Internal mobility"),
    ("Energy, water, helium and nitrogen, insurance, postal, misc.", "Centralised expenses", 4, "Energy, water"),
    ("Interest, bank and financial expenses, in-kind", "Centralised expenses", 4, "Interest, bank"),
    ("Scientific projects", "Expenses", 1, "Scientific projects"),
    ("LHC upgrades", "Scientific projects", 2, None),
    ("HL-LHC upgrade", "LHC upgrades", 3, None),
    ("LHC detector upgrades (Phase 1) and consolidation", "LHC upgrades", 3, "LHC detector upgrades (Phase"),
    ("LHC detector upgrades (Phase 2) and R&D", "LHC upgrades", 3, "LHC detector upgrades (Phase"),
]

EXP_MTP = _EXP_TOP + [
    ("Future colliders studies", "Scientific projects", 2, None),
    ("Future Circular Collider", "Future colliders studies", 3, None),
    ("LEP3, Linear Collider, Muon Collider", "Future colliders studies", 3, "LEP3"),
    ("High-energy frontier", "Future colliders studies", 3, None),
    ("Accelerator technologies and R&D", "Scientific projects", 2, None),
    ("R&D for future detectors", "Scientific projects", 2, None),
    ("Scientific diversity projects", "Scientific projects", 2, None),
    ("Neutrino Platform", "Scientific diversity projects", 3, None),
    ("Physics Beyond Colliders", "Scientific diversity projects", 3, None),
    ("High-Intensity ECN3", "Scientific diversity projects", 3, None),
    ("SHiP", "Scientific diversity projects", 3, None),
    ("Computing R&D, support for external facilities", "Scientific diversity projects", 3, "Computing R&D"),
    ("Artificial Intelligence Initiative", "Scientific diversity projects", 3, None),
]

EXP_APR = _EXP_TOP + [
    ("Future colliders studies", "Scientific projects", 2, "Future collider studies"),
    ("Linear collider", "Future colliders studies", 3, None),
    ("Future Circular Collider", "Future colliders studies", 3, None),
    ("Muon colliders", "Future colliders studies", 3, None),
    ("Accelerator technologies and R&D", "Scientific projects", 2, None),
    ("R&D for future detectors", "Scientific projects", 2, None),
    ("Scientific diversity projects", "Scientific projects", 2, None),
    ("Neutrino Platform", "Scientific diversity projects", 3, None),
    ("Physics Beyond Colliders", "Scientific diversity projects", 3, None),
    ("SHiP", "Scientific diversity projects", 3, None),
    ("High-Intensity ECN3", "Scientific diversity projects", 3, None),
    ("Computing R&D, support for external facilities", "Scientific diversity projects", 3, "Computing R&D"),
]

EXP_FB = _EXP_TOP + [
    ("Future colliders studies", "Scientific projects", 2, None),
    ("CLIC", "Future colliders studies", 3, None),
    ("Alternative collider option", "Future colliders studies", 3, None),
    ("Future Circular Collider", "Future colliders studies", 3, None),
    ("Muon colliders", "Future colliders studies", 3, None),
    ("Accelerator technologies and R&D", "Scientific projects", 2, None),
    ("R&D for future detectors", "Scientific projects", 2, None),
    ("Scientific diversity projects", "Scientific projects", 2, None),
    ("Neutrino Platform", "Scientific diversity projects", 3, None),
    ("Physics Beyond Colliders", "Scientific diversity projects", 3, None),
    ("High-Intensity ECN3", "Scientific diversity projects", 3, None),
    ("SHiP", "Scientific diversity projects", 3, None),
    ("Computing R&D, support for external facilities", "Scientific diversity projects", 3, "Computing R&D"),
]

BALANCE = [
    ("Annual balance", None, 0, "Annual balance"),
    ("Recapitalisation Pension Fund", None, 0, "Recapitalisation"),
    ("Annual balance allocated to budget deficit", None, 0, "Annual balance allocated"),
    ("Cumulative budget balance (31 Dec)", None, 0, "Cumulative balance"),
]

MATERIALS_APR = [
    ("Materials expenses", "Total materials", 1, None),
    ("Goods, consumables and supplies", "Materials expenses", 2, "Goods, consumables"),
    ("Industrial services", "Materials expenses", 2, None),
    ("Service contracts", "Industrial services", 3, None),
    ("Temporary labour", "Industrial services", 3, None),
    ("Electricity, heating gas and water", "Materials expenses", 2, None),
    ("Helium and nitrogen", "Materials expenses", 2, None),
    ("Fellows and graduates", "Materials expenses", 2, None),
    ("Associated Members of the personnel", "Materials expenses", 2, "Associated Members"),
    ("Other overheads", "Materials expenses", 2, "Other overheads"),
    ("Consultancy", "Other overheads", 3, "Consultancy"),
    ("Contributions to collaborations", "Other overheads", 3, "Contributions to collaborations"),
    ("Miscellaneous", "Other overheads", 3, "Miscellaneous"),
    ("Interest and financial costs", "Total materials", 1, None),
    ("In-kind (FIPOI interest 0%)", "Interest and financial costs", 2, "In-kind"),
    ("Short-term interest", "Interest and financial costs", 2, None),
    ("Other financial expenses", "Interest and financial costs", 2, None),
    ("Total materials", None, 0, "TOTAL MATERIALS"),
]

PERSONNEL_APR = [
    ("Staff members", "Total personnel", 1, None),
    ("Basic salaries (including saved leave)", "Staff members", 2, "Basic salaries (including"),
    ("Basic salaries", "Basic salaries (including saved leave)", 3, "Basic salaries"),
    ("Performance payment (non-pensionable)", "Basic salaries (including saved leave)", 3, "Performance payment"),
    ("Contribution to saved leave schemes", "Basic salaries (including saved leave)", 3, "Contribution to saved"),
    ("Annual variation - paid leave", "Staff members", 2, "Annual variation"),
    ("Allowances", "Staff members", 2, None),
    ("Non-resident allowances / international indemnities", "Allowances", 3, "Non-resident"),
    ("Family and child allowances", "Allowances", 3, None),
    ("Special allowances", "Allowances", 3, None),
    ("Overtime", "Allowances", 3, None),
    ("Various allowances", "Allowances", 3, None),
    ("Social contributions", "Staff members", 2, None),
    ("Pension Fund", "Social contributions", 3, None),
    ("Health insurance", "Social contributions", 3, None),
    ("Centralised personnel budget", "Total personnel", 1, None),
    ("Centralised personnel expenses", "Centralised personnel budget", 2, None),
    ("Installation, recruitment and termination of contracts", "Centralised personnel expenses", 3, "Installation, recruitment"),
    ("Installation and removal costs", "Installation, recruitment and termination of contracts", 4, "Installation and removal"),
    ("Termination allowances", "Installation, recruitment and termination of contracts", 4, None),
    ("Contribution to health insurance for pensioners incl. long-term care", "Centralised personnel expenses", 3, "Contribution to health insurance for pensioners incl"),
    ("Contribution to health insurance for pensioners", "Contribution to health insurance for pensioners incl. long-term care", 4, "Contribution to health"),
    ("Contribution to long-term care for pensioners", "Contribution to health insurance for pensioners incl. long-term care", 4, "Contribution to long-term"),
    ("Internal taxation", "Centralised personnel budget", 2, None),
    ("Total personnel", None, 0, "TOTAL PERSONNEL"),
]

ENERGY_APR = [
    ("Energy and water (baseload)", "Total energy", 1, None),
    ("Electricity (baseload)", "Energy and water (baseload)", 2, "Electricity"),
    ("Heating oil and gas", "Energy and water (baseload)", 2, None),
    ("Water and waste water", "Energy and water (baseload)", 2, None),
    ("Energy for basic programmes", "Total energy", 1, None),
    ("Experimental areas", "Energy for basic programmes", 2, None),
    ("CERN Data Center", "Energy for basic programmes", 2, None),
    ("Accelerators", "Energy for basic programmes", 2, None),
    ("AD", "Accelerators", 3, None),
    ("PS", "Accelerators", 3, None),
    ("SPS", "Accelerators", 3, None),
    ("LHC", "Energy for basic programmes", 2, None),
    ("Total energy", None, 0, "TOTAL ENERGY"),
]


def match_rows(parsed, structure, where):
    """Match parsed rows to the expected structure, in order."""
    out, i = [], 0
    for name, parent, level, key in structure:
        k = norm(key or name)
        found = None
        for j in range(i, len(parsed)):
            if norm(parsed[j]["label"]).startswith(k):
                found = j
                break
        if found is None:  # label printed on a neighbouring line (wrapped / offset)
            for j in range(i, len(parsed)):
                if any(norm(l).startswith(k) for l in parsed[j]["label_lines"]):
                    found = j
                    break
        if found is None:
            raise SystemExit(f"[{where}] could not find line item: {name!r}")
        out.append((name, parent, level, parsed[found]))
        i = found + 1
    return out


def tidy(matched, columns, meta):
    """columns: {col_index: dict(year=, measure=, unit=, precision=)}"""
    recs = []
    for order, (name, parent, level, row) in enumerate(matched):
        for ci, col in columns.items():
            raw = row["values"].get(ci)
            if raw is None:
                continue
            published = to_number(raw)
            unit_pub = col["unit"]
            # Decision (Stage 2): all money in MCHF. kCHF tables are divided by 1,000 and
            # kept at full precision; the original figure stays in value_as_published.
            v = published / 1000 if unit_pub == "kCHF" else published
            unit = "MCHF" if unit_pub == "kCHF" else unit_pub
            recs.append({
                "line_item": name,
                "label_in_source": row["label"],
                "parent": parent or "",
                "level": level,
                "row_order": order,
                "year": col["year"],
                "measure": col["measure"],
                "value": v,
                "unit": unit,
                "value_as_published": published,
                "unit_as_published": unit_pub,
                "price_basis": col.get("price_basis", ""),
                "precision": col.get("precision", ""),
                **meta,
            })
    return recs


def meta(doc, page, table):
    return {"source_document": doc.replace(".pdf", ""), "source_page": page,
            "printed_page": page - PAGE_OFFSET if page > PAGE_OFFSET else None, "source_table": table}


# ---------------------------------------------------------------------------
# 1-3. MTP five-year plan (p.28 revenues, p.32 expenses & balance)
# ---------------------------------------------------------------------------
def mtp_columns(edges_years, unit="MCHF"):
    cols = {}
    for i, y in enumerate(edges_years):
        if y is None:
            continue
        measure = "Revised Budget" if y == 2026 else ("Draft Budget" if y == 2027 else "MTP plan")
        cols[i] = dict(year=y, measure=measure, unit=unit,
                       price_basis="2026 prices", precision="0.1" if y <= 2031 else "1")
    return cols


MTP_YEARS = [2026, 2027, 2028, 2029, 2030, 2031, None, 2032, 2033, 2034, 2035, 2036, None]
TOTAL_COLS = {6: "Total 2026-2031", 12: "Total 2026-2036"}


def run_mtp():
    out = {}
    # revenues p.28
    edges = [388.3, 426.3, 460.9, 495.3, 529.9, 564.3, 593.7, 625.3, 656.8, 688.3, 719.8, 751.3, 783.6]
    rows = read_table(MTP, 32, edges, label_x=(0, 380), y_range=(140, 380))
    m = match_rows(rows, REV_MTP, "MTP p32")
    out["revenues"] = tidy(m, mtp_columns(MTP_YEARS), meta(MTP, 32, "Figure 1: Anticipated revenues"))
    totals = [dict(line_item=n, column=TOTAL_COLS[c], published_value=to_number(r["values"][c]),
                   unit="MCHF", **meta(MTP, 32, "Figure 1: Anticipated revenues"))
              for n, _, _, r in m for c in TOTAL_COLS if c in r["values"]]

    # expenses + balance p.32
    edges = [418.4, 449.7, 481.0, 512.3, 543.6, 574.9, 612.5, 639.4, 666.4, 693.4, 720.4, 747.4, 784.9]
    rows = read_table(MTP, 36, edges, label_x=(0, 405), y_range=(140, 460))
    m = match_rows(rows, EXP_MTP, "MTP p36 expenses")
    note = "Energy and water in 2027 prices (MTP p.32 footnote 1)"
    recs = tidy(m, mtp_columns(MTP_YEARS), meta(MTP, 36, "Figure 2: Estimated expenses and budget balances"))
    for r in recs:
        if r["line_item"].startswith("Energy, water"):
            r["price_basis"] = "2027 prices (energy and water)"
    out["expenses"] = recs
    totals += [dict(line_item=n, column=TOTAL_COLS[c], published_value=to_number(r["values"][c]),
                    unit="MCHF", **meta(MTP, 36, "Figure 2: Estimated expenses and budget balances"))
               for n, _, _, r in m for c in TOTAL_COLS if c in r["values"]]

    rows = read_table(MTP, 36, edges, label_x=(0, 405), y_range=(460, 515))
    m = match_rows(rows, BALANCE, "MTP p36 balance")
    bal = tidy(m, mtp_columns(MTP_YEARS), meta(MTP, 36, "Figure 2: Estimated expenses and budget balances"))
    # Opening cumulative deficit at 31/12/2025, printed in the label area of the same row
    bal.append({"line_item": "Cumulative budget balance (31 Dec)", "label_in_source": "-Cumulative balance (at 31/12 of the year) - 220.4",
                "parent": "", "level": 0, "row_order": 3, "year": 2025,
                "measure": "Out-turn (opening balance)", "value": -220.4, "unit": "MCHF", "value_as_published": -220.4, "unit_as_published": "MCHF",
                "price_basis": "", "precision": "0.1",
                **meta(MTP, 36, "Figure 2: Estimated expenses and budget balances"),
                "note": "Cumulative budget deficit at 31/12/2025 per Financial Statements 2025 (CERN/FC/7008 p.23), MTP p.32 footnote 3"})
    out["balance"] = bal
    out["totals"] = totals
    return out


# ---------------------------------------------------------------------------
# 4-5. APR 2025 variance (p.24 revenues, p.27 expenses, p.38/40/43 nature)
# ---------------------------------------------------------------------------
def apr_columns(unit, with_usage):
    base = {0: "Final Budget", 1: "Revised Budget", 2: "Out-Turn"}
    cols = {i: dict(year=2025, measure=m, unit=unit, price_basis="2025 prices") for i, m in base.items()}
    if with_usage:
        cols[3] = dict(year=2025, measure="Budget usage (published)", unit="%", price_basis="2025 prices")
        cols[4] = dict(year=2025, measure="Variance vs Revised (published)", unit=unit, price_basis="2025 prices")
        cols[5] = dict(year=2025, measure="Variance vs Revised % (published)", unit="%", price_basis="2025 prices")
    else:
        cols[3] = dict(year=2025, measure="Variance vs Revised (published)", unit=unit, price_basis="2025 prices")
        cols[4] = dict(year=2025, measure="Variance vs Revised % (published)", unit="%", price_basis="2025 prices")
    return cols


def run_apr():
    recs = []
    edges = [436, 517, 598, 679, 760]
    rows = read_table(APR, 28, edges, label_x=(0, 420), y_range=(175, 430))
    for r in tidy(match_rows(rows, REV_APR, "APR p28"), apr_columns("MCHF", False),
                  meta(APR, 28, "Figure 2: Total Revenues")):
        recs.append({"section": "Revenues", **r})

    edges = [458, 539, 620, 701, 782]
    rows = read_table(APR, 31, edges, label_x=(0, 430), y_range=(160, 445))
    for r in tidy(match_rows(rows, EXP_APR, "APR p31 expenses"), apr_columns("MCHF", False),
                  meta(APR, 31, "Figure 3: Total Expenses by Activity and Balance")):
        recs.append({"section": "Expenses", **r})
    rows = read_table(APR, 31, edges, label_x=(0, 430), y_range=(455, 495))
    bal = tidy(match_rows(rows, BALANCE, "APR p31 balance"), apr_columns("MCHF", False),
               meta(APR, 31, "Figure 3: Total Expenses by Activity and Balance"))
    for r in bal:
        recs.append({"section": "Balance", **r})
    programme = recs

    nature = []
    edges = [382, 454, 526, 599, 662, 724]
    rows = read_table(APR, 42, edges, label_x=(205, 345), y_range=(180, 370))
    for r in tidy(match_rows(rows, MATERIALS_APR, "APR p42"), apr_columns("kCHF", True),
                  meta(APR, 42, "Figure 9: Materials expenses by nature")):
        nature.append({"category": "Materials", **r})
    edges = [417, 466, 540, 590, 638, 687]
    rows = read_table(APR, 44, edges, label_x=(0, 400), y_range=(160, 455))
    for r in tidy(match_rows(rows, PERSONNEL_APR, "APR p44"), apr_columns("kCHF", True),
                  meta(APR, 44, "Figure 11: Personnel expenses by nature")):
        nature.append({"category": "Personnel", **r})
    edges = [324, 412, 490, 573, 656, 732]
    rows = read_table(APR, 47, edges, label_x=(0, 300), y_range=(185, 330))
    for r in tidy(match_rows(rows, ENERGY_APR, "APR p47"), apr_columns("MCHF", True),
                  meta(APR, 47, "Figure 13: Expenses - energy and water")):
        nature.append({"category": "Energy and water (memo: part of materials)", **r})
    return programme, nature


# ---------------------------------------------------------------------------
# 6. Final Budget 2026 (p.10 revenues, p.14 expenses & balance)
# ---------------------------------------------------------------------------
FB_COLS = {0: dict(year=2025, measure="Probable (FB26)", unit="MCHF", price_basis="2025 prices"),
           1: dict(year=2026, measure="Final Budget", unit="MCHF", price_basis="2026 prices"),
           2: dict(year=2026, measure="Variation vs 2025 Probable % (published)", unit="%", price_basis="")}


def run_fb():
    recs = []
    rows = read_table(FB26, 14, [514, 615, 705], label_x=(0, 420), y_range=(155, 460))
    for r in tidy(match_rows(rows, REV_FB, "FB p14"), FB_COLS, meta(FB26, 14, "Figure 2: Overview of revenues")):
        recs.append({"section": "Revenues", **r})
    rows = read_table(FB26, 18, [619, 688, 770], label_x=(180, 560), y_range=(140, 445))
    for r in tidy(match_rows(rows, EXP_FB, "FB p18 expenses"), FB_COLS,
                  meta(FB26, 18, "Figure 3: Overview of expenses and budget balances")):
        recs.append({"section": "Expenses", **r})
    rows = read_table(FB26, 18, [619, 688, 770], label_x=(180, 560), y_range=(455, 500))
    for r in tidy(match_rows(rows, BALANCE, "FB p18 balance"), FB_COLS,
                  meta(FB26, 18, "Figure 3: Overview of expenses and budget balances")):
        if r["measure"].startswith("Variation"):
            continue  # FB26 prints "0.00 %" in the variation column of balance rows: not meaningful, skipped
        recs.append({"section": "Balance", **r})
    recs.append({"section": "Balance", "line_item": "Cumulative budget balance (31 Dec)",
                 "label_in_source": "-Cumulative balance (at 31/12 of the year) - 200.3", "parent": "", "level": 0,
                 "row_order": 3, "year": 2024, "measure": "Actual (opening balance)", "value": -200.3,
                 "unit": "MCHF", "value_as_published": -200.3, "unit_as_published": "MCHF", "price_basis": "", "precision": "0.1",
                 **meta(FB26, 18, "Figure 3: Overview of expenses and budget balances"),
                 "note": "Cumulative budget deficit at 31/12/2024 per Financial Statements 2024, FB26 p.14 footnote 2"})
    return recs


# ---------------------------------------------------------------------------
# 7. Drivers: MTP Table f (p.22) parsed; indexation rates typed from text
# ---------------------------------------------------------------------------
TABLE_F = [
    ("Market price purchase", "€/MWh"),
    ("CEE", "€/MWh"),
    ("Capacity", "€/MWh"),
    ("Transmission", "€/MWh"),
    ("PPA including aggregation", "€/MWh"),
    ("CERN average electricity cost", "€/MWh"),
    ("Total electricity cost", "MCHF"),
]


def run_drivers():
    recs = []
    edges_years = list(range(2026, 2037))
    # Table f is a simple text table: read it line by line from the page text.
    import pdfplumber
    with pdfplumber.open(locate(MTP)) as pdf:
        lines = pdf.pages[25].extract_text().splitlines()
    for name, unit in TABLE_F:
        line = next(l for l in lines if norm(l).startswith(norm(name)))
        nums = line[len(line) - len(line.lstrip()):].split()[-11:]
        for y, v in zip(edges_years, nums):
            recs.append({"driver": f"Electricity: {name}", "year": y, "value": float(v), "unit": unit,
                         "basis": "CERN assumption", **meta(MTP, 26, "Table f: Electricity tariffs and expenses"),
                         "note": "Tariff of 65 €/MWh used from 2029 (MTP p.22 comments)" if name == "Market price purchase" else ""})
    manual = [
        ("Indexation of Member/Associate Member State contributions", 2026, 0.39, "%", 1, "Cover page (resolution)",
         "Indexation in line with the 'corridor principle' (CERN/FC/5644-CERN/3023)"),
        ("Cost-variation index: personnel budget", 2026, 1.24, "%", 8, "Introduction: Changes in expenses",
         "Subject to Council approval (CERN/FC/6962-CERN/3953)"),
        ("Cost-variation index: materials budget", 2026, -0.26, "%", 8, "Introduction: Changes in expenses",
         "Subject to Council approval (CERN/FC/6962-CERN/3953)"),
        ("Cost-variation index: energy (overall impact)", 2026, 8.0, "%", 31, "Comments on Figure 7",
         "'overall impact on energy of +8% as shown in the Cost-Variation Index for 2026'"),
    ]
    for d, y, v, u, p, t, n in manual:
        recs.append({"driver": d, "year": y, "value": v, "unit": u, "basis": "CERN (Final Budget 2026)",
                     **meta(FB26, p, t), "note": n})
    recs.append({"driver": "Recapitalisation of Pension Fund (annual)", "year": "2026-2036", "value": -60.0,
                 "unit": "MCHF", "basis": "CERN plan", **meta(MTP, 36, "Figure 2: Estimated expenses and budget balances"),
                 "note": "Constant -60.0 MCHF in every plan year"})
    recs.append({"driver": "Price basis of MTP plan years", "year": "2027-2036", "value": None, "unit": "",
                 "basis": "CERN plan", **meta(MTP, 36, "Figure 2: Estimated expenses and budget balances"),
                 "note": "All plan years in constant 2026 prices; energy and water in 2027 prices; no cost-variation index applied to future years"})
    return recs


def save(records, name):
    df = pd.DataFrame(records)
    if "note" not in df.columns:
        df["note"] = ""
    df.to_csv(DATA / name, index=False)
    print(f"{name:34s} {len(df):5d} rows")
    return df


if __name__ == "__main__":
    mtp = run_mtp()
    save(mtp["revenues"], "revenues_plan.csv")
    save(mtp["expenses"], "expenses_plan.csv")
    save(mtp["balance"], "balance_plan.csv")
    save(mtp["totals"], "mtp_published_row_totals.csv")
    programme, nature = run_apr()
    save(programme, "variance_2025_programme.csv")
    save(nature, "variance_2025_nature.csv")
    save(run_fb(), "budget_2026_final.csv")
    save(run_drivers(), "drivers.csv")
