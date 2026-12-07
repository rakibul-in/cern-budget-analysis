"""Position-based table reader for the CERN budget PDFs.

pdfplumber returns every word on a page with its x/y position. In these tables
numbers are right-aligned, so every column has a fixed right edge (x1). We:
  1. split words into a label zone (left) and a number zone (right);
  2. glue number fragments back together: "1" + "463.2" -> "1463.2", and
     letter-spaced fragments such as "-" "8" "1" "." "8" -> "-81.8";
  3. group words into lines by vertical position, and attach each line of
     numbers to the nearest label line (some labels sit 2-4 pt above their
     numbers, and some wrap onto two lines);
  4. put each number in the column whose right edge is closest.
"""
import re
from pathlib import Path

import pdfplumber

NUM = re.compile(r"^-?\d+(\.\d+)?%?$")
SUPERSCRIPTS = "¹²³⁴⁵⁶⁷⁸⁹⁰"


def _lines(words, tol=3.0):
    """Group words into lines by their 'top' coordinate."""
    lines = []
    for w in sorted(words, key=lambda w: w["top"]):
        if lines and abs(w["top"] - lines[-1]["top"]) <= tol:
            lines[-1]["words"].append(w)
        else:
            lines.append({"top": w["top"], "words": [w]})
    for ln in lines:
        ln["words"].sort(key=lambda w: w["x0"])
    return lines


def _glue(words, max_gap=3.6):
    """Join horizontally adjacent fragments in the number zone."""
    out = []
    for w in words:
        if out and 0 <= w["x0"] - out[-1]["x1"] < max_gap or (out and w["x0"] < out[-1]["x1"]):
            p = out[-1]
            out[-1] = dict(p, text=p["text"] + w["text"], x1=max(p["x1"], w["x1"]))
        else:
            out.append(dict(w))
    return out


def clean_label(text):
    return " ".join(text.translate({ord(c): None for c in SUPERSCRIPTS}).split()).strip(" -")


def norm(label):
    """Normalised key for matching labels: lowercase letters/digits only."""
    t = label.lower().translate({ord(c): None for c in SUPERSCRIPTS})
    return re.sub(r"[^a-z0-9]", "", t)


ROOT = Path(__file__).resolve().parent.parent


def locate(name):
    """Find a source PDF: first in sources/ (as in the GitHub repository), then in the project root."""
    for cand in (ROOT / "sources" / Path(name).name, ROOT / Path(name).name):
        if cand.exists():
            return cand
    raise FileNotFoundError(f"{Path(name).name} not found in sources/ or the project root")


def read_table(pdf_path, page_no, col_edges, label_x=(0, 400), num_xmin=None,
               y_range=None, attach_tol=7.0, edge_tol=12.0):
    """Read one table region.

    page_no   : 1-based PDF page number
    col_edges : right edges (x1) of the numeric columns, left to right
    label_x   : (xmin, xmax) of the label zone
    num_xmin  : words with x0 >= num_xmin are treated as the number zone
                (default: 40 pt left of the first column edge)
    Returns a list of dicts {label, values{col_index: str}, top}.
    """
    num_xmin = (col_edges[0] - 40) if num_xmin is None else num_xmin
    with pdfplumber.open(locate(pdf_path)) as pdf:
        words = pdf.pages[page_no - 1].extract_words(x_tolerance=1.5)
    if y_range:
        words = [w for w in words if y_range[0] <= w["top"] <= y_range[1]]

    lab_words = [w for w in words if w["x0"] >= label_x[0] and w["x1"] <= label_x[1]
                 and w["x0"] < num_xmin]
    num_words = [w for w in words if w["x0"] >= num_xmin]

    label_lines = _lines(lab_words)
    for ln in label_lines:
        ln["text"] = clean_label(" ".join(w["text"] for w in ln["words"]))

    rows = []
    for ln in _lines(num_words):
        toks = [t for t in _glue(ln["words"]) if NUM.match(t["text"])]
        if not toks:
            continue
        vals = {}
        for t in toks:
            i = min(range(len(col_edges)), key=lambda k: abs(col_edges[k] - t["x1"]))
            if abs(col_edges[i] - t["x1"]) <= edge_tol:
                vals[i] = t["text"]
        if not vals:
            continue
        # nearest label line (labels may sit a few points above the numbers)
        cands = [l for l in label_lines if abs(l["top"] - ln["top"]) <= attach_tol and l["text"]]
        label = ""
        if cands:
            best = min(cands, key=lambda l: abs(l["top"] - ln["top"]))
            label = best["text"]
            # wrapped label: a label-only line directly above/below that has no numbers
        rows.append({"label": label, "values": vals, "top": round(ln["top"], 1),
                     "label_lines": [l["text"] for l in label_lines
                                     if -14 <= l["top"] - ln["top"] <= 14]})
    return rows


def to_number(text):
    return float(text.replace("%", ""))
