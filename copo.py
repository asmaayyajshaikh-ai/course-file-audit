"""Competency / performance-indicator percentages for each CO, and the CO-PO levels calculated from them.
Mirrors the template's own formulas (indicator % -> competency average -> PO average -> level 0-3). No Streamlit here."""
import re, copy
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
VERSION = "2026-12-24-1"

PO_KEYS = [f"PO{i}" for i in range(1, 12)] + ["PSO1", "PSO2"]
BLOCKS = [("D", "E", "F", "G"), ("H", "I", "J", "K"), ("L", "M", "N", "O"), ("P", "Q", "R", "S"), ("T", "U", "V", "W"), ("X", "Y", "Z", "AA")]
REP = {0: 0, 1: 40, 2: 60, 3: 80}                      # a percentage that gives each level
STOP = set("""this that with from into using their these those which have been being such other than then also any all can able
ability apply applies applying demonstrate demonstrates demonstrated identify identifies understand used uses given various different
appropriate specific based engineering engineer problem problems solve solving students student course knowledge concepts concept""".split())


def level_of(pct):
    return 0 if pct < 30 else 1 if pct < 50 else 2 if pct < 70 else 3


def read_structure(ws):
    """PO blocks, competency blocks and indicators of the template's Comp-Indicator sheet."""
    starts = []
    for r in range(5, 130):
        a = ws.cell(r, 1).value
        if a not in (None, ""):
            starts.append((r, f"PO{int(float(a))}" if isinstance(a, (int, float)) else str(a).strip()))
    last = max(r for r in range(5, 130) if ws.cell(r, 3).value not in (None, ""))
    pos = {k: (s, (starts[i + 1][0] - 1 if i + 1 < len(starts) else last)) for i, (s, k) in enumerate(starts)}
    comps = []
    for k, (s, e) in pos.items():
        rows = [r for r in range(s, e + 1) if ws.cell(r, 2).value not in (None, "")]
        comps += [(r, (rows[i + 1] - 1 if i + 1 < len(rows) else e), k) for i, r in enumerate(rows)]
    inds = [{"row": r, "po": k, "text": str(ws.cell(r, 3).value), "comp": str(ws.cell(cs, 2).value)}
            for cs, ce, k in comps for r in range(cs, ce + 1) if ws.cell(r, 3).value]
    return {"pos": pos, "comps": comps, "inds": inds, "last": last}


def _toks(text):
    return {w[:5] for w in re.findall(r"[a-z]{4,}", str(text).lower()) if w not in STOP}


def _base(po, L, prac):
    L = max(1, min(6, int(L)))
    return {"PO1": min(90, 45 + 10 * L), "PO2": {1: 10, 2: 25, 3: 50, 4: 65, 5: 75, 6: 80}[L], "PO3": {1: 0, 2: 5, 3: 20, 4: 35, 5: 55, 6: 70}[L],
            "PO4": {1: 0, 2: 5, 3: 15, 4: 40, 5: 55, 6: 60}[L], "PO5": (40 + 8 * L) if prac else (10 + 5 * L), "PO6": 30 if prac else 20,
            "PO7": 20, "PO8": 50 if prac else 20, "PO9": 40 if prac else 20, "PO10": (30 if prac else 10) + (10 if L >= 5 else 0),
            "PO11": 40 + 5 * L, "PSO1": 15 + 5 * L, "PSO2": 15 + 5 * L}[po]


def draft(cos, units, practicals, course_name, struct, has_practical):
    """pct[k][row] = how far CO k+1 covers each performance indicator (0-100): Bloom level sets the strength for each PO,
    and words shared between the CO / its units and the indicator wording raise or lower it."""
    out = []
    for k, co in enumerate(cos, 1):
        tag = f"CO{k}"
        blob = co["text"] + " " + course_name + " " + " ".join(u.get("title", "") + " " + u.get("content", "")[:400] for u in units if tag in re.findall(r"CO\d+", u.get("co", "")))
        blob += " " + " ".join(p["name"] for p in practicals if tag in re.findall(r"CO\d+", p.get("co", "")))
        ct = _toks(blob); pct = {}
        for ind in struct["inds"]:
            rel = min(1.0, len(ct & _toks(ind["text"] + " " + ind["comp"])) / 3)
            b = _base(ind["po"], co["bl"], has_practical)
            v = b * ((0.5 + rel) if ind["po"].startswith("PSO") else (0.7 + 0.6 * rel)) if b > 5 else 0
            pct[ind["row"]] = int(max(0, min(100, 5 * round(v / 5))))
        out.append(pct)
    return out


def levels(pct, struct):
    """[{PO key: level 0-3}] for each CO, calculated the way the sheet does."""
    res = []
    for pc in pct:
        d = {}
        for k, (s, e) in struct["pos"].items():
            comp_avgs = []
            for cs, ce, kk in struct["comps"]:
                if kk == k:
                    vals = [pc[r] for r in range(cs, ce + 1) if r in pc]
                    if vals: comp_avgs.append(sum(vals) / len(vals))
            d[k] = level_of(sum(comp_avgs) / len(comp_avgs)) if comp_avgs else 0
        res.append(d)
    return res


def apply_overrides(pct, struct, desired):
    """desired[k][PO] = 0-3 chosen by the faculty. Where it differs from the calculated level, set that CO's indicators of the PO to a typical %."""
    cur = levels(pct, struct); new = [dict(p) for p in pct]
    for k, row in enumerate(desired):
        for po, lv in row.items():
            if po in struct["pos"] and lv != cur[k][po]:
                s, e = struct["pos"][po]
                for ind in struct["inds"]:
                    if ind["po"] == po: new[k][ind["row"]] = REP[lv]
    return new


def _set(ws, addr, value):
    """Write a cell, skipping the hidden cells of a merged range."""
    c = ws[addr]
    if type(c).__name__ != "MergedCell": c.value = value


def write_sheet(ws, pct, struct):
    """Write the percentages and the formulas into the template's Comp-Indicator sheet (CO1-CO6 blocks)."""
    n = len(pct); last = struct["last"]
    if n > 4:                                            # the template has 4 CO blocks: copy block 4's look for CO5 / CO6
        for k in range(4, n):
            for off in range(4):
                src, dst = BLOCKS[3][off], BLOCKS[k][off]
                ws.column_dimensions[dst].width = ws.column_dimensions[src].width or 6
                for r in range(1, last + 1):
                    a, b = ws[f"{src}{r}"], ws[f"{dst}{r}"]
                    b._style = copy.copy(a._style)
            ws.merge_cells(f"{BLOCKS[k][0]}4:{BLOCKS[k][3]}4"); ws[f"{BLOCKS[k][0]}4"] = f"CO{k + 1}"
        end = BLOCKS[n - 1][3]
        for r in (1, 2, 3):
            for m in [m for m in ws.merged_cells.ranges if m.min_row == r and m.min_col == 1]: ws.unmerge_cells(str(m))
            ws.merge_cells(f"A{r}:{end}{r}")
    for blk in BLOCKS[:max(n, 4)]:
        for c in blk[1:3]: ws.column_dimensions[c].width = max(ws.column_dimensions[c].width or 0, 5.5)     # room for 3-digit averages
    calc_cols = {CI(c) for blk in BLOCKS[:max(n, 4)] for c in blk[1:]}      # average and level columns of every CO block
    for m in [m for m in ws.merged_cells.ranges if m.min_row >= 5 and m.min_col in calc_cols and m.max_col in calc_cols]:
        ws.unmerge_cells(str(m))                                         # the template merges some of them across competencies
    for k, (inp, comp, po, lvl) in enumerate(BLOCKS[:max(n, 4)]):
        if k >= n:                                       # unused CO column block: empty it
            for r in range(5, last + 1):
                for c in (inp, comp, po, lvl): _set(ws, f"{c}{r}", None)
            _set(ws, f"{inp}4", None)
            continue
        for r in range(5, last + 1):
            for c in (inp, comp, po, lvl): _set(ws, f"{c}{r}", None)
        for ind in struct["inds"]: _set(ws, f"{inp}{ind['row']}", float(pct[k].get(ind["row"], 0)))
        for cs, ce, _ in struct["comps"]: _set(ws, f"{comp}{cs}", f"=AVERAGE({inp}{cs}:{inp}{ce})")
        for key, (s, e) in struct["pos"].items():
            _set(ws, f"{po}{s}", f"=AVERAGE({comp}{s}:{comp}{e})")
            _set(ws, f"{lvl}{s}", f"=IF({po}{s}<30,0,IF({po}{s}<50,1,IF({po}{s}<70,2,3)))")
        for cs, ce, _ in struct["comps"]:
            if ce > cs: ws.merge_cells(f"{comp}{cs}:{comp}{ce}")
        for key, (s_, e_) in struct["pos"].items():
            if e_ > s_:
                ws.merge_cells(f"{po}{s_}:{po}{e_}"); ws.merge_cells(f"{lvl}{s_}:{lvl}{e_}")


def copo_formula(k, po_key, struct):
    lvl = BLOCKS[k][3]; s = struct["pos"][po_key][0]; ref = f"'10 Comp-Indicator'!{lvl}{s}"
    return f'=IF({ref}="","",IF({ref}=0,"-",{ref}))'
