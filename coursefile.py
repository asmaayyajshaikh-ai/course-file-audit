"""Fill the department's course file template (Excel) from syllabus data. No Streamlit here."""
import io, re, copy, math, datetime as dt
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as COL, column_index_from_string as CI
from syllabus import BL_NAMES, split_topics, group_topics, default_co_map
import docs, copo

VERSION = "2026-12-24-2"
ROMANS = {"I", "II", "III", "IV", "V", "VI", "VII", "VIII"}
PO_COLS = copo.PO_KEYS
EVAL_MAP = {"ISE": "ISE", "MSE": "MSE", "ESE": "ESE", "TA": "TA-L", "CAS": "CAS", "CA": "CAS", "POE": "PESE", "CIE": "ISE", "SEE": "ESE", "IA": "ISE", "TW": "CAS"}
RESULT_SHEETS = {"16 TA Result Analysis (L)": ("TA-L", 12, 86, 11), "17 TA Result Analysis (P)": ("TA-P", 12, 86, 11), "17 Tutorial Result Analysis": ("TUT", 12, 86, 11),
                 "18 MSE Result Analysis": ("MSE", 12, 86, 11), "19 ESE Result Analysis": ("ESE", 12, 86, 11), "20 CAS Result Analysis": ("CAS", 11, 86, None)}


def comp_code(name):
    """Map a component name from the syllabus (ISE, 'Mid Semester', 'CIA (Practical)' ...) to a template component."""
    n = name.upper().strip()
    if "CIA" in n: return "TA-P" if "PRACT" in n else "CAS"
    if n in EVAL_MAP: return EVAL_MAP[n]
    for rx, code in ((r"IN[\s-]*SEM|INTERNAL", "ISE"), (r"MID", "MSE"), (r"END|FINAL|SEMESTER EXAM", "ESE"), (r"CONTINUOUS", "CAS"),
                     (r"TEACHER", "TA-L"), (r"PRACTICAL|ORAL|VIVA", "PESE"), (r"TUTORIAL", "TUT")):
        if re.search(rx, n): return code
    return None
COMPONENTS = {"ISE": ("In-Semester Evaluation (ISE)", "Formative"), "TA-L": ("Teacher Assessment (Lecture)", "Formative"),
              "TA-P": ("Practical ISE / Teacher Assessment (Practical)", "Formative"), "TUT": ("Tutorial Assessment", "Formative"),
              "CAS": ("Continuous Assessment (CAS)", "Formative"), "MSE": ("Mid-Semester Examination (MSE)", "Summative"),
              "ESE": ("End-Semester Examination (ESE)", "Summative"), "PESE": ("Practical End-Semester Examination", "Summative")}


# ------------------------------------------------------------------ small helpers
def sem_roman(cls, parity):
    base = next((v for k, v in {"FY": 0, "SY": 2, "TY": 4, "Final Year": 6}.items() if cls.startswith(k)), 0)
    return ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII"][base + (2 if parity == "Even" else 1)]


def schedule(start, weekdays, count, holidays=()):
    """The next `count` dates on the given weekdays (0 = Monday), skipping holidays."""
    out, d, guard = [], start, 0
    while len(out) < count and guard < 800 and weekdays:
        if d.weekday() in weekdays and d not in holidays: out.append(d)
        d += dt.timedelta(1); guard += 1
    return out


def sheet(wb, name):
    return wb[next(n for n in wb.sheetnames if n.strip() == name.strip())]


def _copy_style(src, dst):
    dst._style = copy.copy(src._style)


def _spans(ws, pred):
    return [m for m in list(ws.merged_cells.ranges) if pred(m)]


def insert_rows(ws, idx, n):
    """Insert n rows before idx, moving merged cells and row heights with the content."""
    below = _spans(ws, lambda m: m.min_row >= idx)
    keep = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in below]
    for m in below: ws.unmerge_cells(str(m))
    heights = {r: ws.row_dimensions[r].height for r in range(idx, ws.max_row + 1)}
    ws.insert_rows(idx, n)
    for r, h in heights.items(): ws.row_dimensions[r + n].height = h
    for r in range(idx, idx + n): ws.row_dimensions[r].height = None
    for a, b, c, d in keep: ws.merge_cells(start_row=a + n, start_column=b, end_row=c + n, end_column=d)


def delete_rows(ws, idx, n):
    inside = _spans(ws, lambda m: m.min_row < idx + n and m.max_row >= idx)
    for m in inside: ws.unmerge_cells(str(m))
    below = _spans(ws, lambda m: m.min_row >= idx + n)
    keep = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in below]
    for m in below: ws.unmerge_cells(str(m))
    heights = {r: ws.row_dimensions[r].height for r in range(idx + n, ws.max_row + 1)}
    ws.delete_rows(idx, n)
    for r, h in heights.items(): ws.row_dimensions[r - n].height = h
    for a, b, c, d in keep: ws.merge_cells(start_row=a - n, start_column=b, end_row=c - n, end_column=d)


def ensure_rows(ws, first, last, need, maxcol, row_merges=()):
    """Make the table rows first..last exactly `need` rows long (copying the last row's look), clear them, re-merge."""
    for m in _spans(ws, lambda m: m.min_row >= first and m.max_row <= last): ws.unmerge_cells(str(m))
    cap = last - first + 1
    if need > cap:
        insert_rows(ws, last + 1, need - cap)
        for r in range(last + 1, last + 1 + need - cap):
            for c in range(1, maxcol + 1): _copy_style(ws.cell(last, c), ws.cell(r, c))
            ws.row_dimensions[r].height = ws.row_dimensions[last].height
    elif need < cap:
        delete_rows(ws, first + need, cap - need)
    for r in range(first, first + need):
        for c in range(1, maxcol + 1):
            if not type(ws.cell(r, c)).__name__ == "MergedCell": ws.cell(r, c).value = None
        for c1, c2 in row_merges: ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    return first + need                           # the row just below the table (its totals row)


def put_date(cell, d):
    cell.value = d; cell.number_format = "DD/MM/YYYY"


# ------------------------------------------------------------------ steps
def global_replace(wb, info):
    subs = [("Kinematics of Machines", info["course_name"]), ("Java Programming", info["course_name"]),
            ("2ADPC218", info["course_code"]), ("Dr. Asma Ayyaj Shaikh", info["coordinator"]), ("Dr. Asma Shaikh", info["coordinator"])]
    for ws in wb.worksheets:
        if ws.sheet_state != "visible": continue
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str) or v.startswith("="): continue
                s = v.strip()
                if re.fullmatch(r"\d{4}-\d{2,4}", s): c.value = info["ay"]
                elif re.fullmatch(r"(FY|SY|TY|Final Year) B Tech", s): c.value = info["class"]
                elif s in ("Even", "Odd"): c.value = info["semester"] + (" " if v.endswith(" ") else "")
                elif s in ROMANS and c.column > 1 and str(ws.cell(c.row, c.column - 1).value or "").strip().lower().startswith("sem"):
                    c.value = info["sem_roman"]
                elif s.startswith("UG in ") and "Mechanical" in s: c.value = info["program"]
                else:
                    nv = v
                    for a, b in subs: nv = nv.replace(a, b)
                    if nv != v: c.value = nv


def fill_label(wb, info):
    ws = sheet(wb, "1.Course File Label")
    for k, v in {"B5": info["ay"], "D5": info["semester"], "B6": info["class"], "D6": info["division"], "B7": info["course_name"],
                 "D7": info["course_code"], "B8": info["incharge"], "B9": info["coordinator"],
                 "B12": info["L"], "C12": info["T"], "D12": info["P"], "C13": info["L"] + info["T"] + info["P"] / 2}.items(): ws[k] = v


def fill_cos(wb, info):
    ws = sheet(wb, "8. CO Statements"); cos = info["cos"]
    ensure_rows(ws, 14, 17, len(cos), 5)
    for i, co in enumerate(cos):
        r = 14 + i
        ws.cell(r, 1).value = f"CO{i + 1}:"; ws.cell(r, 2).value = f"{info['course_code']}_{i + 1}"
        ws.cell(r, 3).value = co["text"]; ws.cell(r, 4).value = BL_NAMES.get(co["bl"], BL_NAMES[3])


def fill_copo(wb, info):
    """Competencies and performance indicators -> CO-PO mapping (the mapping sheet reads the levels from the indicator sheet)."""
    ci = sheet(wb, "10 Comp-Indicator"); struct = copo.read_structure(ci); n = len(info["cos"])
    pct = info.get("pct") or copo.draft(info["cos"], info["units"], info["practicals"], info["course_name"], struct, info["P"] > 0)
    copo.write_sheet(ci, pct, struct)
    ws = sheet(wb, "11 CO-PO Mapping"); last = ensure_rows(ws, 9, 12, n, 14)
    for i in range(n):
        ws.cell(9 + i, 1).value = i + 1
        for j, po in enumerate(copo.PO_KEYS): ws.cell(9 + i, 2 + j).value = copo.copo_formula(i, po, struct)
    for j in range(len(copo.PO_KEYS)):
        L = COL(2 + j); ws.cell(last, 2 + j).value = f'=IF(COUNT({L}9:{L}{last - 1})=0,"-",AVERAGEIF({L}9:{L}{last - 1},">=0"))'


def fill_targets(wb, info):
    ws = sheet(wb, "12 CO Level and Targets"); n = len(info["cos"])
    for cell, v in zip(("D20", "D22", "D24", "D26"), info.get("target_answers", ["Yes", "No", "No", "Yes"])): ws[cell] = v
    if n > 5:
        for c in range(5, 13): _copy_style(ws.cell(39, c), ws.cell(40, c))
        ws["I40"] = '=IF(COUNT(F40:H40)=0,"-",AVERAGE(F40:H40))'
    for k in range(6):
        r = 35 + k
        if k < n: ws.cell(r, 5).value = f"CO{k + 1}"; ws.cell(r, 11).value = f"CO{k + 1}"; ws.cell(r, 12).value = 1
        elif k < 5: ws.cell(r, 5).value = ws.cell(r, 11).value = ws.cell(r, 12).value = None


def _co_codes(info, co_text):
    nums = re.findall(r"\d+", co_text or "")
    return ", ".join(f"{info['course_code']}_{k}" for k in nums)


def fill_lectures(wb, info, warns):
    ws = sheet(wb, "13 Teaching Plan - Lec (L)")
    units = info["units"]; rows = []                       # rows: (unit no, co text, topics text, first-of-unit)
    for u in units:
        topics = split_topics(u.get("content", "")) or [u["title"]]
        n = int(u.get("hours") or max(1, len(topics) // 3 or 1))
        for k, g in enumerate(group_topics(topics, n)): rows.append((u["no"], u.get("co", ""), g, k == 0))
    if not rows: warns.append("No units were found, so the lecture plan was left empty."); rows = []
    N = len(rows); total_row = ensure_rows(ws, 10, 33, N, 10, [(3, 5)])
    dates = schedule(info["start_date"], info["lecture_days"], N, info["holidays"])
    span_start = None
    for i, (no, co, topic, first) in enumerate(rows):
        r = 10 + i
        ws.cell(r, 1).value = i + 1; ws.cell(r, 3).value = topic
        if i < len(dates): put_date(ws.cell(r, 7), dates[i])
        if first:
            if span_start is not None: _merge_unit(ws, span_start, r - 1)
            span_start = r; ws.cell(r, 2).value = no; ws.cell(r, 6).value = _co_codes(info, co)
    if span_start is not None: _merge_unit(ws, span_start, 10 + N - 1)
    ws.cell(total_row, 6).value = N
    if N > len(dates): warns.append("Not enough lecture days before the dates ran out - some planned dates are blank.")
    if dates and (dates[-1] - dates[0]).days > 175:
        warns.append(f"The {N} lectures run for {(dates[-1] - dates[0]).days // 7 + 1} weeks. Check the lecture days per week (a semester is about 15-16 weeks).")


def _merge_unit(ws, a, b):
    if b > a:
        for c in (2, 6): ws.merge_cells(start_row=a, start_column=c, end_row=b, end_column=c)


def _plan_sheet(ws, items, info, dates, label):
    N = len(items); total_row = ensure_rows(ws, 9, 20, N, 10, [(3, 5)])
    for i, it in enumerate(items):
        r = 9 + i
        ws.cell(r, 1).value = i + 1; ws.cell(r, 2).value = i + 1 if label != "T" else (it.get("unit") or "")
        ws.cell(r, 3).value = it["name"]; ws.cell(r, 6).value = _co_codes(info, it.get("co", ""))
        if i < len(dates): put_date(ws.cell(r, 7), dates[i])
    ws.cell(total_row, 6).value = N


def fill_practicals_tutorials(wb, info, warns):
    names = wb.sheetnames
    t_sheet = next((n for n in names if "Teaching Plan (T)" in n), None)
    if t_sheet:
        if info["T"] > 0 and info["tutorials"]:
            _plan_sheet(wb[t_sheet], info["tutorials"], info, schedule(info["start_date"], info["tutorial_days"], len(info["tutorials"]), info["holidays"]), "T")
        else: wb.remove(wb[t_sheet])
    pracs = [n for n in names if "Teaching Plan (P)" in n]
    keep = int(info["batches"]) if info["P"] > 0 and info["practicals"] else 0
    for k, n in enumerate(pracs, 1):
        ws = wb[n]
        if k > keep: wb.remove(ws); continue
        day = info["batch_days"][k - 1] if k - 1 < len(info["batch_days"]) else 0
        _plan_sheet(ws, info["practicals"], info, schedule(info["start_date"], [day], len(info["practicals"]), info["holidays"]), "P")
        ws["A5"] = f"Teaching Plan: Practical (Batch B{k})"
    if info["P"] > 0 and not info["practicals"]: warns.append("No practical list was found, so the practical plan sheets were removed.")


def fill_self_learning(wb, info, warns):
    ws = sheet(wb, "SelfLearning (SL) planning"); L, T, P = info["L"], info["T"], info["P"]
    ws["B13"], ws["C13"], ws["D13"] = L, T, P
    total = (L + T + P / 2) * 15; ltp = (L + T) * 15
    ws["C15"], ws["C16"], ws["C17"] = total, ltp, total - ltp
    items = info["self_learning"][:15]
    if len(info["self_learning"]) > 15: warns.append("Only 15 self-learning weeks fit in the template; extra activities were not written.")
    for i in range(15):
        r = 22 + i
        if i < len(items):
            ws.cell(r, 2).value = items[i]["name"]; ws.cell(r, 3).value = _co_codes(info, items[i].get("co", "")); ws.cell(r, 4).value = "=C18"
        else: ws.cell(r, 2).value = ws.cell(r, 3).value = ws.cell(r, 4).value = None


def philosophy(info):
    co_text = {f"CO{i + 1}": c["text"] for i, c in enumerate(info["cos"])}
    terms = docs.key_terms(co_text, list(co_text)[:4])[:5]
    return (f"My teaching philosophy for the {info['course_name']} course is centered on building a strong conceptual foundation while enabling "
            f"students to apply {docs._join(terms) if terms else 'the course concepts'} to real-world problems. I follow outcome-based teaching with "
            "hands-on practice, regular feedback and continuous assessment so that every student can attain the stated course outcomes.")


def fill_portfolio(wb, info, warns):
    ws = sheet(wb, "9 Teaching Portfolio")
    ws["J7"] = info["division"]; ws["A10"] = philosophy(info)
    comps = [COMPONENTS[c] for c in info["components"] if c in COMPONENTS] or [COMPONENTS["ISE"]]
    ensure_rows(ws, 16, 18, len(comps), 19, [(2, 4)])
    flags = ["Yes", "-", "Yes", "Yes", "Yes", "-", "-"]                      # PO5..PO11 alignment, as in the template
    for i, (name, typ) in enumerate(comps):
        r = 16 + i
        ws.cell(r, 1).value = i + 1; ws.cell(r, 2).value = name
        for k in range(5): ws.cell(r, 5 + k).value = "Yes" if k < len(info["cos"]) else "-"
        ws.cell(r, 11).value = info.get("sdg", 4); ws.cell(r, 12).value = typ
        for k, f in enumerate(flags): ws.cell(r, 13 + k).value = f
    if len(info["cos"]) > 5: warns.append("The Teaching Portfolio has columns for CO1-CO5 only; CO6 is not shown there.")


# ------------------------------------------------------------------ students and result sheets
def parse_roll_call(data: bytes, filename: str):
    """Roll call list from Excel / CSV: [{roll, name, batch}]. Finds the columns by their headings (Roll No / URN, Name, Batch)."""
    import pandas as pd
    df = pd.read_csv(io.BytesIO(data), dtype=str, header=None) if filename.lower().endswith(".csv") else pd.read_excel(io.BytesIO(data), dtype=str, header=None)
    df = df.dropna(how="all").fillna("")
    hdr = next((i for i in range(min(8, len(df))) if any(re.search(r"name", str(x), re.I) for x in df.iloc[i])), None)
    cols = [str(x).strip().lower() for x in df.iloc[hdr]] if hdr is not None else []
    find = lambda rx: next((i for i, x in enumerate(cols) if re.search(rx, x)), None)
    ni = find(r"name"); ri = find(r"urn|roll|prn|reg|enrol|seat|id\b"); bi = find(r"batch")
    body = df.iloc[(hdr + 1) if hdr is not None else 0:]
    if ni is None: ni, ri = (1, 0) if df.shape[1] > 1 else (0, None)
    if ri is None: ri = next((i for i in range(df.shape[1]) if i != ni), None)
    out = []
    for _, r in body.iterrows():
        name = str(r.iloc[ni]).strip()
        if not name or re.fullmatch(r"\d+(\.0)?", name): continue
        roll = str(r.iloc[ri]).strip() if ri is not None else ""
        out.append({"roll": roll[:-2] if roll.endswith(".0") else roll, "name": name, "batch": str(r.iloc[bi]).strip() if bi is not None else ""})
    return out


def component_marks(info):
    marks = {}
    for e in info.get("eval_components", []):
        code = comp_code(e["name"])
        if code == "ISE": code = "TA-L"                       # in-semester evaluation = the TA sheets of the template
        if code: marks[code] = marks.get(code, 0) + e["marks"]
    return marks


def fill_students(wb, info, warns):
    rc = info.get("roll_call") or []; CAP = 75
    if len(rc) > CAP: warns.append(f"The result sheets have room for {CAP} students; only the first {CAP} of {len(rc)} were written.")
    n_cos = len(info["cos"]); marks = component_marks(info)
    ws = sheet(wb, "16 TA Result Analysis (L)")
    for i in range(CAP):                                    # the other result sheets read the names from this one
        r = 12 + i; ok = i < len(rc)
        ws.cell(r, 1).value = (i + 1) if (ok or not rc) else None
        ws.cell(r, 2).value = rc[i]["roll"] if ok else None
        ws.cell(r, 4).value = rc[i]["name"] if ok else None
    if rc: ws["Z88"] = min(len(rc), CAP)
    for name, (code, r1, r2, maxrow) in RESULT_SHEETS.items():
        w = sheet(wb, name)
        for r in range(r1, r2 + 1):                          # marks typed for the sample course
            for col in range(27, 33):
                if isinstance(w.cell(r, col).value, (int, float)): w.cell(r, col).value = None
        if code in marks and maxrow:
            total = marks[code]; per = round(total / n_cos, 2)
            for k in range(6): w.cell(maxrow, 27 + k).value = per if k < n_cos else None
            w["Z10"] = f"({total:g})"
            z = w["Z87"].value
            if isinstance(z, str) and z.upper().startswith("=COUNTIF"): w["Z87"] = f'=COUNTIF(Z12:Z86,">{total * 0.5:g}")'
    pe = sheet(wb, "22 ESE Result Analysis (P)")
    for r in range(16, 92):
        if isinstance(pe.cell(r, 14).value, (int, float)): pe.cell(r, 14).value = None
    if not rc: warns.append("No roll call list was uploaded, so the student columns of the result sheets are empty.")


def fill_attainment(wb, info):
    """Final CO attainment: which assessments exist, their marks and which COs they cover (taken from the evaluation scheme)."""
    ws = sheet(wb, "24 Final CO Attainment (3)"); marks = component_marks(info); n = len(info["cos"])
    for code, col, label in (("TA-L", "C", "TA"), ("MSE", "D", "MSE"), ("ESE", "E", "ESE")):
        if code in marks:
            ws[f"{col}16"] = f"{label} ({marks[code]:g})"; ws[f"{COL(CI(col) + 6)}16"] = f"{label} ({marks[code]:g})"
    for k in range(6):                                     # theory assessments are assumed to cover every CO
        for code, col in (("TA-L", "C"), ("MSE", "D"), ("ESE", "E"), ("CAS", "F"), ("TA-P", "G"), ("PESE", "H")):
            ws[f"{col}{17 + k}"] = "Yes" if (k < n and code in marks) else "-"
    for r, code in ((11, "CAS"), (12, "TA-P"), (13, "PESE")):
        ws[f"L{r}"] = "Yes" if code in marks else "No"; ws[f"M{r}"] = marks.get(code, 0)
        ws[f"N{r}"] = f"=IFERROR(M{r}/M14,0)"
    for a, f in (("B21", "='8. CO Statements '!B18"), ("B22", "='8. CO Statements '!B19"), ("C26", "='8. CO Statements '!C14"),
                 ("C30", "='8. CO Statements '!C18"), ("C31", "='8. CO Statements '!C19"), ("K31", "='12 CO Level and Targets'!L40")):
        ws[a] = f                                          # links that were broken (#REF!) in the template
    act = sheet(wb, "25 Action on CO attainment")
    for k in range(6):
        r = 8 + k
        if type(act[f"B{r}"]).__name__ != "MergedCell": act[f"B{r}"] = f"='8. CO Statements '!C{14 + k}" if k < n else None
        act[f"O{r}"] = f"='24 Final CO Attainment (3)'!M{26 + k}" if k < n else None


# ------------------------------------------------------------------ new sheets in the template's own style
THIN = Side(style="thin", color="000000"); BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HFILL = PatternFill("solid", fgColor="D9E2F3")


def header_sheet(wb, name, title, after):
    """A new sheet that starts with the same college header, logos and course block as the CO Statements sheet."""
    src = sheet(wb, "8. CO Statements")
    ws = wb.copy_worksheet(src); ws.title = name
    if not hasattr(wb, "_cf_imgs"):                       # read the logos once: openpyxl closes an image after the first read
        wb._cf_imgs = [(img.ref.getvalue(), copy.copy(img.anchor), img.width, img.height) for img in src._images]
    for raw, anchor, w, h in wb._cf_imgs:
        im = XLImage(io.BytesIO(raw)); im.anchor = copy.copy(anchor); im.width, im.height = w, h; ws.add_image(im)
    for m in [m for m in ws.merged_cells.ranges if m.min_row >= 13]: ws.unmerge_cells(str(m))
    ws.delete_rows(13, ws.max_row)
    for r in range(13, 40): ws.row_dimensions[r].height = None
    ws["A4"] = title
    pos = wb.sheetnames.index(next(n for n in wb.sheetnames if n.strip() == after.strip())) + 1
    wb.move_sheet(ws, offset=pos - wb.sheetnames.index(ws.title))
    return ws


class Writer:
    """Writes bordered table rows below the header, in the CO Statements sheet's columns (A 16, B 15, C 45, D 12)."""
    W = [15.7, 15.3, 45.4, 12.4]

    def __init__(self, ws, row=13):
        self.ws, self.r = ws, row

    def _lines(self, text, width):
        return sum(max(1, math.ceil(len(p) / max(6, width * 0.85))) for p in str(text).split("\n"))

    def row(self, vals, merges=(), bold=False, fill=None, align="left"):
        ws, r = self.ws, self.r
        spans = {a: b for a, b in merges}                       # {first col: last col} (1-based)
        lines = 1
        for i, v in enumerate(vals, 1):
            end = spans.get(i, i)
            if end > i: ws.merge_cells(start_row=r, start_column=i, end_row=r, end_column=end)
            c = ws.cell(r, i, v); c.font = Font(name="Play", size=11 if not bold else 12, bold=bold)
            c.alignment = Alignment(wrap_text=True, vertical="center" if bold else "top", horizontal="left" if (isinstance(v, str) and len(v) > 40 and not bold) else (align if i > 1 or bold else "center"))
            if v not in (None, ""): lines = max(lines, self._lines(v, sum(self.W[i - 1:end])))
        for i in range(1, 5):
            cc = ws.cell(r, i); cc.border = BOX
            if fill: cc.fill = fill
        ws.row_dimensions[r].height = max(18, 15 * lines + 3); self.r += 1

    def section(self, title):
        self.r += 1; self.row([title, None, None, None], merges=[(1, 4)], bold=True, fill=HFILL)

    def head(self, cols, merges=()):
        self.row(cols, merges=merges, bold=True, fill=HFILL, align="center")


def add_curriculum(wb, info):
    ws = header_sheet(wb, "5 Course Curriculum", "Course Curriculum", "7. PO Statements")
    w = Writer(ws)
    w.section("Teaching scheme")
    w.head(["Lecture (hrs/week)", "Tutorial (hrs/week)", "Practical (hrs/week)", "Credits"])
    w.row([info["L"], info["T"], info["P"], f"{info['L'] + info['T'] + info['P'] / 2:g}"], align="center")
    if info.get("self_study"): w.row(["Self study", None, f"{info['self_study']} hrs/week", None], merges=[(1, 2), (3, 4)])
    if info.get("eval_components"):
        w.section("Evaluation scheme")
        w.head(["Sr", "Component", None, "Marks"], merges=[(2, 3)])
        for i, e in enumerate(info["eval_components"], 1): w.row([i, e["name"], None, e["marks"]], merges=[(2, 3)], align="center")
        w.row(["", "Total", None, sum(e["marks"] for e in info["eval_components"])], merges=[(2, 3)], bold=True, align="center")
    if info.get("ise"):
        w.section("ISE activities planned")
        w.head(["Sr", "Date", "Activity and topic", "Marks / COs"])
        for i, a in enumerate(sorted(info["ise"], key=lambda x: x["date"]), 1):
            body = a["name"] + (f"\nTopic: {a['topics']}" if a.get("topics") else "") + f"\nBloom's level: {', '.join(a['bloom'])}"
            w.row([i, dt.date.fromisoformat(a["date"]).strftime("%d/%m/%Y"), body, f"{a['marks']:g}\n{', '.join(a['cos'])}"], align="center")
    if info.get("objectives"):
        w.section("Course objectives")
        for i, o in enumerate(info["objectives"], 1): w.row([i, o, None, None], merges=[(2, 4)])
    w.section("Course outcomes")
    w.head(["CO", "Code", "CO statement", "BL"])
    for i, co in enumerate(info["cos"], 1): w.row([f"CO{i}", f"{info['course_code']}_{i}", co["text"], BL_NAMES.get(co["bl"], "")], align="center")
    if info["units"]:
        w.section("Units / modules")
        w.head(["Unit", "Hours", "Title and topics", "CO"])
        for u in info["units"]:
            body = f"{u['title']}\n{u['content']}" if u.get("content") and u["content"] != u["title"] else u["title"]
            w.row([u["no"], u.get("hours") or "", body, u.get("co", "")], align="center")
    for title, key in (("Practicals", "practicals"), ("Tutorials", "tutorials")):
        if info[key]:
            w.section(title); w.head(["No", "Unit" if key == "tutorials" else "", "Title", "CO"])
            for i, x in enumerate(info[key], 1): w.row([i, x.get("unit", "") if key == "tutorials" else "", x["name"], x.get("co", "")], align="center")
    for title, key in (("Text books", "textbooks"), ("Reference books and web resources", "references")):
        if info.get(key):
            w.section(title)
            for i, x in enumerate(info[key], 1): w.row([i, x, None, None], merges=[(2, 4)])
    ws.page_setup.fitToWidth = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToHeight = 0


def add_roll_call(wb, info):
    rc = info.get("roll_call") or []
    if not rc: return
    ws = header_sheet(wb, "Roll Call List", "Roll Call List", "12 CO Level and Targets")
    nb = int(info.get("batches") or 0) if info["P"] > 0 else 0
    w = Writer(ws); w.r = 13
    w.head(["Sr", "Roll / URN no", "Name of the student", "Batch" if nb else "Division"])
    size = math.ceil(len(rc) / nb) if nb else 0
    for i, s in enumerate(rc, 1):
        batch = s.get("batch") or (f"B{min(nb, (i - 1) // size + 1)}" if nb else info["division"])
        w.row([i, s["roll"], s["name"], batch], align="center")
    w.row(["", "", f"Total students: {len(rc)}", ""], bold=True)
    ws.page_setup.fitToWidth = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToHeight = 0


def clean_other_sheets(wb, info):
    ws = sheet(wb, "ISE")                              # the template's rubric is for another course: keep the header only
    ws["A4"] = "Rubric for ISE Activity"
    ws["A5"] = f"Academic Year:{info['ay']}     Class :{info['class']}     Sem:{info['sem_roman']}"
    ws["G5"] = f"Course: {info['course_name']}"; ws["C6"] = info["coordinator"]; ws["G6"] = f"Course Code:{info['course_code']}"
    for r in (7, 8):
        ws.cell(r, 3).value = None; ws.cell(r, 4).value = None
    lv = sheet(wb, "12 CO Level and Targets")           # committee meeting references of the sample course
    for a in ("J7", "J8"):
        if isinstance(lv[a].value, str) and "/" in lv[a].value: lv[a].value = None
    for a in ("G7", "G8"):
        if isinstance(lv[a].value, str) and re.search(r"\d", lv[a].value): lv[a].value = "Date: "
    for r in range(12, 17):
        for c in range(2, 9):
            if type(ws.cell(r, c)).__name__ != "MergedCell": ws.cell(r, c).value = None
    ws["C12"] = "Prepare the activity-wise rubric from the ISE planning page of the portal (rubric sheet PDF / Excel) and attach it here."
    ws["A9"] = "Name of the Students:"
    ct = sheet(wb, "2 Content of Course File")        # tick what this tool prepared (Sl.No as listed on that sheet)
    done = {1, 2, 3, 4, 5, 6, 7, 10, 11, 12, 13, 16, 18} | ({17} if info.get("roll_call") else set()) \
        | ({19} if info["T"] > 0 and info["tutorials"] else set()) | ({20} if info["P"] > 0 and info["practicals"] else set())
    for r in range(7, 31):
        try: sl = int(float(ct.cell(r, 1).value))
        except (TypeError, ValueError): continue
        ct.cell(r, 9).value = "✔" if sl in done else None


# ------------------------------------------------------------------ entry point
def build_course_file(template_path, info):
    """Return (xlsx bytes, list of notes for the faculty)."""
    warns = []
    wb = load_workbook(template_path)
    info = {**{"incharge": info.get("coordinator", ""), "division": "A", "batches": 4, "batch_days": [], "tutorial_days": [], "holidays": set(),
               "components": [], "units": [], "practicals": [], "tutorials": [], "self_learning": [], "roll_call": []}, **info}
    info["sem_roman"] = sem_roman(info["class"], info["semester"])
    info["program"] = str(sheet(wb, "6 PEO Statements")["B6"].value or "")
    wb._cf_imgs = [(img.ref.getvalue(), copy.copy(img.anchor), img.width, img.height) for img in sheet(wb, "8. CO Statements")._images]
    global_replace(wb, info); fill_label(wb, info); fill_cos(wb, info); fill_copo(wb, info); fill_targets(wb, info)
    fill_lectures(wb, info, warns); fill_practicals_tutorials(wb, info, warns); fill_self_learning(wb, info, warns)
    fill_portfolio(wb, info, warns); fill_students(wb, info, warns); fill_attainment(wb, info); clean_other_sheets(wb, info)
    add_curriculum(wb, info); add_roll_call(wb, info)
    wb.calculation.fullCalcOnLoad = True
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue(), warns
