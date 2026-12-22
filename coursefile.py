"""Fill the department's course file template (Excel) from syllabus data. No Streamlit here."""
import io, re, copy, datetime as dt
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter as COL
from syllabus import BL_NAMES, split_topics, group_topics, default_co_map
import docs

VERSION = "2026-12-22-1"
ROMANS = {"I", "II", "III", "IV", "V", "VI", "VII", "VIII"}
PO_COLS = [f"PO{i}" for i in range(1, 12)] + ["PSO1", "PSO2"]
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


def copo_suggest(cos, has_practical):
    rows = []
    for c in cos:
        L = c["bl"]
        rows.append({"PO1": 3 if L <= 3 else 2, "PO2": 1 if L < 3 else 2 if L < 5 else 3, "PO3": "-" if L < 4 else 1 if L == 4 else 2 if L == 5 else 3,
                     "PO4": "-" if L < 4 else 1, "PO5": 2 if has_practical else 1, "PO6": "-", "PO7": "-", "PO8": 1 if has_practical else "-",
                     "PO9": 1, "PO10": "-", "PO11": 1, "PSO1": 2, "PSO2": 1})
    return rows


def fill_copo(wb, info):
    ws = sheet(wb, "11 CO-PO Mapping"); n = len(info["cos"])
    last = ensure_rows(ws, 9, 12, n, 14)
    grid = info.get("copo") or []
    for i in range(n):
        ws.cell(9 + i, 1).value = i + 1
        for j, po in enumerate(PO_COLS):
            v = grid[i].get(po, "-") if i < len(grid) else "-"
            ws.cell(9 + i, 2 + j).value = "-" if v in (0, "", None) else v
    for j in range(len(PO_COLS)):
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
        ws.cell(r, 1).value = i + 1; ws.cell(r, 2).value = i + 1 if label != "T" else it.get("unit", "")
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


def clean_other_sheets(wb, info):
    ws = sheet(wb, "ISE")                              # the template's rubric is for another course: keep the header only
    ws["A4"] = "Rubric for ISE Activity"
    ws["A5"] = f"Academic Year:{info['ay']}     Class :{info['class']}     Sem:{info['sem_roman']}"
    ws["G5"] = f"Course: {info['course_name']}"; ws["C6"] = info["coordinator"]; ws["G6"] = f"Course Code:{info['course_code']}"
    for r in (7, 8):
        ws.cell(r, 3).value = None; ws.cell(r, 4).value = None
    for r in range(12, 17):
        for c in range(2, 9):
            if type(ws.cell(r, c)).__name__ != "MergedCell": ws.cell(r, c).value = None
    ws["C12"] = "Prepare the activity-wise rubric from the ISE planning page of the portal (rubric sheet PDF / Excel) and attach it here."
    ws["A9"] = "Name of the Students:"
    ci = sheet(wb, "10 Comp-Indicator")                # marks typed for the sample course: reset to zero
    for r in range(5, ci.max_row + 1):
        for col in "DEHILMPQ":
            c = ci[f"{col}{r}"]
            if isinstance(c.value, (int, float)): c.value = 0.0
    ct = sheet(wb, "2 Content of Course File")        # tick what this tool prepared
    done = {1, 2, 3, 4, 5, 6, 7, 10, 12, 13, 16, 18} | ({19} if info["T"] > 0 and info["tutorials"] else set()) | ({20} if info["P"] > 0 and info["practicals"] else set())
    for r in range(7, 31):
        try: sl = int(float(ct.cell(r, 1).value))
        except (TypeError, ValueError): continue
        ct.cell(r, 9).value = "✔" if sl in done else None


def add_curriculum(wb, info):
    idx = wb.sheetnames.index(next(n for n in wb.sheetnames if n.strip() == "7. PO Statements")) + 1
    ws = wb.create_sheet("5 Course Curriculum", idx)
    for col, w in zip("ABCDE", (14, 70, 16, 16, 16)): ws.column_dimensions[col].width = w
    wrap = Alignment(wrap_text=True, vertical="top"); row = [1]

    def put(vals, bold=False, size=None):
        for j, v in enumerate(vals, 1):
            cell = ws.cell(row[0], j, v); cell.alignment = wrap
            if bold or size: cell.font = Font(bold=bold, size=size or 11)
        row[0] += 1

    def head(t): row[0] += 1; put([t], True, 12)
    put(["Course Curriculum"], True, 14)
    put(["Course", f"{info['course_code']} - {info['course_name']}"]); put(["Class / AY", f"{info['class']}  |  {info['ay']}"])
    head("Teaching scheme")
    put(["Scheme", f"Lecture {info['L']} hrs/week | Tutorial {info['T']} hrs/week | Practical {info['P']} hrs/week | "
                   + (f"Self study {info['self_study']} hrs/week | " if info.get("self_study") else "")
                   + f"Credits {info['L'] + info['T'] + info['P'] / 2:g}"])
    if info.get("teaching_text", "").strip(): put(["As in syllabus", info["teaching_text"].strip().replace("\n", "  |  ")])
    if info.get("eval_components"):
        head("Evaluation scheme"); put(["Sr", "Component", "Marks"], True)
        for i, e in enumerate(info["eval_components"], 1): put([i, e["name"], e["marks"]])
        put(["", "Total", sum(e["marks"] for e in info["eval_components"])], True)
    if info.get("objectives"):
        head("Course objectives")
        for i, o in enumerate(info["objectives"], 1): put([i, o])
    head("Course outcomes"); put(["CO", "Statement", "Bloom level"], True)
    for i, c in enumerate(info["cos"], 1): put([f"CO{i}", c["text"], BL_NAMES.get(c["bl"], "")])
    if info["units"]:
        head("Units"); put(["Unit", "Title and topics", "Hours", "CO"], True)
        for u in info["units"]: put([u["no"], f"{u['title']}: {u['content']}" if u.get("content") and u["content"] != u["title"] else u["title"], u.get("hours") or "", u.get("co", "")])
    for title, key in (("Practicals", "practicals"), ("Tutorials", "tutorials")):
        if info[key]:
            head(title); put(["No", "Name", "CO"], True)
            for i, x in enumerate(info[key], 1): put([i, x["name"], x.get("co", "")])
    for title, key in (("Text books", "textbooks"), ("Reference books and web resources", "references")):
        if info.get(key):
            head(title)
            for i, x in enumerate(info[key], 1): put([i, x])
    head("Syllabus text as submitted")
    for line in [l for l in info.get("curriculum_text", "").splitlines() if l.strip()]: put(["", line.strip()])


# ------------------------------------------------------------------ entry point
def build_course_file(template_path, info):
    """Return (xlsx bytes, list of notes for the faculty)."""
    warns = []
    wb = load_workbook(template_path)
    info = {**{"incharge": info.get("coordinator", ""), "division": "A", "batches": 4, "batch_days": [], "tutorial_days": [], "holidays": set(),
               "components": [], "units": [], "practicals": [], "tutorials": [], "self_learning": []}, **info}
    info["sem_roman"] = sem_roman(info["class"], info["semester"])
    info["program"] = str(sheet(wb, "6 PEO Statements")["B6"].value or "")
    global_replace(wb, info); fill_label(wb, info); fill_cos(wb, info); fill_copo(wb, info); fill_targets(wb, info)
    fill_lectures(wb, info, warns); fill_practicals_tutorials(wb, info, warns); fill_self_learning(wb, info, warns)
    fill_portfolio(wb, info, warns); clean_other_sheets(wb, info); add_curriculum(wb, info)
    wb.calculation.fullCalcOnLoad = True
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue(), warns
