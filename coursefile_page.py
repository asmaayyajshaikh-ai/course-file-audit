"""Course file preparation page: upload the syllabus, review what was read, download the filled template."""
import re, hashlib, datetime as dt
from pathlib import Path
import pandas as pd
import streamlit as st
import syllabus, coursefile
from coursefile import COMPONENTS, PO_COLS

VERSION = "2026-12-22-1"
TEMPLATE = Path(__file__).parent / "data" / "course_file_template.xlsx"
CLASS_LABEL = {"SY": "SY B Tech", "TY": "TY B Tech", "B.Tech": "Final Year B Tech"}
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
BL_OPTIONS = list(syllabus.BL_NAMES.values())
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
EVAL_MAP = {"ISE": "ISE", "MSE": "MSE", "ESE": "ESE", "TA": "TA-L", "CAS": "CAS", "CA": "CAS", "POE": "PESE", "CIE": "ISE", "SEE": "ESE", "IA": "ISE", "TW": "CAS"}


def comp_code(name):
    """Map a component name from the syllabus (ISE, 'Mid Semester', 'Practical exam' ...) to a Teaching Portfolio component."""
    n = name.upper().strip()
    if "CIA" in n: return "TA-P" if "PRACT" in n else "CAS"
    if n in EVAL_MAP: return EVAL_MAP[n]
    for rx, code in ((r"IN[\s-]*SEM|INTERNAL", "ISE"), (r"MID", "MSE"), (r"END|FINAL|SEMESTER EXAM", "ESE"), (r"CONTINUOUS", "CAS"),
                     (r"TEACHER", "TA-L"), (r"PRACTICAL|ORAL|VIVA", "PESE"), (r"TUTORIAL", "TUT")):
        if re.search(rx, n): return code
    return None


def _ay_long(ay):
    m = re.fullmatch(r"(\d{4})-(\d{2})", ay)
    return f"{m.group(1)}-{m.group(1)[:2]}{m.group(2)}" if m else ay


def _rows(df, key):
    return [r for r in df.fillna("").to_dict("records") if str(r.get(key, "")).strip()]


def page(ay, classes):
    st.header("📚 Course file preparation")
    if not TEMPLATE.exists():
        st.error("The course file template is missing (data/course_file_template.xlsx)."); return
    cls = st.selectbox("Class", list(classes), key="cf_cls")
    labels = [f"{c['code']} – {c['name']}  ·  {c['faculty']}" for c in classes[cls]]
    n = st.selectbox("Course", range(len(labels)), format_func=lambda i: labels[i], key=f"cf_n|{cls}")
    up = st.file_uploader("Upload the syllabus copy (PDF, Word .docx or text file)", type=["pdf", "docx", "txt"], key="cf_up")
    if up is None:
        st.info("Choose the course, then upload its syllabus. The app reads the course outcomes, units, practicals and "
                "credits, lets you check them, and fills the department's course file template for you."); return
    data = up.getvalue(); key = hashlib.md5(data).hexdigest() + f"|{cls}|{n}"
    if st.session_state.get("cf_key") != key:
        try:
            text = syllabus.extract_text(data, up.name); parsed = syllabus.parse_syllabus(text)
        except Exception as e:
            st.error(f"Could not read this file ({e}). Try the Word or text version of the syllabus."); return
        st.session_state.update(cf_key=key, cf_parsed=parsed, cf_text=text, cf_ver=st.session_state.get("cf_ver", 0) + 1, cf_out=None)
    review(st.session_state["cf_parsed"], st.session_state["cf_text"], classes, cls, n, ay, st.session_state["cf_ver"])


def review(P, text, classes, cls, n, ay, v):
    c = classes[cls][n]
    st.success(f"Syllabus read: {len(P['cos'])} course outcomes, {len(P['units'])} units, {len(P['practicals'])} practicals found. "
               "Please check everything below, correct what is wrong, then generate the file.")
    if P["code"] and P["code"] != c["code"]:
        st.warning(f"The syllabus shows course code {P['code']} but you selected {c['code']}. Check that you uploaded the right syllabus.")
    if P.get("self_study"): st.caption(f"Self study per week in the syllabus: {P['self_study']} hrs.  Credits: {P.get('credits') or '-'}")
    st.subheader("1. Course details")
    a, b, d = st.columns(3)
    ay_v = a.text_input("Academic year", _ay_long(ay), key=f"ay{v}")
    sem = b.radio("Semester", ["Even", "Odd"], horizontal=True, index=1 if P.get("parity") == "Odd" else 0, key=f"sm{v}")
    labels_cl = list(CLASS_LABEL.values())
    guess = P.get("class_label") if P.get("class_label") in labels_cl else CLASS_LABEL.get(cls, labels_cl[0])
    cl = d.selectbox("Class", labels_cl, index=labels_cl.index(guess), key=f"cl{v}")
    a, b, d = st.columns(3)
    div = a.text_input("Division", "A", key=f"dv{v}"); code = b.text_input("Course code", c["code"], key=f"cc{v}")
    name = d.text_input("Course name", c["name"], key=f"cn{v}")
    a, b = st.columns(2)
    coord = a.text_input("Course coordinator", c["faculty"], key=f"co{v}"); inch = b.text_input("Course incharge", c["faculty"], key=f"ci{v}")
    a, b, d = st.columns(3)
    L = a.number_input("Lecture hrs/week (L)", 0, 10, int(P["L"] or 0), key=f"L{v}")
    T = b.number_input("Tutorial hrs/week (T)", 0, 10, int(P["T"] or 0), key=f"T{v}")
    Pr = d.number_input("Practical hrs/week (P)", 0, 10, int(P["P"] or 0), key=f"P{v}")

    st.subheader("2. Course outcomes")
    if P.get("teaching_text"): st.caption(f"Teaching scheme found in the syllabus: {P['teaching_text'].strip().replace(chr(10), '  |  ')[:220]}")
    init = P["cos"]
    if not init:
        st.warning("No course outcomes were recognised in this syllabus. Paste them below (one per line) or type them in the table.")
        paste = st.text_area("Paste the course outcomes here (CO1: ... or 1. ... , one per line)", key=f"pc{v}")
        lines = [l for l in paste.splitlines() if l.strip()]
        init = syllabus._parse_cos(lines, numbered=True) or [{"text": l.strip(), "bl": syllabus.bloom_level(l)} for l in lines]
    with st.expander("What the app read from the syllabus file (use this to check it)"):
        st.text(text[:9000] or "(nothing could be read from the file)")
    co_df = st.data_editor(pd.DataFrame([{"Course outcome statement": x["text"], "Bloom level": syllabus.BL_NAMES[x["bl"]]} for x in init]
                                        or [{"Course outcome statement": "", "Bloom level": BL_OPTIONS[2]}]),
                           num_rows="dynamic", width="stretch", hide_index=True, key=f"cos{v}|{len(init)}",
                           column_config={"Bloom level": st.column_config.SelectboxColumn(options=BL_OPTIONS, required=True)})
    cos = [{"text": r["Course outcome statement"].strip(), "bl": BL_OPTIONS.index(r["Bloom level"]) + 1 if r["Bloom level"] in BL_OPTIONS else 3}
           for r in _rows(co_df, "Course outcome statement")]
    nco = len(cos)

    st.subheader("3. Units (lecture plan)")
    cmap = syllabus.default_co_map(len(P["units"]), nco)
    u_df = st.data_editor(pd.DataFrame([{"Unit": u["no"], "Title": u["title"], "Hours": u["hours"] or 0, "Topics": u["content"], "CO": u["co"] or cmap[i]}
                                        for i, u in enumerate(P["units"])] or [{"Unit": 1, "Title": "", "Hours": 0, "Topics": "", "CO": "CO1"}]),
                          num_rows="dynamic", width="stretch", hide_index=True, key=f"un{v}")
    units = [{"no": int(r["Unit"] or i + 1), "title": r["Title"], "hours": int(r["Hours"] or 0), "content": r["Topics"] or r["Title"], "co": r["CO"]}
             for i, r in enumerate(_rows(u_df, "Title"))]
    st.caption("Hours = number of lectures for the unit. The topics are shared between those lectures in order. CO can be 'CO1' or 'CO1, CO2'.")

    def table(title, items, key_name, extra=None):
        st.subheader(title)
        cm = syllabus.default_co_map(len(items), nco)
        df = st.data_editor(pd.DataFrame([{"Name": x["name"], "CO": x["co"] or cm[i]} for i, x in enumerate(items)] or [{"Name": "", "CO": "CO1"}]),
                            num_rows="dynamic", width="stretch", hide_index=True, key=f"{key_name}{v}")
        return [{"name": r["Name"], "co": r["CO"]} for r in _rows(df, "Name")]

    practicals = table("4. Practicals / experiments", P["practicals"], "pr")
    tut_default = P["tutorials"] or ([{"name": f"Problem-solving tutorial on {u['title']}", "co": u["co"]} for u in units] if T > 0 else [])
    tutorials = table("5. Tutorials (leave empty if none)", tut_default, "tu") if T > 0 or P["tutorials"] else []
    sl_default = P["self_learning"] or [{"name": f"Self-study and assignment on {u['title']}", "co": u["co"]} for u in units[:15]]
    selflearn = table("6. Self learning / term work activities", sl_default, "sl")

    st.subheader("7. Evaluation scheme")
    ev_df = st.data_editor(pd.DataFrame([{"Component": e["name"], "Marks": e["marks"]} for e in P["eval_components"]] or [{"Component": "", "Marks": 0}]),
                           num_rows="dynamic", width="stretch", hide_index=True, key=f"ev{v}")
    ev = [{"name": r["Component"].strip(), "marks": int(r["Marks"] or 0)} for r in _rows(ev_df, "Component")]
    comps = list(dict.fromkeys(c for c in (comp_code(e["name"]) for e in ev) if c)) or \
        ((["TA-L", "MSE", "ESE"] if L else []) + (["TA-P", "PESE"] if Pr else []) + (["TUT"] if T else []))
    st.caption("Examples: ISE, MSE, ESE, CAS, TA, POE. These decide the assessment rows of the Teaching Portfolio.")
    st.subheader("8. Text books and reference books")
    tb = st.text_area("Text books (one per line)", "\n".join(P["textbooks"]), key=f"tb{v}", height=110)
    rb = st.text_area("Reference books and web resources (one per line)", "\n".join(P["references"]), key=f"rb{v}", height=110)
    st.subheader("9. Schedule and mapping")
    a, b = st.columns(2)
    start = a.date_input("Semester start date", dt.date.today(), key=f"sd{v}")
    ldays = b.multiselect("Lecture days", DAYS, default=DAYS[:max(1, int(L))], key=f"ld{v}")
    tdays = st.multiselect("Tutorial days", DAYS, default=DAYS[:1], key=f"td{v}") if T > 0 else []
    batches = st.number_input("Number of practical batches", 1, 4, 4, key=f"nb{v}") if Pr > 0 else 0
    bdays = [DAYS.index(st.selectbox(f"Batch B{k} practical day", DAYS, index=(k - 1) % 5, key=f"bd{k}{v}")) for k in range(1, int(batches) + 1)]
    hol_txt = st.text_area("Holidays (dd/mm/yyyy, separated by commas or new lines)", key=f"hl{v}")
    hols = set()
    for tok in re.split(r"[,\n;]", hol_txt):
        try: hols.add(dt.datetime.strptime(tok.strip(), "%d/%m/%Y").date())
        except ValueError: pass
    suggest = st.checkbox("Pre-fill a suggested CO–PO/PSO mapping from the Bloom levels (review it before approval)", True, key=f"sg{v}")
    sug = coursefile.copo_suggest(cos, Pr > 0) if suggest else [{p: "-" for p in PO_COLS} for _ in cos]
    cp_df = st.data_editor(pd.DataFrame([{**{"CO": f"CO{i + 1}"}, **{p: str(r[p]) for p in PO_COLS}} for i, r in enumerate(sug)]),
                           width="stretch", hide_index=True, key=f"cpo{v}|{int(suggest)}|{nco}", disabled=["CO"],
                           column_config={p: st.column_config.SelectboxColumn(options=["-", "1", "2", "3"]) for p in PO_COLS})
    grid = [{p: (int(r[p]) if str(r[p]) in ("1", "2", "3") else "-") for p in PO_COLS} for r in cp_df.to_dict("records")]
    with st.expander("CO target questions (section 12 of the file)"):
        yn = ["Yes", "No"]
        ans = [st.radio(q, yn, index=i, horizontal=True, key=f"q{k}{v}") for k, (q, i) in enumerate([
            ("Will the course run for the first time?", 0), ("Did a similar course with a different code/title exist?", 1),
            ("Is at least 60% content similar to a previous curriculum course?", 1), ("Are new CO statements drafted for this course?", 0)])]

    if st.button("🛠 Generate course file", type="primary", key=f"go{v}"):
        errs = ([] if cos else ["Add at least one course outcome."]) + ([] if ldays else ["Select at least one lecture day."]) \
            + ([] if code.strip() and name.strip() else ["Course code and name are required."])
        for e in errs: st.error(e)
        if not errs:
            info = {"ay": ay_v, "semester": sem, "class": cl, "division": div, "course_name": name.strip(), "course_code": code.strip(),
                    "coordinator": coord, "incharge": inch, "L": int(L), "T": int(T), "P": int(Pr), "cos": cos, "units": units, "practicals": practicals,
                    "tutorials": tutorials, "self_learning": selflearn, "components": comps, "start_date": start, "lecture_days": [DAYS.index(x) for x in ldays],
                    "tutorial_days": [DAYS.index(x) for x in tdays], "batches": int(batches), "batch_days": bdays, "holidays": hols, "copo": grid,
                    "target_answers": ans, "curriculum_text": text, "eval_components": ev, "teaching_text": P.get("teaching_text", ""), "objectives": P.get("objectives", []), "self_study": P.get("self_study"),
                    "textbooks": [x.strip() for x in tb.splitlines() if x.strip()], "references": [x.strip() for x in rb.splitlines() if x.strip()]}
            with st.spinner("Filling the template…"):
                try: out, warns = coursefile.build_course_file(TEMPLATE, info)
                except Exception as e: st.error(f"Could not build the file ({e})."); return
            st.session_state["cf_out"] = (out, warns, f"CourseFile_{code.strip()}_{cl.replace(' ', '')}.xlsx")
    res = st.session_state.get("cf_out")
    if res:
        out, warns, fname = res
        st.success("Course file generated.")
        for w in warns: st.warning(w)
        st.download_button("⬇ Download course file (Excel)", out, fname, XLSX, type="primary", on_click="ignore")
        st.caption("Check the filled sheets, then add what only you have: Comp-Indicator marks, time tables, roll call list, and the result and attainment "
                   "sheets after the exams.")
