"""Course file preparation page: type the course details, upload the syllabus and roll call, review, download the filled template."""
import re, hashlib, datetime as dt
from pathlib import Path
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
import syllabus, coursefile, copo, ise_plan

VERSION = "2026-12-24-2"
TEMPLATE = Path(__file__).parent / "course_file_template.xlsx"
CLASS_LABELS = ["FY B Tech", "SY B Tech", "TY B Tech", "Final Year B Tech"]
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
BL_OPTIONS = list(syllabus.BL_NAMES.values())
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
comp_code = coursefile.comp_code


def _ay_long(ay):
    m = re.fullmatch(r"(\d{4})-(\d{2})", ay)
    return f"{m.group(1)}-{m.group(1)[:2]}{m.group(2)}" if m else ay


def _rows(df, key):
    return [r for r in df.fillna("").to_dict("records") if str(r.get(key, "")).strip()]


@st.cache_resource(show_spinner="Reading the template…")
def _structure():
    return copo.read_structure(load_workbook(TEMPLATE)["10 Comp-Indicator"])


def page(ay, store=None, meta=None):
    st.header("📚 Course file and ISE planning")
    if not TEMPLATE.exists():
        st.error("The course file template is missing (data/course_file_template.xlsx)."); return
    up = st.file_uploader("Upload the syllabus copy to fill the details automatically (optional: PDF, Word .docx or text file)",
                          type=["pdf", "docx", "txt"], key="cf_up")
    if up is None:
        parsed, text, v = syllabus.parse_syllabus(""), "", 0
        st.info("Type the course details and course outcomes below, or upload the syllabus above and they are filled in for you. "
                "The ISE activities are in section 3 of this same page.")
    else:
        data = up.getvalue(); key = hashlib.md5(data).hexdigest()
        if st.session_state.get("cf_key") != key:
            try:
                text = syllabus.extract_text(data, up.name); parsed = syllabus.parse_syllabus(text)
            except Exception as e:
                st.error(f"Could not read this file ({e}). Try the Word or text version of the syllabus."); return
            st.session_state.update(cf_key=key, cf_parsed=parsed, cf_text=text, cf_ver=st.session_state.get("cf_ver", 0) + 1, cf_out=None)
        parsed, text, v = st.session_state["cf_parsed"], st.session_state["cf_text"], st.session_state["cf_ver"]
    review(parsed, text, ay, v, store, meta or {}, uploaded=up is not None)


def review(P, text, ay, v, store=None, meta=None, uploaded=True):
    if uploaded:
        st.success(f"Syllabus read: {len(P['cos'])} course outcomes, {len(P['units'])} units, {len(P['practicals'])} practicals found. "
                   "Please check everything below, correct what is wrong, then generate the file.")
    if P.get("self_study"): st.caption(f"Self study per week in the syllabus: {P['self_study']} hrs.  Credits: {P.get('credits') or '-'}")
    st.subheader("1. Course details")
    a, b = st.columns(2)
    name = a.text_input("Course name *", P["name"], key=f"cn{v}"); code = b.text_input("Course code *", P["code"], key=f"cc{v}")
    a, b = st.columns(2)
    fac = a.text_input("Faculty name (course incharge) *", key=f"fa{v}", placeholder="e.g. Dr. A. B. Patil")
    coord = b.text_input("Course coordinator (leave empty if the same)", key=f"co{v}")
    a, b, d, e = st.columns(4)
    ay_v = a.text_input("Academic year", _ay_long(ay), key=f"ay{v}")
    sem = b.radio("Semester", ["Even", "Odd"], horizontal=True, index=1 if P.get("parity") == "Odd" else 0, key=f"sm{v}")
    guess = P.get("class_label") if P.get("class_label") in CLASS_LABELS else CLASS_LABELS[1]
    cl = d.selectbox("Class", CLASS_LABELS, index=CLASS_LABELS.index(guess), key=f"cl{v}")
    div = e.text_input("Division", "A", key=f"dv{v}")
    a, b, d = st.columns(3)
    L = a.number_input("Lecture hrs/week (L)", 0, 10, int(P["L"] or 0), key=f"L{v}")
    T = b.number_input("Tutorial hrs/week (T)", 0, 10, int(P["T"] or 0), key=f"T{v}")
    Pr = d.number_input("Practical hrs/week (P)", 0, 10, int(P["P"] or 0), key=f"P{v}")

    st.subheader("2. Course outcomes")
    if P.get("teaching_text"): st.caption(f"Teaching scheme found in the syllabus: {P['teaching_text'].strip().replace(chr(10), '  |  ')[:220]}")
    init = P["cos"]
    if not init:
        (st.warning if uploaded else st.info)("No course outcomes were recognised in this syllabus. Paste them below (one per line) or type them in the table."
                                              if uploaded else "Type the course outcomes in the table below (use + to add a row), or paste them here, one per line.")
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
    if nco > 6: st.warning("The template supports up to 6 course outcomes; extra ones will not fit the attainment sheets.")

    ise_acts = ise_plan.section(store, ay, cl, code, name, fac, int(Pr), cos, {**(meta or {}), "ay": ay_v})

    st.subheader("4. Units (lecture plan)")
    cmap = syllabus.default_co_map(len(P["units"]), nco)
    u_df = st.data_editor(pd.DataFrame([{"Unit": u["no"], "Title": u["title"], "Hours": u["hours"] or 0, "Topics": u["content"], "CO": u["co"] or cmap[i]}
                                        for i, u in enumerate(P["units"])] or [{"Unit": 1, "Title": "", "Hours": 0, "Topics": "", "CO": "CO1"}]),
                          num_rows="dynamic", width="stretch", hide_index=True, key=f"un{v}")
    units = [{"no": int(r["Unit"] or i + 1), "title": r["Title"], "hours": int(r["Hours"] or 0), "content": r["Topics"] or r["Title"], "co": r["CO"]}
             for i, r in enumerate(_rows(u_df, "Title"))]
    st.caption("Hours = number of lectures for the unit. The topics are shared between those lectures in order. CO can be 'CO1' or 'CO1, CO2'.")

    def table(title, items, key_name, unit_col=False):
        st.subheader(title)
        cm = syllabus.default_co_map(len(items), nco)
        rows = [{**({"Unit": x.get("unit", "")} if unit_col else {}), "Name": x["name"], "CO": x["co"] or cm[i]} for i, x in enumerate(items)]
        df = st.data_editor(pd.DataFrame(rows or [{**({"Unit": ""} if unit_col else {}), "Name": "", "CO": "CO1"}]), num_rows="dynamic", width="stretch",
                            hide_index=True, key=f"{key_name}{v}")
        return [{"name": r["Name"], "co": r["CO"], **({"unit": r["Unit"]} if unit_col else {})} for r in _rows(df, "Name")]

    practicals = table("5. Practicals / experiments", P["practicals"], "pr")
    tut_default = P["tutorials"] or ([{"name": f"Problem-solving tutorial on {u['title']}", "co": u["co"], "unit": u["no"]} for u in units] if T > 0 else [])
    tutorials = table("6. Tutorials (leave empty if none)", tut_default, "tu", unit_col=True) if T > 0 or P["tutorials"] else []
    sl_default = P["self_learning"] or [{"name": f"Self-study and assignment on {u['title']}", "co": u["co"]} for u in units[:15]]
    selflearn = table("7. Self learning / term work activities", sl_default, "sl")

    st.subheader("8. Evaluation scheme")
    ev_df = st.data_editor(pd.DataFrame([{"Component": e["name"], "Marks": e["marks"]} for e in P["eval_components"]] or [{"Component": "", "Marks": 0}]),
                           num_rows="dynamic", width="stretch", hide_index=True, key=f"ev{v}")
    ev = [{"name": r["Component"].strip(), "marks": int(r["Marks"] or 0)} for r in _rows(ev_df, "Component")]
    comps = list(dict.fromkeys(c for c in (comp_code(e["name"]) for e in ev) if c)) or \
        ((["TA-L", "MSE", "ESE"] if L else []) + (["TA-P", "PESE"] if Pr else []) + (["TUT"] if T else []))
    st.caption("Examples: ISE, MSE, ESE, CAS, TA, CIA. The marks set the maximum marks of the result sheets; the components set the Teaching Portfolio rows.")
    st.subheader("9. Text books and reference books")
    tb = st.text_area("Text books (one per line)", "\n".join(P["textbooks"]), key=f"tb{v}", height=110)
    rb = st.text_area("Reference books and web resources (one per line)", "\n".join(P["references"]), key=f"rb{v}", height=110)

    st.subheader("10. Competencies, indicators and CO–PO mapping")
    struct = _structure()
    pct = copo.draft(cos, units, practicals, name, struct, Pr > 0) if cos else []
    lv = copo.levels(pct, struct) if cos else []
    st.caption("Each CO is matched to the performance indicators of the department's Competency sheet from its Bloom level and wording. "
               "The levels below come from those percentages (0-3, '-' = none) and the CO–PO sheet is calculated from them. "
               "Change a level here if it is not right; you can also edit the percentages in the Excel sheet afterwards.")
    ch = hashlib.md5("|".join(c["text"] + str(c["bl"]) for c in cos).encode()).hexdigest()[:8]
    cp_df = st.data_editor(pd.DataFrame([{**{"CO": f"CO{i + 1}"}, **{p: (str(lv[i][p]) if lv[i][p] else "-") for p in copo.PO_KEYS}} for i in range(nco)]),
                           width="stretch", hide_index=True, key=f"cpo{v}|{ch}", disabled=["CO"],
                           column_config={p: st.column_config.SelectboxColumn(options=["-", "1", "2", "3"]) for p in copo.PO_KEYS}) if cos else None
    if cos:
        want = [{p: (int(r[p]) if str(r[p]) in ("1", "2", "3") else 0) for p in copo.PO_KEYS} for r in cp_df.to_dict("records")]
        pct = copo.apply_overrides(pct, struct, want)

    st.subheader("11. Roll call list (to prepare the result sheets)")
    ru = st.file_uploader("Upload the roll call list (Excel .xlsx or .csv with Roll/URN no and Name columns; a Batch column is optional)",
                          type=["xlsx", "csv"], key=f"rc{v}")
    roll = []
    if ru is not None:
        try: roll = coursefile.parse_roll_call(ru.getvalue(), ru.name)
        except Exception as e: st.error(f"Could not read the roll call list ({e}).")
        if roll:
            st.success(f"{len(roll)} students read.")
            st.dataframe(pd.DataFrame(roll).rename(columns={"roll": "Roll / URN", "name": "Name", "batch": "Batch"}).head(8), width="stretch", hide_index=True)
            if len(roll) > 75: st.warning("The result sheets have room for 75 students; the first 75 will be written.")
        else: st.warning("No students were found. Check that the file has a Name column.")

    st.subheader("12. Schedule")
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
    with st.expander("CO target questions (section 12 of the file)"):
        yn = ["Yes", "No"]
        ans = [st.radio(q, yn, index=i, horizontal=True, key=f"q{k}{v}") for k, (q, i) in enumerate([
            ("Will the course run for the first time?", 0), ("Did a similar course with a different code/title exist?", 1),
            ("Is at least 60% content similar to a previous curriculum course?", 1), ("Are new CO statements drafted for this course?", 0)])]

    if st.button("🛠 Generate course file", type="primary", key=f"go{v}"):
        errs = ([] if cos else ["Add at least one course outcome."]) + ([] if ldays else ["Select at least one lecture day."]) \
            + ([] if code.strip() and name.strip() else ["Enter the course name and the course code."]) + ([] if fac.strip() else ["Enter the faculty name."]) \
            + ([] if len(ise_acts) >= ise_plan.MIN_ACTIVITIES else [f"Add at least {ise_plan.MIN_ACTIVITIES} ISE activities (section 3)."])
        for e in errs: st.error(e)
        if not errs:
            info = {"ay": ay_v, "semester": sem, "class": cl, "division": div, "course_name": name.strip(), "course_code": code.strip(),
                    "coordinator": (coord or fac).strip(), "incharge": fac.strip(), "L": int(L), "T": int(T), "P": int(Pr), "cos": cos, "units": units,
                    "practicals": practicals, "tutorials": tutorials, "self_learning": selflearn, "components": comps, "start_date": start,
                    "lecture_days": [DAYS.index(x) for x in ldays], "tutorial_days": [DAYS.index(x) for x in tdays], "batches": int(batches),
                    "batch_days": bdays, "holidays": hols, "pct": pct, "target_answers": ans, "curriculum_text": text, "eval_components": ev,
                    "teaching_text": P.get("teaching_text", ""), "objectives": P.get("objectives", []), "self_study": P.get("self_study"),
                    "textbooks": [x.strip() for x in tb.splitlines() if x.strip()], "references": [x.strip() for x in rb.splitlines() if x.strip()],
                    "roll_call": roll, "ise": ise_acts}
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
        st.caption("Check the filled sheets, then add what only you have: marks in the result sheets after the exams, time tables and calendars.")
