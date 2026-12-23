"""ISE (In-Semester Evaluation): faculty planning page + auditor ISE audit page."""
VERSION = "2026-12-23-1"
import io, json, html as _html, datetime as dt
import pandas as pd
import streamlit as st
from docs import make_notice, make_rubric, make_rubric_xlsx, co_terms, key_terms
import ise_report
from ise_report import DECISIONS

BLOOMS = ["L1 Remember", "L2 Understand", "L3 Apply", "L4 Analyze", "L5 Evaluate", "L6 Create"]
# Number of ISE activities required per class (edit here if the rule changes)
ISE_ACTIVITIES = {"SY": 2, "TY": 3, "B.Tech": 3}
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _path(ay, cls, n):
    return f"ISE/{ay}/{cls}_{n:02d}.json"           # one file per course (n = row in courses.json)


def _read(store, ay, cls, n):
    fresh = st.session_state.get("fresh", {}).pop(_path(ay, cls, n), None)   # our own just-saved copy
    if fresh is not None:
        return fresh
    raw = store.read_optional(_path(ay, cls, n))
    return json.loads(raw) if raw else None


def _write(store, ay, cls, n, data):
    store.save(_path(ay, cls, n), json.dumps(data, indent=1, ensure_ascii=False).encode("utf-8"))
    st.session_state.setdefault("fresh", {})[_path(ay, cls, n)] = json.loads(json.dumps(data))
    load_all.clear()


def _apath(ay, cls, n):
    return f"ISE_AUDIT/{ay}/{cls}_{n:02d}.json"         # the auditor's decision for one course


@st.cache_data(ttl=60, show_spinner="Loading audit decisions…")
def load_audits(_store, ay):
    return [json.loads(_store.read(p)) for p in _store.list(f"ISE_AUDIT/{ay}")]


@st.cache_data(ttl=60, show_spinner="Loading ISE data…")
def load_all(_store, ay):
    return [json.loads(_store.read(p)) for p in _store.list(f"ISE/{ay}")]


# ------------------------------------------------------------------ faculty page
def planning_page(store, ay, classes, co_count=5, target=None, meta=None):
    st.header("📝 ISE planning")
    if store is None:
        st.error("Shared storage is not configured. Ask the administrator to add GITHUB_TOKEN and "
                 "GITHUB_DATA_REPO in the app's Secrets."); return
    meta = meta or {}
    flash = st.session_state.pop("flash", None)
    if flash: st.success(flash)
    cls = st.selectbox("Class", list(classes))
    labels = [f"{c['code']} – {c['name']}  ·  {c['faculty']}" for c in classes[cls]]
    n = st.selectbox("Course name", range(len(labels)), format_func=lambda i: labels[i])
    c = classes[cls][n]
    try:
        data = _read(store, ay, cls, n) or {"cls": cls, "idx": n, "code": c["code"], "course": c["name"],
                                            "faculty": c["faculty"], "activities": []}
    except Exception as e:
        st.error(f"Could not access shared storage ({e})."); return
    try:
        raw = store.read_optional(_apath(ay, cls, n))
        if raw:
            rec = json.loads(raw)
            msg = f"🔍 **Audit decision: {rec['decision']}** – {rec.get('comment') or 'no comment'}  (by {rec['auditor']}, {rec['date']})"
            (st.success if rec["decision"] == DECISIONS[0] else st.warning if rec["decision"] == DECISIONS[1] else st.error)(msg)
    except Exception:
        pass
    acts = data["activities"]
    used_max = max([int(x[2:]) for a in acts for x in a["cos"]] or [0])
    opts = [k for k in (4, 5, 6) if k >= used_max]
    stored = data.get("co_count", co_count)
    co_n = st.radio("Number of course outcomes (COs) in this course", opts, horizontal=True,
                    index=opts.index(stored) if stored in opts else 0, key=f"con|{cls}|{n}",
                    help="Cannot be lowered below the highest CO already used in an activity.")
    # ---- step 1: write the course outcomes
    st.subheader("1. Course outcomes")
    with st.form(f"co_form|{cls}|{n}"):
        texts = [st.text_input(f"CO{i} *", value=data.get("co_text", {}).get(f"CO{i}", ""),
                               key=f"cot|{cls}|{n}|{i}|{co_n}") for i in range(1, co_n + 1)]
        co_saved = st.form_submit_button("💾 Save course outcomes")
    if co_saved:
        if not all(t.strip() for t in texts):
            st.error("Write the statement of every course outcome.")
        else:
            try:
                data["co_count"] = co_n
                data["co_text"] = {f"CO{i}": t.strip() for i, t in enumerate(texts, 1)}
                _write(store, ay, cls, n, data); st.success("Course outcomes saved.")
            except Exception as e:
                st.error(f"Could not save ({e}).")
    co_text = data.get("co_text", {})
    if co_text:
        with st.expander("Key terms the rubric will use from each CO"):
            for k, t in co_text.items(): st.write(f"**{k}** → " + ("; ".join(co_terms(t)) or "(no key term found – rewrite the statement)"))
            st.caption("If a term looks wrong, edit the CO statement above, or type your own key terms when adding an activity.")
    ready = data.get("co_count") == co_n and all(co_text.get(f"CO{i}") for i in range(1, co_n + 1))
    # ---- step 2: add activities
    st.subheader("2. Add an ISE activity")
    ok = saved = False
    if not ready:
        st.info("Write and save the course outcomes above first. They are used in the notice and the rubric.")
    else:
        v = st.session_state.setdefault("ise_ver", 0)      # new number after a save -> fresh empty form
        st.caption("Fill in all the fields, then click **Add activity**. (Pressing Enter inside a box also submits the form.)")
        with st.form("ise_form"):
            name = st.text_input("Name of activity *", key=f"an|{v}")
            marks = st.number_input("Total marks *", min_value=0.0, step=1.0, key=f"am|{v}")
            cos = st.multiselect("Course outcome(s) mapped *", [f"CO{i}" for i in range(1, co_n + 1)],
                                 format_func=lambda k: f"{k} – {co_text[k][:70]}", key=f"ac|{v}")
            bloom = st.multiselect("Bloom's level *", BLOOMS, key=f"ab|{v}")
            date = st.date_input("Planned date of activity *", dt.date.today(), key=f"ad|{v}")
            topics = st.text_area("Topic / syllabus covered *  (shown on the ISE calendar and the notice)", key=f"at|{v}")
            kw = st.text_input("Key terms for the rubric (optional – leave blank to take them from the COs)", key=f"ak|{v}")
            ok = st.form_submit_button("➕ Add activity", type="primary")
    if ok:
        errs = [m for m, bad in [("Enter the name of the activity.", not name.strip()),
                                 ("Total marks must be more than 0.", marks <= 0),
                                 ("Select at least one course outcome.", not cos),
                                 ("Select at least one Bloom's level.", not bloom),
                                 ("Write the topic / syllabus covered.", not topics.strip())] if bad]
        for e in errs: st.error(e)
        if not errs:
            try:
                acts.append({"name": name.strip(), "marks": marks, "cos": cos, "bloom": bloom, "date": date.isoformat(),
                             "topics": topics.strip(), "keywords": kw.strip(), "added": dt.datetime.now().strftime("%d/%m/%Y %H:%M")})
                _write(store, ay, cls, n, data)
                saved = True
            except Exception as e:
                acts.pop(); st.error(f"Could not save ({e}).")
    if saved:                                               # clear the form only after a successful save
        st.session_state["ise_ver"] += 1
        st.session_state["flash"] = f"Saved: {name.strip()}"
        st.rerun()
    total = sum(a["marks"] for a in acts)
    req = ISE_ACTIVITIES.get(cls)
    st.subheader(f"3. Planned activities – {c['code']}")
    m = st.columns(2)
    m[0].metric("Activities planned", f"{len(acts)}" + (f" / {req} required" if req else ""))
    m[1].metric("Total ISE marks planned", f"{total:g}" + (f" / {target:g}" if target else ""))
    if req and len(acts) < req:
        st.info(f"{req - len(acts)} more activity(ies) to be added for {cls}.")
    if req and len(acts) > req:
        st.warning(f"{cls} needs {req} activities, but {len(acts)} are entered. Please delete the extra one(s).")
    if target and total > target:
        st.warning(f"Total marks ({total:g}) exceed the ISE total of {target:g}.")
    if not acts:
        st.info("No activities added yet for this course."); return
    widths = [3, 1, 2, 3, 2, 1]
    for col, t in zip(st.columns(widths), ["Activity", "Marks", "COs", "Bloom's level", "Planned date", ""]):
        col.caption(t)
    for i, a in enumerate(acts):
        cols = st.columns(widths)
        cols[0].write(a["name"]); cols[1].write(f"{a['marks']:g}")
        cols[2].write(", ".join(a["cos"])); cols[3].write(", ".join(a["bloom"]))
        cols[4].write(dt.date.fromisoformat(a["date"]).strftime("%d/%m/%Y"))
        if cols[5].button("🗑", key=f"del|{cls}|{n}|{i}", help="Delete this activity"):
            try:
                acts.pop(i); _write(store, ay, cls, n, data); st.rerun()
            except Exception as e:
                st.error(f"Could not delete ({e}).")
    st.subheader("4. Notice and rubric sheet (black and white)")
    st.caption("Notice as a Word file; rubric sheet as PDF and Excel.")
    for i, a in enumerate(acts):
        cols = st.columns([3, 2, 2, 2]); cols[0].write(a["name"])
        cols[0].caption("Rubric key terms: " + ("; ".join(key_terms(co_text, a["cos"], a.get("keywords", ""))) or "-")); f = f"{c['code']}_{i + 1}"
        cols[1].download_button("📢 Notice (Word)", make_notice(meta, cls, c, a, co_text), f"ISE_Notice_{f}.docx",
                                DOCX, key=f"nt|{cls}|{n}|{i}", on_click="ignore")
        cols[2].download_button("📋 Rubric (PDF)", make_rubric(meta, cls, c, a, co_text), f"ISE_Rubric_{f}.pdf",
                                "application/pdf", key=f"rb|{cls}|{n}|{i}", on_click="ignore")
        cols[3].download_button("📊 Rubric (Excel)", make_rubric_xlsx(meta, cls, c, a, co_text), f"ISE_Rubric_{f}.xlsx",
                                XLSX, key=f"rx|{cls}|{n}|{i}", on_click="ignore")


# ------------------------------------------------------------------ auditor page
def summarise(datas, classes, co_count, target, audits=None):
    audits = audits or {}
    by = {(d["cls"], d["idx"]): d for d in datas}
    rows = []
    for cls, cs in classes.items():
        for n, c in enumerate(cs):
            acts = by.get((cls, n), {}).get("activities", [])
            used = sorted({co for a in acts for co in a["cos"]}, key=lambda x: int(x[2:]))
            co_n = by.get((cls, n), {}).get("co_count", co_count)
            gaps = [f"CO{i}" for i in range(1, co_n + 1) if f"CO{i}" not in used]
            total = sum(a["marks"] for a in acts)
            req = ISE_ACTIVITIES.get(cls)
            if not acts:
                flag = "❌ No ISE planned"
            else:
                issues = []
                if not by[(cls, n)].get("co_text"): issues.append("CO statements not entered")
                if req and len(acts) < req: issues.append(f"Only {len(acts)} of {req} activities")
                if req and len(acts) > req: issues.append(f"{len(acts)} activities (required {req})")
                if gaps: issues.append("COs not mapped: " + ", ".join(gaps))
                if target and abs(total - target) > 1e-9: issues.append(f"Total {total:g} ≠ {target:g}")
                flag = "⚠ " + "; ".join(issues) if issues else "✅ OK"
            a = audits.get((cls, n))
            rows.append({"Class": cls, "Code": c["code"], "Course": c["name"], "Faculty": c["faculty"],
                         "COs in course": co_n, "Required": req, "Activities": len(acts), "Total marks": total,
                         "COs mapped": ", ".join(used),
                         "Bloom levels": ", ".join(sorted({b for x in acts for b in x["bloom"]})),
                         "Audit flag": flag,
                         "Decision": a["decision"] if a else ("Not yet audited" if acts else "No ISE planned"),
                         "Comment": a.get("comment", "") if a else "", "Auditor": a["auditor"] if a else "",
                         "Audit date": a["date"] if a else ""})
    return pd.DataFrame(rows)


def _calendar_html(acts, year, month):
    """Month calendar (Mon-Sun); dates with an ISE are shaded and list class, course, activity and topic."""
    e = _html.escape
    cell = "border:1px solid rgba(128,128,128,.55);vertical-align:top;padding:4px;height:96px;"
    head = "".join(f"<th style='{cell}height:auto;text-align:center'>{d}</th>" for d in ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"])
    body = ""
    for week in ise_report.month_weeks(acts, year, month):
        body += "<tr>"
        for d, inm, items in week:
            style = cell + ("opacity:.3;" if not inm else "background:rgba(128,128,128,.16);" if items else "")
            inner = f"<div style='font-weight:700'>{d.day}</div>"
            for a in items:
                top = (a.get("Topic") or "").strip()
                inner += ("<div style='margin-top:3px;padding:2px 4px;border:1px solid currentColor;border-radius:3px;font-size:11px;line-height:1.25'>"
                          f"<b>{e(a['Class'])}</b> {e(a['Code'])}<br/>{e(a['Activity'])} ({a['Total marks']:g})"
                          + (f"<br/><i>{e(top[:90])}</i>" if top else "") + "</div>")
            body += f"<td style='{style}'>{inner}</td>"
        body += "</tr>"
    return (f"<div style='font-weight:700;margin:4px 0'>{dt.date(year, month, 1):%B %Y}</div>"
            f"<table style='width:100%;border-collapse:collapse;table-layout:fixed;font-size:12px'><tr>{head}</tr>{body}</table>")


def audit_page(store, ay, classes, co_count=5, target=None, auditor="", meta=None):
    st.header("🔍 ISE audit")
    if store is None:
        st.error("Shared storage is not configured, so ISE entries cannot be loaded."); return
    meta = meta or {}
    flash = st.session_state.pop("flash", None)
    if flash: st.success(flash)
    if st.button("🔄 Refresh"): load_all.clear(); load_audits.clear()
    try:
        datas = load_all(store, ay)
        audits = {(a["cls"], a["idx"]): a for a in load_audits(store, ay)}
    except Exception as e: st.error(f"Could not read ISE data ({e})."); return
    by = {(d["cls"], d["idx"]): d for d in datas}
    summ = summarise(datas, classes, co_count, target, audits)
    acts = pd.DataFrame([{"Class": d["cls"], "Code": d["code"], "Course": d["course"],
                          "Faculty": d["faculty"], "Activity": a["name"], "Total marks": a["marks"],
                          "COs": ", ".join(a["cos"]), "Bloom's level": ", ".join(a["bloom"]),
                          "Topic": a.get("topics", ""), "Planned date": a["date"]} for d in datas for a in d["activities"]])
    no = int((summ["Activities"] == 0).sum()); issues = int(summ["Audit flag"].str.startswith("⚠").sum())
    m = st.columns(4)
    m[0].metric("Courses with ISE planned", f"{len(summ) - no} / {len(summ)}")
    m[1].metric("No ISE planned", no); m[2].metric("Courses with issues", issues)
    m[3].metric("Total activities", len(acts))
    dc = summ["Decision"].value_counts(); m = st.columns(4)
    for col, k in zip(m, DECISIONS + ["Not yet audited"]): col.metric(k, int(dc.get(k, 0)))
    st.subheader("Course-wise ISE summary")
    st.dataframe(summ.drop(columns=["Bloom levels", "Audit date"]), width="stretch", hide_index=True)
    if acts.empty:
        st.info("No ISE activities have been entered yet."); return

    # ---- decision for one subject
    st.subheader("Audit decision for a subject")
    cls = st.selectbox("Class", list(classes), key="ad_cls")
    labels = [f"{c['code']} – {c['name']}  ·  {c['faculty']}" for c in classes[cls]]
    n = st.selectbox("Course", range(len(labels)), format_func=lambda i: labels[i], key=f"ad_n|{cls}")
    d = by.get((cls, n))
    if not d or not d["activities"]:
        st.info("The faculty has not entered any ISE activity for this course yet.")
    else:
        st.dataframe(pd.DataFrame([{"Activity": a["name"], "Total marks": a["marks"], "COs": ", ".join(a["cos"]),
                                    "Bloom's level": ", ".join(a["bloom"]), "Planned date": a["date"]} for a in d["activities"]]),
                     width="stretch", hide_index=True)
        if d.get("co_text"):
            with st.expander("Course outcome statements"):
                for k, t in d["co_text"].items(): st.write(f"**{k}** – {t}")
        rec = audits.get((cls, n)) or {}
        key = f"{cls}|{n}"
        decision = st.radio("Decision", DECISIONS, key=f"dec|{key}", horizontal=True,
                            index=DECISIONS.index(rec["decision"]) if rec.get("decision") in DECISIONS else 0)
        comment = st.text_area("Comment (required for 'Accepted with minor correction' and 'Rejected')",
                               value=rec.get("comment", ""), key=f"cmt|{key}")
        who = st.text_input("Auditor name *", value=rec.get("auditor") or auditor, key="ad_name")
        if st.button("💾 Save decision", type="primary", key=f"sv|{key}"):
            if not who.strip(): st.error("Enter the auditor name.")
            elif decision != DECISIONS[0] and not comment.strip(): st.error("Write a comment for this decision.")
            else:
                try:
                    store.save(_apath(ay, cls, n), json.dumps({"cls": cls, "idx": n, "code": d["code"], "course": d["course"],
                               "faculty": d["faculty"], "decision": decision, "comment": comment.strip(), "auditor": who.strip(),
                               "date": dt.date.today().strftime("%d/%m/%Y")}, ensure_ascii=False, indent=1).encode("utf-8"))
                    load_audits.clear()
                    st.session_state["flash"] = f"Decision saved for {d['code']}: {decision}"
                except Exception as e:
                    st.error(f"Could not save ({e})."); st.stop()
                st.rerun()

    # ---- one combined report
    st.subheader("ISE calendar and audit summary (all ISE together)")
    st.caption("One report with the full ISE calendar, class-wise summary and every course's audit decision.")
    c1, c2 = st.columns(2)
    c1.download_button("⬇ Report (PDF)", ise_report.make_pdf(meta, summ, acts), f"ISE_Calendar_Audit_Summary_{ay}.pdf",
                       "application/pdf", on_click="ignore")
    c2.download_button("⬇ Report (Excel)", ise_report.make_xlsx(summ, acts), f"ISE_Calendar_Audit_Summary_{ay}.xlsx",
                       XLSX, on_click="ignore")
    st.subheader("📅 ISE calendar")
    months = sorted({a[:7] for a in acts["Planned date"]})
    idx = next((i for i, mm in enumerate(months) if mm >= dt.date.today().strftime("%Y-%m")), 0)
    k1, k2 = st.columns(2)
    ym = k1.selectbox("Month", months, index=idx, key="cal_month",
                      format_func=lambda x: dt.date.fromisoformat(x + "-01").strftime("%B %Y"))
    kc = k2.selectbox("Class", ["All"] + list(classes), key="cal_cls")
    st.html(_calendar_html(acts if kc == "All" else acts[acts["Class"] == kc], int(ym[:4]), int(ym[5:])))
    g1, g2 = st.columns(2)
    co = pd.Series([x for d in datas for a in d["activities"] for x in a["cos"]]).value_counts()
    top = max([d.get("co_count", co_count) for d in datas] + [co_count])
    g1.caption("Activities per course outcome")
    g1.bar_chart(co.reindex([f"CO{i}" for i in range(1, top + 1)], fill_value=0))
    bl = pd.Series([x for d in datas for a in d["activities"] for x in a["bloom"]]).value_counts()
    g2.caption("Activities per Bloom's level")
    g2.bar_chart(bl.reindex(BLOOMS, fill_value=0))
    st.subheader("All planned activities")
    pick = st.selectbox("Class", ["All"] + list(classes), key="all_cls")
    view = acts if pick == "All" else acts[acts["Class"] == pick]
    st.dataframe(view.sort_values("Planned date"), width="stretch", hide_index=True)
