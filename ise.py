"""ISE (In-Semester Evaluation): faculty planning page + auditor ISE audit page."""
VERSION = "2026-12-24-1"
import io, re, json, html as _html, datetime as dt
import pandas as pd
import streamlit as st
import ise_report
from ise_report import DECISIONS

BLOOMS = ["L1 Remember", "L2 Understand", "L3 Apply", "L4 Analyze", "L5 Evaluate", "L6 Create"]
# Number of ISE activities required per class (edit here if the rule changes)
ISE_ACTIVITIES = {"SY": 2, "TY": 3, "B.Tech": 3}
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def slug(s):
    return re.sub(r"[^A-Za-z0-9]+", "_", str(s)).strip("_")[:40]


def _apath(ay, cls, code, faculty):
    return f"ISE_AUDIT/{ay}/{cls}_{slug(code)}_{slug(faculty)}.json"     # the auditor's decision for one course


@st.cache_data(ttl=60, show_spinner="Loading audit decisions…")
def load_audits(_store, ay):
    return [json.loads(_store.read(p)) for p in _store.list(f"ISE_AUDIT/{ay}")]


@st.cache_data(ttl=60, show_spinner="Loading ISE data…")
def load_all(_store, ay):
    return [json.loads(_store.read(p)) for p in _store.list(f"ISE/{ay}")]


def _norm(s):
    return re.sub(r"\W+", "", str(s).lower())


def index_courses(datas, classes):
    """The department course list plus any typed course that is not in it; returns (courses per class, {(class, n): saved data}).
    A course is recognised by its code and faculty name, so a course typed by a faculty member joins the right row."""
    allc = {cls: [dict(c) for c in cs] for cls, cs in classes.items()}
    by = {}
    for d in datas:
        cs = allc.setdefault(d["cls"], [])
        n = next((i for i, c in enumerate(cs) if c["code"] == d["code"] and _norm(c["faculty"]) == _norm(d["faculty"])), None)
        if n is None:
            n = next((i for i, c in enumerate(cs) if c["code"] == d["code"] and (d["cls"], i) not in by), None)
        if n is None:
            cs.append({"code": d["code"], "name": d["course"], "faculty": d["faculty"]}); n = len(cs) - 1
        by[(d["cls"], n)] = d                                              # a later file for the same course replaces an older one
    return allc, by


def index_audits(recs, allc):
    out = {}
    for r in recs:
        cs = allc.get(r["cls"], [])
        n = next((i for i, c in enumerate(cs) if c["code"] == r["code"] and _norm(c["faculty"]) == _norm(r["faculty"])), None)
        if n is None: n = next((i for i, c in enumerate(cs) if c["code"] == r["code"]), None)
        if n is not None: out[(r["cls"], n)] = r
    return out


def summarise(allc, by, co_count, target, audits=None):
    audits = audits or {}
    rows = []
    for cls, cs in allc.items():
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
        raw, recs = load_all(store, ay), load_audits(store, ay)
    except Exception as e: st.error(f"Could not read ISE data ({e})."); return
    classes, by = index_courses(raw, classes)                      # typed courses that are not in the department list are added
    datas = list(by.values()); audits = index_audits(recs, classes)
    summ = summarise(classes, by, co_count, target, audits)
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
                    store.save(_apath(ay, cls, d["code"], d["faculty"]), json.dumps({"cls": cls, "code": d["code"], "course": d["course"],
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
