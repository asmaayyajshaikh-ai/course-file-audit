"""Scoring, analysis, merging and report generation (PDF + Excel)."""
VERSION = "2026-12-24-1"
import io
from xml.sax.saxutils import escape as esc
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table,
                                TableStyle, Image, PageBreak)

PENDING = "Absent - file not available (re-audit later)"
GRADE_COLORS = {"Excellent": "#C8E6C9", "Good": "#E8F5E9", "Needs Improvement": "#FFF3CD",
                "Critical": "#F8D7DA", "Re-audit pending": "#E0E0E0"}


def grade(p):
    return ("Excellent" if p >= 90 else "Good" if p >= 75
            else "Needs Improvement" if p >= 50 else "Critical")


def build_df(records, params):
    """records: dict(cls, code, course, faculty, ticks, remark, status, auditor)"""
    rows = []
    for r in records:
        base = {"Auditor": r.get("auditor", ""), "Class": r["cls"], "Code": r["code"],
                "Course": r["course"], "Faculty": r["faculty"],
                "Auditee": r.get("status", "Present"), "Total": len(params)}
        if r.get("status") == PENDING:                     # not scored
            rows.append({**base, "Done": 0, "Score %": float("nan"),
                         "Missing": "File not available - re-audit required",
                         "Remark": r["remark"].strip(), **{p: "-" for p in params}})
            continue
        done = sum(r["ticks"])
        rows.append({**base, "Done": done, "Score %": round(100 * done / len(params), 1),
                     "Missing": "; ".join(p for p, t in zip(params, r["ticks"]) if not t),
                     "Remark": r["remark"].strip(),
                     **{p: ("✔" if t else "✘") for p, t in zip(params, r["ticks"])}})
    df = pd.DataFrame(rows)
    df["Grade"] = [("Re-audit pending" if s != s else grade(s)) for s in df["Score %"]]
    return df


def merge_submissions(datas, class_order=()):
    """Combine several auditors' saved JSON files into one record list."""
    recs, metas, comments = {}, [], []
    for d in datas:
        m = d["meta"]; metas.append(m)
        for r in d["records"]:
            r.setdefault("auditor", m["auditor"])
            recs[(r["cls"], r["code"], r["faculty"])] = r      # same course twice: latest wins
        if d.get("overall_comment", "").strip():
            comments.append(f"{m['auditor']}: {d['overall_comment'].strip()}")
    order = {c: i for i, c in enumerate(class_order)}
    out = sorted(recs.values(), key=lambda r: order.get(r["cls"], 99))
    return out, metas, comments


def analyse(df, params):
    pend = df[df["Grade"] == "Re-audit pending"]
    absent = int((df["Auditee"] != "Present").sum())
    df = df[df["Grade"] != "Re-audit pending"]
    a = {"overall": round(df["Score %"].mean(), 1) if len(df) else 0.0,
         "courses": len(df), "pending": len(pend), "absent": absent}
    if df.empty:
        a.update(by_class=pd.Series(dtype=float), by_faculty=pd.Series(dtype=float),
                 by_param=pd.Series(dtype=float), grades=pd.Series(dtype=int), full=0,
                 insights=["No course file could be scored; all need a re-audit."])
        return a
    a["by_class"] = df.groupby("Class", sort=False)["Score %"].mean().round(1)
    a["by_faculty"] = df.groupby("Faculty")["Score %"].mean().round(1).sort_values()
    a["by_param"] = pd.Series(
        {p: round(100 * (df[p] == "✔").mean(), 1) for p in params}).sort_values()
    a["grades"] = df["Grade"].value_counts()
    a["full"] = int((df["Score %"] == 100).sum())
    ins = [f"Overall compliance is {a['overall']}% across {a['courses']} course files "
           f"({grade(a['overall'])}); {a['full']} file(s) are 100% complete."]
    ins.append("Most frequently missing documents: " + ", ".join(
        f"{k} ({v}% present)" for k, v in a["by_param"].head(3).items()) + ".")
    if len(a["by_class"]) > 1:
        ins.append(f"Weakest class: {a['by_class'].idxmin()} ({a['by_class'].min()}%); "
                   f"strongest: {a['by_class'].idxmax()} ({a['by_class'].max()}%).")
    low = df[df["Score %"] < 50]
    if len(low):
        ins.append("Critical files (<50%): " + ", ".join(
            f"{r.Code} ({r.Faculty})" for r in low.itertuples()) + ".")
    if absent:
        ins.append(f"Auditee (faculty) not present for {absent} course(s); {len(pend)} file(s) "
                   "were not available and need a re-audit"
                   + (": " + ", ".join(f"{x.Code} ({x.Faculty})" for x in pend.itertuples())
                      if len(pend) else "") + ".")
    ins.append("Recommended action: faculty with missing items should submit them "
               "to the Academic Coordinator before the next review.")
    a["insights"] = ins
    return a


def auditor_table(df):
    rows = []
    for name, g in df.groupby("Auditor", sort=False):
        avg = g["Score %"].mean()
        rows.append([name, ", ".join(dict.fromkeys(g["Class"])), len(g),
                     "-" if avg != avg else f"{avg:.1f}%", int((g["Grade"] == "Re-audit pending").sum())])
    return rows


def _chart(series, title, color="#2E5BBA", fig_w=7, horizontal=True):
    n = len(series)
    fig, ax = plt.subplots(figsize=(fig_w, max(2.2, 0.32 * n + 0.8) if horizontal else 3))
    labels, vals = series.index.astype(str), series.values
    if horizontal:
        ax.barh(labels, vals, color=color); ax.set_xlim(0, 115)
        for i, v in enumerate(vals): ax.text(v + 1, i, f"{v}%", va="center", fontsize=7)
    else:                                   # vertical bars: the limit belongs on the y axis
        ax.bar(labels, vals, color=color); ax.set_ylim(0, 115)
        for i, v in enumerate(vals): ax.text(i, v + 1.5, f"{v}%", ha="center", fontsize=8)
    ax.set_title(title, fontsize=10); ax.tick_params(labelsize=7); fig.tight_layout()
    buf = io.BytesIO(); fig.savefig(buf, format="png", dpi=150)
    h = fig.get_size_inches()[1]; plt.close(fig); buf.seek(0)
    return Image(buf, width=16 * cm, height=16 * cm * h / fig_w)


def _tbl(data, widths=None, extra=()):
    t = Table(data, colWidths=widths, repeatRows=1)
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2E5BBA")),
                           ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                           ("FONTSIZE", (0, 0), (-1, -1), 8),
                           ("GRID", (0, 0), (-1, -1), .4, colors.grey),
                           ("VALIGN", (0, 0), (-1, -1), "TOP"), *extra]))
    return t


def make_pdf(meta, df, a, params, overall_comment):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=1.5*cm, rightMargin=1.5*cm,
                            topMargin=1.5*cm, bottomMargin=1.5*cm)
    st = getSampleStyleSheet(); small = st["BodyText"].clone("s", fontSize=7.5, leading=9)
    P = lambda t, s="BodyText": Paragraph(t, small if s == "small" else st[s])
    multi = df["Auditor"].nunique() > 1
    sc = lambda v: "Pending" if v != v else f"{v}%"
    el = [P(esc(meta["institute"]), "Title"),
          P("Course File Audit Report" + (" – Consolidated" if multi else ""), "Heading2"),
          P(f"<b>Department:</b> {esc(meta['dept'])} &nbsp; <b>AY:</b> {meta['ay']} &nbsp; "
            f"<b>Date:</b> {meta['date']}"),
          P(f"<b>{'Auditors' if multi else 'Auditor'}:</b> {esc(meta['auditor'])} "
            f"({esc(meta['email'])})"), Spacer(1, 8), P("1. Summary", "Heading3"),
          _tbl([["Overall score", "Files audited", "Grade", "100% complete", "Re-audit pending"],
                [f"{a['overall']}%", a["courses"], grade(a["overall"]), a["full"], a["pending"]]])]
    if multi:
        el += [Spacer(1, 6), P("Auditor-wise summary", "Heading4"),
               _tbl([["Auditor", "Classes", "Files", "Avg score", "Re-audit pending"]]
                    + auditor_table(df))]

    # ---- 2. Course-wise summary (one row per course) ----
    hdr = ["#", "Class", "Course", "Faculty"] + (["Auditor"] if multi else []) + ["Done", "Score", "Grade"]
    w = ([0.6, 1.3, 4.6, 3.0, 2.4, 1.2, 1.4, 3.5] if multi else [0.7, 1.5, 5.5, 3.6, 1.4, 1.5, 3.8])
    rows, extra = [hdr], []
    for i, (_, r) in enumerate(df.iterrows(), 1):
        done = "-" if r["Grade"] == "Re-audit pending" else f"{r['Done']}/{r['Total']}"
        rows.append([i, r["Class"], P(esc(f"{r['Code']} {r['Course']}"), "small"),
                     P(esc(r["Faculty"]), "small")] + ([P(esc(r["Auditor"]), "small")] if multi else [])
                    + [done, sc(r["Score %"]), r["Grade"]])
        extra.append(("BACKGROUND", (len(hdr) - 1, i), (len(hdr) - 1, i),
                      colors.HexColor(GRADE_COLORS[r["Grade"]])))
    el += [Spacer(1, 8), P("2. Course-wise Summary", "Heading3"), _tbl(rows, [x * cm for x in w], extra)]

    # ---- 3. Analysis ----
    el += [Spacer(1, 8), P("3. Analysis", "Heading3")] + [P("• " + esc(i)) for i in a["insights"]]
    if len(a["by_class"]):
        el += [Spacer(1, 6),
               _chart(a["by_class"], "Average score by class", horizontal=False, fig_w=6),
               _chart(a["by_param"], "% of course files containing each document", "#2E8B57"),
               _chart(a["by_faculty"], "Average score by faculty", "#C97B1A")]
    el += [PageBreak(), P("4. Detailed Findings (missing items and remarks)", "Heading3")]
    rows = [["Class", "Course", "Faculty", "Score", "Missing items / Remark"]]
    for _, r in df.sort_values(["Class", "Score %"], kind="stable").iterrows():
        txt = f"<b>Missing:</b> {esc(r['Missing']) or '—'}"
        if r["Remark"]: txt += f"<br/><b>Remark:</b> {esc(r['Remark'])}"
        if r["Auditee"] != "Present": txt = f"<b>Auditee:</b> {esc(r['Auditee'])}<br/>" + txt
        rows.append([r["Class"], P(esc(f"{r['Code']} {r['Course']}"), "small"),
                     P(esc(r["Faculty"]), "small"), sc(r["Score %"]), P(txt, "small")])
    el += [_tbl(rows, [1.5*cm, 4.5*cm, 3*cm, 1.4*cm, 7.6*cm]), Spacer(1, 8),
           P("5. Auditor's Overall Comment", "Heading3"),
           P(esc(overall_comment.strip()).replace("\n", "<br/>") or "—"), Spacer(1, 20),
           P("Auditor sign: ____________ &nbsp;&nbsp; Academic Coordinator: ____________ "
             "&nbsp;&nbsp; HOD: ____________")]
    doc.build(el)
    return buf.getvalue()


def make_xlsx(df, a):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.drop(columns=["Done", "Total"]).to_excel(w, sheet_name="Audit Matrix", index=False)
        if len(a["by_class"]):
            a["by_class"].rename("Avg Score %").to_frame().to_excel(w, sheet_name="By Class")
            a["by_faculty"].rename("Avg Score %").to_frame().to_excel(w, sheet_name="By Faculty")
            a["by_param"].rename("% Present").to_frame().to_excel(w, sheet_name="By Document")
    return buf.getvalue()
