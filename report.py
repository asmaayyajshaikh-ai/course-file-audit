"""Scoring, analysis and report generation (PDF + Excel)."""
import io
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


def grade(p):
    return ("Excellent" if p >= 90 else "Good" if p >= 75
            else "Needs Improvement" if p >= 50 else "Critical")


def build_df(records, params):
    """records: list of dict(cls, code, course, faculty, ticks[list[bool]], remark)"""
    rows = []
    for r in records:
        if r.get("status") == PENDING:           # file not available -> not scored
            rows.append({"Class": r["cls"], "Code": r["code"], "Course": r["course"],
                         "Faculty": r["faculty"], "Auditee": r["status"], "Done": 0,
                         "Total": len(params), "Score %": float("nan"),
                         "Missing": "File not available - re-audit required",
                         "Remark": r["remark"].strip(), **{p: "-" for p in params}})
            continue
        done = sum(r["ticks"])
        rows.append({
            "Class": r["cls"], "Code": r["code"], "Course": r["course"],
            "Faculty": r["faculty"], "Auditee": r.get("status", "Present"),
            "Done": done, "Total": len(params),
            "Score %": round(100 * done / len(params), 1),
            "Missing": "; ".join(p for p, t in zip(params, r["ticks"]) if not t),
            "Remark": r["remark"].strip(),
            **{p: ("✔" if t else "✘") for p, t in zip(params, r["ticks"])},
        })
    df = pd.DataFrame(rows)
    df["Grade"] = [("Re-audit pending" if s != s else grade(s)) for s in df["Score %"]]
    return df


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
    a["by_class"] = df.groupby("Class")["Score %"].mean().round(1)
    a["by_faculty"] = df.groupby("Faculty")["Score %"].mean().round(1).sort_values()
    a["by_param"] = pd.Series(
        {p: round(100 * (df[p] == "✔").mean(), 1) for p in params}).sort_values()
    a["grades"] = df["Grade"].value_counts()
    a["full"] = int((df["Score %"] == 100).sum())
    ins = [f"Overall compliance is {a['overall']}% across {a['courses']} course files "
           f"({grade(a['overall'])}); {a['full']} file(s) are 100% complete."]
    ws = a["by_param"].head(3)
    ins.append("Most frequently missing documents: " +
               ", ".join(f"{k} ({v}% present)" for k, v in ws.items()) + ".")
    ins.append(f"Weakest class: {a['by_class'].idxmin()} ({a['by_class'].min()}%); "
               f"strongest: {a['by_class'].idxmax()} ({a['by_class'].max()}%).")
    low = df[df["Score %"] < 50]
    if len(low):
        ins.append("Critical files (<50%): " + ", ".join(
            f"{r.Code} ({r.Faculty})" for r in low.itertuples()) + ".")
    if absent:
        ins.append(f"Auditee (faculty) not present for {absent} course(s); "
                   f"{len(pend)} file(s) were not available and need a re-audit"
                   + (": " + ", ".join(f"{x.Code} ({x.Faculty})" for x in pend.itertuples()) if len(pend) else "") + ".")
    ins.append("Recommended action: faculty with missing items should submit them "
               "to the Academic Coordinator before the next review.")
    a["insights"] = ins
    return a


def _chart(series, title, color="#2E5BBA", fig_w=7, horizontal=True):
    fig, ax = plt.subplots(figsize=(fig_w, max(2.2, 0.32 * len(series) + 0.8)))
    (ax.barh if horizontal else ax.bar)(series.index.astype(str), series.values, color=color)
    ax.set_xlim(0, 100); ax.set_title(title, fontsize=10)
    for i, v in enumerate(series.values):
        ax.text(v + 1, i, f"{v}%", va="center", fontsize=7)
    ax.tick_params(labelsize=7); fig.tight_layout()
    buf = io.BytesIO(); fig.savefig(buf, format="png", dpi=150); plt.close(fig)
    buf.seek(0)
    return Image(buf, width=16 * cm, height=16 * cm * fig.get_size_inches()[1] / fig_w)


def make_pdf(meta, df, a, params, overall_comment):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=1.5*cm, rightMargin=1.5*cm,
                            topMargin=1.5*cm, bottomMargin=1.5*cm)
    st = getSampleStyleSheet(); small = st["BodyText"].clone("s", fontSize=7.5, leading=9)
    P = lambda t, s="BodyText": Paragraph(t, st[s] if isinstance(s, str) else s)
    tbl = lambda data, w=None: _tbl(data, w)
    el = [P(meta["institute"], "Title"), P("Course File Audit Report", "Heading2"),
          P(f"<b>Department:</b> {meta['dept']} &nbsp; <b>AY:</b> {meta['ay']} &nbsp; "
            f"<b>Date:</b> {meta['date']}"),
          P(f"<b>Auditor:</b> {meta['auditor']} ({meta['email']})"), Spacer(1, 8),
          P("1. Summary", "Heading3"),
          tbl([["Overall score", "Files audited", "Grade", "100% complete", "Re-audit pending"],
               [f"{a['overall']}%", a["courses"], grade(a["overall"]), a["full"], a["pending"]]]),
          Spacer(1, 6), P("2. Analysis", "Heading3")]
    el += [P("• " + i) for i in a["insights"]]
    el += [Spacer(1, 6),
           *([_chart(a["by_class"], "Average score by class", horizontal=False, fig_w=5),
           _chart(a["by_param"], "% of course files containing each document", "#2E8B57"),
           _chart(a["by_faculty"], "Average score by faculty", "#C97B1A")] if len(a["by_class"]) else []), PageBreak(),
           P("3. Course-wise Findings", "Heading3")]
    rows = [["Class", "Course", "Faculty", "Score", "Missing items / Remark"]]
    for _, r in df.sort_values(["Class", "Score %"]).iterrows():
        txt = (f"<b>Missing:</b> {r['Missing'] or '—'}" +
               (f"<br/><b>Remark:</b> {r['Remark']}" if r["Remark"] else ""))
        sc = "Pending" if r["Score %"] != r["Score %"] else f"{r['Score %']}%"
        if r["Auditee"] != "Present":
            txt = f"<b>Auditee:</b> {r['Auditee']}<br/>" + txt
        rows.append([r["Class"], P(f"{r['Code']} {r['Course']}", small),
                     P(r["Faculty"], small), sc, P(txt, small)])
    el += [tbl(rows, [1.5*cm, 4.5*cm, 3*cm, 1.4*cm, 7.6*cm]), Spacer(1, 8),
           P("4. Auditor's Overall Comment", "Heading3"),
           P(overall_comment.strip() or "—"), Spacer(1, 20),
           P("Auditor sign: ____________ &nbsp;&nbsp; Academic Coordinator: ____________ "
             "&nbsp;&nbsp; HOD: ____________")]
    doc.build(el)
    return buf.getvalue()


def _tbl(data, widths=None):
    t = Table(data, colWidths=widths, repeatRows=1)
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2E5BBA")),
                           ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                           ("FONTSIZE", (0, 0), (-1, -1), 8),
                           ("GRID", (0, 0), (-1, -1), .4, colors.grey),
                           ("VALIGN", (0, 0), (-1, -1), "TOP")]))
    return t


def make_xlsx(df, a):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.drop(columns=["Done", "Total"]).to_excel(w, sheet_name="Audit Matrix", index=False)
        a["by_class"].rename("Avg Score %").to_frame().to_excel(w, sheet_name="By Class")
        a["by_faculty"].rename("Avg Score %").to_frame().to_excel(w, sheet_name="By Faculty")
        a["by_param"].rename("% Present").to_frame().to_excel(w, sheet_name="By Document")
    return buf.getvalue()
