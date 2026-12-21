"""One combined ISE report: calendar of all ISE activities + audit decisions (black and white). PDF and Excel."""
VERSION = "2026-12-18-1"
import io, calendar, datetime as dt
import pandas as pd
from openpyxl.styles import Alignment
from xml.sax.saxutils import escape as esc
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak

DECISIONS = ["Accepted", "Accepted with minor correction", "Rejected"]


def class_summary(summ):
    rows = []
    for cls, g in summ.groupby("Class", sort=False):
        planned = int((g["Activities"] > 0).sum()); dec = g["Decision"].value_counts()
        rows.append([cls, len(g), planned, len(g) - planned, int(g["Activities"].sum()), int(dec.get(DECISIONS[0], 0)),
                     int(dec.get(DECISIONS[1], 0)), int(dec.get(DECISIONS[2], 0)), int(dec.get("Not yet audited", 0))])
    return rows


CLASS_HDR = ["Class", "Courses", "ISE planned", "No ISE", "Activities", "Accepted", "Minor correction", "Rejected", "Not yet audited"]


def clashes(acts):
    """Dates on which one class has more than one ISE activity."""
    out = []
    for (cls, date), g in acts.groupby(["Class", "Planned date"]):
        if len(g) > 1:
            out.append([cls, dt.date.fromisoformat(date).strftime("%d/%m/%Y"), "; ".join(f"{r['Code']} {r['Activity']}" for _, r in g.iterrows())])
    return out


def month_weeks(acts, year, month):
    """Weeks (Mon-Sun) of one month: [(date, in_month, [activity rows])]. Shared by the PDF and the on-screen calendar."""
    by = {}
    for _, a in acts.iterrows():
        by.setdefault(a["Planned date"], []).append(a)
    return [[(d, d.month == month, by.get(d.isoformat(), [])) for d in week]
            for week in calendar.Calendar(0).monthdatescalendar(year, month)]


def _grid(rows, widths, month_rows=()):
    t = Table(rows, colWidths=widths, repeatRows=1)
    st = [("GRID", (0, 0), (-1, -1), .5, colors.black), ("FONTSIZE", (0, 0), (-1, -1), 8), ("VALIGN", (0, 0), (-1, -1), "TOP"),
          ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("LINEBELOW", (0, 0), (-1, 0), 1.5, colors.black)]
    for r in month_rows:
        st += [("SPAN", (0, r), (-1, r)), ("FONTNAME", (0, r), (-1, r), "Helvetica-Bold"), ("LINEBELOW", (0, r), (-1, r), 1, colors.black)]
    t.setStyle(TableStyle(st))
    return t


def make_pdf(meta, summ, acts):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=1.5*cm, rightMargin=1.5*cm, topMargin=1.3*cm, bottomMargin=1.3*cm)
    st = getSampleStyleSheet(); small = st["BodyText"].clone("s", fontSize=7.5, leading=9.2)
    P = lambda t: Paragraph(esc(str(t)), small); H = lambda t: Paragraph(t, st["Heading3"])
    dec = summ["Decision"].value_counts(); planned = int((summ["Activities"] > 0).sum())
    el = [Paragraph(esc(meta.get("institute", "")), st["Heading2"]),
          Paragraph(f"Department of {esc(meta.get('dept', ''))} &nbsp;|&nbsp; AY {meta.get('ay', '')} &nbsp;|&nbsp; Generated on {dt.date.today():%d/%m/%Y}", st["BodyText"]),
          Paragraph("<b>ISE Calendar and Audit Summary</b>", st["Title"]), H("1. Summary"),
          _grid([["Courses", "ISE planned", "No ISE planned", "Total activities", "Total marks", "Accepted", "Accepted with minor correction", "Rejected", "Not yet audited"],
                 [len(summ), planned, len(summ) - planned, len(acts), f"{acts['Total marks'].sum():g}" if len(acts) else 0,
                  int(dec.get(DECISIONS[0], 0)), int(dec.get(DECISIONS[1], 0)), int(dec.get(DECISIONS[2], 0)), int(dec.get("Not yet audited", 0))]],
                [2.5*cm, 2.6*cm, 3*cm, 3*cm, 2.5*cm, 2.4*cm, 5*cm, 2.5*cm, 3.2*cm]),
          Spacer(1, 6), Paragraph("<b>Class-wise summary</b>", st["BodyText"]), Spacer(1, 3),
          _grid([CLASS_HDR] + class_summary(summ), [3*cm] + [2.9*cm] * 8), Spacer(1, 8), H("2. ISE calendar – list (all ISE activities together)")]
    if acts.empty:
        el.append(Paragraph("No ISE activities have been planned yet.", st["BodyText"]))
    else:
        rows, months = [["Date", "Day", "Class", "Course", "Faculty", "Activity", "Marks", "COs", "Bloom's level"]], []
        last = None
        for _, r in acts.sort_values(["Planned date", "Class"]).iterrows():
            d = dt.date.fromisoformat(r["Planned date"])
            if (d.year, d.month) != last:
                last = (d.year, d.month); rows.append([d.strftime("%B %Y")] + [""] * 8); months.append(len(rows) - 1)
            rows.append([d.strftime("%d/%m/%Y"), d.strftime("%a"), r["Class"], P(f"{r['Code']} {r['Course']}"), P(r["Faculty"]),
                         Paragraph(esc(r["Activity"]) + (f"<br/><i>{esc(r.get('Topic', ''))}</i>" if r.get("Topic") else ""), small),
                         f"{r['Total marks']:g}", r["COs"], P(r["Bloom's level"])])
        el.append(_grid(rows, [2.2*cm, 1.4*cm, 1.5*cm, 6.2*cm, 4.2*cm, 4.4*cm, 1.2*cm, 2.2*cm, 3.4*cm], months))
        cl = clashes(acts)
        if cl:
            el += [Spacer(1, 6), Paragraph("<b>Note: more than one ISE on the same date for a class</b>", st["BodyText"]), Spacer(1, 3),
                   _grid([["Class", "Date", "Activities"]] + [[a, b, P(c)] for a, b, c in cl], [2*cm, 2.4*cm, 22*cm])]
    if not acts.empty:
        small2 = st["BodyText"].clone("s2", fontSize=6.5, leading=7.8)
        for ym in sorted({a[:7] for a in acts["Planned date"]}):
            y, mth = int(ym[:4]), int(ym[5:])
            data = [["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]]; boxes = []
            for wi, week in enumerate(month_weeks(acts, y, mth), 1):
                row = []
                for di, (d, inm, items) in enumerate(week):
                    if not inm:
                        row.append(""); continue
                    txt = f"<b>{d.day}</b>"
                    for it in items:
                        top = (it.get("Topic") or "").strip()
                        txt += f"<br/>• <b>{esc(it['Class'])}</b> {esc(it['Code'])}: {esc(it['Activity'])}" + (f" – <i>{esc(top[:60])}</i>" if top else "")
                    txt += "<br/>" * max(0, 7 - 2 * len(items))
                    row.append(Paragraph(txt, small2))
                    if items: boxes.append(("BOX", (di, wi), (di, wi), 2, colors.black))
                data.append(row)
            t = Table(data, colWidths=[3.8*cm] * 7)
            t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), .5, colors.black), ("VALIGN", (0, 0), (-1, -1), "TOP"), ("ALIGN", (0, 0), (-1, 0), "CENTER"),
                                   ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 8), ("LINEBELOW", (0, 0), (-1, 0), 1.5, colors.black), *boxes]))
            el += [PageBreak(), H(f"3. ISE calendar – {dt.date(y, mth, 1):%B %Y}"), Paragraph("Dates with an ISE are boxed. Format: class, course code: activity – topic.", st["BodyText"]), Spacer(1, 4), t]
        el.append(PageBreak())
    rows = [["Class", "Course", "Faculty", "Activities", "Marks", "Audit decision", "Auditor's comment"]]
    for _, r in summ.iterrows():
        rows.append([r["Class"], P(f"{r['Code']} {r['Course']}"), P(r["Faculty"]), r["Activities"], f"{r['Total marks']:g}", P(r["Decision"]), P(r["Comment"])])
    el += [Spacer(1, 8), H("4. Course-wise audit decisions"), _grid(rows, [1.6*cm, 6.4*cm, 4.2*cm, 1.6*cm, 1.4*cm, 3.6*cm, 7.9*cm]), Spacer(1, 20),
           Paragraph("Auditor sign: ____________ &nbsp;&nbsp;&nbsp; Academic Coordinator: ____________ &nbsp;&nbsp;&nbsp; HOD: ____________", st["BodyText"])]
    doc.build(el)
    return buf.getvalue()


def make_xlsx(summ, acts):
    cal = acts.sort_values(["Planned date", "Class"]).copy() if len(acts) else acts.copy()
    if len(cal):
        d = pd.to_datetime(cal["Planned date"])
        cal.insert(0, "Day", d.dt.strftime("%A")); cal.insert(0, "Date", d.dt.date); cal = cal.drop(columns=["Planned date"])
    cols = ["Class", "Code", "Course", "Faculty", "Activities", "Required", "Total marks", "COs mapped", "Decision", "Comment", "Auditor", "Audit date"]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        cal.to_excel(w, sheet_name="ISE Calendar", index=False)
        summ[cols].to_excel(w, sheet_name="Course Audit", index=False)
        pd.DataFrame(class_summary(summ), columns=CLASS_HDR).to_excel(w, sheet_name="Class Summary", index=False)
        for ws in w.book.worksheets:
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col) + 2, 55)
                for c in col[1:]: c.alignment = Alignment(wrap_text=True, vertical="top")
    return buf.getvalue()

