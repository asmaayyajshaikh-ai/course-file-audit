"""ISE notice and rubric sheet (PDF) for one planned activity."""
import io, datetime as dt
from xml.sax.saxutils import escape as esc
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak

LEVELS = ["Excellent (5)", "Good (4)", "Satisfactory (3)", "Needs Improvement (2)", "Poor (1)"]
# Edit marks / wording here if the department changes the rubric.
RUBRIC = [
    {"name": "Knowledge", "domain": "Cognitive domain", "marks": 10,
     "desc": "Understanding of the concepts behind the mapped COs and the ability to apply them to the activity.",
     "levels": ["Thorough and accurate understanding of all concepts; applies them correctly and confidently, even to new situations; answers every question with insight.",
                "Sound understanding of most concepts; applies them correctly with minor errors; answers most questions correctly.",
                "Basic understanding of key concepts; application is only partly correct; answers some questions with prompting.",
                "Limited understanding; frequent errors when applying concepts; answers few questions correctly.",
                "Little or no understanding; unable to apply concepts; cannot answer questions."]},
    {"name": "Psychomotor domain", "domain": "Skills", "marks": 10,
     "desc": "Hands-on execution of the activity: use of tools and techniques, accuracy and quality of the work produced.",
     "levels": ["Carries out all tasks accurately and independently; uses tools and techniques efficiently; output is complete, of high quality and well documented.",
                "Carries out most tasks correctly with little guidance; good use of tools; output is complete with minor flaws.",
                "Carries out basic tasks with some guidance; output is partly complete or has noticeable flaws.",
                "Needs substantial guidance; frequent errors in execution; output is incomplete.",
                "Unable to carry out tasks even with guidance; no meaningful output."]},
    {"name": "Attitude domain", "domain": "Affective domain", "marks": 5,
     "desc": "Interest, discipline, punctuality, teamwork, communication, ethics and timely submission.",
     "levels": ["Highly motivated and proactive; punctual; submits on time; works well in a team; communicates professionally; follows ethics.",
                "Generally interested and punctual; submits on time; cooperates with others; communicates clearly.",
                "Moderate interest; occasional lapses in punctuality or participation; submission sometimes delayed.",
                "Low interest; frequent lapses; needs reminders; weak teamwork.",
                "Disinterested or irregular; ignores instructions or ethics; no submission."]},
]


def _styles():
    st = getSampleStyleSheet()
    return st, st["BodyText"].clone("s", fontSize=7.5, leading=9.2)


def _grid(data, widths, header=True, font=8):
    t = Table(data, colWidths=widths, repeatRows=1 if header else 0)
    style = [("GRID", (0, 0), (-1, -1), .5, colors.grey), ("FONTSIZE", (0, 0), (-1, -1), font),
             ("VALIGN", (0, 0), (-1, -1), "TOP")]
    if header:
        style += [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2E5BBA")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white)]
    t.setStyle(TableStyle(style))
    return t


def _details(P, cls, course, act):
    d = dt.date.fromisoformat(act["date"]).strftime("%d/%m/%Y")
    rows = [[P("<b>Course</b>"), P(esc(f"{course['code']} – {course['name']}")), P("<b>Class</b>"), P(esc(cls))],
            [P("<b>Course faculty</b>"), P(esc(course["faculty"])), P("<b>Planned date</b>"), P(d)],
            [P("<b>ISE activity</b>"), P(esc(act["name"])), P("<b>Total marks</b>"), P(f"{act['marks']:g}")],
            [P("<b>CO(s) mapped</b>"), P(esc(", ".join(act["cos"]))), P("<b>Bloom's level</b>"), P(esc(", ".join(act["bloom"])))]]
    return rows


def make_rubric(meta, cls, course, act):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=1.5*cm, rightMargin=1.5*cm,
                            topMargin=1.2*cm, bottomMargin=1.2*cm)
    st, small = _styles(); P = lambda t: Paragraph(t, small)
    total = sum(r["marks"] for r in RUBRIC)
    head = lambda: [Paragraph(esc(meta.get("institute", "")), st["Heading3"]),
                    Paragraph(f"Department of {esc(meta.get('dept', ''))} &nbsp;|&nbsp; AY {meta.get('ay', '')}", st["BodyText"]),
                    Paragraph("<b>In-Semester Evaluation (ISE) – Rubric Sheet</b>", st["Heading2"]),
                    _grid(_details(P, cls, course, act), [3.2*cm, 10.5*cm, 3.2*cm, 9.8*cm], header=False), Spacer(1, 8)]
    hdr = [P("<b>Category / description</b>")] + [P(f"<b>{l}</b>") for l in LEVELS]
    rows = [hdr]
    for r in RUBRIC:
        cells = [P(f"<b>{r['name']}</b> ({r['marks']} marks)<br/><i>{r['domain']}</i><br/>{esc(r['desc'])}")]
        for k, text in zip((5, 4, 3, 2, 1), r["levels"]):
            cells.append(P(f"<b>{r['marks'] * k / 5:g} marks</b><br/>{esc(text)}"))
        rows.append(cells)
    el = head() + [_grid(rows, [5.2*cm] + [4.3*cm] * 5), Spacer(1, 6),
                   Paragraph(f"<b>Total = {total} marks</b>" + (
                       f" &nbsp; (marks obtained out of {total} are converted to the activity's total of {act['marks']:g})"
                       if abs(act["marks"] - total) > 1e-9 else ""), st["BodyText"]), PageBreak()]
    # page 2: evaluation sheet
    cols = ["Sr", "Roll no.", "Student name"] + [f"{r['name'].split()[0]}\n/{r['marks']}" for r in RUBRIC] + [f"Total\n/{total}", f"Converted\n/{act['marks']:g}", "Sign"]
    ev = [cols] + [[i, "", "", "", "", "", "", "", ""] for i in range(1, 19)]
    t = _grid(ev, [1*cm, 2.6*cm, 7.5*cm, 2.4*cm, 2.4*cm, 2.4*cm, 2.4*cm, 2.8*cm, 2.8*cm])
    t.setStyle(TableStyle([("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F5F7FB")]),
                           ("TOPPADDING", (0, 1), (-1, -1), 3.5), ("BOTTOMPADDING", (0, 1), (-1, -1), 3.5)]))
    el += [Paragraph("<b>ISE Evaluation sheet</b> &nbsp; (AY " + str(meta.get("ay", "")) + ")", st["Heading3"]), _grid(_details(P, cls, course, act), [3.2*cm, 10.5*cm, 3.2*cm, 9.8*cm], header=False),
                        Spacer(1, 4), t, Spacer(1, 8),
                        Paragraph("Course faculty: ____________ &nbsp;&nbsp;&nbsp; Academic Coordinator: ____________ &nbsp;&nbsp;&nbsp; HOD: ____________", st["BodyText"])]
    doc.build(el)
    return buf.getvalue()


def make_notice(meta, cls, course, act):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=2*cm, rightMargin=2*cm, topMargin=2*cm, bottomMargin=2*cm)
    st, small = _styles(); P = lambda t: Paragraph(t, st["BodyText"])
    when = dt.date.fromisoformat(act["date"]).strftime("%A, %d %B %Y")
    el = [Paragraph(esc(meta.get("institute", "")), st["Title"]),
          Paragraph(f"Department of {esc(meta.get('dept', ''))}", st["Heading3"]), Spacer(1, 6),
          Paragraph("<b>NOTICE</b>", st["Heading2"]),
          P(f"<b>Date:</b> {dt.date.today():%d/%m/%Y}"), Spacer(1, 6),
          P(f"<b>Subject: In-Semester Evaluation (ISE) – {esc(act['name'])}</b>"), Spacer(1, 10),
          P(f"All students of <b>{esc(cls)}</b> are hereby informed that the ISE activity <b>{esc(act['name'])}</b> for the course "
            f"<b>{esc(course['code'])} – {esc(course['name'])}</b> will be conducted on <b>{when}</b>."), Spacer(1, 10),
          _grid([["Course", "Activity", "Total marks", "CO(s) mapped", "Bloom's level", "Date"],
                 [P(esc(f"{course['code']} {course['name']}")), P(esc(act["name"])), f"{act['marks']:g}",
                  P(esc(", ".join(act["cos"]))), P(esc(", ".join(act["bloom"]))), dt.date.fromisoformat(act["date"]).strftime("%d/%m/%Y")]],
                [4.2*cm, 3.2*cm, 1.9*cm, 2.3*cm, 3.3*cm, 2.1*cm])]
    if act.get("topics", "").strip():
        el += [Spacer(1, 10), P("<b>Topics / instructions:</b>"), P(esc(act["topics"].strip()).replace("\n", "<br/>"))]
    el += [Spacer(1, 10),
           P("Students must be present on the date mentioned and bring the required material. Evaluation will be carried out as per the "
             "rubric (Knowledge, Psychomotor domain and Attitude domain) shared by the course faculty."),
           Spacer(1, 40),
           Table([[P(f"Course faculty<br/>{esc(course['faculty'])}"), P("Academic Coordinator"), P("HOD")]],
                 colWidths=[6*cm, 5.5*cm, 5.5*cm])]
    doc.build(el)
    return buf.getvalue()
