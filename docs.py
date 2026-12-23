"""ISE notice (Word) and rubric sheet (PDF + Excel) for one planned activity. Black and white only."""
VERSION = "2026-12-23-1"
import io, re, datetime as dt
from xml.sax.saxutils import escape as esc
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.worksheet.datavalidation import DataValidation

LEVELS = ["Excellent (5)", "Good (4)", "Satisfactory (3)", "Needs Improvement (2)", "Poor (1)"]
# Edit marks / wording here if the department changes the rubric.
RUBRIC = [
    {"name": "Knowledge", "domain": "Cognitive domain", "marks": 10,
     "desc": "Understanding of {kw} ({cos}) and the ability to apply these concepts in the activity.",
     "levels": ["Thorough and accurate understanding of {kw}; applies the concepts correctly and confidently, even to new situations; answers every question with insight.",
                "Sound understanding of {kw}; applies the concepts correctly with minor errors; answers maost questions correctly.",
                "Basic understanding of the key concepts of {kw}; application is only partly correct; answers some questions with prompting.",
                "Limited understanding of {kw}; frequent errors when applying the concepts; answers few questions correctly.",
                "Little or no understanding of {kw}; unable to apply the concepts; cannot answer questions."]},
    {"name": "Psychomotor domain", "domain": "Skills", "marks": 10,
     "desc": "Hands-on execution of the tasks on {kw}: use of tools and techniques, accuracy and quality of the work produced.",
     "levels": ["Carries out all tasks on {kw} accurately and independently; uses tools and techniques efficiently; output is complete, of high quality and well documented.",
                "Carries out most tasks on {kw} correctly with little guidance; good use of tools; output is complete with minor flaws.",
                "Carries out basic tasks on {kw} with some guidance; output is partly complete or has noticeable flaws.",
                "Needs substantial guidance in {kw}; frequent errors in execution; output is incomplete.",
                "Unable to carry out tasks on {kw} even with guidance; no meaningful output."]},
    {"name": "Attitude domain", "domain": "Affective domain", "marks": 5,
     "desc": "Interest, discipline, punctuality, teamwork, communication, ethics and timely submission.",
     "levels": ["Highly motivated and proactive; punctual; submits on time; works well in a team; communicates professionally; follows ethics.",
                "Generally interested and punctual; submits on time; cooperates with others; communicates clearly.",
                "Moderate interest; occasional lapses in punctuality or participation; submission sometimes delayed.",
                "Low interest; frequent lapses; needs reminders; weak teamwork.",
                "Disinterested or irregular; ignores instructions or ethics; no submission."]},
]
TOTAL = sum(r["marks"] for r in RUBRIC)


_VERBS = set("""apply analyze analyse design develop explain describe identify implement evaluate create build demonstrate understand
illustrate compare classify solve use write formulate interpret construct select recognize recall define list summarize discuss predict
justify assess test perform examine differentiate determine choose calculate compute model simulate optimize deploy integrate distinguish
outline state relate infer organize apply remember analyze plan generate compose critique judge""".split())
_SPLIT = set("""to for using with by in on from that which so as and or into through while when where based via along per at over
between among within across about against towards during""".split())
_ARTICLES = set("a an the its their his her this these those each any some various different".split())
_GENERIC = set("""problem problems application applications given real use cases case way ways requirement requirements need needs
situation situations scenario scenarios level levels part parts role concepts concept techniques technique methods method tools tool
principles principle fundamentals approaches approach knowledge skills skill ability basic basics simple common suitable appropriate
solutions solution system systems""".split())
_AMBIGUOUS = {"model", "test", "plan", "list", "state", "use", "outline"}   # also nouns: strip only at the start of the statement
_LEAD = re.compile(r"^(basic |fundamental |key |important )?(concepts|principles|fundamentals|techniques|methods|aspects|elements|overview|basics) of ", re.I)


def co_terms(text):
    """Important key terms of ONE CO statement: noun-phrase chunks left after removing action verbs, articles and filler."""
    t = " ".join(str(text).split()).strip(" .")
    t = re.sub(r"^(the )?students? (will|shall) be able to\s+|^ability to\s+|^able to\s+", "", t, flags=re.I)
    out, seen = [], []

    def flush(cur):
        w = list(cur)
        verb = len(w) > 1 and w[0].lower() in _VERBS and (w[0].lower() not in _AMBIGUOUS or not seen)
        seen.append(1)
        if len(w) == 1 and w[0].lower() in _VERBS: return                # a lone verb ("Apply and test ...") is not a key term
        if verb: w = w[1:]                                              # action verb (Apply, Design, solve ...)
        while len(w) > 1 and w[0].lower() in _ARTICLES: w = w[1:]
        c = _LEAD.sub("", " ".join(w[:8]))
        if len(c) >= 3 and not all(x.lower().strip("-") in _GENERIC | _ARTICLES for x in c.split()):
            if c.lower() not in [o.lower() for o in out]: out.append(c)

    for part in re.split(r"[,;:()/]|\s[–-]\s", t):
        cur = []
        for w in part.split():
            if w.lower().strip(".") in _SPLIT: flush(cur); cur = []
            else: cur.append(w)
        flush(cur)
    return out


def key_terms(co_text, cos, override=""):
    """Key terms for an activity: typed by faculty, else taken from every mapped CO (each CO represented first)."""
    if override.strip():
        return [x.strip() for x in re.split(r"[,;\n]", override) if x.strip()]
    lists = [co_terms(co_text.get(c, "")) for c in cos if co_text.get(c)]
    out = []
    for i in range(4):
        for l in lists:
            if i < len(l) and l[i].lower() not in [o.lower() for o in out]: out.append(l[i])
    return out[:8]


def _join(items):
    return items[0] if len(items) == 1 else ", ".join(items[:-1]) + " and " + items[-1]


def _kw(act, co_text):
    """(short phrase for the level sentences, full list for the descriptions and the key-terms line)"""
    terms = key_terms(co_text, act["cos"], act.get("keywords", ""))
    if not terms:
        return "the mapped course outcomes", "the mapped course outcomes"
    return _join(terms[:3]), _join(terms)


def _desc(r, act, kw):
    return r["desc"].format(cos=", ".join(act["cos"]), kw=kw)


def _levels(r, kw):
    return [t.format(kw=kw) for t in r["levels"]]


def _fmt_date(act):
    return dt.date.fromisoformat(act["date"]).strftime("%d/%m/%Y")


# ------------------------------------------------------------------ rubric PDF
def _styles():
    st = getSampleStyleSheet()
    return st, st["BodyText"].clone("s", fontSize=7.5, leading=9.2)


def _grid(data, widths, header=True, font=8):
    t = Table(data, colWidths=widths, repeatRows=1 if header else 0)
    style = [("GRID", (0, 0), (-1, -1), .6, colors.black), ("FONTSIZE", (0, 0), (-1, -1), font),
             ("VALIGN", (0, 0), (-1, -1), "TOP")]
    if header:
        style += [("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("LINEBELOW", (0, 0), (-1, 0), 1.5, colors.black)]
    t.setStyle(TableStyle(style))
    return t


def _details(P, cls, course, act):
    return [[P("<b>Course</b>"), P(esc(f"{course['code']} – {course['name']}")), P("<b>Class</b>"), P(esc(cls))],
            [P("<b>Course faculty</b>"), P(esc(course["faculty"])), P("<b>Planned date</b>"), P(_fmt_date(act))],
            [P("<b>ISE activity</b>"), P(esc(act["name"])), P("<b>Total marks</b>"), P(f"{act['marks']:g}")],
            [P("<b>Bloom's level</b>"), P(esc(", ".join(act["bloom"]))), P("<b>CO(s) mapped</b>"), P(esc(", ".join(act["cos"])))]]


def make_rubric(meta, cls, course, act, co_text):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=1.5*cm, rightMargin=1.5*cm,
                            topMargin=1.2*cm, bottomMargin=1.2*cm)
    st, small = _styles(); P = lambda t: Paragraph(t, small)
    kw, kwa = _kw(act, co_text)
    W = [3.2*cm, 10.5*cm, 3.2*cm, 9.8*cm]
    el = [Paragraph(esc(meta.get("institute", "")), st["Heading3"]),
          Paragraph(f"Department of {esc(meta.get('dept', ''))} &nbsp;|&nbsp; AY {meta.get('ay', '')}", st["BodyText"]),
          Paragraph("<b>In-Semester Evaluation (ISE) – Rubric Sheet</b>", st["Heading2"]),
          _grid(_details(P, cls, course, act), W, header=False), Spacer(1, 6),
          _grid([["CO", "Course outcome (statement)"]] + [[co, P(esc(co_text.get(co, "")))] for co in act["cos"]], [1.6*cm, 25*cm]),
          Spacer(1, 3), Paragraph(f"<b>Key terms from the COs used in the rubric:</b> {esc(kwa)}", small), Spacer(1, 5)]
    rows = [[P("<b>Category / description</b>")] + [P(f"<b>{l}</b>") for l in LEVELS]]
    for r in RUBRIC:
        cells = [P(f"<b>{r['name']}</b> ({r['marks']} marks)<br/><i>{r['domain']}</i><br/>{esc(_desc(r, act, kwa))}")]
        for k, text in zip((5, 4, 3, 2, 1), _levels(r, kw)):
            cells.append(P(f"<b>{r['marks'] * k / 5:g} marks</b><br/>{esc(text)}"))
        rows.append(cells)
    el += [_grid(rows, [5.2*cm] + [4.3*cm] * 5), Spacer(1, 5),
           Paragraph(f"<b>Total = {TOTAL} marks</b>" + (
               f" &nbsp; (marks obtained out of {TOTAL} are converted to the activity's total of {act['marks']:g})"
               if abs(act["marks"] - TOTAL) > 1e-9 else ""), st["BodyText"]), PageBreak()]
    cols = ["Sr", "Roll no.", "Student name"] + [f"{r['name'].split()[0]}\n/{r['marks']}" for r in RUBRIC] + [f"Total\n/{TOTAL}", f"Converted\n/{act['marks']:g}", "Sign"]
    t = _grid([cols] + [[i, "", "", "", "", "", "", "", ""] for i in range(1, 19)],
              [1*cm, 2.6*cm, 7.5*cm, 2.4*cm, 2.4*cm, 2.4*cm, 2.4*cm, 2.8*cm, 2.8*cm])
    t.setStyle(TableStyle([("TOPPADDING", (0, 1), (-1, -1), 3.5), ("BOTTOMPADDING", (0, 1), (-1, -1), 3.5)]))
    el += [Paragraph(f"<b>ISE Evaluation sheet</b> &nbsp; (AY {meta.get('ay', '')})", st["Heading3"]),
           _grid(_details(P, cls, course, act), W, header=False), Spacer(1, 4), t, Spacer(1, 8),
           Paragraph("Course faculty: ____________ &nbsp;&nbsp;&nbsp; Academic Coordinator: ____________ &nbsp;&nbsp;&nbsp; HOD: ____________", st["BodyText"])]
    doc.build(el)
    return buf.getvalue()


# ------------------------------------------------------------------ rubric Excel
def make_rubric_xlsx(meta, cls, course, act, co_text):
    kw, kwa = _kw(act, co_text)
    wb = Workbook(); ws = wb.active; ws.title = "Rubric"
    thin = Side(style="thin", color="000000"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap = Alignment(wrap_text=True, vertical="top", horizontal="left"); bold = Font(bold=True)
    for col, w in zip("ABCDEF", [34, 30, 30, 30, 30, 30]): ws.column_dimensions[col].width = w
    ws["A1"] = meta.get("institute", ""); ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"Department of {meta.get('dept', '')} | AY {meta.get('ay', '')}"
    ws["A3"] = "In-Semester Evaluation (ISE) – Rubric Sheet"; ws["A3"].font = Font(bold=True, size=12)
    info = [("Course", f"{course['code']} – {course['name']}", "Class", cls),
            ("Course faculty", course["faculty"], "Planned date", _fmt_date(act)),
            ("ISE activity", act["name"], "Total marks", act["marks"]),
            ("Bloom's level", ", ".join(act["bloom"]), "CO(s) mapped", ", ".join(act["cos"]))]
    r = 5
    for a, b, c, d in info:
        ws.cell(r, 1, a).font = bold; ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3); ws.cell(r, 2, b)
        ws.cell(r, 4, c).font = bold; ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6); ws.cell(r, 5, d)
        for col in range(1, 7): ws.cell(r, col).border = box; ws.cell(r, col).alignment = wrap
        r += 1
    r += 1
    ws.cell(r, 1, "CO").font = bold; ws.cell(r, 2, "Course outcome (statement)").font = bold
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    for col in range(1, 7): ws.cell(r, col).border = box
    for co in act["cos"]:
        r += 1
        ws.cell(r, 1, co); ws.cell(r, 2, co_text.get(co, "")); ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        ws.row_dimensions[r].height = 30
        for col in range(1, 7): ws.cell(r, col).border = box; ws.cell(r, col).alignment = wrap
    r += 1
    ws.cell(r, 1, "Key terms from the COs used in the rubric:").font = bold; ws.cell(r, 2, kwa)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6); ws.cell(r, 2).alignment = wrap; ws.row_dimensions[r].height = 30
    r += 2
    for i, h in enumerate(["Category / description"] + LEVELS, 1):
        c = ws.cell(r, i, h); c.font = bold; c.border = Border(left=thin, right=thin, top=thin, bottom=Side(style="medium")); c.alignment = wrap
    for rub in RUBRIC:
        r += 1; ws.row_dimensions[r].height = 105
        ws.cell(r, 1, f"{rub['name']} ({rub['marks']} marks)\n{rub['domain']}\n{_desc(rub, act, kwa)}")
        for i, (k, text) in enumerate(zip((5, 4, 3, 2, 1), _levels(rub, kw)), 2):
            ws.cell(r, i, f"{rub['marks'] * k / 5:g} marks\n{text}")
        for col in range(1, 7): ws.cell(r, col).border = box; ws.cell(r, col).alignment = wrap
    ws.cell(r + 2, 1, f"Total = {TOTAL} marks" + (f" (converted to the activity total of {act['marks']:g} on the Evaluation sheet)" if abs(act["marks"] - TOTAL) > 1e-9 else "")).font = bold
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToHeight = 0

    ev = wb.create_sheet("Evaluation")
    ev["A1"] = f"ISE Evaluation sheet – {course['code']} {course['name']} – {act['name']} ({cls})"; ev["A1"].font = Font(bold=True, size=12)
    ev["A2"] = f"Faculty: {course['faculty']} | Planned date: {_fmt_date(act)} | CO(s): {', '.join(act['cos'])} | Total marks: {act['marks']:g}"
    heads = ["Sr", "Roll no.", "Student name"] + [f"{x['name']} /{x['marks']}" for x in RUBRIC] + [f"Total /{TOTAL}", f"Converted /{act['marks']:g}", "Sign"]
    for i, (h, w) in enumerate(zip(heads, [6, 12, 32, 16, 18, 16, 12, 16, 14]), 1):
        c = ev.cell(4, i, h); c.font = bold; c.border = Border(left=thin, right=thin, top=thin, bottom=Side(style="medium"))
        c.alignment = Alignment(wrap_text=True, horizontal="center"); ev.column_dimensions[c.column_letter].width = w
    for n in range(1, 81):
        row = 4 + n; ev.cell(row, 1, n)
        ev.cell(row, 7, f'=IF(COUNT(D{row}:F{row})=0,"",SUM(D{row}:F{row}))')
        ev.cell(row, 8, f'=IF(G{row}="","",ROUND(G{row}/{TOTAL}*{act["marks"]:g},1))')
        for col in range(1, 10): ev.cell(row, col).border = box
    for col, rub in zip("DEF", RUBRIC):             # marks cannot exceed the category maximum
        dv = DataValidation(type="decimal", operator="between", formula1="0", formula2=str(rub["marks"]), allow_blank=True,
                            showErrorMessage=True, error=f"Enter 0 to {rub['marks']}")
        ev.add_data_validation(dv); dv.add(f"{col}5:{col}84")
    ev.freeze_panes = "A5"
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue()


# ------------------------------------------------------------------ notice (Word)
def make_notice(meta, cls, course, act, co_text):
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(2.2)
    n = d.styles["Normal"]; n.font.name = "Times New Roman"; n.font.size = Pt(12)

    def para(parts, align=None, after=6, size=None):
        p = d.add_paragraph(); p.paragraph_format.space_after = Pt(after)
        if align: p.alignment = align
        for text, b in (parts if isinstance(parts, list) else [(parts, False)]):
            r = p.add_run(text); r.bold = b
            if size: r.font.size = Pt(size)
        return p

    def table(rows, widths, bold_header=True):
        t = d.add_table(rows=len(rows), cols=len(rows[0])); t.style = "Table Grid"; t.autofit = False
        for j, w in enumerate(widths): t.columns[j].width = Cm(w)
        for i, row in enumerate(rows):
            for j, txt in enumerate(row):
                c = t.cell(i, j); c.width = Cm(widths[j]); c.text = ""
                run = c.paragraphs[0].add_run(str(txt)); run.bold = bold_header and i == 0
        return t

    C = WD_ALIGN_PARAGRAPH.CENTER
    para([(meta.get("institute", ""), True)], C, 2, 15)
    para(f"Department of {meta.get('dept', '')}", C, 10, 12)
    para([("NOTICE", True)], C, 8, 16)
    para([("Date: ", True), (f"{dt.date.today():%d/%m/%Y}", False)])
    para([(f"Subject: In-Semester Evaluation (ISE) – {act['name']}", True)], after=10)
    when = dt.date.fromisoformat(act["date"]).strftime("%A, %d %B %Y")
    para([("All students of ", False), (cls, True), (" are hereby informed that the ISE activity ", False), (act["name"], True),
          (" for the course ", False), (f"{course['code']} – {course['name']}", True), (" will be conducted on ", False), (when, True), (".", False)], after=10)
    table([["Course", "Activity", "Total marks", "Bloom's level", "Date"],
           [f"{course['code']} {course['name']}", act["name"], f"{act['marks']:g}", ", ".join(act["bloom"]), _fmt_date(act)]],
          [5.2, 3.6, 2.2, 3.4, 2.4])
    para("", after=4)
    para([("Course outcomes (COs) covered:", True)], after=3)
    table([["CO", "Statement"]] + [[co, co_text.get(co, "")] for co in act["cos"]], [1.8, 15])
    if act.get("topics", "").strip():
        para("", after=4); para([("Topics / instructions:", True)], after=3)
        for line in act["topics"].strip().splitlines(): para(line, after=2)
    para("", after=4)
    para("Students must be present on the date mentioned and bring the required material. Evaluation will be carried out as per the "
         "rubric (Knowledge, Psychomotor domain and Attitude domain) shared by the course faculty.", after=36)
    sig = d.add_table(rows=1, cols=3)
    for c, txt in zip(sig.rows[0].cells, [f"Course faculty\n{course['faculty']}", "Academic Coordinator", "HOD"]): c.text = txt
    buf = io.BytesIO(); d.save(buf)
    return buf.getvalue()
