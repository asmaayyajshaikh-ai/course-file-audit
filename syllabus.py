"""Read a syllabus (PDF / Word / text) and pull out the items needed for the course file. No Streamlit here."""
import io, re
VERSION = "2026-12-18-1"

BLOOM_VERBS = {1: "define list state name identify recall recognize label select",
               2: "explain describe summarize summarise discuss illustrate classify understand interpret compare outline",
               3: "apply implement use solve demonstrate execute perform operate show practice",
               4: "analyze analyse examine differentiate distinguish investigate organize test",
               5: "evaluate assess justify critique judge recommend validate",
               6: "develop design create construct formulate build compose propose generate integrate plan"}
BL_NAMES = {1: "Level 1 (Remember)", 2: "Level 2 (Understand)", 3: "Level 3 (Apply)",
            4: "Level 4 (Analyze)", 5: "Level 5 (Evaluate)", 6: "Level 6 (Create)"}
ROMAN = {"i": 1, "ii": 2, "iii": 3, "iv": 4, "v": 5, "vi": 6, "vii": 7, "viii": 8, "ix": 9, "x": 10}


# ------------------------------------------------------------------ text extraction
def extract_text(data: bytes, filename: str) -> str:
    name = filename.lower()
    if name.endswith(".pdf"):
        from pypdf import PdfReader
        return "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(data)).pages)
    if name.endswith(".docx"):
        from docx import Document
        d = Document(io.BytesIO(data)); out = []
        from docx.table import Table
        from docx.text.paragraph import Paragraph
        for el in d.element.body.iterchildren():           # keep paragraphs and tables in document order
            if el.tag.endswith("}p"):
                out.append(Paragraph(el, d).text)
            elif el.tag.endswith("}tbl"):
                for row in Table(el, d).rows:
                    cells = []
                    for c in row.cells:
                        t = " ".join(c.text.split())
                        if not cells or cells[-1] != t: cells.append(t)     # merged cells repeat
                    out.append(" | ".join(cells))
        return "\n".join(out)
    return data.decode("utf-8", errors="ignore")


# ------------------------------------------------------------------ helpers
def bloom_level(text):
    m = re.search(r"\b(?:BL|BTL|L|Level)\s*[-:]?\s*([1-6])\b", text, re.I)
    if m: return int(m.group(1))
    w = re.findall(r"[A-Za-z]+", text)[:2]
    for word in w:
        for lvl in (6, 5, 4, 3, 2, 1):
            if word.lower() in BLOOM_VERBS[lvl].split(): return lvl
    return 3


def _num(s):
    m = re.search(r"\d+(?:\.\d+)?", s or ""); return float(m.group()) if m else None


def split_topics(text):
    """'A, B and C; D' -> ['A', 'B and C', 'D'] (used to share a unit's topics between its lectures)."""
    parts = [p.strip(" .•-–\t") for p in re.split(r"[;\n•]|,(?![^()]*\))", text)]
    return [p for p in parts if len(p) > 2]


def group_topics(topics, n):
    """Share the topics over n lectures in order. Fewer topics than lectures -> one topic per lecture."""
    if not topics: return []
    n = max(1, min(n, len(topics))); base, extra = divmod(len(topics), n); out, i = [], 0
    for k in range(n):
        size = base + (1 if k < extra else 0); out.append(", ".join(topics[i:i + size])); i += size
    return out


_HEAD = {
    "co": re.compile(r"^\s*(course\s+(learning\s+)?outcomes?|learning\s+outcomes?|cos?)\s*[:\-–]?\s*$", re.I),
    "unit": re.compile(r"^\s*(unit|module|section)\s*[-–:.]?\s*(?:no\.?)?\s*([ivx]+|\d+)\b\s*[:\-–.)]*\s*(.*)$", re.I),
    "prac": re.compile(r"^\s*(list\s+of\s+)?(practicals?|experiments?|laborator(y|ies)\s+(work|assignments?|experiments?)|lab\s+(work|assignments?|experiments?)|assignments?)\b.{0,40}$", re.I),
    "tut": re.compile(r"^\s*(list\s+of\s+)?tutorials?\b.{0,40}$", re.I),
    "sl": re.compile(r"^\s*(self[\s-]*learning|term\s*work|self[\s-]*study)\b.{0,50}$", re.I),
    "ref": re.compile(r"^\s*(text\s*books?|reference\s*books?|references|suggested\s+readings?|web\s+resources?|e-?resources?)\b", re.I),
    "eval": re.compile(r"^\s*(evaluation|assessment|examination)\s+(scheme|pattern)\b", re.I),
}


def parse_syllabus(text: str) -> dict:
    lines = [re.sub(r"[ \t]+", " ", l).strip() for l in text.replace("\r", "\n").split("\n")]
    res = {"code": "", "name": "", "L": None, "T": None, "P": None, "credits": None,
           "cos": [], "units": [], "practicals": [], "tutorials": [], "self_learning": [], "evaluation": [], "references": []}
    full = "\n".join(lines)
    m = re.search(r"\b\d[A-Z]{2,6}\d{2,4}[A-Z]?\b", full) or re.search(r"\b[A-Z]{2,5}\s?-?\d{3}[A-Z]?\b", full)
    if m: res["code"] = m.group().replace(" ", "")
    m = re.search(r"(?:course|subject)\s*(?:title|name)\s*[:\-–|]\s*([^\n|]+)", full, re.I) or re.search(r"title\s+of\s+the\s+course\s*[:\-–|]\s*([^\n|]+)", full, re.I)
    if m: res["name"] = m.group(1).strip(" .")
    elif res["code"]:
        m = re.search(re.escape(res["code"]) + r"\s*[:\-–|]?\s*([A-Za-z][^\n|]{3,70})", full)
        if m: res["name"] = m.group(1).strip(" .")
    for key, pat in (("L", r"lectures?|\bL\b"), ("T", r"tutorials?|\bT\b"), ("P", r"practicals?|\bP\b")):
        m = re.search(rf"(?:{pat})\s*(?:\(.*?\))?\s*[:\-–=]?\s*(\d+)\s*(?:hrs?|hours?)?", full, re.I)
        if m: res[key] = int(m.group(1))
    m = re.search(r"\bL\s*[-–:]?\s*T\s*[-–:]?\s*P\b\s*[:\-–]?\s*(\d)\s*[-–:,/ ]\s*(\d)\s*[-–:,/ ]\s*(\d)", full, re.I)
    if m: res["L"], res["T"], res["P"] = (int(x) for x in m.groups())
    m = re.search(r"credits?\s*[:\-–=]?\s*(\d+(?:\.\d+)?)", full, re.I)
    if m: res["credits"] = float(m.group(1))

    sec, unit, cur = None, None, None
    for line in lines:
        if not line: continue
        mu = _HEAD["unit"].match(line)
        if mu and len(line) < 400:                                       # a new unit
            label = mu.group(2).lower(); no = ROMAN.get(label) or (int(label) if label.isdigit() else len(res["units"]) + 1)
            rest = mu.group(3).strip(); hrs = None
            mh = re.search(r"[\[(]?\s*(\d+)\s*(?:hrs?\.?|hours?|lectures?)\s*[\])]?", rest, re.I)
            if mh: hrs = int(mh.group(1)); rest = (rest[:mh.start()] + rest[mh.end():]).strip(" :-–()[]|")
            cells = [c.strip() for c in rest.split("|")] if "|" in rest else None
            title = cells[0] if cells else re.split(r"\s[:–-]\s|:", rest, 1)[0].strip()
            body = " ".join(cells[1:]) if cells and len(cells) > 1 else (rest[len(title):].lstrip(" :–-") if rest != title else "")
            if cells:                                                     # table row: last numeric cell = hours
                for c in reversed(cells[1:]):
                    if re.fullmatch(r"\d{1,2}", c.strip()): hrs = hrs or int(c); body = body.replace(c, "").strip(" |"); break
            unit = {"no": no, "title": title, "hours": hrs, "content": body, "co": ""}
            res["units"].append(unit); sec = "unit"; cur = None; continue
        hit = next((k for k, rx in _HEAD.items() if k != "unit" and rx.match(line) and len(line) < 80), None)
        if hit:
            sec = hit; unit = unit if hit == "unit" else None; cur = None; continue
        if sec == "unit" and unit is not None:
            mc = re.match(r"^(?:CO|course outcomes?)\s*(?:mapped)?\s*[:\-–]\s*(.+)$", line, re.I)
            if mc: unit["co"] = ", ".join(f"CO{n}" for n in re.findall(r"\d", mc.group(1)))
            else: unit["content"] = (unit["content"] + " " + line).strip()
            continue
        if sec == "co" or re.match(r"^CO\s*\.?\s*\d", line, re.I):
            mc = re.match(r"^(?:CO\s*\.?\s*)?(\d)\s*[:.)\-–]\s*(.+)$", line, re.I) if sec == "co" else re.match(r"^CO\s*\.?\s*(\d)\s*[:.)\-–]?\s*(.+)$", line, re.I)
            if mc:
                st = mc.group(2).strip(); cells = [c.strip() for c in st.split("|")]
                bl = None
                for c in cells[1:]:
                    if re.fullmatch(r"(?:BL|BTL|L|Level)?\s*-?\s*[1-6]", c, re.I): bl = int(re.search(r"[1-6]", c).group())
                st = cells[0]; bl = bl or bloom_level(st)
                st = re.sub(r"\s*[\[(]?\s*\b(?:BL|BTL|L|Level)\s*-?\s*[1-6]\s*[\])]?\s*\.?\s*$", ".", st).strip()    # drop the "(Level 2)" tag
                cur = {"text": st, "bl": bl}; res["cos"].append(cur)
            elif cur is not None and sec == "co" and not re.match(r"^(unit|module)\b", line, re.I): cur["text"] += " " + line
            continue
        if sec in ("prac", "tut", "sl"):
            mp = re.match(r"^(?:(?:practical|experiment|assignment|lab|tutorial|week)\s*(?:no\.?)?\s*)?(\d{1,2})\s*[:.)\-–]\s*(.+)$", line, re.I)
            key = {"prac": "practicals", "tut": "tutorials", "sl": "self_learning"}[sec]
            if mp:
                cells = [c.strip() for c in mp.group(2).split("|")]
                cur = {"name": cells[0], "co": ""}
                mc = next((re.findall(r"\d", c) for c in cells[1:] if re.search(r"CO", c, re.I)), None)
                if mc: cur["co"] = ", ".join(f"CO{n}" for n in mc)
                res[key].append(cur)
            elif cur is not None and res[key] and cur is res[key][-1]: cur["name"] += " " + line
            continue
        if sec == "ref": res["references"].append(line)
    ev = re.findall(r"\b(ISE|MSE|ESE|CAS|TA|POE|CA)\b|continuous assessment", full)
    res["evaluation"] = sorted({e or "CA" for e in ev})
    return res


def default_co_map(n_items, n_cos):
    """Spread items (units, practicals ...) over the COs in order: 6 units / 4 COs -> CO1,CO1,CO2,CO3,CO3,CO4."""
    return [f"CO{min(n_cos, i * n_cos // max(1, n_items) + 1)}" for i in range(n_items)] if n_cos else [""] * n_items
