"""Read a syllabus (PDF / Word / text) and pull out what the course file needs. No Streamlit here."""
import io, re
VERSION = "2026-12-23-1"

BLOOM_VERBS = {1: "define list state name identify recall recognize label select",
               2: "explain describe summarize summarise discuss illustrate classify understand interpret compare outline",
               3: "apply implement use solve demonstrate execute perform operate show practice",
               4: "analyze analyse examine differentiate distinguish investigate organize test",
               5: "evaluate assess justify critique judge recommend validate",
               6: "develop design create construct formulate build compose propose generate integrate plan"}
BL_NAMES = {1: "Level 1 (Remember)", 2: "Level 2 (Understand)", 3: "Level 3 (Apply)",
            4: "Level 4 (Analyze)", 5: "Level 5 (Evaluate)", 6: "Level 6 (Create)"}
BL_WORDS = [(1, r"remember|knowledge"), (2, r"understand|comprehen"), (3, r"appl(y|ication)"),
            (4, r"analy[sz]"), (5, r"evaluat"), (6, r"creat|synthes")]
ROMAN = {"i": 1, "ii": 2, "iii": 3, "iv": 4, "v": 5, "vi": 6, "vii": 7, "viii": 8, "ix": 9, "x": 10}
EVAL_NAMES = [("ISE", r"in[\s-]*semester\s+evaluation"), ("MSE", r"mid[\s-]*semester"), ("ESE", r"end[\s-]*semester"),
              ("CAS", r"continuous\s+assessment"), ("TA", r"teacher'?s?\s+assessment")]


# ------------------------------------------------------------------ text extraction
def extract_text(data: bytes, filename: str) -> str:
    name = filename.lower()
    if name.endswith(".pdf"):
        from pypdf import PdfReader
        return "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(data)).pages)
    if name.endswith(".docx"):
        from docx import Document
        from docx.table import Table
        from docx.text.paragraph import Paragraph
        d = Document(io.BytesIO(data)); out = []
        for el in d.element.body.iterchildren():           # paragraphs and tables in document order
            if el.tag.endswith("}p"):
                out.append(Paragraph(el, d).text)
            elif el.tag.endswith("}tbl"):
                for row in Table(el, d).rows:
                    cells, seen = [], set()
                    for c in row.cells:
                        if id(c._tc) in seen: continue                        # a horizontally merged cell is returned once per column
                        seen.add(id(c._tc)); cells.append(" ".join(c.text.split()))
                    out.append(" | ".join(cells))
        return "\n".join(out)
    return data.decode("utf-8", errors="ignore")


# ------------------------------------------------------------------ helpers
def bloom_from_words(text):
    for lvl, rx in BL_WORDS:
        if re.search(rx, text, re.I): return lvl
    m = re.search(r"\b(?:BL|BTL|L|Level)\s*[-:]?\s*([1-6])\b", text, re.I)
    return int(m.group(1)) if m else None


def bloom_level(text):
    b = None
    m = re.search(r"\b(?:BL|BTL|L|Level)\s*[-:]?\s*([1-6])\b", text, re.I)
    if m: return int(m.group(1))
    for word in re.findall(r"[A-Za-z]+", text)[:2]:
        for lvl in (6, 5, 4, 3, 2, 1):
            if word.lower() in BLOOM_VERBS[lvl].split(): return lvl
    return 3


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


def default_co_map(n_items, n_cos):
    """Spread items over the COs in order: 6 units / 4 COs -> CO1,CO1,CO2,CO3,CO3,CO4."""
    return [f"CO{min(n_cos, i * n_cos // max(1, n_items) + 1)}" for i in range(n_items)] if n_cos else [""] * n_items


_NUM = r"(?:\d+|[ivx]+)"
HEADS = [
    ("co", r"(?:course\s+(?:learning\s+)?outcomes?|learning\s+outcomes?|course\s+outcomes?\s*\(cos?\))"),
    ("teach", r"(?:teaching\s+(?:and\s+\w+\s+)?scheme|credit\s+structure|teaching\s+hours|teaching\s+scheme\s+and\s+credits)"),
    ("eval", r"(?:(?:evaluation|examination|assessment|marking)\s+(?:scheme|pattern|system)|scheme\s+of\s+(?:evaluation|examination|assessment))"),
    ("text", r"(?:text\s*-?\s*books?)"),
    ("ref", r"(?:reference\s*(?:books?|material|text)?|references|suggested\s+reading|e-?\s?resources|web\s*(?:resources|links|references)|useful\s+links|moocs?|online\s+(?:learning\s+)?resources?)"),
    ("prac", r"(?:list\s+of\s+)?(?:practicals?|experiments?|laborator(?:y|ies)(?:\s+(?:work|assignments?|experiments?|practicals?))?|lab(?:\s+(?:work|assignments?|experiments?))?)"),
    ("tut", r"(?:list\s+of\s+)?tutorials?"),
    ("sl", r"(?:self[\s-]*learning|self[\s-]*study|term\s*work)"),
    ("obj", r"(?:course\s+objectives?|objectives?)"),
    ("other", r"(?:course\s+(?:objectives?|description|prerequisites?|content)|pre-?requisites?|objectives?|syllabus|contents?)"),
]
_HEAD_RX = [(k, re.compile(rf"^\W*(?:\d+\s*[.)]?\s*)?{p}\b", re.I)) for k, p in HEADS]
_UNIT_RX = re.compile(rf"^\s*(?:unit|module|section)\s*[-–:.]?\s*(?:no\.?)?\s*({_NUM})\b\s*[:\-–.)|]*\s*(.*)$", re.I)
_CO_RX = re.compile(r"^\W*CO\s*[-.]?\s*(\d{1,2})\b\s*[:.)\-–—|]*\s*(.*)$", re.I)
_NUMBERED = re.compile(r"^\W*(\d{1,2})\s*[.)\-–:|]\s*(.+)$")


def heading_of(line):
    if len(line) > 140: return None
    for k, rx in _HEAD_RX:
        if rx.match(line):
            if k in ("prac", "tut", "sl") and re.search(r"\d", line): return None     # 'Practical: 2 Hrs/week' is not a heading
            if len(line) <= 70 or ("|" in line and len(line) <= 120) or re.match(r"^[^:]{0,50}:", line): return k
    return None


def _hours(text):
    m = re.search(r"[\[(]?\s*(\d+)\s*(?:hrs?\.?|hours?|lectures?|periods?)\b\s*[\])]?|(?:hrs?|hours?|lectures?|periods?)\s*[:\-]\s*(\d+)", text, re.I)
    return (int(m.group(1) or m.group(2)), m.start(), m.end()) if m else (None, 0, 0)


def _books(lines):
    items, numbered = [], any(re.match(r"^\W*(\d+\s*[.)\]]|\[\d+\]|•|-)\s*", l) for l in lines)
    for l in lines:
        if " | " in l:
            cs = l.split(" | ")
            if re.fullmatch(r"\d{1,2}\.?", cs[0].strip()): cs = cs[1:]
            l = ", ".join(c for c in cs if c.strip())
        if re.match(r"^\W*(\d+\s*[.)\]]|\[\d+\]|•|-)\s*", l) or not numbered or not items:
            items.append(re.sub(r"^\W*(\d+\s*[.)\]]|\[\d+\]|•|-)\s*", "", l).strip())
        else:
            items[-1] += " " + l
    return [i for i in items if len(i) > 3]


def _parse_cos(lines, head_rest="", numbered=False):
    cos, pending = [], None
    for line in ([head_rest] if head_rest else []) + lines:
        if not line.strip(): continue
        cells = [c.strip() for c in line.split(" | ")]
        m = _CO_RX.match(cells[0] + (" " + " ".join(cells[1:2]) if len(cells) == 1 else ""))
        mc = _CO_RX.match(line)
        if not mc and numbered and not heading_of(line):
            mn = _NUMBERED.match(line)
            if mn and len(mn.group(2)) > 8 and not _UNIT_RX.match(line): mc = re.match(r"^(\d+)\s*(.*)$", f"{mn.group(1)} {mn.group(2)}")
        if mc or (len(cells) >= 2 and re.fullmatch(r"CO\s*\.?\s*\d{1,2}|\d{1,2}", cells[0], re.I) and len(cells[1]) > 8):
            if mc and len(cells) < 2:
                st = mc.group(2).strip(); bl = None
            else:
                rest = cells[1:] if len(cells) >= 2 else [mc.group(2)]
                st = max(rest, key=len); bl = next((bloom_from_words(c) for c in rest if c != st and bloom_from_words(c)), None)
            if not st: pending = {"text": "", "bl": bl}; cos.append(pending); continue
            bl = bl or (bloom_from_words(st[-12:]) if re.search(r"\b(?:BL|BTL|L|Level)\s*-?\s*[1-6]\b", st[-14:], re.I) else None) or bloom_level(st)
            st = re.sub(r"\s*[\[(]?\s*\b(?:BL|BTL|L|Level)\s*-?\s*[1-6]\s*[\])]?\s*\.?\s*$", ".", st).strip()
            pending = {"text": st, "bl": bl}; cos.append(pending); continue
        if cos and pending is not None:
            if not pending["text"]: pending["text"] = line.strip(); pending["bl"] = pending["bl"] or bloom_level(line); continue
            if (not pending["text"].rstrip().endswith((".", ";")) or line[:1].islower()) and len(line) < 200 and not heading_of(line):
                pending["text"] += " " + line.strip()
    return [c for c in cos if c["text"]]


def parse_syllabus(text: str) -> dict:
    lines = [re.sub(r"[ \t]+", " ", l).strip() for l in text.replace("\r", "\n").split("\n")]
    lines = [l for l in lines if l and not re.fullmatch(r"[\|\s_\-–=]+", l)]
    res = {"code": "", "name": "", "L": None, "T": None, "P": None, "credits": None, "cos": [], "units": [], "practicals": [],
           "tutorials": [], "self_learning": [], "evaluation": [], "eval_components": [], "evaluation_text": "", "teaching_text": "",
           "textbooks": [], "references": [], "objectives": [], "self_study": None, "class_label": "", "sem_no": None, "parity": ""}
    full = "\n".join(lines)
    m = re.search(r"\b\d[A-Z]{2,6}\d{2,4}[A-Z]?\b", full) or re.search(r"\b[A-Z]{2,5}\s?-?\d{3}[A-Z]?\b", full)
    if m: res["code"] = m.group().replace(" ", "")
    m = re.search(r"(?:course|subject)\s*(?:title|name)\s*[:\-–|]\s*([^\n|]+)", full, re.I) or re.search(r"title\s+of\s+the\s+course\s*[:\-–|]\s*([^\n|]+)", full, re.I)
    if m: res["name"] = m.group(1).strip(" .")
    elif res["code"]:
        m = re.search(re.escape(res["code"]) + r"\s*[:\-–|]?\s*([A-Za-z][^\n|]{3,70})", full)
        if m: res["name"] = m.group(1).strip(" .")

    # ---- split into sections
    secs, cur, unit, utable = [], {"type": "pre", "rest": "", "lines": []}, None, None
    secs.append(cur)
    for line in lines:
        cells = [c.strip() for c in line.split(" | ")]
        low = [c.lower() for c in cells]
        if len(cells) >= 3 and any(re.match(r"(unit|module|sr|no)", c) for c in low[:2]) and any(re.search(r"content|topic|syllabus", c) for c in low) \
                and any(re.search(r"hour|hrs|lecture|period", c) for c in low):
            utable = {"title": next((i for i, c in enumerate(low) if re.search(r"title|name", c)), None),
                      "content": next((i for i, c in enumerate(low) if re.search(r"content|topic|syllabus", c)), 1),
                      "hours": next((i for i, c in enumerate(low) if re.search(r"hour|hrs|lecture|period", c)), None),
                      "co": next((i for i, c in enumerate(low) if re.fullmatch(r"cos?|co mapped|co mapping", c)), None)}
            cur = {"type": "unit", "rest": "", "lines": []}; secs.append(cur); continue
        if utable and len(cells) >= 3 and re.fullmatch(rf"(?:unit|module)?\s*[-–]?\s*({_NUM})\.?", cells[0], re.I):
            lab = re.sub(r"(?i)^(unit|module)\s*[-–]?\s*", "", cells[0]).strip(" .").lower()
            get = lambda k: cells[utable[k]] if utable.get(k) is not None and utable[k] < len(cells) else ""
            content = get("content"); title = get("title")
            if not title:
                mt = re.match(r"^(.{3,90}?)\s*:\s*(.*)$", content, re.S)
                if mt: title, content = mt.group(1).strip(), mt.group(2).strip()
                else: title = " ".join(content.split()[:6])
            hrs = re.search(r"\d+", get("hours") or ""); co = ", ".join(f"CO{n}" for n in re.findall(r"\d", get("co")))
            u = {"no": ROMAN.get(lab) or (int(lab) if lab.isdigit() else len(res["units"]) + 1), "title": title.strip(), "hours": int(hrs.group()) if hrs else None, "content": content, "co": co}
            res["units"].append(u); continue
        mu = _UNIT_RX.match(line)
        if mu and len(line) < 600 and (mu.group(1).lower() in ROMAN or mu.group(1).isdigit()):
            label = mu.group(1).lower(); no = ROMAN.get(label) or (int(label) if label.isdigit() else len(res["units"]) + 1)
            rest = mu.group(2).strip(); hrs, a, b = _hours(rest)
            if hrs is not None: rest = (rest[:a] + " " + rest[b:]).strip(" :-–()[]|")
            if "|" in rest:
                cs = [c.strip() for c in rest.split("|")]; title, body = cs[0], " ".join(cs[1:])
                for c in reversed(cs[1:]):
                    if re.fullmatch(r"\d{1,2}", c): hrs = hrs or int(c); body = body.replace(c, "").strip(" |"); break
            else:
                title = re.split(r"\s[:–-]\s|:", rest, 1)[0].strip(); body = rest[len(title):].lstrip(" :–-")
            unit = {"no": no, "title": title, "hours": hrs, "content": body, "co": ""}
            res["units"].append(unit); cur = {"type": "unit", "rest": "", "lines": [], "unit": unit}; secs.append(cur); continue
        h = heading_of(line)
        if h:
            rest = re.split(r"[:\-–]", line, 1)[1].strip() if re.search(r"[:\-–]", line) else ""
            if h in ("teach", "eval"): rest = line
            cur = {"type": h, "rest": rest, "lines": []}; secs.append(cur); utable = utable if h == "unit" else None; continue
        cur["lines"].append(line)

    # ---- read each section
    for s in secs:
        t, body = s["type"], s["lines"]
        if t == "unit" and s.get("unit"):
            u = s["unit"]
            for l in body:
                mc = re.match(r"^(?:CO|course outcomes?)\s*(?:mapped|mapping)?\s*[:\-–]\s*(.+)$", l, re.I)
                if mc: u["co"] = ", ".join(f"CO{n}" for n in re.findall(r"\d", mc.group(1)))
                else: u["content"] = (u["content"] + " " + l).strip()
        elif t == "co": res["cos"] += _parse_cos(body, s["rest"], numbered=True)
        elif t == "obj":
            for l in body:
                cs = [c.strip() for c in l.split(" | ")]
                if re.fullmatch(r"\d{1,2}\.?", cs[0]) and len(cs) > 1: res["objectives"].append(max(cs[1:], key=len))
                elif _NUMBERED.match(l): res["objectives"].append(_NUMBERED.match(l).group(2).strip())
        elif t == "teach": res["teaching_text"] += "\n".join(([s["rest"]] if s["rest"] else []) + body[:6]) + "\n"
        elif t == "eval": res["evaluation_text"] += " ".join(([s["rest"]] if s["rest"] else []) + body[:12]) + " "
        elif t == "text": res["textbooks"] += _books(([s["rest"]] if s["rest"] else []) + body)
        elif t == "ref": res["references"] += _books(([s["rest"]] if s["rest"] else []) + body)
        elif t in ("prac", "tut", "sl"):
            key = {"prac": "practicals", "tut": "tutorials", "sl": "self_learning"}[t]; prev = None
            for l in body:
                cells = [c.strip() for c in l.split(" | ")]
                mp = re.match(r"^(?:(?:practical|experiment|assignment|lab|tutorial|week|sr\.?)\s*(?:no\.?)?\s*)?(\d{1,2})\s*[:.)\-–]?\s*(.+)$", cells[0] + (" " + cells[1] if len(cells) > 1 else ""), re.I) if cells else None
                if mp and (len(cells) > 1 or re.match(r"^\W*\d{1,2}\s*[:.)\-–]|^(practical|experiment|assignment|lab|tutorial|week)", l, re.I)):
                    nm = max(cells[1:], key=len) if len(cells) > 1 else mp.group(2).strip()
                    co = next((", ".join(f"CO{n}" for n in re.findall(r"\d", c)) for c in cells[1:] if re.fullmatch(r"(?:CO\s*)?\d(?:\s*[,&]\s*(?:CO\s*)?\d)*", c, re.I) and "CO" in c.upper()), "")
                    prev = {"name": nm, "co": co}; res[key].append(prev)
                elif prev is not None and len(l) < 200: prev["name"] += " " + l

    # ---- fall back: COs written anywhere in the text
    if not res["cos"]:
        res["cos"] = _parse_cos([l for l in lines if _CO_RX.match(l)])
    # ---- teaching scheme
    window = res["teaching_text"] or "\n".join(lines[:60])
    toks = [t.strip() for t in re.split(r"[|\n]", window)]
    LAB = (("L", r"lectures?|theory|l"), ("T", r"tutorials?|t"), ("P", r"practicals?|laborator\w*|lab|p"), ("C", r"(?:total\s+)?credits?"))
    labs = [(i, k) for i, t in enumerate(toks) for k, rx in LAB if re.fullmatch(rf"(?:{rx})(?:\s*\(.*\))?(?:\s*hrs?/?(?:week|wk)?)?", t, re.I)]
    if len(labs) >= 2:
        nums = [int(float(t)) for t in toks[labs[-1][0] + 1:] if re.fullmatch(r"\d+(?:\.\d+)?", t)]
        if len(nums) >= len(labs):
            for (i, k), n in zip(labs, nums):
                if k == "C": res["credits"] = float(n)
                else: res[k] = n
    for key, rx in (("L", r"(?:lectures?|theory|\bL\b)"), ("T", r"(?:tutorials?|\bT\b)"), ("P", r"(?:practicals?|laborator\w*|\blab\b|\bP\b)")):
        m = re.search(rx + r"[^\d\n|]{0,22}?(\d+)", window, re.I)
        if m and res[key] is None: res[key] = int(m.group(1))
    m = re.search(r"\bL\s*[-–:]?\s*T\s*[-–:]?\s*P\b[^\d]{0,6}(\d)\s*[-–:,/ ]\s*(\d)\s*[-–:,/ ]\s*(\d)", full, re.I)
    if m: res["L"], res["T"], res["P"] = (int(x) for x in m.groups())
    m = re.search(r"credits?[^\d\n|]{0,15}(\d+(?:\.\d+)?)", full, re.I)
    if m and res["credits"] is None: res["credits"] = float(m.group(1))
    # ---- tables where a header row of labels sits above a row of values (positional)
    def pair(rx):
        for i in range(len(lines) - 1):
            if re.match(rx, lines[i], re.I) and re.match(rx, lines[i + 1], re.I) and "|" in lines[i]:
                return [c.strip() for c in lines[i].split("|")][1:], [c.strip() for c in lines[i + 1].split("|")][1:]
    val = lambda v: int(float(v)) if re.fullmatch(r"\d+(?:\.\d+)?", v.strip()) else 0           # '-' means none
    tp = pair(r"teaching\s+scheme")
    if tp:
        for h, v in zip(*tp):
            if re.match(r"(lectures?|theory)", h, re.I): res["L"] = val(v)
            elif re.match(r"tutorials?", h, re.I): res["T"] = val(v)
            elif re.match(r"(practicals?|lab)", h, re.I): res["P"] = val(v)
            elif re.match(r"self", h, re.I): res["self_study"] = val(v)
            elif re.match(r"credits?", h, re.I): res["credits"] = float(val(v))
    ep = pair(r"(examination|evaluation|assessment)\s+scheme")
    if ep:
        grp, comps = "", []
        for h, v in zip(*ep):
            if re.fullmatch(r"theory|practical|oral|term\s*work", h, re.I): grp = h.title(); continue
            if re.fullmatch(r"\d{1,3}(?:\.\d+)?", v.strip()):
                comps.append({"name": h if grp in ("", "Theory") else f"{h} ({grp})", "marks": val(v)})
        if comps:
            res["eval_components"] = comps; res["evaluation"] = [c["name"] for c in comps]
    if res["code"]: res["name"] = re.sub(rf"^{re.escape(res['code'])}\s*[:\-–]?\s*", "", res["name"]).strip()
    m = re.search(r"\b(FY|SY|TY)\b\.?\s*B\.?\s*Tech", full, re.I)
    if m: res["class_label"] = f"{m.group(1).upper()} B Tech"
    elif re.search(r"final\s+year\s+B\.?\s*Tech", full, re.I): res["class_label"] = "Final Year B Tech"
    m = re.search(r"semester\s*[-–:]?\s*(\d|[IVX]+)\b", full, re.I)
    if m:
        sn = int(m.group(1)) if m.group(1).isdigit() else ROMAN.get(m.group(1).lower())
        if sn: res["sem_no"] = sn; res["parity"] = "Odd" if sn % 2 else "Even"
    # ---- evaluation scheme components (ISE 25, MSE 30 ...)
    ev = res["evaluation_text"] or full
    comps = {}
    for m in re.finditer(r"\b(ISE|MSE|ESE|CAS|CA|TA|POE|OE|CIE|SEE|IA|TW)\b\s*(?:\([^)]*\))?\s*[:\-–=|]?\s*(\d{1,3})\b", ev):
        comps.setdefault(m.group(1), int(m.group(2)))
    for code, rx in EVAL_NAMES:
        m = re.search(rx + r"[^\d\n]{0,25}?(\d{1,3})\b", ev, re.I)
        if m: comps.setdefault(code, int(m.group(1)))
    if not res["eval_components"]:
        res["eval_components"] = [{"name": k, "marks": v} for k, v in comps.items()]
        res["evaluation"] = list(comps)
    return res
