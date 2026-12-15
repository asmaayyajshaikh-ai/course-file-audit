"""One-off helper: reads the Excel checklist and writes data/courses.json.
Re-run each year:  python build_courses.py Course_File_Audit_2027-28.xlsx"""
import sys, re, json
from openpyxl import load_workbook

src = sys.argv[1] if len(sys.argv) > 1 else "Course_File_Audit_2026-27.xlsx"
wb = load_workbook(src, data_only=True)
out = {"parameters": None, "classes": {}}
code_re = re.compile(r"^\d[A-Z]{2,}\w*\s")          # e.g. 1ADPE411, 3ILOE2XX
for ws in wb.worksheets:
    hdr = next(r for r in ws.iter_rows(values_only=True) if r[0] == "Sl.No")
    params = [" ".join(str(h).split()).replace("Corriculum", "Curriculum").replace("institute &", "Institute &") for h in hdr[3:19]]
    out["parameters"] = out["parameters"] or params
    courses = []
    for r in ws.iter_rows(values_only=True):
        name = " ".join(str(r[1] or "").split())
        if code_re.match(name):                       # skips stale template rows
            code, _, title = name.partition(" ")
            courses.append({"code": code, "name": title.strip(),
                            "faculty": " ".join(str(r[2] or "").split())})
    out["classes"][ws.title] = courses
json.dump(out, open("data/courses.json", "w"), indent=1, ensure_ascii=False)
print({k: len(v) for k, v in out["classes"].items()}, len(out["parameters"]), "parameters")
