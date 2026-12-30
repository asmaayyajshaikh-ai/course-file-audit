"""Departmental Course File Audit – Streamlit app."""
import json, re, smtplib, hashlib, hmac, importlib, datetime as dt
from email.message import EmailMessage
from pathlib import Path
import streamlit as st

st.set_page_config(page_title="Course File Audit", page_icon="✅", layout="wide")
st.title("📋 Course File Audit")
_REQUIRED = ["ise", "docs", "ise_report", "report", "storage", "syllabus", "coursefile", "coursefile_page", "copo"]
_missing_files, _missing_pkgs = [], []
for _n in _REQUIRED:                                   # name a missing file in plain words (Streamlit hides the real error text)
    try: globals()[_n] = importlib.import_module(_n)
    except ModuleNotFoundError as _e:
        (_missing_files if (_e.name or "") in _REQUIRED else _missing_pkgs).append(_e.name or _n)
if _missing_files or _missing_pkgs:
    if _missing_files: st.error("These files are MISSING from your GitHub repository: " + ", ".join(f"{n}.py" for n in sorted(set(_missing_files))) +
                                ". Upload them next to app.py (the main folder, not inside another folder), then reboot the app.")
    if _missing_pkgs: st.error("These Python packages are missing: " + ", ".join(sorted(set(_missing_pkgs))) + ". Replace requirements.txt with the latest version, then reboot the app.")
    st.stop()
from storage import get_store, diagnose
from report import (build_df, analyse, make_pdf, make_xlsx, grade, merge_submissions, PENDING)

DATA = json.load(open(Path(__file__).parent / "courses.json", encoding="utf-8"))
PARAMS, CLASSES = DATA["parameters"], DATA["classes"]
try:
    CFG = dict(st.secrets)
except Exception:          # no secrets.toml yet -> app still runs, email is skipped
    CFG = {}
META = {"institute": CFG.get("INSTITUTE", "Annasaheb Dange College of Engineering and Technology, Ashta"),
        "dept": CFG.get("DEPARTMENT", "Artificial Intelligence and Data Science"),
        "ay": CFG.get("ACADEMIC_YEAR", "2026-27")}
EMAIL_RE = re.compile(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

APP_VERSION = "2026-12-24-3"
_old = [n for n, m in [("ise.py", ise), ("docs.py", docs), ("ise_report.py", ise_report), ("storage.py", storage), ("report.py", report),
                          ("syllabus.py", syllabus), ("coursefile.py", coursefile), ("coursefile_page.py", coursefile_page), ("copo.py", copo)]
        if getattr(m, "VERSION", None) != APP_VERSION]
if _old:
    st.error("These app files on GitHub are OUT OF DATE: " + ", ".join(_old) +
             ". Replace them with the latest versions from the zip, then reboot the app.")
    st.stop()
st.sidebar.caption(f"Version {APP_VERSION}")
st.caption(f"{META['institute']} · Dept. of {META['dept']} · AY {META['ay']}")


# ---------- Login (users are defined in Streamlit Secrets, passwords stored hashed) ----------
def hash_pw(pw):
    salt = str(CFG.get("PASSWORD_SALT", "change-me")).encode()
    return hashlib.pbkdf2_hmac("sha256", pw.encode(), salt, 200_000).hex()

def pw_ok(rec, p):
    if "password" in rec:                               # simple plain password (Secrets are private)
        return hmac.compare_digest(str(rec["password"]), p)
    return hmac.compare_digest(hash_pw(p), str(rec.get("password_hash", "")))

USERS = CFG.get("users", {})
user = None
if USERS:
    if "user" not in st.session_state:
        st.subheader("🔐 Login")
        u = st.text_input("Username").strip().lower()
        p = st.text_input("Password", type="password")
        if st.button("Login", type="primary"):
            rec = USERS.get(u)
            if rec and pw_ok(rec, p):
                st.session_state.user = {"name": rec.get("name", ""), "email": rec.get("email", ""), "login": u, "role": rec.get("role", "auditor")}
                st.rerun()
            st.error("Invalid username or password.")
        st.stop()
    user = st.session_state.user
    st.sidebar.write(f"👤 {user['name'] or user['login']}")
    if st.sidebar.button("Logout"):
        del st.session_state.user
        st.rerun()
else:
    st.warning("Login is not configured – anyone with the link can use this app.")


# ---------- helpers ----------
def send_mail(to, subject, body, attachments):
    msg = EmailMessage()
    msg["From"], msg["To"], msg["Subject"] = CFG["SMTP_USER"], ", ".join(to), subject
    msg.set_content(body)
    for name, data, mime in attachments:
        main, sub = mime.split("/")
        msg.add_attachment(data, maintype=main, subtype=sub, filename=name)
    port = int(CFG.get("SMTP_PORT", 465))
    if port == 465:
        s = smtplib.SMTP_SSL(CFG.get("SMTP_HOST", "smtp.gmail.com"), port)
    else:
        s = smtplib.SMTP(CFG.get("SMTP_HOST", "smtp.gmail.com"), port); s.starttls()
    with s:
        s.login(CFG["SMTP_USER"], CFG["SMTP_PASSWORD"]); s.send_message(msg)


def try_email(recipients, subject, body, attachments):
    try:
        if not CFG.get("SMTP_USER"):
            raise RuntimeError("SMTP secrets not configured")
        send_mail(recipients, subject, body, attachments)
        st.success("Report emailed to: " + ", ".join(recipients))
    except Exception as e:
        st.warning(f"Email could not be sent ({e}). Use the download buttons below.")


def mail_body(heading, meta, a):
    return (f"{heading} – {meta['dept']} (AY {meta['ay']})\nAuditor(s): {meta['auditor']} | "
            f"Date: {meta['date']}\n\nSUMMARY\nOverall score: {a['overall']}% ({grade(a['overall'])}) "
            f"across {a['courses']} files; re-audit pending: {a['pending']}\n\nANALYSIS\n"
            + "\n".join("• " + i for i in a["insights"]) + "\n\nFull report (PDF) and data attached.")


def show_report(df, a, downloads):
    st.subheader("Summary")
    m = st.columns(5)
    m[0].metric("Overall score", f"{a['overall']}%"); m[1].metric("Files audited", a["courses"])
    m[2].metric("Grade", grade(a["overall"])); m[3].metric("100% complete", a["full"])
    m[4].metric("Re-audit pending", a["pending"])
    st.subheader("Course-wise summary")
    st.dataframe(df[["Auditor", "Class", "Code", "Course", "Faculty", "Auditee", "Score %", "Grade"]],
                 width="stretch", hide_index=True)
    st.subheader("Analysis")
    for i in a["insights"]: st.write("• " + i)
    if len(a["by_class"]):
        g1, g2 = st.columns(2)
        g1.caption("Average score by class (%)"); g1.bar_chart(a["by_class"])
        g2.caption("% of files containing each document"); g2.bar_chart(a["by_param"])
    st.dataframe(df[["Class", "Code", "Faculty", "Missing", "Remark"]], width="stretch", hide_index=True)
    cols = st.columns(len(downloads))
    for c, (label, data, name, mime) in zip(cols, downloads):
        c.download_button(label, data, name, mime, on_click="ignore")


# ---------- Consolidated report (all auditors together) ----------
def load_all(store):
    return [json.loads(store.read(p)) for p in store.list(META["ay"])]    # oldest -> newest


def build_consolidated(datas):
    records, metas, comments = merge_submissions(datas, list(CLASSES))
    emails = list(dict.fromkeys(m["email"] for m in metas))
    meta = {**META, "auditor": ", ".join(dict.fromkeys(m["auditor"] for m in metas)),
            "email": ", ".join(emails), "date": dt.date.today().strftime("%d/%m/%Y")}
    df = build_df(records, PARAMS); a = analyse(df, PARAMS)
    pdf, xlsx = make_pdf(meta, df, a, PARAMS, "\n".join(comments)), make_xlsx(df, a)
    return meta, df, a, pdf, xlsx, f"Consolidated_Audit_{dt.date.today():%Y%m%d}", emails


def email_consolidated(meta, a, pdf, xlsx, stem, emails):
    rcpt = emails + ([CFG["HOD_EMAIL"]] if CFG.get("HOD_EMAIL") else [])
    try_email(rcpt, f"Consolidated Course File Audit Report – {meta['date']}",
              mail_body("Consolidated Course File Audit", meta, a),
              [(stem + ".pdf", pdf, "application/pdf"), (stem + ".xlsx", xlsx, XLSX)])


def auto_consolidate(store, js, stem):
    """Save this audit; when every class has been audited, build + email the combined report."""
    try:
        store.save(f"{META['ay']}/{dt.datetime.now():%Y%m%d_%H%M%S}_{stem}.json", js)
        datas = load_all(store)
        done = {r["cls"] for d in datas for r in d["records"]}
        missing = [c for c in CLASSES if c not in done]
        if missing:
            st.info("✅ Your audit is saved. Still waiting for: " + ", ".join(missing) +
                    ". The combined report is emailed automatically once every class is audited.")
        else:
            meta, df, a, pdf, xlsx, cstem, emails = build_consolidated(datas)
            email_consolidated(meta, a, pdf, xlsx, cstem, emails)
            st.success("🎉 All classes are audited – the consolidated report was generated and sent "
                       "to the HOD and all auditors automatically.")
    except Exception as e:
        st.warning(f"Could not save to shared storage ({e}). Send your .json file to the HOD instead.")


def consolidated():
    st.header("📚 Consolidated report – all auditors")
    pw = CFG.get("ADMIN_PASSWORD")
    if pw and not hmac.compare_digest(st.text_input("HOD / coordinator password", type="password"), str(pw)):
        st.info("Enter the HOD / coordinator password to continue."); return
    store = get_store(CFG)
    if store:
        try: datas = load_all(store)
        except Exception as e: st.error(f"Could not read saved audits: {e}"); return
        if not datas: st.info("No audits have been submitted yet."); return
    else:
        st.write("Shared storage is not configured, so upload the **.json files** each auditor received by email.")
        files = st.file_uploader("Audit data files (.json)", type="json", accept_multiple_files=True)
        if not files: return
        datas = []
        for f in files:
            try: datas.append(json.load(f))
            except Exception: st.error(f"{f.name} is not a valid audit data file."); return
    status = []
    for c in CLASSES:
        who = [d["meta"] for d in datas if any(r["cls"] == c for r in d["records"])]
        status.append({"Class": c, "Status": f"✅ {who[-1]['auditor']} ({who[-1]['date']})" if who else "⏳ Not yet audited"})
    st.table(status)
    do_mail = st.checkbox("Email the consolidated report to the HOD and all auditors", value=True)
    if not st.button("Generate consolidated report", type="primary"): return
    meta, df, a, pdf, xlsx, stem, emails = build_consolidated(datas)
    if do_mail: email_consolidated(meta, a, pdf, xlsx, stem, emails)
    show_report(df, a, [("⬇ PDF report", pdf, stem + ".pdf", "application/pdf"),
                        ("⬇ Excel data", xlsx, stem + ".xlsx", XLSX)])


role = user["role"] if user else "all"
CO_COUNT = int(CFG.get("CO_COUNT", 5))      # default when a course has not set its own
ISE_TARGET = float(CFG["ISE_TOTAL_MARKS"]) if CFG.get("ISE_TOTAL_MARKS") else None
menu = (["Course file & ISE"] if role == "faculty" else ["New audit", "Consolidated report", "ISE audit", "Course file & ISE"])
page = st.sidebar.radio("Menu", menu)
if role != "faculty" and st.sidebar.button("🔧 Test storage connection"):
    for line in diagnose(CFG): st.sidebar.write(line)
if page == "Course file & ISE":
    coursefile_page.page(META["ay"], get_store(CFG), META); st.stop()
if page == "ISE audit":
    ise.audit_page(get_store(CFG), META["ay"], CLASSES, CO_COUNT, ISE_TARGET, (user or {}).get("name", ""), META); st.stop()
if page == "Consolidated report":
    consolidated(); st.stop()

# ---------- 1. Auditor details ----------
c1, c2 = st.columns(2)
auditor = c1.text_input("Auditor name *", value=user["name"] if user else "", disabled=bool(user and user["name"]))
email = c2.text_input("Auditor email *", value=user["email"] if user else "", disabled=bool(user and user["email"]))
audit_date = st.date_input("Audit date", dt.date.today())
chosen = st.multiselect("Classes you are auditing", list(CLASSES))
st.info("Tick a box **only if the document is present** in the course file. "
        "Leave it unticked if missing and write a comment for that course.")

# ---------- 2. Checklist ----------
records = []
tabs = st.tabs(chosen) if chosen else []
for tab, cls in zip(tabs, chosen):
    with tab:
        for n, c in enumerate(CLASSES[cls]):
            k = f"{cls}|{n}"          # row number: course codes can repeat (open electives)
            with st.expander(f"{c['code']} – {c['name']}  ·  👤 {c['faculty']}"):
                status = st.radio("Auditee (faculty) status",
                                  ["Present", "Absent - file audited anyway", PENDING],
                                  key=f"{k}|status", horizontal=True)
                if status == PENDING:
                    note = st.text_area("Reason / when will the faculty be available?", key=f"{k}|rem")
                    records.append(dict(cls=cls, code=c["code"], course=c["name"], faculty=c["faculty"],
                                        ticks=[False] * len(PARAMS), remark=note, status=status))
                    continue
                def tick_all(k=k):
                    for i in range(len(PARAMS)):
                        st.session_state[f"{k}|{i}"] = st.session_state[f"{k}|all"]
                st.checkbox("✅ Tick all", key=f"{k}|all", on_change=tick_all)
                cols = st.columns(2)
                ticks = [cols[i % 2].checkbox(p, key=f"{k}|{i}") for i, p in enumerate(PARAMS)]
                remark = ""
                if not all(ticks):
                    remark = st.text_area("Comment on missing items *", key=f"{k}|rem",
                                          placeholder="e.g. CO–PO mapping not signed; lab manual pending")
                records.append(dict(cls=cls, code=c["code"], course=c["name"], faculty=c["faculty"],
                                    ticks=ticks, remark=remark, status=status))

overall_comment = st.text_area("Overall comment (optional)")

# ---------- 3. Submit ----------
if st.button("📤 Submit audit & generate report", type="primary"):
    errs = []
    if not auditor.strip(): errs.append("Enter auditor name.")
    if not EMAIL_RE.match(email.strip()): errs.append("Enter a valid auditor email.")
    if not records: errs.append("Select at least one class.")
    missing_cmt = [r["code"] for r in records if r["status"] != PENDING
                   and not all(r["ticks"]) and not r["remark"].strip()]
    if missing_cmt: errs.append("Comment required for: " + ", ".join(missing_cmt))
    if errs:
        for e in errs: st.error(e)
        st.stop()

    for r in records: r["auditor"] = auditor.strip()
    meta = {**META, "auditor": auditor.strip(), "email": email.strip(),
            "date": audit_date.strftime("%d/%m/%Y")}
    df = build_df(records, PARAMS); a = analyse(df, PARAMS)
    pdf, xlsx = make_pdf(meta, df, a, PARAMS, overall_comment), make_xlsx(df, a)
    safe_name = re.sub(r"[^A-Za-z0-9]+", "_", auditor.strip()) or "auditor"      # (no backslash inside f-string: py<3.12)
    stem = f"Audit_{safe_name}_{audit_date:%Y%m%d}"
    js = json.dumps({"meta": meta, "records": records, "overall_comment": overall_comment},
                    indent=1, ensure_ascii=False).encode("utf-8")   # used for the consolidated report

    recipients = [email.strip()] + ([CFG["HOD_EMAIL"]] if CFG.get("HOD_EMAIL") else [])
    try_email(recipients, f"Course File Audit Report – {auditor} – {meta['date']}",
              mail_body("Course File Audit", meta, a),
              [(stem + ".pdf", pdf, "application/pdf"), (stem + ".xlsx", xlsx, XLSX),
               (stem + ".json", js, "application/json")])
    store = get_store(CFG)
    if store: auto_consolidate(store, js, stem)
    show_report(df, a, [("⬇ PDF report", pdf, stem + ".pdf", "application/pdf"),
                        ("⬇ Excel data", xlsx, stem + ".xlsx", XLSX),
                        ("⬇ Audit data (.json)", js, stem + ".json", "application/json")])
