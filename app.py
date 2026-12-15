"""Departmental Course File Audit – Streamlit app."""
import json, re, smtplib, hashlib, hmac, datetime as dt
from email.message import EmailMessage
from pathlib import Path
import streamlit as st
from report import build_df, analyse, make_pdf, make_xlsx, grade, PENDING

DATA = json.load(open(Path(__file__).parent / "data" / "courses.json", encoding="utf-8"))
PARAMS, CLASSES = DATA["parameters"], DATA["classes"]
try:
    CFG = dict(st.secrets)
except Exception:          # no secrets.toml yet -> app still runs, email is skipped
    CFG = {}
META = {"institute": CFG.get("INSTITUTE", "Annasaheb Dange College of Engineering and Technology, Ashta"),
        "dept": CFG.get("DEPARTMENT", "Artificial Intelligence and Data Science"),
        "ay": CFG.get("ACADEMIC_YEAR", "2026-27")}
EMAIL_RE = re.compile(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$")

st.set_page_config(page_title="Course File Audit", page_icon="✅", layout="wide")
st.title("📋 Course File Audit")
st.caption(f"{META['institute']} · Dept. of {META['dept']} · AY {META['ay']}")


# ---------- 0. Login (users are defined in Streamlit Secrets, passwords stored hashed) ----------
def hash_pw(pw):
    salt = str(CFG.get("PASSWORD_SALT", "change-me")).encode()
    return hashlib.pbkdf2_hmac("sha256", pw.encode(), salt, 200_000).hex()

USERS = CFG.get("users", {})
user = None
if USERS:
    if "user" not in st.session_state:
        st.subheader("🔐 Auditor login")
        u = st.text_input("Username").strip().lower()
        p = st.text_input("Password", type="password")
        if st.button("Login", type="primary"):
            rec = USERS.get(u)
            if rec and hmac.compare_digest(hash_pw(p), str(rec["password_hash"])):
                st.session_state.user = {"name": rec.get("name", ""), "email": rec.get("email", ""), "login": u}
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


# ---------- 1. Auditor details ----------
c1, c2 = st.columns(2)
auditor = c1.text_input("Auditor name *", value=user["name"] if user else "", disabled=bool(user and user["name"]))
email = c2.text_input("Auditor email *", value=user["email"] if user else "", disabled=bool(user and user["email"]))
audit_date = st.date_input("Audit date", dt.date.today())
chosen = st.multiselect("Classes to audit", list(CLASSES), default=list(CLASSES))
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
                    records.append(dict(cls=cls, code=c["code"], course=c["name"],
                                        faculty=c["faculty"], ticks=[False] * len(PARAMS),
                                        remark=note, status=status))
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
                records.append(dict(cls=cls, code=c["code"], course=c["name"],
                                    faculty=c["faculty"], ticks=ticks, remark=remark, status=status))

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

    meta = {**META, "auditor": auditor.strip(), "email": email.strip(),
            "date": audit_date.strftime("%d/%m/%Y")}
    df = build_df(records, PARAMS)
    a = analyse(df, PARAMS)
    pdf, xlsx = make_pdf(meta, df, a, PARAMS, overall_comment), make_xlsx(df, a)
    safe_name = re.sub(r"\W+", "_", auditor.strip())      # (no backslash inside f-string: py<3.12)
    stem = f"Audit_{safe_name}_{audit_date:%Y%m%d}"

    out = Path("submissions"); out.mkdir(exist_ok=True)       # local copy (see README)
    (out / f"{stem}.json").write_text(json.dumps(
        {"meta": meta, "records": records, "overall_comment": overall_comment}, indent=1))

    body = (f"Course File Audit – {META['dept']} (AY {META['ay']})\n"
            f"Auditor: {auditor} | Date: {meta['date']}\n\nSUMMARY\n"
            f"Overall score: {a['overall']}% ({grade(a['overall'])}) across {a['courses']} files\n\n"
            "ANALYSIS\n" + "\n".join("• " + i for i in a["insights"]) +
            "\n\nFull report (PDF) and data (Excel) attached.")
    recipients = [email.strip()] + ([CFG["HOD_EMAIL"]] if CFG.get("HOD_EMAIL") else [])
    try:
        if not CFG.get("SMTP_USER"):
            raise RuntimeError("SMTP secrets not configured")
        send_mail(recipients, f"Course File Audit Report – {auditor} – {meta['date']}", body,
                  [(stem + ".pdf", pdf, "application/pdf"),
                   (stem + ".xlsx", xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")])
        st.success("Report emailed to: " + ", ".join(recipients))
    except Exception as e:
        st.warning(f"Email could not be sent ({e}). Use the download buttons below.")

    st.subheader("Summary")
    m = st.columns(5); m[4].metric("Re-audit pending", a["pending"])
    m[0].metric("Overall score", f"{a['overall']}%"); m[1].metric("Files audited", a["courses"])
    m[2].metric("Grade", grade(a["overall"])); m[3].metric("100% complete", a["full"])
    for i in a["insights"]: st.write("• " + i)
    g1, g2 = st.columns(2)
    g1.bar_chart(a["by_class"]); g2.bar_chart(a["by_param"])
    st.dataframe(df[["Class", "Code", "Course", "Faculty", "Auditee", "Score %", "Grade", "Missing", "Remark"]],
                 width="stretch")
    d1, d2 = st.columns(2)
    d1.download_button("⬇ PDF report", pdf, stem + ".pdf", "application/pdf")
    d2.download_button("⬇ Excel data", xlsx, stem + ".xlsx")
