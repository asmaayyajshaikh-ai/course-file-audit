"""Shared storage for submitted audits.
Uses a PRIVATE GitHub repo (via the GitHub API) so submissions survive app restarts.
STORAGE="memory" in secrets is for testing only."""
import base64, email, imaplib, json, smtplib, urllib.request, urllib.error, urllib.parse
from email.header import decode_header, make_header
from email.message import EmailMessage


class GitHubStore:
    def __init__(self, token, repo, branch="main"):
        self.token, self.repo, self.branch = token, repo, branch

    def _call(self, method, path, body=None, raw=False):
        url = f"https://api.github.com/repos/{self.repo}/contents/{urllib.parse.quote(path)}"
        if method == "GET":
            url += f"?ref={self.branch}"
        req = urllib.request.Request(
            url, method=method, data=json.dumps(body).encode() if body else None,
            headers={"Authorization": f"Bearer {self.token}", "User-Agent": "course-file-audit",
                     "X-GitHub-Api-Version": "2022-11-28",
                     "Accept": "application/vnd.github.raw+json" if raw else "application/vnd.github+json"})
        with urllib.request.urlopen(req, timeout=30) as r:
            payload = r.read()
        return payload if raw else json.loads(payload)

    def save(self, path, data: bytes):
        self._call("PUT", path, {"message": f"audit {path}", "branch": self.branch,
                                 "content": base64.b64encode(data).decode()})

    def list(self, folder):
        try:
            items = self._call("GET", folder)
        except urllib.error.HTTPError as e:
            if e.code == 404:                      # folder not created yet
                return []
            raise
        return sorted(i["path"] for i in items if i["name"].endswith(".json"))

    def read(self, path) -> bytes:
        return self._call("GET", path, raw=True)


class MemoryStore:
    files = {}
    def save(self, path, data): self.files[path] = data
    def list(self, folder): return sorted(p for p in self.files if p.startswith(folder + "/"))
    def read(self, path): return self.files[path]


class EmailStore:
    """Keeps each audit as a small email (to the sender's own Gmail) and reads them back over IMAP.
    Needs no extra account: it reuses SMTP_USER / SMTP_PASSWORD (Gmail App Password)."""
    TAG = "AUDIT-DATA "

    def __init__(self, user, password, smtp_host="smtp.gmail.com", smtp_port=465, imap_host="imap.gmail.com"):
        self.user, self.password = user, password
        self.smtp_host, self.smtp_port, self.imap_host = smtp_host, int(smtp_port), imap_host

    def save(self, path, data: bytes):
        msg = EmailMessage()
        msg["From"] = msg["To"] = self.user
        msg["Subject"] = self.TAG + path
        msg.set_content("Stored audit data used for the consolidated report. Please do not delete.")
        msg.add_attachment(data, maintype="application", subtype="json", filename="audit.json")
        if self.smtp_port == 465:
            s = smtplib.SMTP_SSL(self.smtp_host, 465)
        else:
            s = smtplib.SMTP(self.smtp_host, self.smtp_port); s.starttls()
        with s:
            s.login(self.user, self.password); s.send_message(msg)

    def _imap(self):
        M = imaplib.IMAP4_SSL(self.imap_host)
        M.login(self.user, self.password); M.select("INBOX", readonly=True)
        return M

    @staticmethod
    def _subject(raw):
        m = email.message_from_bytes(raw)
        return " ".join(str(make_header(decode_header(m["Subject"] or ""))).split())

    def _ids(self, M, text):
        return M.search(None, "SUBJECT", f'"{text}"')[1][0].split()

    def list(self, folder):
        M = self._imap()
        try:
            out, prefix = set(), self.TAG + folder + "/"
            for i in self._ids(M, prefix):
                subj = self._subject(M.fetch(i, "(BODY.PEEK[HEADER.FIELDS (SUBJECT)])")[1][0][1])
                if subj.startswith(prefix):               # Gmail search is fuzzy: re-check exactly
                    out.add(subj[len(self.TAG):])
            return sorted(out)
        finally:
            M.logout()

    def read(self, path) -> bytes:
        M = self._imap()
        try:
            for i in self._ids(M, self.TAG + path):
                msg = email.message_from_bytes(M.fetch(i, "(BODY.PEEK[])")[1][0][1])
                if self._subject(msg.as_bytes()) == self.TAG + path:
                    for part in msg.walk():
                        if part.get_filename():
                            return part.get_payload(decode=True)
            raise FileNotFoundError(path)
        finally:
            M.logout()


def get_store(cfg):
    if cfg.get("STORAGE") == "memory":
        return MemoryStore()
    if cfg.get("GITHUB_TOKEN") and cfg.get("GITHUB_DATA_REPO"):
        return GitHubStore(cfg["GITHUB_TOKEN"], cfg["GITHUB_DATA_REPO"], cfg.get("GITHUB_DATA_BRANCH", "main"))
    if cfg.get("STORAGE") == "email" and cfg.get("SMTP_USER") and cfg.get("SMTP_PASSWORD"):
        return EmailStore(cfg["SMTP_USER"], cfg["SMTP_PASSWORD"], cfg.get("SMTP_HOST", "smtp.gmail.com"),
                          cfg.get("SMTP_PORT", 465), cfg.get("IMAP_HOST", "imap.gmail.com"))
    return None
