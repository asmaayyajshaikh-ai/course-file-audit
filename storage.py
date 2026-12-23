"""Shared storage for saved data: a PRIVATE GitHub repo (via the GitHub API).
STORAGE="memory" in secrets is for testing only."""
VERSION = "2026-12-24-1"
import base64, json, urllib.request, urllib.error, urllib.parse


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
        """Create the file, or overwrite it if it already exists."""
        body = {"message": f"update {path}", "branch": self.branch,
                "content": base64.b64encode(data).decode()}
        try:
            body["sha"] = self._call("GET", path)["sha"]      # needed by GitHub to overwrite
        except urllib.error.HTTPError as e:
            if e.code != 404:
                raise
        self._call("PUT", path, body)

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

    def read_optional(self, path):
        """File contents, or None if it does not exist (any other error is raised)."""
        try:
            return self.read(path)
        except urllib.error.HTTPError as e:
            if e.code == 404:
                return None
            raise


def diagnose(cfg):
    """Step-by-step check of the GitHub settings; returns human-readable lines."""
    repo, tok = cfg.get("GITHUB_DATA_REPO"), cfg.get("GITHUB_TOKEN")
    branch = cfg.get("GITHUB_DATA_BRANCH", "main")
    if not tok or not repo:
        return ["❌ GITHUB_TOKEN or GITHUB_DATA_REPO is missing. In Secrets they must be written ABOVE the [users...] lines."]
    def get(url):
        req = urllib.request.Request(url, headers={"Authorization": f"Bearer {tok}", "User-Agent": "course-file-audit",
                                                   "Accept": "application/vnd.github+json"})
        with urllib.request.urlopen(req, timeout=30) as r:
            return json.loads(r.read())
    out = []
    try:
        info = get(f"https://api.github.com/repos/{repo}")
        out.append(f"✅ Repository found: {info['full_name']} ({'private' if info.get('private') else 'PUBLIC - please make it private'})")
    except urllib.error.HTTPError as e:
        why = {401: "The token is wrong, expired or was not copied fully.",
               404: f"Either the name '{repo}' is wrong (it must be username/repo-name), or the token was not given access to this repository."}
        return out + [f"❌ Cannot open the repository (HTTP {e.code}). " + why.get(e.code, "")]
    try:
        get(f"https://api.github.com/repos/{repo}/branches/{branch}")
        out.append(f"✅ Branch '{branch}' exists")
    except urllib.error.HTTPError as e:
        return out + [f"❌ Branch '{branch}' not found (HTTP {e.code}). Most likely the data repo is EMPTY: open it on GitHub, "
                      "click Add file -> Create new file, name it README.md, type any text and Commit. "
                      f"If the repo is not empty, set GITHUB_DATA_BRANCH to its branch name (default is '{info.get('default_branch')}')."]
    try:
        GitHubStore(tok, repo, branch).save("_connection_check.txt", b"ok")
        out.append("✅ Write test passed - storage is working. (You may delete _connection_check.txt from the data repo.)")
    except urllib.error.HTTPError as e:
        out.append(f"❌ Cannot write (HTTP {e.code}). Edit the token and set Repository permissions -> Contents = Read and write.")
    return out


class MemoryStore:                                  # testing only
    files = {}
    def save(self, path, data): self.files[path] = data
    def list(self, folder): return sorted(p for p in self.files if p.startswith(folder + "/"))
    def read(self, path): return self.files[path]
    def read_optional(self, path): return self.files.get(path)


def get_store(cfg):
    if cfg.get("STORAGE") == "memory":
        return MemoryStore()
    if cfg.get("GITHUB_TOKEN") and cfg.get("GITHUB_DATA_REPO"):
        return GitHubStore(cfg["GITHUB_TOKEN"], cfg["GITHUB_DATA_REPO"], cfg.get("GITHUB_DATA_BRANCH", "main"))
    return None
