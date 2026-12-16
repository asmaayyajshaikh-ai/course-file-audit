"""Shared storage for saved data: a PRIVATE GitHub repo (via the GitHub API).
STORAGE="memory" in secrets is for testing only."""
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
