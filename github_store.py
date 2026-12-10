"""Tiny GitHub REST helper (no extra dependency except requests)."""
from __future__ import annotations

import base64
import requests

API = "https://api.github.com"


class GitHubRepo:
    def __init__(self, token: str, repo: str, branch: str = "main"):
        self.repo, self.branch = repo, branch
        self.h = {"Authorization": f"Bearer {token}", "X-GitHub-Api-Version": "2022-11-28"}

    def _url(self, path):
        return f"{API}/repos/{self.repo}/contents/{path}"

    def get(self, path: str) -> bytes:
        r = requests.get(self._url(path), headers={**self.h, "Accept": "application/vnd.github.raw+json"},
                         params={"ref": self.branch}, timeout=60)
        r.raise_for_status()
        return r.content

    def sha(self, path: str) -> str | None:
        r = requests.get(self._url(path), headers=self.h, params={"ref": self.branch}, timeout=60)
        return r.json().get("sha") if r.status_code == 200 else None

    def put(self, path: str, content: bytes, message: str):
        body = {"message": message, "branch": self.branch,
                "content": base64.b64encode(content).decode()}
        sha = self.sha(path)
        if sha:
            body["sha"] = sha
        r = requests.put(self._url(path), headers=self.h, json=body, timeout=120)
        r.raise_for_status()
        return r.json()
