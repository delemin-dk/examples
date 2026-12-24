"""A minimal deleminAPI client – standard library only. MIT licence.

    from delemin import Delemin
    d = Delemin()                      # reads DELEMIN_KEY from the environment
    print(d.get("/companies/59388517"))
    print(d.get("/lookup", q="Copenhagen Atomics"))
"""
import json
import os
import urllib.parse
import urllib.request

BASE = "https://delemin.com/api/v1"


class Delemin:
    def __init__(self, key: str | None = None, base: str = BASE):
        self.key = key or os.environ["DELEMIN_KEY"]
        self.base = base.rstrip("/")

    def get(self, path: str, **params):
        url = self.base + path + ("?" + urllib.parse.urlencode(params) if params else "")
        req = urllib.request.Request(url, headers={"Authorization": f"Bearer {self.key}", "Accept": "application/json"})
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.load(r)


if __name__ == "__main__":
    d = Delemin()
    company = d.get("/companies/59388517")
    print(json.dumps(company, ensure_ascii=False, indent=2)[:2000])
