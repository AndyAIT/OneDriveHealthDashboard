"""Local dashboard: OneDrive sync health across your GDAP customer tenants.

Usage: .venv/bin/python server.py [--port 8765]
Run login.py once (any tenant) and list_tenants.py once first so cached sign-ins exist.
Binds to 127.0.0.1 only; tokens never leave this machine.
"""
import argparse
import json
import os
import re
import threading
import urllib.error
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import list_tenants
import login
import onedrive_health

login.load_env()
HOME_TENANT = os.environ.get("M365_HOME_TENANT")
HINT = os.environ.get("M365_LOGIN_HINT")
CLIENT_ID = os.environ.get("M365_CLIENT_ID", login.DEFAULT_CLIENT_ID)
PAGE = (Path(__file__).parent / "web" / "index.html").read_text()
GUID = re.compile(r"^[0-9a-fA-F-]{36}$")

_lock = threading.Lock()  # MSAL cache file is shared; serialise token calls
_tenants = None


def tenants(refresh=False):
    global _tenants
    with _lock:
        if _tenants is None or refresh:
            token = list_tenants.get_token(HOME_TENANT, HINT, interactive=False)
            rows = list_tenants.find_tenants(token)
            _tenants = [{"name": n, "tenantId": t, "gdapEnds": e}
                        for n, t, e, ok in sorted(rows, key=lambda r: str(r[0]).lower()) if ok]
        return _tenants


def health(tenant_id):
    with _lock:
        token = login.get_cached_token(tenant_id, CLIENT_ID, HINT, HOME_TENANT)
    if not token:
        raise RuntimeError("Could not get a token for this tenant")
    reports = onedrive_health.fetch_reports(token)
    return [{k: r.get(k) for k in (
        "deviceName", "userName", "userEmail", "osName", "osVersion", "oneDriveVersion",
        "totalErrorCount", "errorDetails", "lastUpToDateSyncTimestamp", "reportTimestamp")}
        for r in reports]


class Handler(BaseHTTPRequestHandler):
    def send(self, code, body, ctype="application/json"):
        data = body.encode() if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        url = urlparse(self.path)
        try:
            if url.path == "/":
                return self.send(200, PAGE, "text/html; charset=utf-8")
            if url.path == "/api/tenants":
                refresh = parse_qs(url.query).get("refresh") == ["1"]
                return self.send(200, json.dumps(tenants(refresh)))
            if url.path == "/api/health":
                tid = parse_qs(url.query).get("tenant", [""])[0]
                if not GUID.match(tid):
                    return self.send(400, json.dumps({"error": "bad tenant id"}))
                return self.send(200, json.dumps(health(tid)))
            self.send(404, json.dumps({"error": "not found"}))
        except urllib.error.HTTPError as e:
            self.send(502, json.dumps({"error": f"upstream HTTP {e.code}"}))
        except Exception as e:
            self.send(500, json.dumps({"error": str(e)}))

    def log_message(self, fmt, *args):
        pass


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--port", type=int, default=8765)
    a = p.parse_args()
    if not HOME_TENANT:
        raise SystemExit("Set M365_HOME_TENANT in .env")
    print(f"Serving on http://127.0.0.1:{a.port}", flush=True)
    ThreadingHTTPServer(("127.0.0.1", a.port), Handler).serve_forever()
