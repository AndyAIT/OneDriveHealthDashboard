"""Local dashboard: OneDrive sync health across your GDAP customer tenants.

Usage: python server.py [--port 8765] [--no-browser]

The page walks you through setup, both sign-ins and tenant discovery, then loads every
tenant. Binds to 127.0.0.1 only; tokens never leave this machine.
"""
import argparse
import json
import os
import re
import threading
import urllib.error
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

try:
    import msal  # noqa: F401
except ImportError:
    raise SystemExit("Missing dependency. Run: python -m pip install -r requirements.txt")

import list_tenants
import login
import onedrive_health

VERSION = "0.2.0"
ROOT = Path(__file__).parent
CONFIG_PATH = ROOT / ".config.json"
PAGE = (ROOT / "web" / "index.html").read_text()
GUID = re.compile(r"^[0-9a-fA-F-]{36}$")
TENANT = re.compile(r"^[A-Za-z0-9][A-Za-z0-9.-]{0,252}$")
UPN = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

login.load_env()
CLIENTS = {
    "office": (os.environ.get("M365_CLIENT_ID", login.DEFAULT_CLIENT_ID), login.SCOPES),
    "graph": (list_tenants.GRAPH_CLIENT_ID, list_tenants.SCOPES),
}
ENV_CONFIG = bool(os.environ.get("M365_HOME_TENANT") and os.environ.get("M365_LOGIN_HINT"))

PORT = 8765
_lock = threading.Lock()  # the MSAL cache file is shared; serialise token calls
_invalid = {"office": False, "graph": False}  # set when a silent refresh fails
_signin = {"state": "idle"}  # idle | pending | error
_discovery = {"state": "idle", "done": 0, "total": 0}  # idle | running | done | error
_tenants = []


def load_config():
    cfg = {}
    if CONFIG_PATH.exists():
        try:
            cfg = json.loads(CONFIG_PATH.read_text())
        except ValueError:
            pass
    return (os.environ.get("M365_HOME_TENANT") or cfg.get("homeTenant"),
            os.environ.get("M365_LOGIN_HINT") or cfg.get("loginHint"))


HOME_TENANT, HINT = load_config()


def signed_in(kind):
    if not (HOME_TENANT and HINT) or _invalid[kind]:
        return False
    app, _ = login.build_app(HOME_TENANT, CLIENTS[kind][0])
    return bool(app.get_accounts(username=HINT))


def status():
    configured = bool(HOME_TENANT and HINT)
    office, graph = signed_in("office"), signed_in("graph")
    if configured and office and graph and _discovery["state"] == "idle":
        start_discovery()
    return {
        "version": VERSION,
        "configured": configured,
        "configFromEnv": ENV_CONFIG,
        "homeTenant": HOME_TENANT,
        "loginHint": HINT,
        "office": office,
        "graph": graph,
        "signin": dict(_signin),
        "discovery": {**_discovery, "count": len(_tenants)},
    }


def start_signin(kind, method):
    if _signin["state"] == "pending":
        raise ValueError("A sign-in is already in progress")
    if not (HOME_TENANT and HINT):
        raise ValueError("Set your tenant and username first")
    _signin.clear()
    _signin.update(state="pending", kind=kind, method=method)
    threading.Thread(target=run_signin, args=(kind, method), daemon=True).start()


def run_signin(kind, method):
    client_id, scopes = CLIENTS[kind]
    try:
        app, cache = login.build_app(HOME_TENANT, client_id)

        def on_code(flow):
            _signin.update(userCode=flow["user_code"], url=flow["verification_uri"])

        result = login.sign_in(app, scopes, HINT, method, on_code)
        if "access_token" not in result:
            raise RuntimeError((result.get("error_description") or result.get("error") or "Sign-in failed").splitlines()[0])
        who = (result.get("id_token_claims") or {}).get("preferred_username")
        if who and who.lower() != HINT.lower():
            raise RuntimeError(f"Signed in as {who}, but expected {HINT}")
        with _lock:
            login.save(cache)
        _invalid[kind] = False
        _signin.clear()
        _signin["state"] = "idle"
    except Exception as e:
        _signin.update(state="error", error=str(e))


def start_discovery():
    if _discovery["state"] == "running":
        return
    _discovery.clear()
    _discovery.update(state="running", done=0, total=0)
    threading.Thread(target=run_discovery, daemon=True).start()


def run_discovery():
    global _tenants
    try:
        with _lock:
            token = list_tenants.get_token(HOME_TENANT, HINT, interactive=False)
        rows = list_tenants.find_tenants(
            token, progress=lambda done, total: _discovery.update(done=done, total=total))
        _tenants = [{"name": n, "tenantId": t, "gdapEnds": e}
                    for n, t, e, ok in sorted(rows, key=lambda r: str(r[0]).lower()) if ok]
        _discovery["state"] = "done"
    except login.NotSignedIn:
        _invalid["graph"] = True
        _discovery.update(state="idle")
    except urllib.error.HTTPError as e:
        _discovery.update(state="error", error=f"Microsoft Graph returned HTTP {e.code}")
    except Exception as e:
        _discovery.update(state="error", error=str(e))


def health(tenant_id):
    if not signed_in("office"):
        _invalid["office"] = True
        raise login.NotSignedIn("Office sign-in has expired")
    with _lock:
        token = login.get_cached_token(tenant_id, CLIENTS["office"][0], HINT, HOME_TENANT)
    if not token:
        raise RuntimeError("Could not get a token for this tenant")
    reports = onedrive_health.fetch_reports(token)
    return [{k: r.get(k) for k in (
        "deviceName", "userName", "userEmail", "osName", "osVersion", "oneDriveVersion",
        "totalErrorCount", "errorDetails", "lastUpToDateSyncTimestamp", "reportTimestamp")}
        for r in reports]


def save_config(body):
    global HOME_TENANT, HINT
    if ENV_CONFIG:
        raise ValueError("Settings come from .env; edit that file instead")
    tenant, hint = str(body.get("homeTenant", "")).strip(), str(body.get("loginHint", "")).strip()
    if not TENANT.match(tenant) or not UPN.match(hint):
        raise ValueError("Enter a tenant domain (or ID) and a user name like you@partner.com")
    CONFIG_PATH.write_text(json.dumps({"homeTenant": tenant, "loginHint": hint}))
    CONFIG_PATH.chmod(0o600)
    HOME_TENANT, HINT = tenant, hint
    reset_state()


def reset_state():
    global _tenants
    _tenants = []
    _discovery.clear()
    _discovery.update(state="idle", done=0, total=0)
    _signin.clear()
    _signin["state"] = "idle"
    _invalid.update(office=False, graph=False)


def sign_out():
    with _lock:
        login.CACHE_PATH.unlink(missing_ok=True)
    reset_state()


class Handler(BaseHTTPRequestHandler):
    def send(self, code, body, ctype="application/json"):
        data = body.encode() if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def json(self, code, obj):
        self.send(code, json.dumps(obj))

    def allowed(self, post):
        # Host check blocks DNS rebinding; Origin + JSON content type block cross-site POSTs.
        hosts = {f"127.0.0.1:{PORT}", f"localhost:{PORT}"}
        if self.headers.get("Host") not in hosts:
            return False
        if post:
            origin = self.headers.get("Origin")
            if origin not in {f"http://{h}" for h in hosts}:
                return False
            if not (self.headers.get("Content-Type") or "").startswith("application/json"):
                return False
        return True

    def handle_errors(self, fn):
        try:
            fn()
        except login.NotSignedIn as e:
            self.json(401, {"error": str(e), "signin": True})
        except ValueError as e:
            self.json(400, {"error": str(e)})
        except urllib.error.HTTPError as e:
            self.json(502, {"error": f"upstream HTTP {e.code}"})
        except Exception as e:
            self.json(500, {"error": str(e)})

    def do_GET(self):
        if not self.allowed(False):
            return self.json(403, {"error": "forbidden"})
        path, _, query = self.path.partition("?")

        def route():
            if path == "/":
                return self.send(200, PAGE, "text/html; charset=utf-8")
            if path == "/api/status":
                return self.json(200, status())
            if path == "/api/tenants":
                if _discovery["state"] != "done":
                    return self.json(409, {"error": "Tenant discovery has not finished"})
                return self.json(200, _tenants)
            if path == "/api/health":
                tid = dict(p.split("=", 1) for p in query.split("&") if "=" in p).get("tenant", "")
                if not GUID.match(tid):
                    return self.json(400, {"error": "bad tenant id"})
                return self.json(200, health(tid))
            self.json(404, {"error": "not found"})

        self.handle_errors(route)

    def do_POST(self):
        if not self.allowed(True):
            return self.json(403, {"error": "forbidden"})
        length = int(self.headers.get("Content-Length") or 0)
        if length > 4096:
            return self.json(413, {"error": "too large"})

        def route():
            try:
                body = json.loads(self.rfile.read(length) or b"{}")
            except ValueError:
                raise ValueError("Invalid JSON")
            if self.path == "/api/config":
                save_config(body)
            elif self.path == "/api/signin":
                if body.get("kind") not in CLIENTS or body.get("method") not in ("interactive", "device"):
                    raise ValueError("bad request")
                start_signin(body["kind"], body["method"])
            elif self.path == "/api/tenants/refresh":
                start_discovery()
            elif self.path == "/api/signout":
                sign_out()
            else:
                return self.json(404, {"error": "not found"})
            self.json(200, status())

        self.handle_errors(route)

    def log_message(self, fmt, *args):
        pass


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--port", type=int, default=8765)
    p.add_argument("--no-browser", action="store_true")
    a = p.parse_args()
    PORT = a.port
    url = f"http://127.0.0.1:{PORT}/"
    server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    print(f"OneDrive Health Dashboard {VERSION} on {url}  (Ctrl+C to stop)", flush=True)
    if not a.no_browser:
        threading.Timer(0.5, webbrowser.open, args=(url,)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
