"""Validate the M365_BEARER_TOKEN in .env and test it against config.office.net.

Never prints the token itself. Standard library only.
"""
import base64
import json
import os
import ssl
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

OFFICE_APPS_ADMIN_ROLE_ID = "2b745bdf-0803-4d80-aa65-822c4493daac"
TEST_URL = "https://clients.config.office.net/appConfig/v1.0/userflights"


def load_env(path: Path) -> None:
    if not path.exists():
        return
    for line in path.read_text().splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


def get_token() -> str:
    # Prefer a token cached by login.py when a tenant is configured.
    tenant = os.environ.get("M365_TENANT")
    if tenant:
        try:
            import login

            cached = login.get_cached_token(
                tenant,
                os.environ.get("M365_CLIENT_ID", login.DEFAULT_CLIENT_ID),
                os.environ.get("M365_LOGIN_HINT"),
                os.environ.get("M365_HOME_TENANT"),
            )
            if cached:
                return cached
        except ImportError:
            pass
    token = os.environ.get("M365_BEARER_TOKEN", "").strip()
    if token.lower().startswith("bearer "):
        token = token[7:].strip()
    return token


def decode_claims(token: str) -> dict:
    parts = token.split(".")
    if len(parts) != 3:
        raise ValueError("Token is not a JWT (expected 3 dot-separated parts)")
    payload = parts[1] + "=" * (-len(parts[1]) % 4)
    return json.loads(base64.urlsafe_b64decode(payload))


def report_claims(claims: dict) -> None:
    exp = claims.get("exp")
    remaining = int(exp - time.time()) if exp else None
    wids = claims.get("wids", [])
    print("Token claims:")
    for name in ("aud", "iss", "tid", "appid", "upn", "scp"):
        if name in claims:
            print(f"  {name}: {claims[name]}")
    if remaining is not None:
        status = f"{remaining // 60} min remaining" if remaining > 0 else "EXPIRED"
        print(f"  exp: {exp} ({status})")
    print(f"  Office Apps Administrator role (wids): {OFFICE_APPS_ADMIN_ROLE_ID in wids}")
    if not wids:
        print("  note: no wids claim present; role cannot be confirmed from the token")


def call(url: str, token: str) -> int:
    req = urllib.request.Request(
        url,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/json",
            # The gateway returns 403 for the default Python-urllib User-Agent.
            "User-Agent": "m365appsapi/0.1",
        },
    )
    # python.org builds on macOS ship without a CA bundle; fall back to the system one.
    ctx = ssl.create_default_context()
    if not ctx.get_ca_certs() and Path("/etc/ssl/cert.pem").exists():
        ctx = ssl.create_default_context(cafile="/etc/ssl/cert.pem")
    try:
        with urllib.request.urlopen(req, timeout=30, context=ctx) as resp:
            body = resp.read()
            print(f"GET {url}\n  -> {resp.status}, {len(body)} bytes")
            return resp.status
    except urllib.error.HTTPError as e:
        print(f"GET {url}\n  -> {e.code} {e.reason}")
        print(f"  www-authenticate: {e.headers.get('WWW-Authenticate')}")
        print(f"  body: {e.read()[:300].decode(errors='replace')}")
        return e.code


def main() -> int:
    load_env(Path(__file__).parent / ".env")
    token = get_token()
    if not token:
        print("M365_BEARER_TOKEN is not set (.env or environment)")
        return 2
    try:
        claims = decode_claims(token)
    except Exception as e:
        print(f"Could not decode token: {e}")
        return 2
    report_claims(claims)
    return 0 if call(TEST_URL, token) == 200 else 1


if __name__ == "__main__":
    sys.exit(main())
