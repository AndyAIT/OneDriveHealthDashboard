"""Sign in as a (partner) user against a target tenant and cache the token.

Usage: .venv/bin/python login.py [--tenant TENANT] [--user UPN] [--flow device|interactive]
Defaults come from M365_TENANT / M365_LOGIN_HINT / M365_CLIENT_ID in .env.
The token is cached in .token_cache.json (git-ignored); check_auth.py picks it up.
"""
import argparse
import os
import sys
from pathlib import Path

import msal

ROOT = Path(__file__).parent
CACHE_PATH = ROOT / ".token_cache.json"
# First-party client the portal uses (appid seen in a portal-issued token).
DEFAULT_CLIENT_ID = "d3590ed6-52b3-4102-aeff-aad2292ab01c"
SCOPES = ["https://config.office.net/user_impersonation"]


class NotSignedIn(RuntimeError):
    """No usable cached sign-in; the user has to sign in again."""


def sign_in(app, scopes, hint=None, method="device", on_code=None) -> dict:
    """Sign in with the system browser (`interactive`) or the device code flow."""
    if method == "interactive":
        return app.acquire_token_interactive(scopes, login_hint=hint, timeout=300)
    flow = app.initiate_device_flow(scopes)
    if "user_code" not in flow:
        return {"error": flow.get("error"), "error_description": flow.get("error_description")}
    (on_code or (lambda f: print(f["message"], flush=True)))(flow)
    return app.acquire_token_by_device_flow(flow)


def load_env() -> None:
    path = ROOT / ".env"
    if not path.exists():
        return
    for line in path.read_text().splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, _, v = line.partition("=")
            os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


def authority(tenant: str) -> str:
    return f"https://login.microsoftonline.com/{tenant}"


def build_app(
    sign_in_tenant: str, client_id: str
) -> tuple[msal.PublicClientApplication, msal.SerializableTokenCache]:
    cache = msal.SerializableTokenCache()
    if CACHE_PATH.exists():
        cache.deserialize(CACHE_PATH.read_text())
    app = msal.PublicClientApplication(
        client_id, authority=authority(sign_in_tenant), token_cache=cache
    )
    return app, cache


def save(cache: msal.SerializableTokenCache) -> None:
    if cache.has_state_changed:
        CACHE_PATH.write_text(cache.serialize())
        CACHE_PATH.chmod(0o600)


def get_cached_token(
    tenant: str, client_id: str, hint: str | None, home_tenant: str | None = None
) -> str | None:
    """Token for `tenant`, redeemed from a session signed in at `home_tenant` (GDAP)."""
    home_app, cache = build_app(home_tenant or tenant, client_id)
    accounts = home_app.get_accounts(username=hint) if hint else home_app.get_accounts()
    if not accounts:
        return None
    # An app bound to the target authority makes MSAL redeem the refresh token there;
    # passing `authority=` to a home-bound app just returns the cached home token.
    app = msal.PublicClientApplication(client_id, authority=authority(tenant), token_cache=cache)
    result = app.acquire_token_silent(SCOPES, account=accounts[0])
    if result and "access_token" not in result:
        print("Silent token acquisition failed:", result.get("error"), "-", result.get("error_description"))
        return None
    save(cache)
    return result.get("access_token") if result else None


def main() -> int:
    load_env()
    p = argparse.ArgumentParser()
    p.add_argument("--tenant", default=os.environ.get("M365_TENANT"))
    p.add_argument("--home-tenant", default=os.environ.get("M365_HOME_TENANT"),
                   help="Partner tenant to sign in at; token is then redeemed for --tenant")
    p.add_argument("--user", default=os.environ.get("M365_LOGIN_HINT"))
    p.add_argument("--client-id", default=os.environ.get("M365_CLIENT_ID", DEFAULT_CLIENT_ID))
    p.add_argument("--flow", choices=["device", "interactive"], default="device")
    a = p.parse_args()
    if not a.tenant and not a.home_tenant:
        print("Provide --home-tenant/M365_HOME_TENANT (or --tenant/M365_TENANT)")
        return 2

    app, cache = build_app(a.home_tenant or a.tenant, a.client_id)
    if a.flow == "interactive":
        result = app.acquire_token_interactive(SCOPES, login_hint=a.user)
    else:
        flow = app.initiate_device_flow(SCOPES)
        if "user_code" not in flow:
            print("Device flow failed:", flow.get("error"), flow.get("error_description"))
            return 1
        print(flow["message"])
        result = app.acquire_token_by_device_flow(flow)
    save(cache)
    if "access_token" not in result:
        print("Login failed:", result.get("error"), "-", result.get("error_description"))
        return 1
    if not a.tenant:
        print("Login OK; session cached. Set M365_TENANT to redeem for a customer tenant.")
        return 0
    print("Login OK; redeeming for target tenant...")
    if not get_cached_token(a.tenant, a.client_id, a.user, a.home_tenant):
        print("Signed in, but could not get a token for the target tenant.")
        return 1
    print("Token for target tenant cached; run check_auth.py")
    return 0


if __name__ == "__main__":
    sys.exit(main())
