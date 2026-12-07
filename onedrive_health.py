"""List OneDrive sync health per device: errors, last sync, last report."""
import json
import os
import ssl
import sys
import urllib.request

import login

BASE = "https://clients.config.office.net/odbhealth/v1.0/synchealth/reports"


def get_token():
    token = login.get_cached_token(
        os.environ["M365_TENANT"],
        os.environ.get("M365_CLIENT_ID", "d3590ed6-52b3-4102-aeff-aad2292ab01c"),
        os.environ.get("M365_LOGIN_HINT"),
        os.environ.get("M365_HOME_TENANT"),
    )
    return token if isinstance(token, str) else token["access_token"]


def fetch(url, token):
    req = urllib.request.Request(
        url, headers={"Authorization": f"Bearer {token}", "User-Agent": "m365appsapi/0.1"}
    )
    ctx = ssl.create_default_context(cafile="/etc/ssl/cert.pem") if os.path.exists("/etc/ssl/cert.pem") else None
    return json.loads(urllib.request.urlopen(req, context=ctx).read())


def fetch_reports(token, top="50"):
    data = fetch(f"{BASE}?top={top}&orderby=UserName%20asc", token)
    return data if isinstance(data, list) else data.get("reports", data.get("value", [data]))


def main():
    top = sys.argv[1] if len(sys.argv) > 1 else "50"
    rows = fetch_reports(get_token(), top)
    print(f"{'Device':<24}{'User':<32}{'Errors':>6}  {'Last up-to-date sync':<22}{'Last report':<22}")
    for r in rows:
        print(
            f"{str(r.get('deviceName')):<24}{str(r.get('userEmail')):<32}"
            f"{r.get('totalErrorCount', 0):>6}  {str(r.get('lastUpToDateSyncTimestamp')):<22}"
            f"{str(r.get('reportTimestamp')):<22}"
        )
        for e in r.get("errorDetails") or []:
            print(f"    error: {e}")
    print(f"\n{len(rows)} device report(s)")


if __name__ == "__main__":
    for line in open(".env") if os.path.exists(".env") else []:
        if "=" in line and not line.startswith("#"):
            k, v = line.strip().split("=", 1)
            os.environ.setdefault(k, v.strip('"\''))
    main()
