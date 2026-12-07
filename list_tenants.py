"""List customer tenants where you hold the Office Apps Administrator role via GDAP.

Uses Microsoft Graph (tenantRelationships/delegatedAdminRelationships) signed in at the
partner home tenant. A tenant qualifies when an active relationship has an access
assignment that grants the role to a security group you are a member of.

Usage: .venv/bin/python list_tenants.py [--home-tenant T] [--user UPN] [--all]
"""
import argparse
import json
import os
import ssl
import sys
import urllib.parse
import urllib.request

import msal

import login

# Microsoft Graph Command Line Tools: public client that supports this delegated scope.
GRAPH_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"
SCOPES = ["https://graph.microsoft.com/DelegatedAdminRelationship.Read.All"]
GRAPH = "https://graph.microsoft.com/v1.0"
OFFICE_APPS_ADMIN = "2b745bdf-0803-4d80-aa65-822c4493daac"
CTX = ssl.create_default_context(cafile="/etc/ssl/cert.pem") if os.path.exists("/etc/ssl/cert.pem") else None


def graph(method, path, token, body=None):
    url = path if path.startswith("http") else GRAPH + path
    data = json.dumps(body).encode() if body is not None else None
    req = urllib.request.Request(
        url, data=data, method=method,
        headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json",
                 "User-Agent": "m365appsapi/0.1"},
    )
    return json.loads(urllib.request.urlopen(req, context=CTX).read())


def pages(path, token):
    url = path
    while url:
        r = graph("GET", url, token)
        yield from r.get("value", [])
        url = r.get("@odata.nextLink")


def get_token(home_tenant, user, interactive=True):
    app, cache = login.build_app(home_tenant, GRAPH_CLIENT_ID)
    accounts = app.get_accounts(username=user) if user else app.get_accounts()
    result = app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None
    if not result or "access_token" not in result:
        if not interactive:
            raise login.NotSignedIn("Not signed in for Graph")
        flow = app.initiate_device_flow(SCOPES)
        if "user_code" not in flow:
            sys.exit(f"Device flow failed: {flow.get('error_description')}")
        print(flow["message"], flush=True)
        result = app.acquire_token_by_device_flow(flow)
    login.save(cache)
    if "access_token" not in result:
        sys.exit(f"Login failed: {result.get('error')} - {result.get('error_description')}")
    return result["access_token"]


def find_tenants(token, progress=None):
    """Rows of (customer name, tenant id, GDAP end date, has Office Apps Admin).

    `progress(done, total)` is called as each relationship is checked.
    """
    my_groups = set(graph("POST", "/me/getMemberObjects", token, {"securityEnabledOnly": True})["value"])
    flt = urllib.parse.quote("status eq 'active'")
    rels = list(pages(f"/tenantRelationships/delegatedAdminRelationships?$filter={flt}", token))
    rows = []
    for i, rel in enumerate(rels):
        if progress:
            progress(i, len(rels))
        has_role = False
        for asg in pages(f"/tenantRelationships/delegatedAdminRelationships/{rel['id']}/accessAssignments", token):
            roles = {r["roleDefinitionId"] for r in asg.get("accessDetails", {}).get("unifiedRoles", [])}
            if (asg.get("status") == "active" and OFFICE_APPS_ADMIN in roles
                    and asg.get("accessContainer", {}).get("accessContainerId") in my_groups):
                has_role = True
                break
        rows.append((rel["customer"].get("displayName"), rel["customer"]["tenantId"],
                     (rel.get("endDateTime") or "")[:10], has_role))
    if progress:
        progress(len(rels), len(rels))
    return rows


def main():
    login.load_env()
    p = argparse.ArgumentParser()
    p.add_argument("--home-tenant", default=os.environ.get("M365_HOME_TENANT"))
    p.add_argument("--user", default=os.environ.get("M365_LOGIN_HINT"))
    p.add_argument("--all", action="store_true", help="also list active tenants without the role")
    a = p.parse_args()
    if not a.home_tenant:
        sys.exit("Provide --home-tenant or M365_HOME_TENANT")

    rows = find_tenants(get_token(a.home_tenant, a.user))
    rows.sort(key=lambda r: (not r[3], str(r[0]).lower()))
    shown = [r for r in rows if r[3] or a.all]
    print(f"\n{'Customer':<40}{'Tenant ID':<38}{'GDAP ends':<12}Office Apps Admin")
    for name, tid, end, ok in shown:
        print(f"{str(name):<40}{tid:<38}{end:<12}{'yes' if ok else 'no'}")
    print(f"\n{sum(r[3] for r in rows)} of {len(rows)} active relationship(s) grant you Office Apps Administrator")


if __name__ == "__main__":
    main()
