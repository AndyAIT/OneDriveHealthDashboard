# OneDrive Health Dashboard

Documented references for the M365 Apps Admin Center (config.office.com) backend APIs, plus a small
Python toolkit that signs in with **GDAP delegated partner access** and shows **OneDrive sync health
across all of your customer tenants** in a local web dashboard.

The API reference and the original project come from
[skiptotheendpoint/m365appsapi](https://github.com/skiptotheendpoint/m365appsapi) (CC0). The sign-in
tooling and dashboard are additions to it.

> **Unofficial and unsupported.** These are internal, undocumented Microsoft endpoints. They can change
> or stop working at any time, and using them may not be permitted for your scenario. Test on a
> non-critical tenant, use at your own risk, and see [SECURITY.md](./SECURITY.md).

## What's in this repo

| Path | Purpose |
|---|---|
| [`APIReference/`](./APIReference) | Endpoint documentation (see the index below) |
| `login.py` | Signs in at your partner tenant (MFA) and redeems the session for a customer tenant |
| `check_auth.py` | Decodes the token, checks for the Office Apps Administrator role, calls a test endpoint |
| `list_tenants.py` | Lists customer tenants where you hold Office Apps Administrator through an active GDAP relationship |
| `onedrive_health.py` | Prints per-device OneDrive sync health (errors, last sync, last report) for one tenant |
| `server.py`, `web/` | Self-contained local dashboard: setup, sign-in, discovery and health for all qualifying tenants |

## How authentication works

The Admin Center needs a bearer token for the `https://config.office.net` resource from a user with the
**Office Apps Administrator** role. Partner users get that role in customer tenants through GDAP.

1. You sign in once, with MFA, at your **partner (home) tenant** using the public Microsoft Office
   client (`d3590ed6-52b3-4102-aeff-aad2292ab01c`), either in the browser or with a device code.
2. The refresh token is cached in `.token_cache.json`.
3. For each customer tenant, the refresh token is redeemed against that tenant's authority to get a
   tenant-scoped access token. Nothing is created or changed in customer tenants.
4. Tenant discovery uses Microsoft Graph (`tenantRelationships/delegatedAdminRelationships`) through a
   second sign-in with the Microsoft Graph Command Line Tools client. A tenant qualifies when an active
   relationship has an active access assignment that grants Office Apps Administrator to a security group
   you belong to.

Why not sign in directly to the customer tenant? Customers with Security Defaults demand MFA
registration in their own tenant, which a partner account can't satisfy. Signing in at home and
redeeming the token avoids that.

## Requirements

- Python 3.10 or newer
- A partner account with active GDAP relationships that include **Office Apps Administrator**, with
  your user in a security group assigned that role
- Permission to sign in to Microsoft Graph Command Line Tools and consent to
  `DelegatedAdminRelationship.Read.All` (once, in your own tenant)

## Quick start

```bash
git clone https://github.com/AndyAIT/OneDriveHealthDashboard.git
cd OneDriveHealthDashboard
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt     # Windows: .venv\Scripts\pip
.venv/bin/python server.py                    # Windows: .venv\Scripts\python
```

`server.py` opens http://127.0.0.1:8765/ in your browser (use `--no-browser` to skip, `--port` to change
the port). The page walks you through everything:

1. **Your account**: enter your partner user name (for example `you@partner.com`). The home tenant is
   filled in from the domain. This is saved to `.config.json` (git-ignored).
2. **Office sign-in**: device code only. Open the link shown, enter the code and approve MFA. (The Office
   client doesn't allow a browser redirect to localhost; that fails with AADSTS50011.)
3. **Graph sign-in**: **Sign in with browser**, or a device code if the browser option is blocked. Once,
   to discover your tenants.
4. **Discovery**: a progress bar runs while qualifying customer tenants are found (about a minute).

After that the dashboard loads every tenant automatically. Each device shows the OneDrive version, error
count, last up-to-date sync and last report. Devices with errors, or no up-to-date sync for 7 days, are
highlighted. Header buttons: **Refresh tenants**, **Reload data** and **Sign out** (deletes the cached
sign-ins). If a sign-in expires, the page takes you back through the sign-in steps.

### Optional: configure with `.env`

Instead of the setup form you can copy `.env.example` to `.env` and set `M365_HOME_TENANT` and
`M365_LOGIN_HINT`. Values in `.env` or the environment take precedence over `.config.json`.

## Command-line tools (optional)

The scripts still work on their own and share the same cached sign-in:

```bash
.venv/bin/python login.py                  # Office sign-in (--flow device for a device code)
.venv/bin/python check_auth.py             # confirms audience, tenant, role, calls a test endpoint
.venv/bin/python list_tenants.py           # add --all to include tenants without the role
M365_TENANT=customer.onmicrosoft.com .venv/bin/python onedrive_health.py
```

| Variable | Used by | Meaning |
|---|---|---|
| `M365_HOME_TENANT`, `M365_LOGIN_HINT` | all | Partner tenant and user |
| `M365_TENANT` | `check_auth.py`, `onedrive_health.py` | A customer tenant domain or ID |
| `M365_CLIENT_ID` | no | Override the Office client ID |
| `M365_BEARER_TOKEN` | `check_auth.py` | A raw JWT fallback |

## Troubleshooting

| Symptom | Likely cause |
|---|---|
| `AADSTS50011` redirect URI mismatch | You used the portal's own client ID. Use the default Office client. |
| `AADSTS7000218` client secret required | Same cause. |
| "Keep your account secure" / MFA registration prompt | Signing in directly to a customer tenant. Sign in at your home tenant instead. |
| Token `tid` is your home tenant | The token wasn't redeemed for the customer. Always check `tid`. |
| `403` HTML page from the gateway | The default Python User-Agent is blocked. The scripts set their own. |
| `SSL: CERTIFICATE_VERIFY_FAILED` on macOS | Run "Install Certificates.command" for your Python, or rely on the `/etc/ssl/cert.pem` fallback. |
| `401` from the API with a valid token | The tenant may not be usable through this route. Observed on some tenants; cause unconfirmed. |
| `AADSTS50011` on sign-in | Browser sign-in isn't supported for the Office client. Use the device code. |
| Tenant missing from the list | No active GDAP relationship with the role, or your user isn't in the assigned group. |

## Security

Read [SECURITY.md](./SECURITY.md) before using this. In short: `.token_cache.json` is a powerful secret,
the dashboard binds to localhost only and rejects requests with a foreign Host or Origin, and everything is read-only.

## Roadmap ideas

- A tenant argument and report output for the command-line tools
- Other Admin Center areas from the API reference (Apps Health, Device Inventory, Security Update Status)
- A wrapper exposing the same data as an MCP server

## API reference

Authentication requires the Bearer Token of a user account with the "Office Apps Administrator" Azure AD
role.

### [Tenant Flighting](./APIReference/TenantFlighting.md)
List of all service flighting options. Note: Some of these are likely to be for internal/development use.

### [Service Settings](./APIReference/ServiceSettings.md)
Available tenant features and eligibility as well as provisioning status.

### [Servicing Profiles](./APIReference/ServicingProfiles.md)
Servicing Profile-related endpoints for profiles and rules, and reporting on update rollout status, wave progress, rollbacks and issues.

### [Apps Health](./APIReference/AppsHealth.md)
M365 App health status, and reporting metrics for devices, users and individual applications.

### [OneDrive](./APIReference/OneDrive.md)
OneDrive Sync Health status, Sync Client version reports and device information including user details, KFM status and sync errors.

### [Device Inventory](./APIReference/DeviceInventory.md)
Device Inventory reporting including build, channel and add-in breakdowns.

### [Security Update Status](./APIReference/SecurityUpdateStatus.md)
Security reporting summary including feature-rich inventory data of devices that are not up to date.

## License

- The code in this repository (the Python scripts and `web/`) is released under the [MIT License](./LICENSE).
- The API reference content in `APIReference/` and the original project are dedicated to the public
  domain under [CC0 1.0](./LICENSE-CC0), from
  [skiptotheendpoint/m365appsapi](https://github.com/skiptotheendpoint/m365appsapi).

Microsoft, Microsoft 365, OneDrive and Entra are trademarks of Microsoft. This project is not affiliated
with or endorsed by Microsoft.
