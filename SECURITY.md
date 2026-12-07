# Security

## Handling credentials

This tool signs in as you and caches tokens locally. Treat these files as secrets:

| File | Contains |
|---|---|
| `.token_cache.json` | Refresh tokens that can mint access tokens for every tenant you can reach. Most sensitive. |
| `.env` | Your configuration and, optionally, a raw bearer token. |
| `.tenant_association.key` | A tenant association key, if you fetch one. |

All of them are git-ignored. Do not commit, share, zip or paste them. If one is exposed, sign out of
the account (revoke sessions in Entra) and delete the file.

The dashboard binds to `127.0.0.1` only and has no authentication of its own. Do not expose it on a
network, and do not share screenshots that show customer names or user email addresses.

## Scope and permissions

- Everything is read-only (HTTP GET, plus a Graph POST used only to read your group memberships).
- Nothing is created or modified in customer tenants. Sign-ins appear in their logs as delegated
  partner activity.
- Sign-in creates enterprise applications ("Microsoft Office", "Microsoft Graph Command Line Tools")
  in your own tenant on first use. These are Microsoft's apps, and you can remove them.

## Reporting a vulnerability

Open a private security advisory on the GitHub repository, or contact the maintainer directly. Please
do not post tokens or tenant data in public issues.
