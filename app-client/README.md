# StorageIQ — Client-side app (scanner + dashboard)

Deploys to the **customer's** Azure. Holds nothing secret: a read-only
SharePoint scanner (commodity Microsoft Graph calls) plus the static dashboard.
The customer's data never leaves their tenant — scan output lands in their own
storage and the dashboard reads it from there.

Async: a multi-hour scan runs in a background thread while the dashboard and
status endpoint stay responsive.

## Routes

| Method | Path | Purpose |
|---|---|---|
| GET | `/` | redirect to the dashboard |
| GET | `/siteexplorer.html` | the dashboard page |
| GET | `/sites.json` | scan output the dashboard fetches |
| GET | `/allfiles.json` | per-file drill-down data |
| POST | `/scan/start` | start a scan in the background |
| GET | `/scan/status` | `{state, sites_done, sites_total, current, error}` |
| GET | `/health` | liveness |

## Config (env vars)

```
TENANT_ID, CLIENT_ID, CLIENT_SECRET   Graph app creds (read-only perms)
SITE_URLS      comma-separated SharePoint site URLs to scan
OUT_DIR        where sites.json etc. are written (default ./out;
               mount an Azure File share / blob here in production)
THRESHOLD_MB   only version-scan files larger than this (default 10)
WORKERS        version-scan thread pool size (default 8)
```

Read-only Graph application permissions, admin-consented:
`Sites.Read.All`, `Files.Read.All`, `Reports.Read.All`, `Organization.Read.All`.

## Run locally

```bash
pip install -r requirements.txt
export SITE_URLS="https://contoso.sharepoint.com/sites/Finance"
export TENANT_ID=... CLIENT_ID=... CLIENT_SECRET=...
uvicorn main:app --reload
# open http://localhost:8000  -> dashboard
# POST http://localhost:8000/scan/start  -> runs a scan, then rollup
```

## Run with Docker

```bash
docker build -t storageiq-client .
docker run -p 8000:8000 \
  -e TENANT_ID=... -e CLIENT_ID=... -e CLIENT_SECRET=... \
  -e SITE_URLS="https://contoso.sharepoint.com/sites/Finance" \
  -v storageiq_data:/data \
  storageiq-client
```

## Deploy to the customer's Azure

Always-on is required — a long scan must not be killed by a 10-minute
Consumption Function timeout. Use **App Service for Containers** (or Container
Apps) on an always-on plan; `gunicorn --timeout 0` keeps the scan driver alive.

```bash
# push the image to the customer's ACR, then point an App Service at it
az acr build -r <customerRegistry> -t storageiq-client:latest .
# set TENANT_ID / CLIENT_ID / CLIENT_SECRET / SITE_URLS as app settings
# mount an Azure File share at /data so output persists in their tenant
```

## Pipeline

```
scan_core.scan_site()   -> per-site NDJSON in OUT_DIR   (Graph walk, paginated*)
rollup.rollup()         -> sites.json + allfiles.json   (dashboard shape)
siteexplorer.html       -> reads sites.json             (the screenshot)
```

\* `scan_core.py` follows `@odata.nextLink` on the `/versions` feed, so files
with more than 200 versions are counted correctly (the durable scanner's bug
is not present here).

## What is NOT here (by design)

The archival engine and the savings/pricing math do **not** live in this app.
They stay on our server (`app-server/`), licence-gated. This app only *reads*
and *reports*; it never archives. See the project's IP-protection notes.
