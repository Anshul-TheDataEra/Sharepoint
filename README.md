# StorageIQ

Two related products in one repository. Keep them straight — they have
separate backends, separate frontends, separate data, and their numbers are
**not** interchangeable.

> **Picking this up in a new session? Read [`docs/HANDOFF.md`](docs/HANDOFF.md) first.**
> It carries the tenant details, what is and is not permitted, the measured
> results, the open bug, and several conclusions that contradict the code
> comments.

---

## The two products

### 1. StorageIQ for SharePoint — the archival product

Archives old SharePoint file versions to Azure storage, freeing SharePoint
quota without removing anything users still reach. Runs **inside** SharePoint:
the UI is a SPFx package deployed to the tenant App Catalog.

```
backend/     Azure Functions — archive, restore, preview, download
frontend/    SPFx 1.18.2 — command-bar buttons + web parts, built to .sppkg
```

This is what the customer installs and uses.

### 2. StorageIQ Reporting — the assessment dashboard

Scans a tenant read-only and reports what *could* be archived. Runs
**outside** SharePoint, as a static website. Nothing is modified.

```
dashboard/web/        3 standalone HTML pages (no build step)
dashboard/backend/    the scanners that feed them
dashboard/analysis/   scan output and gap analysis
```

This is the pre-sales / assessment tool. It produced the OSRAM numbers.

**The two do not share a backend.** The dashboard's scanner is read-only and
knows nothing about archiving; the archival API does not write dashboard data.

---

## Layout

```
StorageIQ-SharePoint/
│
├── backend/                 PRODUCT 1 — archival API (Python, Azure Functions)
│   ├── api/                 archive, restore, preview, download (17 routes)
│   ├── intelligence/        scoring and savings calculation (2 routes)
│   └── local.settings.example.json
│
├── frontend/                PRODUCT 1 — SharePoint Framework (SPFx) 1.18.2
│   ├── src/
│   │   ├── extensions/      ListView command set — 4 buttons
│   │   ├── components/      panels: ArchiveFile, Version, SiteSavings, CostIntelligence
│   │   ├── webparts/        ArchiveViewer, SiteArchive
│   │   └── columnFormatting/
│   ├── config/              SPFx build config, package-solution.json
│   ├── sharepoint/assets/   elements.xml — holds the backend URL
│   └── dist/                built .sppkg (v1.12.0.0)
│
├── dashboard/               PRODUCT 2 — reporting dashboard
│   ├── web/                 index.html, siteexplorer.html, savings.html
│   ├── backend/
│   │   ├── durable-scan/    live source of storageiq-durable-scan (pulled from Azure)
│   │   ├── vm-scanner/      storageiq_scan.py — the systemd VM worker
│   │   ├── pull_backend.sh  re-pulls live source from Azure
│   │   └── pull_backend.ps1
│   └── analysis/            edge_cases_sheet.csv, comparison_report.csv
│
├── docs/                    handoff, session notes, onboarding, deploy guide
└── tools/verification/      scripts proving API coverage against the admin centre
```

---

## PRODUCT 1 — SharePoint archival

Two Azure Function apps, both Python, both reading SharePoint through
Microsoft Graph with an app-only token.

| App | Routes | Purpose |
|---|---|---|
| `backend/api/` | 17 | archive a file or version, restore, preview, download, list, site savings |
| `backend/intelligence/` | 2 | turns raw scan numbers into savings figures |

### Running locally

```bash
cd backend/api
cp ../local.settings.example.json local.settings.json   # then fill it in
pip install -r requirements.txt
func start
```

`local.settings.json` is gitignored. Never commit it.

### Required Graph permissions (application, admin consent needed)

| Permission | Why |
|---|---|
| `Sites.Read.All` | read sites and document libraries |
| `Files.Read.All` | read files and version history |
| `Reports.Read.All` | tenant storage usage |
| `Organization.Read.All` | tenant licence information |

Archiving (as opposed to measuring) additionally needs `Sites.ReadWrite.All` /
`Files.ReadWrite.All`. Removing versions goes through SharePoint's own
interface, which Graph does not cover — that needs a SharePoint application
permission and a certificate credential, not a client secret.

### Frontend

SPFx solution `sp-version-archival`, built as a single `.sppkg` that is
uploaded to the tenant App Catalog and deployed tenant-wide
(`skipFeatureDeployment: true`).

Four command-bar buttons and two web parts:

- **View Archived Versions**, **Site Savings**, **StorageIQ**, **Archive File**
- Web parts: `ArchiveViewer`, `SiteArchive`

```bash
cd frontend
npm install
gulp bundle --ship
gulp package-solution --ship
```

Requires Node 16 or 18 — `package.json` pins the range. Newer Node fails the
SPFx build.

#### The backend URL is baked in, in six places

`frontend/sharepoint/assets/elements.xml` carries `azureFuncBase` and
`costIntelligenceUrl` as custom-action properties, and five source files hold
the same URL as a fallback:

```
src/components/ArchiveFilePanel.tsx
src/components/VersionPanel.tsx
src/components/SiteSavingsPanel.tsx
src/webparts/archiveViewer/components/ArchiveViewer.tsx
src/webparts/siteArchive/components/SiteArchive.tsx
```

Deploying to a different tenant means changing **both** places and rebuilding.
If only `elements.xml` is changed, the fallback silently points the new tenant
at the old backend.

---

## PRODUCT 2 — Reporting dashboard

Three standalone HTML pages, no build step, no framework — each file contains
its own HTML, CSS and JavaScript. Served as an Azure Static Website:

```
https://dataeraarchive2026.z9.web.core.windows.net/
```

See [`dashboard/README.md`](dashboard/README.md) for the full walkthrough.

### Its backend — two generations

| Generation | Location | Status |
|---|---|---|
| VM scanner | `dashboard/backend/vm-scanner/storageiq_scan.py` | wrote the 489 `.ndjson` files; **version pagination correct** |
| Durable Functions | `dashboard/backend/durable-scan/` | currently live; **version pagination BUGGED** |

`dashboard/backend/durable-scan/` is the source **pulled out of Azure** from
the running `storageiq-durable-scan` app (via `pull_backend.sh`, which reads
`AzureWebJobsStorage` and unzips the newest `scm-releases` blob). It is the
authoritative copy of what is deployed.

An earlier `backend/scanner/` directory held a copy 324 lines behind this one
and has been removed to stop the two drifting apart.

### Data paths

- `web/index.html` is **live** — calls
  `https://storageiq-durable-scan.azurewebsites.net/api/lastresult` and polls
  `/scanstatus`.
- `web/siteexplorer.html` is **static** — reads `sites.json` (8 MB) and, on
  drill-down, `allfiles.json` (9 MB) from the same container.

---

## Measured coverage

### POC tenant (w7wmf0cp) — 2026-12-01, the defensible figure

| Site | Admin centre | Enumerated via API | Coverage |
|---|---|---|---|
| Test Production Calamba | 159.59 GB | 159.57 GB | 100.0% |
| LEDr OEM | 137.87 GB | 137.87 GB | 100.0% |
| OSRAM OS ELS | 130.34 GB | 121.30 GB | 93.1% |
| **Total** | **427.80 GB** | **418.74 GB** | **97.9%** |

58,145 files and 89,971 versions enumerated, each with its own size. Produced
by `tools/verification/`, which is reproducible from this repo.

### OSRAM production tenant — 6,402 sites, from `dashboard/analysis/`

```
Admin Storage GB : 137,300.2   (134.08 TB)
Our Storage GB   :  86,018.5   ( 84.00 TB)
coverage         :  62.6%
```

**Do not quote 62.6% as a coverage figure.** It is a backlog list, not a
measurement: 529 of those sites were never scanned, and the shortfall
concentrates in a few huge sites (*EVIYOS 2 program* alone accounts for
1,886 GB of it). Status split is 5,239 `NEEDS_CHECK`, 627 `OK`, 529
`NOT_YET_SCANNED`, 7 `DONE_BUT_MISSING_FROM_DASHBOARD`.

The 97.9% POC figure is the one to show a manager. The two tenants are
different sizes, different scanners, and different dates.

### Why sites come up short — `dashboard/analysis/edge_cases_sheet.csv`

55 sites investigated. The dominant signature is *storage is billed but
content is unreachable*: the drive returns HTTP 200 and is empty.

| Category | Sites | Admin GB |
|---|---|---|
| recycle / deleted content | 36 | 1,357.9 |
| locked (HTTP 423) | 5 | 112.7 |
| deleted (HTTP 404) | 14 | 8.5 |

*APAC Finance Applications* is the clearest case: the admin centre bills
200,411 files, the API returns 1.

This is also the best available explanation for OSRAM OS ELS's residual 7% in
the POC table — 36 independent sites showing the same pattern. It remains
circumstantial: `/_api/site/RecycleBin` returns 401 without site collection
administrator rights, so it has never been read directly.

> One row is self-inconsistent: *CSA Product Engineering* is `LOCKED(423)` yet
> reports 101% coverage. A locked site should not be scannable. Recheck that
> row before citing it.

---

## THE BUG — version pagination

Graph returns at most 200 versions per page and signals more with
`@odata.nextLink`. `dashboard/backend/durable-scan/function_app.py`
(`_tally_versions`) reads only the first page, so any file with more than 200
versions is under-counted. **This code is live in production.**

Measured, not assumed: on Test Production Calamba it under-reported the site
by **44 GB** (115.41 GB instead of 159.57 GB). 81 of 217 files there carry
between 220 and 327 versions.

**The fix is already written** — `dashboard/backend/vm-scanner/storageiq_scan.py`
around line 182, with a comment naming the bug:

```python
# Graph caps a versions page at 200. Files with more versions carry an
# @odata.nextLink -- follow it, or the count silently stops at 200.
nxt = body.get("@odata.nextLink") if isinstance(body, dict) else None
while nxt:
    page = gget(nxt, tm)
    if not page: break
    vs.extend(page.get("value", []))
    nxt = page.get("@odata.nextLink")
```

`tools/verification/03_scan_site_paginated.py` carries the same fix in the
batched form the durable scanner needs. Port one of them into
`_tally_versions()` before trusting any scan total.

---

## Verification tools

`tools/verification/` holds the scripts used to prove the API reads what
SharePoint reports. Copy `creds.example.json` to `creds.json` and fill it in
(gitignored).

| Script | What it does |
|---|---|
| `01_verify_permissions.py` | acquires a token, prints the granted roles, exercises each permission |
| `02_site_sizes_vs_admin.py` | per-site storage via `drives.quota.used`, compared to the admin centre |
| `03_scan_site_paginated.py` | full file + version walk of one site, with version pagination |
| `04_scan_site_checkpointed.py` | same, checkpointed per library — for large sites |
