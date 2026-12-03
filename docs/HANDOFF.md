# StorageIQ — Project Handoff

Everything a new session needs to continue this work. Written 2026-12-01.

Read this top to bottom before touching code. Several things here were
learned the hard way and contradict what the code comments say.

---

## 1. What the product does

SharePoint keeps every version of every file, and every version is billed
against the tenant's storage quota. On a busy library the versions dwarf the
live data — on one POC site, 675 MB of current files carry 158.91 GB of
versions.

StorageIQ copies old versions (and optionally whole files) to Azure Data Lake
storage, then removes them from SharePoint, freeing the quota. Users keep a
way back to anything archived.

Three questions the POC has to answer for the customer:

1. Does it work — do versions move without disrupting users?
2. Can data be restored on request?
3. If StorageIQ goes away, can the customer still retrieve its own files from
   its own Azure environment, with a runbook and no vendor?

---

## 2. Where everything lives

### There are TWO products in this repo

This is the single most important thing to get straight. They have separate
backends, separate frontends, separate data, and their numbers are **not**
interchangeable.

| | Product 1 — Archival | Product 2 — Reporting |
|---|---|---|
| What it does | archives old versions to Azure, frees quota | scans read-only, reports what *could* be archived |
| Runs | **inside** SharePoint (SPFx in the App Catalog) | **outside** SharePoint (static website) |
| Code | `backend/` + `frontend/` | `dashboard/` |
| Writes anything? | yes — that is the point | no, never |
| Who uses it | the customer, after purchase | us, during assessment / pre-sales |

Earlier notes treated the dashboard as "a third UI" of one product. That was
wrong and it caused real confusion — it is a separate product with its own
backend generations.

```
StorageIQ-SharePoint/
│
├── backend/                 PRODUCT 1 — archival API
│   ├── api/            ~4,900 lines, 17 HTTP routes  (was azurefunction/azurefunction)
│   ├── intelligence/     216 lines,  2 HTTP routes  (was storageiq-intelligence)
│   └── local.settings.example.json
│
├── frontend/                PRODUCT 1 — SPFx 1.18.2, ~5,800 lines TS/TSX
│
├── dashboard/               PRODUCT 2 — reporting
│   ├── web/                 3 static HTML pages, no build
│   ├── backend/
│   │   ├── durable-scan/    1,022 lines — LIVE source pulled from Azure
│   │   ├── vm-scanner/      storageiq_scan.py — the systemd VM worker
│   │   └── pull_backend.sh / .ps1
│   └── analysis/            edge_cases_sheet.csv, comparison_report.csv
│
├── docs/
└── tools/verification/ scripts that prove API coverage
```

### `dashboard/backend/durable-scan/` was removed — read this before looking for it

It held a copy of the durable scanner **324 lines behind what is actually
deployed in Azure**. It has been deleted. The authoritative copy is
`dashboard/backend/durable-scan/`, pulled out of the running app.

It also sat under `backend/`, implying it belonged to the archival product. It
does not — it is the reporting dashboard's scanner.

### Old folders

The original folders (`azurefunction/`, `storageiq-durable/`,
`storageiq-durable-client/`, `storageiq-intelligence/`, `eee/eee/`) still
exist untouched at the repo root. Nothing was deleted there.

`storageiq-durable-client/function_app.py` is **byte-identical** to
`storageiq-durable/function_app.py`. Only `local.settings.json` differs
(the client copy adds `INTELLIGENCE_API_URL` and `LICENCE_KEY`). One codebase,
settings differentiate.

### A second clone exists, and it is not redundant

`C:\Users\anshu\Downloads\Sharepoint\Sharepoint` is an older clone of the
same GitHub repo (`Anshul-TheDataEra/Sharepoint`), stopping at commit
`396e887` — two commits behind. But it carried ~66 MB of **untracked work that
existed nowhere else**, including both recovered backends. See section 2b.

---

## 2b. The recovery — what was found in the Downloads clone

For most of the previous session the dashboard's backend was believed lost. It
was not. Two generations of it were recovered on 2026-12-02 from
`C:\Users\anshu\Downloads\Sharepoint\Sharepoint`, all of it untracked by
git and one `rm -rf` away from gone.

### What was recovered, and where it now lives

| Recovered file | Now at | Why it matters |
|---|---|---|
| `azurefunction/durable-scan-live/` | `dashboard/backend/durable-scan/` | the **live deployed** scanner, 324 lines ahead of the repo copy |
| `poc/storageiq_scan.py` | `dashboard/backend/vm-scanner/` | the VM worker that wrote the 489 ndjson files — **and it has the pagination fix** |
| `poc/poc_scan.py` | `dashboard/backend/vm-scanner/` | earlier simpler variant |
| `pull_backend.sh` / `.ps1` | `dashboard/backend/` | re-pulls live source from Azure |
| `docs/edge_cases_sheet.csv` | `dashboard/analysis/` | 55 sites investigated — explains the coverage gaps |
| `docs/comparison_report.csv` | `dashboard/analysis/` | 6,402-site tenant-wide comparison |
| `poc/StorageIQ_SiteExplorer_live.html` | `dashboard/analysis/` | earlier 21 KB explorer variant |

### How the live source was obtained

`pull_backend.sh` does not guess or reconstruct. It reads the function app's
`AzureWebJobsStorage` setting, lists the `scm-releases` container, takes the
newest blob, and unzips it:

```bash
cd dashboard/backend && ./pull_backend.sh      # app=storageiq-durable-scan, rg=rg-dataera-grc-dev
```

`oryx-manifest.toml` in the output confirms it is a genuine Azure build
artifact (Python 3.11.15), not a local copy.

**Re-run this before trusting the checked-in copy** — it is a snapshot from
2026-12-02, and the live app may have moved since.

### Still missing

The **rollup step** that turns 489 `.ndjson` files into the `sites.json` and
`allfiles.json` that `siteexplorer.html` reads. Nothing in this repo does
that. `vm_leftover.tgz` contains its *output* but not its code. It has to be
rewritten or recovered from wherever the VM disk went.

### A secret was found loose

`.sasurl_tmp` in that clone held a SAS URL with `sp=racw` — read/add/create/
**write** on `$web/sites.json`. It expired `2026-10-01T20:25Z` so it is dead,
and being untracked it never reached GitHub. Do not commit SAS tokens;
generate them at upload time.

Also in that clone: `_extract_squashfs.py` has hardcoded paths
(`c:/New folder/Sharepoint/...`) that no longer exist. It will fail if run.

---

## 3. Environment and credentials

### The POC tenant

| Item | Value |
|---|---|
| Tenant | `w7wmf0cp.onmicrosoft.com` |
| Tenant ID | `485c17fd-7c36-4575-a97a-7225f4871402` |
| App registration | **StorageIQ** |
| Client ID | `d854e3b4-23e9-4ab6-b7d1-637cea4b58a9` |
| Azure subscription | `93a485ca-a69c-437b-822e-c8e0b6526574` |
| Resource group | `azure-signup-rg` |

**The client secret used during this session was rotated / is to be rotated.**
Do not expect any stored secret to work. Ask the user for a fresh one and put
it in a gitignored `creds.json` — never in a command line (shell history) and
never in chat.

### Azure CLI gotcha

The user has two Azure accounts. `az login` defaults to `DataeraGRC`
(`anshul@thedataera.com`, tenant `996f08a9-…`), which **cannot see** the POC
subscription. To work on the POC:

```bash
az login --tenant w7wmf0cp.onmicrosoft.com
az account set --subscription 93a485ca-a69c-437b-822e-c8e0b6526574
```

### Graph permissions — granted and consented

All four are **application** permissions with admin consent granted:

| Permission | Used for |
|---|---|
| `Sites.Read.All` | list sites, subsites, document libraries |
| `Files.Read.All` | file metadata, version history, sizes |
| `Reports.Read.All` | tenant storage usage report |
| `Organization.Read.All` | tenant licence info |

Verified working — `tools/verification/01_verify_permissions.py` acquires a
token and prints the `roles` claim; all four appear.

### What is NOT granted

- No write permissions. Archiving (the actual removal of versions) will need
  `Sites.ReadWrite.All` / `Files.ReadWrite.All`, plus a **SharePoint**
  application permission for version removal, which Graph does not cover.
- No site collection administrator rights. This blocks the recycle bin and
  storage metrics — see §6.
- No SharePoint Admin Centre access. The `.sppkg` is uploaded through a
  contact named **Praveen** for now.

---

## 4. Azure infrastructure, as it stands

| Resource | State |
|---|---|
| Web App `StorageIQ` | Running, Linux, **Python 3.13** |
| App Service Plan `ASP-azuresignuprg-9564` | **P0v3 Premium**, 1 worker, West US 3 |
| Always On | **enabled** |
| HTTPS only | enabled |
| Startup command | **empty — nothing will boot until this is set** |
| App settings | **completely empty** — no TENANT_ID, no secret, nothing |
| Application Insights | not configured |
| Health check | not configured |
| Storage account `storageiq123` | StorageV2, soft delete on (7 days), **East US**, Hot tier, **HNS off** |

### Storage account problems to decide on

- **HNS (hierarchical namespace) is off.** The POC prerequisites ask for ADLS
  Gen2 with HNS on. HNS **cannot be enabled after creation** — it needs a new
  storage account.
- **Region mismatch.** Web App is West US 3, storage is East US. Every blob
  read/write pays cross-region latency and egress.
- **Hot tier**, where the plan asks for Cool.

None of this blocks measurement work. It blocks the archive build.

---

## 5. The architecture decision in flight

The user decided to **move off Azure Durable Functions** onto the App Service
Web App, with FastAPI. Reasons given: 10-minute timeout, cold starts.

Worth knowing before building it:

- `host.json` has `functionTimeout: "00:10:00"` — that is a *chosen setting*,
  not a platform limit. On a dedicated plan it can be `-1`.
- Durable gives crash-resume for free. FastAPI does not. Checkpointing,
  retry, progress tracking all have to be written.
- The existing scan logic (~80%) is reusable: `graph_get`, `graph_get_all`,
  `graph_batch`, `scan_site`, `_aggregate`, `list_all_sites`.
- Keep the route names (`startscan`, `scanstatus`, `saveresult`,
  `lastresult`, `partialresult`) so the frontend does not need rebuilding.

### Deploy settings that must be set on the Web App

```
Startup command:
gunicorn -w 4 -k uvicorn.workers.UvicornWorker main:app --bind 0.0.0.0:8000 --timeout 0
```

`--timeout 0` is not optional. Default gunicorn kills a worker at 30 seconds;
a long scan dies silently without it.

```
App settings:
TENANT_ID, CLIENT_ID, CLIENT_SECRET, STORAGE_CONN_STRING
SCM_DO_BUILD_DURING_DEPLOYMENT = true     # without this, requirements.txt is never installed
```

If scale-out goes above 1 instance, job state must live in blob or Table
Storage, not process memory — requests land on any instance.

---

## 6. THE BUG — read this before trusting any scan number

### Graph paginates `/versions` at 200

`GET /drives/{id}/items/{id}/versions` returns at most 200 versions and
signals more with `@odata.nextLink`.

In `dashboard/backend/durable-scan/function_app.py`, `_tally_versions()` reads
only `body["value"]` and never looks at `@odata.nextLink`:

```python
vlist = body.get("value", []) if isinstance(body, dict) else []
if not vlist: continue
t["versions"] += len(vlist)
```

`@odata.nextLink` appears three times in that file — once in `graph_get_all`
(line 99) and twice in **folder** paging (lines 317, 348). Never in version
paging. **Every file with more than 200 versions is under-counted.**

### This is live in production

The file above is the source pulled out of the running
`storageiq-durable-scan` app. The bug is deployed, not hypothetical.

Its `README.md` actively claimed the opposite — a comparison table row reading
`| Pagination | first page only | follows every @odata.nextLink |`. True for
folders, false for versions. That row has been corrected in place and a
warning section added, because anyone reading it would have trusted the
totals.

### Measured impact

On Test Production Calamba:

| | Buggy | Fixed |
|---|---|---|
| Versions counted | 19,861 | **26,794** |
| Site total | 115.41 GB | **159.57 GB** |
| Coverage vs admin centre | 72.3% | **100.0%** |

A 44 GB error on one site. 81 of its 217 files carry 220–327 versions.

### The fix was already written, months before I "found" the bug

`dashboard/backend/vm-scanner/storageiq_scan.py`, around line 182, already
handles this correctly — with a comment naming the exact failure:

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

So this was solved once and the fix never reached the durable scanner.
**Port that loop — do not reinvent it.**

Two correct implementations now exist in the repo:

| Where | Form |
|---|---|
| `dashboard/backend/vm-scanner/storageiq_scan.py:182` | per-file, inside a `$batch` result loop — closest to what the durable scanner needs |
| `tools/verification/03_scan_site_paginated.py` | batched: collect `nextLink` files during tally, re-fetch with full paging afterwards |

### Consequence for existing data

The VM scanner's 489 `.ndjson` files are **trustworthy on this point**. Any
total produced by the durable scanner — including whatever `index.html` shows
from `/lastresult` — is **a floor, not a measurement**.

### A wrong explanation that was given and withdrawn

Before finding the bug, the 44 GB gap was explained as "SharePoint trimmed old
versions past the 200 limit; they still bill but no API exposes them," and
three pieces of supporting evidence were offered. **All of it was wrong.** The
evidence (81 files sitting at exactly 200, arithmetic that fit, LEDr OEM
matching at 100%) were symptoms of the bug itself. If this explanation
resurfaces anywhere, it is incorrect.

---

## 7. Two ways to read site size — do not mix them

### `drives.quota.used` — matches the admin centre exactly

```
GET /v1.0/sites/{site-id}/drives?$select=id,name,quota
```

`quota.used` is reported at **site collection level** and is **repeated
identically on every drive in the site**. Take it once. Do **not** sum across
drives — summing multiplied LEDr OEM by 4× and OSRAM by 2× in an early run.

Subsites report `quota.used` as 0. The parent carries the whole collection's
figure.

This matched the SharePoint admin centre to the cent on all three sites. But
it is only a counter — nothing can be archived from it.

### File walk — what can actually be acted on

Walk `/drives/{id}/items/{id}/children` recursively, then fetch
`/versions` per file. Slower, but gives per-file, per-version detail, which is
what archiving needs.

Use the counter to state site size. Use the walk to state what is archivable.
Never present a number from one as if it came from the other.

---

## 8. Measured results (2026-12-01)

### The three POC sites

| Site | URL | Admin centre | Enumerated | Coverage |
|---|---|---|---|---|
| Test Production Calamba | `/sites/TestProductionCalamba` | 159.59 GB | **159.57 GB** | **100.0%** |
| LEDr OEM | `/sites/LEDrOEM` | 137.87 GB | **137.87 GB** | **100.0%** |
| OSRAM OS ELS | `/sites/10001869` | 130.34 GB | **121.30 GB** | **93.1%** |
| **Total** | | **427.80 GB** | **418.74 GB** | **97.9%** |

58,145 files and 89,971 versions enumerated, each with its own size.

There is also a **Communication site** at the tenant root — 0 bytes, empty.

### Per-site character — they are completely different workloads

**Test Production Calamba** — 217 files, 26,794 versions, 674.61 MB live data,
158.91 GB versions. Average 123 versions per file. The archival showcase:
99.6% of the site is old versions. Library version limit is 200; the busiest
files have been trimmed and show numbering gaps (1.0 → 4.0 → 17.0 → 38.0).

**LEDr OEM** — 426 files, 457 versions, 125.46 GB live, 12.41 GB versions.
Average 1.07 versions per file; files average ~300 MB. Needs *file*-level
archiving, not version-level. Zero files needed pagination, which is why this
site matched 100% even with the bug present — it was the control case that
eventually proved the bug was ours, not SharePoint's.

**OSRAM OS ELS** — 57,503 files across **9 sites** (parent + 8 subsites),
62,721 versions, 91.80 GB live, 29.50 GB versions. Average 1.09 versions per
file. Biggest libraries, all under `IR Internal`: Product development (35,088
files), Sharing IR internal documents (12,066), Product Line Emitter (6,889),
Product Line Laser (3,871).

### OSRAM's remaining 7% — investigated, not explained

Ruled out, each by direct test:

| Theory | Result |
|---|---|
| Version pagination | `paged=0` — no file there exceeds 200 versions |
| A drive was missed | all 28 drives walked |
| Non-library lists holding attachments | none have items |
| A subsite was missed | 9 sites found recursively, all scanned |
| Files missed by the walk | **exact match** — Product Line Laser: 4,506 list items = 3,871 files + 635 folders, walk found 3,871, difference 0 |

Most likely the recycle bin, which cannot be read (see below). State it as
unexplained rather than inventing a cause — that mistake was already made once.

### Scan runs are not perfectly reproducible

Two OSRAM runs returned 58,410 and 57,503 files. Roughly 1.5% drift, probably
a page dropped under throttling. Worth hardening before quoting exact counts.

---

## 9. What cannot be read, and why

### Recycle bin — blocked

`/_api/site/RecycleBin` returns **401** with `Sites.Read.All`. Needs
`Sites.FullControl.All` or site collection administrator.

In the SharePoint UI the user only gets `RecycleBin.aspx?view=5` ("your
items"). `view=3` (all items) and `view=14` (second stage) **redirect back to
view=5** — also site collection admin only. Both bins appeared empty under
view=5, which proves nothing about the whole bin.

### Storage metrics — blocked

CSOM `Folder.StorageMetrics` (`TotalSize`, `TotalFileStreamSize`,
`TotalFileCount`) throws **"Access denied"**. Also site collection admin.

This is the per-library breakdown including versions, in one call. It would be
far faster than walking files, and would resolve OSRAM's gap.

### The PnP PowerShell route — tested, partially works

The customer's team mentioned a shell script that is fast and does not hit
throttling. That is almost certainly PnP PowerShell on CSOM — a different
protocol with a separate throttling budget, and `Get-PnPFolderStorageMetric`
returns a whole folder's size including versions in one call.

What was tried:

- `PnP.PowerShell 1.12.0` installed (the 3.x line needs PowerShell 7; this
  machine has 5.1 only). **Note: 1.12.0 has no `Get-PnPFolderStorageMetric`.**
- PnP's default multi-tenant app ID fails with **AADSTS700016** — not
  registered in this tenant.
- Fixed by connecting with the project's own app:
  `Connect-PnPOnline -Interactive -ClientId d854e3b4-… -Tenant 485c17fd-…`
  This required, on the app registration:
  - Authentication → **Mobile and desktop applications** platform
  - redirect `https://login.microsoftonline.com/common/oauth2/nativeclient`
  - redirect **`http://localhost`** (PnP opens a random port; without this,
    AADSTS50011)
  - **Allow public client flows = Yes**
  All four are now configured.
- Login then succeeded on all three sites — but **StorageMetrics and
  RecycleBin both returned Access denied**, because the limit is the site
  collection admin role, not the auth method.

**Conclusion: CSOM does not help without the role.** Note also that app-only
CSOM needs a **certificate** — Microsoft blocks client secrets for SharePoint
app-only auth. That is why the prerequisites document asks for a Key Vault
certificate (P4).

If the customer's team is running `-Interactive` as an admin, their speed
advantage comes from the role, not the tool.

### Tenant reports are anonymised

`getSharePointSiteUsageDetail` returns rows with **Site Name, Site URL, and
Site Id all blank** — the tenant has "Conceal user, group and site names in
reports" switched on. Per-site attribution from reports is impossible. The
totals are still usable (tenant: 297.48 GB of 1.24 TB at the time of reading,
later 427.82 GB).

---

## 10. Frontend — SPFx

Solution `sp-version-archival`, version **1.12.0.0**, built package at
`frontend/dist/sp-version-archival.sppkg` (355 KB, built 2026-10-22).

**The built package is current** — no source file under `src/` or `config/`
is newer than the `.sppkg`. It can be uploaded as is.

### What ships

Four command-bar buttons (ListView command set, id
`2239869f-d048-4fa6-8872-f30efa9e65ce`):

| Command | Title |
|---|---|
| COMMAND_1 | View Archived Versions |
| COMMAND_2 | Site Savings |
| COMMAND_3 | StorageIQ |
| COMMAND_4 | Archive File |

Two web parts: `ArchiveViewer`, `SiteArchive`.

Registered on list templates 101 (document library) and 100 (generic list).

### Deployment

Upload to the **tenant App Catalog** → Replace It → Deploy.
`skipFeatureDeployment: true`, so one deploy covers every site; no per-site
install. Allow 5–15 minutes for CDN propagation, then hard-refresh.

App Catalog is visible in this tenant at `/sites/appcatalog`.

### The backend URL is baked into SIX places

`sharepoint/assets/elements.xml` carries it as custom-action properties:

```
azureFuncBase       = https://spversionarchival-e3fdgyhmaqafetb2.canadacentral-01.azurewebsites.net/api
costIntelligenceUrl = https://witty-desert-0cd71220f.7.azurestaticapps.net
```

And five source files repeat it as a fallback:

```
src/components/ArchiveFilePanel.tsx:81
src/components/VersionPanel.tsx:44
src/components/SiteSavingsPanel.tsx:57
src/webparts/archiveViewer/components/ArchiveViewer.tsx:55
src/webparts/siteArchive/components/SiteArchive.tsx:97
```

Each reads `window.__AZURE_FUNC_BASE__ || '<hardcoded>'`.

**Changing only `elements.xml` is the trap.** If the custom action properties
fail to load for any reason, the code silently falls back to the hardcoded
URL — which, in a customer tenant, would send their data to the wrong backend.
Change both, every time. Worth centralising into one config module.

`src/components/costIntelligenceHtml.ts:1835` has a *third* URL,
`https://storageiq-durable-scan.azurewebsites.net/api`, used by the dashboard
HTML rather than the SPFx code. Its deployment status is unconfirmed.

### Building

Needs **Node 16 or 18**. The machine has Node 24; the session notes mention a
"Node 18 spoof wrapper" used for past builds. A plain `gulp bundle` on Node 24
will fail.

```bash
cd frontend
npm install
gulp bundle --ship
gulp package-solution --ship
```

### Backend endpoint the package calls

`https://spversionarchival-e3fdgyhmaqafetb2.canadacentral-01.azurewebsites.net/api`
— confirmed live (`/api/usagemetrics` returns 200). Note `/api/lastresult`
returns 404 there because that route belongs to the *scanner* app, not the
API app.

---

## 10b. The dashboard — now Product 2, with its backend recovered

**This section was substantially wrong in the previous version and has been
rewritten.** It described the dashboard as "a third UI, with no backend in this
repo". Both halves of that are now false: it is a separate *product*, and both
generations of its backend have been recovered. See section 2b for the
recovery and `dashboard/README.md` for the full walkthrough.

What still holds from before:

### Two data paths

- `web/index.html` is **live**: `FUNC_BASE =
  https://storageiq-durable-scan.azurewebsites.net/api`, calls `/lastresult`
  and polls `/scanstatus`.
- `web/siteexplorer.html` is **static**: reads `sites.json` (8 MB) and, on
  drill-down, `allfiles.json` (9 MB) from the same container.

### The login box is not security

Both pages open with a username/password overlay (`#authgate`), validated in
**client-side JavaScript**. The HTML and both JSON files are served directly
over HTTP with no credential — verified, all return 200. The data is OSRAM
production scan output. If it is not meant to be public, this needs real auth
(SAS, Entra on a Static Web App, or a gating backend).

### The raw data (17 GB, deliberately not copied in)

```
F:\storageiq-backup\
├── ndjson/        489 files, 17 GB   per-site output of vm-scanner
├── web/            6 files, 25 MB    the 3 pages + sites.json + allfiles.json
└── vm-leftover/    1 file,  21 MB    vm_leftover.tgz
```

This is **OSRAM production data** (`osram.sharepoint.com`, 489 sites) — a
different, much larger tenant than the POC tenant (`w7wmf0cp`, 21 sites) that
section 8's measurements come from. Do not mix the two sets of numbers.

### Three dashboard URLs now exist

| URL | Used by |
|---|---|
| `dataeraarchive2026.z9.web.core.windows.net` | this static site |
| `witty-desert-0cd71220f.7.azurestaticapps.net` | `costIntelligenceUrl` in the SPFx `elements.xml` |
| `storageiq-durable-scan.azurewebsites.net/api` | backend for `index.html` **and** hardcoded at `costIntelligenceHtml.ts:1835` |

Worth consolidating before the next deployment.

### 10c. The gap analysis that was sitting in Downloads

`dashboard/analysis/edge_cases_sheet.csv` — 55 sites, investigated before this
session started. The dominant signature is *storage billed, content
unreachable*: drive returns HTTP 200 and is empty.

| Category | Sites | Admin GB |
|---|---|---|
| recycle / deleted content | 36 | 1,357.9 |
| locked (HTTP 423) | 5 | 112.7 |
| deleted (HTTP 404) | 14 | 8.5 |

*APAC Finance Applications*: admin centre bills 200,411 files, API returns 1.
*LARP Product Familly*: 61,587 billed, 0 returned.

**This bears directly on section 9 and on OSRAM OS ELS's residual 7%.** 36
independent sites show the same pattern, which is far stronger support for the
recycle-bin theory than anything produced during this session. It is still
circumstantial — `/_api/site/RecycleBin` returns 401 without site collection
administrator rights, so it has never been read directly.

> One row contradicts itself: *CSA Product Engineering* is `LOCKED(423)` yet
> reports 101% coverage. A locked site should not be scannable at all.
> Recheck that row before citing it.

`dashboard/analysis/comparison_report.csv` — 6,402 sites, tenant-wide:

```
Admin Storage GB : 137,300.2   (134.08 TB)
Our Storage GB   :  86,018.5   ( 84.00 TB)
coverage         :  62.6%
```

Status split: 5,239 `NEEDS_CHECK`, 627 `OK`, 529 `NOT_YET_SCANNED`, 7
`DONE_BUT_MISSING_FROM_DASHBOARD`.

**Do not present 62.6% as a coverage figure.** It is a backlog list: 529 sites
were never scanned, and the shortfall concentrates in a few huge sites
(*EVIYOS 2 program* alone is 1,886 GB of it; then OPS 1,083 GB, Facilities
Management 866 GB, Contracts (CLM) 743 GB). Section 8's 97.9% is the
defensible number — different tenant, different scanner, different date.

---

## 11. Open items from the previous session

> **Resolved 2026-12-02:** the dashboard backend is no longer missing. Both
> generations were recovered from the Downloads clone — see section 2b.
> The *rollup* step that builds `sites.json` / `allfiles.json` is still
> missing, and the pagination bug is still live.

From `docs/archival-session-notes.md`, still outstanding:

- `src/columnFormatting/archiveStatus.json` has never been applied to the
  `ArchiveStatus` column (Column settings → Format this column → Advanced).
- **`PREVIEW_` cleanup does not work.** Two orphans were left in the library:
  `PREVIEW_511dd3a9-…_TestReport.xlsx.xlsx.url` and
  `PREVIEW_5c859ffe-…_Its so lomnely.docx`. The viewer's fire-on-modal-close
  call to `cleanuppreview` either never fires or fails silently. A page
  navigation would skip the handler entirely.
- Version archival is unit-tested but **never run against live data**. Needs:
  one blob per version under `blobs/<id>/versions/`, sidecar hashes each,
  `versionsArchived` matches SharePoint's count. Also test a library with
  versioning disabled (should report 0 and still archive cleanly).
- Preview has not been exercised on a PDF or image.
- No UI path to download a *specific* version — the sidecar records each
  version's `blobPath` but `downloadarchive` only knows the current one.

---

## 12. Known debt

### Highest priority

- **The pagination bug is unfixed in `dashboard/backend/durable-scan/`, and
  that code is LIVE.** The fix already exists at
  `dashboard/backend/vm-scanner/storageiq_scan.py:182` — port it, do not
  rewrite it. See section 6.
- **The rollup step is missing.** Nothing in this repo turns the 489
  `.ndjson` files into the `sites.json` / `allfiles.json` that
  `siteexplorer.html` reads. Only its output survived. Rewrite or recover.
- **The dashboard is effectively public.** `#authgate` is client-side only;
  OSRAM production scan data returns HTTP 200 to anyone. See section 10b.

### Structural

- **Backends duplicate** `graph_get`, `graph_get_all`, `graph_batch`,
  `_get_token` across `backend/api/`, `backend/intelligence/` and
  `dashboard/backend/durable-scan/`. A `backend/shared/` was created for this
  and removed as empty — the duplication is still there.
- **Three dashboard URLs** across the project (see the table in section 10b).
  Consolidate before the next deployment.
- **The checked-in live source is a snapshot.**
  `dashboard/backend/durable-scan/` was pulled from Azure on 2026-12-02. Re-run
  `dashboard/backend/pull_backend.sh` before trusting it; the deployed app may
  have moved. This is exactly how `backend/scanner/` fell 324 lines behind.
- **Scan counts drift ~1.5% between runs** under throttling.
- **4,300+ lines uncommitted** in the original tree across 15 files, plus
  untracked directories (`src/webparts/`, `ArchiveFilePanel.tsx`,
  `client-dashboard-aays/`). Branch: `storageiq-durable-scanner`.
- `local.settings.json` files in the **old** tree contain live credentials.
  They were not copied into `StorageIQ-SharePoint/`, but check `.gitignore`
  coverage before committing the old tree anywhere.

---

## 13. Working notes

- **Throttling is per tenant + resource, not per app.** Creating extra app
  registrations will not buy headroom. What works: `$batch` (20 requests per
  call), honouring `Retry-After`, 4–6 threads rather than 20.
- **Scan time tracks file count, not version count.** Calamba's 26,794
  versions took 62 seconds across 217 files; OSRAM's 57,503 files took 90
  minutes. Parallelise per file.
- **Large libraries kill naive scripts.** A plain threaded walk died silently
  on the 12,066-file library — memory and connection pool exhaustion. The
  working pattern: stream files in pages of 500, flush each page, checkpoint
  per library, 4 threads, sized connection pool.
- **Checkpoint everything.** Several runs were lost to session ends.
  `04_scan_site_checkpointed.py` resumes from `osram_fixed_ckpt.json`.
- Secrets go in a gitignored `creds.json` read by the script — not into
  command lines.

---

## 14. Prerequisites still owed by the customer

From `StorageIQ_POC_Prerequisites.pdf` (22 items, P1–P22). Status as of this
session — in the POC tenant most of the Entra work is **done**, but the
customer-side items are not:

**Done:** app registration, four Graph permissions, admin consent, public
client flows and redirect URIs.

**Outstanding and blocking:**
- Site collection administrator on the three POC sites (would unblock recycle
  bin and storage metrics, and explain OSRAM's 7%)
- SharePoint Admin Centre / App Catalog access, or a named person to upload
  the `.sppkg` (currently: Praveen)
- Write permissions for the actual archive step
- Certificate credential in Key Vault — required for SharePoint app-only
  (CSOM); client secrets do not work there
- Confirmation of Conditional Access / IP restrictions on apps
- Confirmation that POC sites carry no retention policy or legal hold —
  versions under hold cannot be removed by any tool, which would mean the POC
  shows no saving at all

Note: no Preservation Hold Library was found on any of the three sites, which
is weak evidence that no retention policy is active. Not a substitute for
written confirmation.

---

## 15. Audience note

The user is building this for a customer POC and reports to a manager. When
producing numbers for either audience:

- Say which method produced a number (counter vs enumeration).
- Do not merge the two into one figure.
- If something is unexplained, say it is unexplained. An invented explanation
  was already given once in this project and had to be withdrawn — do not
  repeat that.
