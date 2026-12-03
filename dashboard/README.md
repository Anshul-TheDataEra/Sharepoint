# StorageIQ Reporting Dashboard

**Product 2 of 2.** This is the assessment tool — it scans a tenant read-only
and reports what *could* be archived. It is not the archival product; see the
repository root `README.md` for the split.

Nothing here modifies SharePoint.

---

## Layout

```
dashboard/
├── web/                  the 3 pages served as a static website
├── backend/
│   ├── durable-scan/     LIVE source, pulled from Azure — currently deployed
│   ├── vm-scanner/       the systemd VM worker that produced the ndjson set
│   ├── pull_backend.sh   re-pull live source from Azure
│   └── pull_backend.ps1
└── analysis/             scan output and gap analysis
```

---

## The frontend

Three standalone HTML pages. No build, no framework, no dependencies — each
file contains its own HTML, CSS and JavaScript. Served from the `$web`
container of a storage account:

```
https://dataeraarchive2026.z9.web.core.windows.net/
```

| File | Size | What it shows |
|---|---|---|
| `web/index.html` | 106 KB | Main dashboard — runs a scan, shows tenant-wide results |
| `web/siteexplorer.html` | 42 KB | Site-by-site table with filters and per-file drill-down |
| `web/savings.html` | 15 KB | Savings model — quota, growth, ADLS cost |

`index.html` is also the site root. `analysis/StorageIQ_SiteExplorer_live.html`
is an earlier 21 KB variant of the explorer, kept for reference.

### Two different data paths

This is the thing to understand before changing anything.

**`index.html` — live, talks to a backend:**

```js
FUNC_BASE = 'https://storageiq-durable-scan.azurewebsites.net/api'
fetch(FUNC_BASE + '/lastresult')
fetch(statusUrl)                  // polls /scanstatus while a scan runs
```

It starts a scan, polls for progress, renders whatever comes back. Nothing is
stored in the page.

**`siteexplorer.html` — static, reads pre-generated JSON:**

```js
fetch('sites.json?t=' + Date.now())            // 8.0 MB — one row per site
fetch('allfiles.json', {cache:'force-cache'})  // 9.0 MB — per-file, on drill-down
```

Both JSON files sit next to the HTML in the same container.

### How `siteexplorer.html` works

606 lines, 22 functions.

| Group | Functions |
|---|---|
| Boot / auth | `boot`, `reveal`, `authCheck` |
| Filters | `applyFilters`, `resetFilters`, `initRanges`, `syncRange` |
| Table | `renderTable`, `renderTiles`, `sortBy`, `changePage`, `draw`, `recompute` |
| Drill-down | `openDrill`, `closeDrill`, `drillFilter`, `drillPage`, `renderDrillFiles`, `loadFiles` |
| Formatting | `fmt`, `fmt1`, `impactPill` |

**Flow:** `boot()` loads `sites.json` → `recompute()` derives per-site metrics
→ `renderTiles()` fills the seven summary cards → `renderTable()` draws the
paged site list. Changing any filter re-runs `applyFilters()` → `draw()`.

Clicking a site calls `openDrill()`, which lazily `loadFiles()` — the only
thing that pulls the 9 MB `allfiles.json`, force-cached so it is fetched once
per session.

**Summary cards:** Sites in view · Total files · Storage used · Total with
versions · Version overhead · Avg version impact · Recoverable per month.

**Filters** (element ids): `f-search`, `f-files-hi`, `f-storage-hi`,
`f-ver-hi`, `f-impact-lo`, `f-quota`, `f-savings-lo`, `f-activity`.

**Savings model** lives in the same file (`sav-*` ids): licence rate,
SharePoint rate vs ADLS rate ($0.20/GB vs $0.003/GB), growth assumption,
retained-version count, and a chart.

### The login box is not security

`index.html` and `siteexplorer.html` open with a username/password overlay
(`#authgate`, `#authuser`, `#authpw`). `authCheck()` validates it **in
client-side JavaScript**, then `reveal()` unhides the page.

Anyone can read the page source, and the data files are served directly:

```
GET /siteexplorer.html   -> 200
GET /sites.json          -> 200
GET /allfiles.json       -> 200
```

No credential is involved. Treat the static website as public. The data it
serves is OSRAM production scan output. If that must not be public it has to
move behind real authentication — SAS tokens, Entra ID on a Static Web App, or
a backend that gates the fetch.

---

## The backend — two generations

For a long time this backend was thought to be lost. It is not: one generation
was recovered from a Downloads folder, the other pulled straight out of Azure.

### Generation 1 — the VM scanner (`backend/vm-scanner/`)

`storageiq_scan.py` (21 KB) is the systemd worker that produced the 489
per-site `.ndjson` files. Its own docstring describes the design:

> Enumerate files per site/drive, FILTER to files > THRESHOLD_MB, then fetch
> version history for only those (via Graph `$batch`, 20 lookups per call).
> Results are APPENDED to per-site NDJSON files. Each drive is a checkpoint:
> once done it is recorded in `state.json` and skipped on restart, so a
> crash/reboot resumes from the last finished drive.

Config is all environment variables: `TENANT_ID`, `CLIENT_ID`,
`CLIENT_SECRET`, `SITE_URLS`, `THRESHOLD_MB` (default 10), `WORKERS`
(default 8), `KEEP_VERSIONS` (default 3), `OUT_DIR`.

**This version handles version pagination correctly** — see the bug section
below. `poc_scan.py` is an earlier, simpler variant.

### Generation 2 — Durable Functions (`backend/durable-scan/`)

This is the **live deployed source** of `storageiq-durable-scan`, pulled out
of Azure rather than reconstructed:

```bash
cd dashboard/backend && ./pull_backend.sh
```

That script reads the app's `AzureWebJobsStorage` setting, finds the newest
blob in the `scm-releases` container, and unzips it. The presence of
`oryx-manifest.toml` confirms it is a genuine Azure build artifact
(Python 3.11.15).

`function_app.py` is 1,022 lines. Routes: `startscan`, `scanonesite`,
`scanstatus`, `usagemetrics`, `saveresult`, `lastresult`, `partialresult`.
Durable hub `StorageIQHub`, 12 concurrent activities, 5 concurrent
orchestrators, 10-minute function timeout with per-site checkpointing so a
scan survives restarts.

It ships with a `Dockerfile` on
`mcr.microsoft.com/azure-functions/python:4-python3.11`, so the same image
runs on Azure Functions Premium, Container Apps, or plain Docker.

> An earlier copy of this app lived at `backend/scanner/` in this repo, 324
> lines behind what was actually deployed. It has been removed — use this
> directory, and re-run `pull_backend.sh` to confirm it is still current.

---

## THE BUG — version pagination is live in production

Graph caps a versions page at 200 items and signals more with
`@odata.nextLink`. In `backend/durable-scan/function_app.py`,
`_tally_versions()` does this:

```python
vlist = body.get("value", []) if isinstance(body, dict) else []
if not vlist: continue
t["versions"] += len(vlist)
```

`@odata.nextLink` appears three times in that file — once in `graph_get_all`
and twice in folder paging. **Never in version paging.** Every file with more
than 200 versions is counted as having exactly 200, and the remaining version
bytes are invisible.

Measured, not assumed: on Test Production Calamba this under-reported the site
by **44 GB** (115.41 GB instead of 159.57 GB). 81 of 217 files there carry
between 220 and 327 versions.

Its `README.md` used to claim the opposite — a comparison table asserting this
scanner "follows every `@odata.nextLink`". True for folders, false for
versions. That row has been corrected in place.

**The fix already exists**, in generation 1,
`backend/vm-scanner/storageiq_scan.py` around line 182:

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

So the VM scanner's NDJSON output is trustworthy on this point and the durable
scanner's totals are not. Port that loop into `_tally_versions()` — or use the
batched form in `tools/verification/03_scan_site_paginated.py` — before
quoting any figure from the live scanner.

---

## Analysis output (`analysis/`)

### `edge_cases_sheet.csv` — 55 sites, why they come up short

The dominant signature is *storage is billed but content is unreachable*: the
drive returns HTTP 200 and is empty.

| Category | Sites | Admin GB |
|---|---|---|
| recycle / deleted content | 36 | 1,357.9 |
| locked (HTTP 423) | 5 | 112.7 |
| deleted (HTTP 404) | 14 | 8.5 |

*APAC Finance Applications*: admin centre bills 200,411 files, API returns 1.
*LARP Product Familly*: 61,587 files billed, 0 returned.

This is the best available explanation for the residual gap on OSRAM OS ELS in
the POC measurements — 36 independent sites with the same pattern. It stays
circumstantial: `/_api/site/RecycleBin` returns 401 without site collection
administrator rights, so the recycle bin has never actually been read.

> *CSA Product Engineering* is `LOCKED(423)` yet reports 101% coverage. A
> locked site should not be scannable at all. That row contradicts itself —
> recheck before citing it.

### `comparison_report.csv` — 6,402 sites, tenant-wide

```
Admin Storage GB : 137,300.2   (134.08 TB)
Our Storage GB   :  86,018.5   ( 84.00 TB)
coverage         :  62.6%
```

Status split: 5,239 `NEEDS_CHECK`, 627 `OK`, 529 `NOT_YET_SCANNED`, 7
`DONE_BUT_MISSING_FROM_DASHBOARD`.

**This 62.6% is a backlog list, not a coverage measurement.** 529 sites were
never scanned, and the shortfall concentrates in a few very large sites:

| Site | Admin GB | Ours | Gap |
|---|---|---|---|
| EVIYOS 2 program | 6,967.6 | 5,081.3 | 1,886.2 |
| OPS | 4,465.2 | 3,381.8 | 1,083.4 |
| Facilities Management | 1,848.4 | 982.4 | 866.0 |
| Contracts (CLM) | 952.2 | 209.4 | 742.8 |

Use the 97.9% POC figure from `tools/verification/` when a coverage number is
needed. Different tenant, different scanner, different date — do not blend the
two.

---

## The raw data (17 GB, not in this repo)

```
F:\storageiq-backup\
├── ndjson/        489 files, 17 GB   per-site output of vm-scanner
├── web/            6 files, 25 MB    the 3 pages + sites.json + allfiles.json
└── vm-leftover/    1 file,  21 MB    vm_leftover.tgz — 197 ndjson + rollups
```

`vm_leftover.tgz` holds only output — 197 `.ndjson` plus `allfiles.json`,
`urlmap.json`, `state.json`, `wurl.csv.gz`, `part_*` shards. No code; the code
is now in `backend/vm-scanner/`.

**Still missing:** the rollup step that turns 489 `.ndjson` files into
`sites.json` and `allfiles.json`. No script in this repo does that. It has to
be rewritten or recovered.

This is **OSRAM production data** (`osram.sharepoint.com`, 489 sites) — a
different, much larger tenant than the POC tenant (`w7wmf0cp`, 21 sites). Do
not mix the two sets of numbers.

---

## Relationship to the SharePoint product

Separate products that share a name and a Graph app registration.

- `frontend/` + `backend/` is the archival product, deployed into SharePoint.
- `dashboard/` is this reporting site, opened in a browser outside SharePoint.

They are linked in one direction only: the SPFx `elements.xml` carries
`costIntelligenceUrl`, pointing the "StorageIQ" command at a cost-intelligence
dashboard — currently
`https://witty-desert-0cd71220f.7.azurestaticapps.net`, a **different** host
from this one. The two were deployed separately.

`frontend/src/components/costIntelligenceHtml.ts` embeds a third copy of
dashboard-style HTML inside the SPFx bundle and hardcodes
`https://storageiq-durable-scan.azurewebsites.net/api` — the same backend
`index.html` calls.

Three dashboard URLs now exist:

| URL | Used by |
|---|---|
| `dataeraarchive2026.z9.web.core.windows.net` | this static site |
| `witty-desert-0cd71220f.7.azurestaticapps.net` | `costIntelligenceUrl` in SPFx `elements.xml` |
| `storageiq-durable-scan.azurewebsites.net/api` | `index.html` **and** `costIntelligenceHtml.ts` |

Worth consolidating before the next deployment.

---

## Deploying

The pages are static; upload them to the `$web` container:

```bash
az storage blob upload-batch \
  --account-name <account> \
  --source dashboard/web \
  --destination '$web' \
  --overwrite
```

`sites.json` and `allfiles.json` must be uploaded alongside them, or
`siteexplorer.html` loads to an empty table.

> Do not commit SAS URLs. A `.sasurl_tmp` file holding a live write-capable
> SAS (`sp=racw`) for `$web/sites.json` was found loose in a working copy. It
> has since expired, but generate SAS tokens at upload time and keep them out
> of the tree.
