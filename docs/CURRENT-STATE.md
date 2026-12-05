# StorageIQ — Current State (2026-12-05)

Latest state. Supersedes HANDOFF.md where they differ (HANDOFF.md is the
2026-12-01 baseline; read it for deep background on the archival engine design,
the Graph pagination story, and the three-site measurements).

---

## What exists and is LIVE

Two deployed apps + one SharePoint package:

| Thing | Where | URL / path |
|---|---|---|
| **Client app** (scanner + dashboard + archival) | POC Azure, B1 always-on | `https://storageiq-client.azurewebsites.net` |
| **Server app** (intelligence / savings math, IP) | DataeraGRC Azure, B1 | `https://storageiq-intel-in.azurewebsites.net` |
| **.sppkg** (SPFx, rebuilt with new URLs) | local, ready to upload | `frontend/dist/sp-version-archival.sppkg` (356 KB) |

### Client app = one FastAPI, async, holds everything
`app-client/` — `main.py` (routes), `scanner/` (scan_core, rollup, adls, archive, endpoints).
Built as a Docker container, deployed via `deploy.ps1`, image in ACR `dataeragrc`.

Routes:
- Scan: `POST /scan/start` (body `{sites:[...]}` = individual scan; none = whole), `GET /scan/status`
- Dashboard data: `GET /sites.json`, `/allfiles.json`, `/tree.json`, `/siteexplorer.html`
- Archival: `POST /archive/dryrun`, `/archive/file`, `/api/archivesite`, `GET /api/listsites`, `POST /api/scansite`, `GET /api/getarchive`, `POST /api/restorefile`, `GET /api/permissions?drive_id=&item_id=`
- Versions: `GET /listversions?file_name=&site_url=` — merged view of live SharePoint + archived ADLS versions

---

## Archival — WORKING (full cycle verified 2026-12-03, LEDrOEM batch 2026-12-04)

Write permissions are GRANTED. Full archive + restore tested on a real file.
Streaming archival (64 MB chunks) deployed for large files (280 MB – 2 GB).

**ADLS layout (hierarchical — the user's requirement):**
```
archived-files/<site>/<folder-path>/<filename>/
    current.<ext>                  current version bytes
    versions/<versionId>_<name>    prior versions
    metadata.json                  path, dates, author, permissions, hashes, state
```

**State machine:** Pending → Copied → VersionsCopied → Verified → StubWritten → SourceRecycled.
Restore: upload current back → re-apply permissions → state Restored.

**Safety (never relax):**
- dry_run defaults TRUE; only `dry_run=false` mutates.
- Original recycled (Graph DELETE → recycle bin), NEVER hard-deleted.
- Original touched only AFTER blob exists + SHA-256 verified.
- Permissions captured BEFORE recycle.
- `ARCHIVE_RECYCLE` env guard: "1" enables real recycle/restore; otherwise archive stops at Verified (copy only, original untouched).

**Verified test:** IR_Application_Scouting_Sheet.xlsx (OSRAM/AppSco) — archived to ADLS (current + 1 version + metadata), original went 404 (recycled), restored back successfully.

**STILL TO DO on deployed app:** set `ARCHIVE_RECYCLE=1` app setting on `storageiq-client` so the dashboard's Archive/Restore buttons do the real thing (right now the deployed app copies+verifies but does not recycle). The code is deployed; only the flag is off.

### LEDrOEM batch archival (2026-12-04)

27 files with version overhead (`overGB > 0`) were targeted for archival on the LEDrOEM site (`w7wmf0cp.sharepoint.com/sites/LEDrOEM`). Files sorted ascending by `overGB × versions` (smallest first).

- **8 small files** (0 GB overhead, xlsx/doc/STEP): all archived successfully (SourceRecycled)
- **6 of 7 × 280 MB files**: archived successfully with streaming
- **Large files (560 MB – 2 GB)**: some failed due to timeout or container OOM; streaming chunks help but `ARCHIVE_WORKERS=1` is needed to stay within B2's 3.5 GB RAM

### Streaming archival (memory-safe large files)

Deployed to handle files up to ~2 GB within the B2 container's 3.5 GB RAM limit:

- **Download**: `requests.get(..., stream=True)` → 64 MB chunks from Graph API
- **Upload**: ADLS `create_file()` → `append_data(chunk)` → `flush_data(total)` — constant memory
- **Verification**: read-back in chunks, SHA-256 compared
- **`ARCHIVE_WORKERS=1`**: reduced from 8 to prevent parallel version downloads from OOM
- **`gc.collect()`** after each version download to reclaim memory immediately

---

## Scanner — current behaviour

- **WORKERS=24** (throttle-tested: 24 threads, 0× 429, ~2× faster than 8). Graph saturates ~17 req/s.
- **THRESHOLD_MB=0** (scan ALL files; version-overhead lives in big files but small files add up for admin-match).
- **SCAN_PERMISSIONS=0** (permissions NOT fetched during scan — too slow at 58k files; fetched on-demand via `/api/permissions` when a file's detail panel opens).
- **Version pagination**: follows every `@odata.nextLink` on `/versions` — no 200-version cap (Calamba has 363-version files, all counted).
- **Per-site save**: rollup publishes to ADLS after EACH site, so a finished site shows immediately; a crash mid-run keeps earlier sites.
- **Individual scan**: `POST /scan/start {sites:[url]}` wipes only that site's NDJSON, leaves others; whole scan wipes all.

### Three POC sites (w7wmf0cp tenant), admin-matched
| Site | Our total | Admin | Match |
|---|---|---|---|
| Test Production Calamba | ~171 GB | 159.59 | 107% |
| LEDr OEM | ~148 GB | 137.87 | 107% |
| OSRAM OS ELS (`/10001869`, 9 webs, 28 drives, 58,385 files) | ~133 GB | 130.45 | ~98-102% |

**Dashboard shows GiB (binary, Windows-style)**, data stored in GB (decimal). So admin GB and dashboard GiB look different by ~7% — same number, different unit. Compare in the SAME unit.

OSRAM's residual gap (~2-5%) is NOT missing files (verified: files that failed SharePoint SEARCH still exist in Graph and in our scan). It is the inherent quota.used vs file-walk difference (HANDOFF §7/§9). Recycle bin is empty — not the cause.

---

## KNOWN BUG — version count off by one (fix in code, NOT yet in dashboard)

`scan_core.py` version_worker USED to report `len(vs)-1` (excluding current) as the
count — showing one version too few vs SharePoint's "Version History". **Fixed in
code** to `len(vs)` (overhead bytes still exclude current, unchanged). To make the
dashboard show the fix, either re-scan OR patch tree.json/allfiles.json (+1 to each
file's `versions` where >0). Size/overhead are correct and unaffected.

---

## Dashboard UI (Site Explorer + Migration Progress)

- Top-right **"Archival ▾"** button → modal: select site → Preview / Archive site (with confirm()).
- Folder hierarchy (from tree.json) — expandable, Chinese/Unicode folder names OK.
- File **⋮** → detail panel: Storage (smart units — KiB/MiB/GiB auto), Ownership (created/by/modified/path), Archival (Preview / Archive this file, with confirm()).
- Permissions load on-demand per file (scan is permission-free for speed).
- Binary units throughout (GiB/MiB/KiB).
- `tree.json` is ~27 MB with OSRAM — dashboard load is a bit slow; lazy-load per site is a future improvement.

### Pricing changes (2026-12-04)

- **GiB-based savings**: all dollar figures now use GiB (binary) instead of GB (decimal). Conversion factor `GB2GiB = 1e9/1073741824 ≈ 0.9313`. This makes numbers ~7% lower — e.g. $94 → ~$88.
- **"Savings Calculation" breakdown boxes** removed from both Site Explorer and Migration Progress tabs (user decision — deemed unnecessary detail).
- **Formula**: `Recoverable/yr = version overhead (GiB) × ($0.15 − $0.003)/GiB/mo × 12`

---

## .sppkg (SPFx) — rebuilt, ready to deploy

- All old URLs replaced with `https://storageiq-client.azurewebsites.net` (5 TS files + elements.xml + ClientSideInstance.xml). 0 old URLs remain.
- **Cost Intelligence button** now points to `https://storageiq-client.azurewebsites.net/siteexplorer.html` (was `dataeraarchive2026.z9.web.core.windows.net`).
- Result: `sp-version-archival.sppkg` 356 KB in `frontend/dist/`.
- **TO DO:** upload to `/sites/appcatalog` → Replace It → Deploy. `azureFuncBase` is also a property-pane field, so an admin can override the URL per web without a rebuild.

To rebuild: `cd frontend && npm install && npx gulp bundle --ship && npx gulp package-solution --ship` (needs Node 16 or 18; machine has Node 24, `npm install` succeeds but gulp may need version compat).

---

## Costs (approx, monthly)

- Client app B1 (POC Azure): ~₹1,100 — on the EXISTING `ASP-azuresignuprg-9564` plan (was P0v3 Premium ~₹5,000, downgraded to B1 → saved ~₹4,000).
- Server app B1 (DataeraGRC): ~₹1,100.
- ADLS `storageiqadls2747` (Central India, HNS on): ~₹0 empty; ~₹400/mo if 466 GB of overhead lands in Cool tier.
- ACR `dataeragrc`: shared with GRC, ~₹0 extra for our small image.
- Deleted `storageiq123` (was empty).
- The DataeraGRC bill (~₹6,080/mo) is mostly GRC's VM (₹3,167) + ACR (₹1,304) — NOT ours.

---

## Open items

1. Set `ARCHIVE_RECYCLE=1` on deployed client app (archival real from dashboard).
2. Deploy `.sppkg` to App Catalog (356 KB, `frontend/dist/sp-version-archival.sppkg`).
3. Version-count fix into dashboard (re-scan or tree.json patch).
4. Dashboard lazy-load (27 MB tree is slow).
5. IP split: archival logic is in the client app (Option B1, fine for POC). For a real third-party client, move the archival DECISION to the server (Option B2) so the logic never ships — see [[ip-protection-split]].
6. Retention/legal-hold check before bulk archive (a file under hold can't be recycled).
7. Site-level archival is capped at `max_files` (synchronous, 230s gateway limit) — a real site needs a durable/batched orchestrator.
8. LEDrOEM large files (560 MB – 2 GB): some still failing — may need longer timeout or retry logic.
9. Redirect at `dataeraarchive2026.z9.web.core.windows.net` → `storageiq-client.azurewebsites.net/siteexplorer.html` is live. Old Executive Summary page preserved at `/report.html`.
