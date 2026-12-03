# StorageIQ — Handoff prompt for a new chat

Paste everything below into a new chat to continue this work. It covers the
project, where things live, credentials, edge cases, testing, and what's next.

---

I'm continuing work on **StorageIQ** — a SharePoint storage-discovery + archival
system. The working directory is `F:\StorageIQ-SharePoint`. Read
`docs/CURRENT-STATE.md` first (it's the latest state, 2026-12-03), then
`docs/HANDOFF.md` for deeper background. Memory files under the project also
carry key decisions.

## What it does
SharePoint keeps every version of every file, billed against the tenant quota.
On busy sites versions dwarf the live data. StorageIQ:
1. **Scans** SharePoint (read-only Graph) and reports recoverable overhead per site/file.
2. **Dashboard** shows a folder hierarchy with per-file versions, metadata, permissions.
3. **Archives** old versions to ADLS (hierarchical), frees quota, and can **restore**.

## Two apps + one package (all built; see CURRENT-STATE.md for details)
- **Client app** (scanner + dashboard + archival), one async FastAPI, Docker:
  `https://storageiq-client.azurewebsites.net` — code in `app-client/`.
- **Server app** (savings math / IP, licence-gated):
  `https://storageiq-intel-in.azurewebsites.net` — code in `app-server/`.
- **.sppkg** (SPFx, rebuilt with new URLs): `frontend/sharepoint/solution/sp-version-archival.sppkg`.

## CREDENTIALS (all gitignored, in `F:\StorageIQ-SharePoint\.secrets\`)
- `client-creds.json` — SharePoint app registration (POC tenant `w7wmf0cp`):
  TENANT_ID `485c17fd-7c36-4575-a97a-7225f4871402`, CLIENT_ID
  `d854e3b4-23e9-4ab6-b7d1-637cea4b58a9`, CLIENT_SECRET (in file).
  **App "StorageIQ" now has all 7 roles**: Sites.Read.All, Files.Read.All,
  Reports.Read.All, Organization.Read.All, **Sites.ReadWrite.All,
  Files.ReadWrite.All, Sites.Manage.All** (write perms granted 2026-12-03).
- `adls_conn.txt` — ADLS `storageiqadls2747` connection string (Central India,
  HNS on; containers `scan-data`, `archived-files`).

### Azure logins (two accounts, MFA)
- **POC subscription** (client app, ADLS): `93a485ca-a69c-437b-822e-c8e0b6526574`
  (tenant w7wmf0cp), user `Anshul.Joshi@w7wmf0cp.onmicrosoft.com`.
- **DataeraGRC** (server app, ACR `dataeragrc`): `8251398d-9e91-4d4a-9e3f-00a82ac719a6`.
  Needs MFA: `az login --tenant 996f08a9-75a8-458e-9746-45fad02e973e --scope https://management.core.windows.net//.default`.
- ACR `dataeragrc` (in DataeraGRC) builds both images; the POC web app pulls
  cross-subscription with admin creds.

## DEPLOY
One-file `deploy.ps1` (server). For the client app, the image builds in ACR
(`az acr build`, cloud build, no local Docker). Azure CLI has a **colorama/cp1252
bug** on this Windows console that crashes `az acr build` while streaming logs —
the fix is `--no-wait` then poll `az acr task list-runs --query "[?runId=='..']"`.
Force a fresh image pull by setting a dummy app setting (`DEPLOY_TS`), then restart.

## EDGE CASES / GOTCHAS (learned the hard way)
- **GiB vs GB**: dashboard shows GiB (binary), admin center & stored data are GB
  (decimal). They differ ~7% — compare in the same unit. A file is e.g. 13.05 GB =
  12.45 GiB (Windows). Not a bug.
- **Version count was off by one**: scanner reported `len(vs)-1`; fixed to `len(vs)`
  to match SharePoint "Version History". Overhead bytes unchanged. Needs re-scan
  or a tree.json +1 patch to show in the dashboard.
- **OSRAM gap (~2-5%)**: NOT missing files (verified — files absent from SharePoint
  SEARCH still exist in Graph and our scan). It's quota.used vs file-walk (recycle
  bin empty). Normal.
- **Version numbers have gaps** (e.g. 5.0, 4.0, 3.0, 1.0 — no 2.0): SharePoint
  trims old versions. We count what Graph returns, which matches the UI.
- **OSRAM is big** (58,385 files, 28 drives, 9 webs) — scans slow; permission
  fetch per-file was removed from the scan (on-demand instead) to speed it up.
- **Azure CLI build crash** (see DEPLOY).
- **Node version**: SPFx 1.18.2 needs Node 16/18; machine has 24. Portable Node 18
  is at `C:\node18` — use it for any `frontend` build.
- **B1 quota = 0 in eastus2/westindia**; use **centralindia**. The client app runs
  on the EXISTING POC plan `ASP-azuresignuprg-9564` (downgraded P0v3→B1).
- **Scan drift ~1.5%** between runs under throttling.
- **tree.json ~27 MB** with OSRAM → dashboard loads slowly; lazy-load is a TODO.

## TESTING / VERIFY (how we check correctness)
- **Admin-match**: compare our site total (GB) to SharePoint admin `quota.used`
  (GB). Calamba/LEDr ~107%, OSRAM ~98-102%. All verified.
- **Independent re-count**: a separate script walks drives and counts files +
  versions to confirm no duplicates (walk-hits == unique item ids per drive, and
  drive ids deduped) — done, zero duplicates found.
- **File content**: SHA-256 of a Graph `/content` download == the user's manual
  download (byte-identical) — verified on MX115.1.xlsx.
- **Archival cycle**: archive a small file (dry-run first), confirm original 404s
  in Graph, confirm ADLS hierarchical layout (current + versions/ + metadata.json),
  then restore and confirm it reappears — ALL verified on
  IR_Application_Scouting_Sheet.xlsx.
- Run scan tests locally with the venv `.venv-test` (fastapi, requests,
  azure-identity, azure-storage-blob, azure-storage-file-datalake). Set env from
  `.secrets/client-creds.json` + `.secrets/adls_conn.txt`. Use `PYTHONIOENCODING=utf-8`
  (cp1252 console chokes on ✓/emoji).

## IMMEDIATE NEXT STEPS
1. **Enable real archival on the deployed app**: set app setting
   `ARCHIVE_RECYCLE=1` on `storageiq-client` (code is deployed; flag is off, so the
   dashboard currently copies+verifies but doesn't recycle). Then test
   Preview/Archive/Restore from the dashboard on a small file.
2. **Deploy .sppkg** to `/sites/appcatalog` (Replace It → Deploy).
3. **Version-count fix into dashboard** (re-scan or tree.json +1 patch).
4. **Dashboard lazy-load** (27 MB tree).
5. **Retention/legal-hold check** before any bulk archive.

## SAFETY RULES (never relax — in archive.py)
dry_run defaults true; original recycled (not hard-deleted); original touched only
after blob exists + SHA-256 verified; permissions captured before recycle;
`ARCHIVE_RECYCLE` guards all write ops. Version-overhead excludes the current
version; version COUNT includes it (matches SharePoint).

## IP PROTECTION (decision already made)
Archival logic is in the client app (Option B1 — fine for POC/test). For a real
third-party client, the archival DECISION should move to OUR server (Option B2) so
the logic never ships to the client; the client runs a thin executor. See the
`ip-protection-split` memory.
