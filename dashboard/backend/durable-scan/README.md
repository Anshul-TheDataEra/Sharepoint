# StorageIQ Durable Scanner (150 TB+)

Background, resumable SharePoint storage/version scanner built on **Azure
Durable Functions** and shipped as a **Docker image** for easy deploy.

This is the large-tenant counterpart to the original single-request
`deepscan`. It does **not** replace or touch the existing function app — it
runs independently.

## Why Durable (not a plain Function)

A plain Consumption Function cold-starts, shuts down when idle, and caps each
run at ~10 minutes. A 150 TB scan runs for hours. Durable Functions splits the
work into checkpointed activities (one per site), so the job:

- survives cold starts / host restarts (resumes from the last completed site),
- runs far beyond the 10-minute limit,
- fans out sites in bounded batches with throttle-aware retries.

No VM required — `AzureWebJobsStorage` holds the checkpoint state.

## What it does right (vs. the old deepscan)

| Concern | Old deepscan | This scanner |
|---|---|---|
| Site cap | `max_sites=25` | none — all sites |
| Files per site | `max_files=200` | none — all files |
| Folders | root only (shallow) | full recursive walk |
| Folder pagination | first page only | follows every `@odata.nextLink` |
| Version pagination | first page only | **first page only — STILL BUGGED, see below** |
| Throttling (429) | dropped silently | `Retry-After` + backoff |
| Long runs | times out | checkpointed, resumable |

Read-only. Nothing is moved, deleted, or modified.


## KNOWN BUG — version pagination (read before trusting any total)

The table above used to claim this scanner "follows every `@odata.nextLink`".
That is true for **folder** paging and false for **version** paging.

`_tally_versions()` reads `body.get("value")` from each `$batch` response and
never looks at `@odata.nextLink`. Graph caps a versions page at 200, so every
file with more than 200 versions is counted as having exactly 200 and the rest
of its version bytes are invisible.

Measured, not assumed: on Test Production Calamba this under-reported the site
by **44 GB** (115.41 GB instead of 159.57 GB). 81 of 217 files there carry
between 220 and 327 versions.

The correct implementation already exists in this repo, in
`dashboard/backend/vm-scanner/storageiq_scan.py` around line 182. Port that
loop into `_tally_versions()` before quoting a scan figure to anyone.

## Endpoints

- `POST /api/startscan` — starts a scan, returns the Durable status URLs +
  `instanceId`. Optional body/query: `tenant_id`, `client_id`, `client_secret`
  (falls back to `TENANT_ID`/`CLIENT_ID`/`CLIENT_SECRET` env vars).
- `GET /api/scanstatus?id=<instanceId>` — progress + final report.
  While running, `customStatus` shows `{ sites_done, sites_total }`.

## Run locally

```bash
# needs Azurite (storage emulator) running for AzureWebJobsStorage
pip install -r requirements.txt
func start
```

## Build & run with Docker

```bash
docker build -t storageiq-durable:latest .

docker run -p 8080:80 \
  -e AzureWebJobsStorage="<azure-storage-connection-string>" \
  -e TENANT_ID=... -e CLIENT_ID=... -e CLIENT_SECRET=... \
  storageiq-durable:latest
```

> `AzureWebJobsStorage` must be a **real Azure Storage connection string** when
> running the container (Durable needs queues/tables/blobs). The dev emulator
> value `UseDevelopmentStorage=true` only works locally with Azurite.

## Deploy to Azure (container)

Push the image to a registry, then run it on **Azure Functions (Premium or
Container)** or **Azure Container Apps**:

```bash
az acr build -r <yourRegistry> -t storageiq-durable:latest .
# then point a Function App (container) or Container App at that image,
# and set AzureWebJobsStorage + TENANT_ID/CLIENT_ID/CLIENT_SECRET app settings.
```

## Required Graph permissions (application, admin-consented)

`Sites.Read.All`, `Files.Read.All` (and `Reports.Read.All`,
`Organization.Read.All` for the reports-first pre-pass / correct quota).
