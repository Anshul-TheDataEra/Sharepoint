# StorageIQ — Server-side app (intelligence, protected IP)

Runs **only on our Azure**. Never ships to a customer. This is where the
commercial moat lives.

What is here and nowhere else:
- the pricing / quota / savings model (the USP)
- the per-site ranking that decides what to archive first
- the licence gate that makes a customer's scanner useless without a valid key
- (stub) the archival-decision brain — see `/archive/plan`

The customer's client-side app sends only **anonymised aggregates** (GB,
counts) here and gets back the valuable output. No raw file names / contents /
PII cross the boundary.

Every route is **one-shot and stateless** — a call comes in, is answered, done.
Nothing runs continuously, so this stays on the smallest always-on tier with a
small, predictable bill.

## Routes

| Method | Path | Purpose |
|---|---|---|
| POST | `/intelligence` | aggregates in → savings + ranking + recommendations |
| POST | `/archive/plan` | archival-decision brain (stub, 501 — Option-B) |
| GET | `/health` | liveness |

`/intelligence` has two modes:
- **deep-scan** (default): `summary.version_storage_gb` + per-site `version_gb`/`cold_gb`
  → tenant savings + ranked sites + recommendations.
- **usage** (`mode: "usage"`): raw report numbers (org used GB, seat count,
  storage add-on GB) → quota formula + per-site pricing.

All calls require a valid `licence_key`.

## Config (env vars)

```
LICENCE_KEYS   comma-separated valid customer keys
               (falls back to DEMO-LICENCE if unset, so the pipeline works
               before real keys are issued)
```

## Run locally

```bash
pip install -r requirements.txt
export LICENCE_KEYS="CUST-ACME-2026,CUST-CONTOSO-2026"
uvicorn main:app --reload
# POST http://localhost:8000/intelligence  with a licence_key
```

## Run with Docker

```bash
docker build -t storageiq-server .
docker run -p 8000:8000 -e LICENCE_KEYS="CUST-ACME-2026" storageiq-server
```

## Deploy to OUR Azure (always-on low tier)

```bash
az acr build -r <ourRegistry> -t storageiq-server:latest .
# App Service for Containers on the smallest always-on tier (e.g. B1),
# or Container Apps with min-replicas=1. Set LICENCE_KEYS as an app setting.
```

Always-on (not a Consumption Function) so the archival-decision calls respond
instantly and we keep full control of specs and cost on our side.

## Issuing a customer licence key

Add the key to `LICENCE_KEYS` (comma-separated) and give the customer their
value. Their scanner/dashboard passes it on every call; without it, this API
returns 403 and the deployed client is just a read-only report with no
intelligence behind it.
