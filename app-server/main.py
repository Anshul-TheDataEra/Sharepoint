"""
StorageIQ — Server-side FastAPI app  (runs ONLY on OUR Azure).

This is FastAPI #2: the protected IP. It never ships to a customer.

What lives here and nowhere else:
  * the pricing / quota / savings model  (the USP)
  * the per-site ranking that decides what to archive first
  * the licence gate that makes a scanner useless without a valid key
  * (later) the archival-decision brain — see /archive/plan stub below

The customer's client-side app sends ONLY anonymised aggregates (GB, counts)
here and gets back the valuable output. No raw file names / contents / PII.

Design constraint: every route is ONE-SHOT and stateless — a call comes in,
is answered, done. Nothing runs continuously, so this stays on the smallest
always-on tier with a small, predictable bill.

Config (env):
    LICENCE_KEYS   comma-separated valid customer keys (falls back to DEMO-LICENCE)
"""
import os
import logging

from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel, Field
from typing import Optional

logging.basicConfig(level=logging.INFO,
                    format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("storageiq.server")

app = FastAPI(title="StorageIQ Intelligence (protected)", version="1.0.0")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],            # dashboard may call from a blob/opaque origin
    allow_methods=["POST", "GET", "OPTIONS"],
    allow_headers=["Content-Type"],
)

# ---------------------------------------------------------------------------
# PROTECTED PRICING / SCORING MODEL  (the IP — stays on our server only)
# ---------------------------------------------------------------------------
SP_RATE = 0.20        # SharePoint $/GB/mo
ADLS_COOL = 0.003     # ADLS cool $/GB/mo
ADLS_COLD = 0.00099   # ADLS archive/cold $/GB/mo

W_VERSION = 0.6       # version bloat weighs most (safest, biggest win)
W_COLD = 0.4          # cold data next


def _licence_ok(key: str) -> bool:
    if not key:
        return False
    valid = os.environ.get("LICENCE_KEYS", "")
    allowed = {k.strip() for k in valid.split(",") if k.strip()}
    if not allowed:
        allowed = {"DEMO-LICENCE"}          # pipeline works before real keys issued
    return key in allowed


def _round(x, n=2):
    try:
        return round(float(x), n)
    except (TypeError, ValueError):
        return 0.0


# ---------------------------------------------------------------------------
# Request models
# ---------------------------------------------------------------------------
class IntelligenceRequest(BaseModel):
    licence_key: str = Field(default="")
    mode: Optional[str] = Field(default="")           # "usage" | "" (deep-scan)
    summary: dict = Field(default_factory=dict)
    sites: list = Field(default_factory=list)


def _site_savings(site: dict) -> dict:
    """Per-site savings + a priority score. This scoring is the USP."""
    version_gb = site.get("version_gb", 0) or 0
    cold_gb = site.get("cold_gb", 0) or 0
    archivable = version_gb + cold_gb

    monthly_now = archivable * SP_RATE
    monthly_after = version_gb * ADLS_COOL + cold_gb * ADLS_COLD
    monthly_saving = monthly_now - monthly_after
    score = W_VERSION * version_gb + W_COLD * cold_gb

    return {
        "name": site.get("name", "Site"),
        "archivable_gb": _round(archivable, 3),
        "monthly_saving_usd": _round(monthly_saving),
        "annual_saving_usd": _round(monthly_saving * 12),
        "priority_score": _round(score, 3),
    }


@app.get("/health")
async def health():
    return {"status": "ok", "service": "storageiq-intelligence"}


@app.post("/intelligence")
async def intelligence(req: IntelligenceRequest):
    # ---- Licence gate (the moat) -------------------------------------
    if not _licence_ok(req.licence_key.strip()):
        raise HTTPException(403, "Invalid or missing licence key.")

    summary = req.summary or {}
    sites = req.sites or []

    # ---- MODE: usage — raw report numbers in, quota + pricing out -----
    if (req.mode or "").lower() == "usage":
        org_used_gb = float(summary.get("org_used_gb", 0) or 0)
        seat_count = int(summary.get("seat_count", 0) or 0)
        storage_addon_gb = float(summary.get("storage_addon_gb", 0) or 0)

        # Quota formula (USP): 1 TB base + 10 GB/seat + purchased add-on.
        licence_pool_gb = 1024 + seat_count * 10
        org_quota_gb = licence_pool_gb + storage_addon_gb
        org_unused_gb = max(0.0, org_quota_gb - org_used_gb)
        org_used_pct = (round(org_used_gb / org_quota_gb * 100, 1)
                        if org_quota_gb > 0 else 0.0)

        priced_sites = []
        for s in sites:
            used_gb = float(s.get("used_gb", 0) or 0)
            s2 = dict(s)
            s2["monthly_cost_usd"] = _round(used_gb * SP_RATE)
            priced_sites.append(s2)

        out_summary = dict(summary)
        out_summary.update({
            "org_quota_gb": _round(org_quota_gb),
            "licence_pool_gb": _round(licence_pool_gb),
            "storage_addon_gb": _round(storage_addon_gb),
            "storage_addon_yearly_usd": _round(storage_addon_gb * SP_RATE * 12),
            "org_unused_gb": _round(org_unused_gb),
            "org_used_pct": org_used_pct,
            "quota_source": "formula" if seat_count else "unavailable",
            "total_monthly_cost_usd": _round(org_used_gb * SP_RATE),
            "total_yearly_cost_usd": _round(org_used_gb * SP_RATE * 12),
            "sp_rate_per_gb_month": SP_RATE,
        })
        return {"status": "success", "summary": out_summary, "sites": priced_sites}

    # ---- Deep-scan mode: tenant savings + per-site ranking ------------
    version_gb = summary.get("version_storage_gb", 0) or 0
    cold_gb = summary.get("cold_storage_gb", 0) or 0
    archivable = version_gb + cold_gb
    monthly_now = archivable * SP_RATE
    monthly_after = version_gb * ADLS_COOL + cold_gb * ADLS_COLD
    monthly_saving = monthly_now - monthly_after

    ranked = sorted((_site_savings(s) for s in sites),
                    key=lambda x: x["priority_score"], reverse=True)
    recommendations = [
        {"rank": i + 1, "site": r["name"],
         "action": "Archive old versions + cold files to ADLS",
         "annual_saving_usd": r["annual_saving_usd"]}
        for i, r in enumerate(ranked[:10]) if r["archivable_gb"] > 0
    ]

    return {
        "status": "success",
        "savings": {
            "archivable_gb": _round(archivable, 3),
            "monthly_saving_usd": _round(monthly_saving),
            "annual_saving_usd": _round(monthly_saving * 12),
            "sp_rate": SP_RATE,
            "adls_cool_rate": ADLS_COOL,
            "adls_cold_rate": ADLS_COLD,
        },
        "ranked_sites": ranked,
        "recommendations": recommendations,
    }


# ---------------------------------------------------------------------------
# Archival-decision brain — STUB for the Option-B split.
# ---------------------------------------------------------------------------
# When the archival step is built, the DECISION logic (state machine order,
# verify-before-recycle, version replay plan) lives HERE and only here. The
# customer's thin executor stub calls this to ask "what do I do next?" and
# receives dumb commands ("recycle item X", "upload blob Y") — never the logic.
# Licence-gated like /intelligence. Not implemented yet by design.
@app.post("/archive/plan")
async def archive_plan():
    raise HTTPException(501, "archival-decision engine not implemented yet "
                             "(Option-B stub — see ip-protection-split)")
