"""
StorageIQ — Intelligence API (the protected USP).

This service NEVER ships to the customer. It runs only on our servers.
The customer's scanner agent sends anonymised aggregate numbers here and
gets back the valuable output: savings, tiering ranking, and recommendations.

Because the savings/ranking logic lives ONLY here (behind a licence check),
the deployed scanner is useless on its own — this is the commercial moat.

Endpoints:
  POST /api/intelligence   -> compute savings + ranking + recommendations
  GET  /api/health         -> liveness probe (no licence required)

Input (from the scanner):
  {
    "licence_key": "<customer licence>",
    "summary": { total_used_gb, version_storage_gb, cold_storage_gb,
                 active_storage_gb, total_files, total_versions },
    "sites":  [ { name, used_gb, version_gb, cold_gb, active_gb,
                  file_count, version_count, avg_versions }, ... ]
  }

No raw file names / contents / PII are required or accepted.
"""

import azure.functions as func
import json
import logging
import os

app = func.FunctionApp(http_auth_level=func.AuthLevel.ANONYMOUS)

# ---------------------------------------------------------------------------
# PROTECTED PRICING / SCORING MODEL  (the IP — stays on our server only)
# ---------------------------------------------------------------------------
SP_RATE = 0.20        # SharePoint $/GB/mo
ADLS_COOL = 0.003     # ADLS cool $/GB/mo
ADLS_COLD = 0.00099   # ADLS archive/cold $/GB/mo
COLD_TIER_DAYS = 180  # move to cold (vs cool) beyond this age signal

# Recommendation ranking weights (tuned — part of the USP).
W_VERSION = 0.6       # version bloat weighs most (safest, biggest win)
W_COLD = 0.4          # cold data next


def _licence_ok(key: str) -> bool:
    """Validate the customer licence key.

    Keys live in the LICENCE_KEYS app setting (comma-separated) on OUR server.
    A scanner with no valid key gets nothing — this is what protects revenue.
    """
    if not key:
        return False
    valid = os.environ.get("LICENCE_KEYS", "")
    allowed = {k.strip() for k in valid.split(",") if k.strip()}
    # Demo fallback so the pipeline works before real keys are provisioned.
    if not allowed:
        allowed = {"DEMO-LICENCE"}
    return key in allowed


def _round(x, n=2):
    try:
        return round(float(x), n)
    except (TypeError, ValueError):
        return 0.0


def _site_savings(site: dict) -> dict:
    """Per-site savings + a priority score. This scoring is the USP."""
    version_gb = site.get("version_gb", 0) or 0
    cold_gb = site.get("cold_gb", 0) or 0
    archivable = version_gb + cold_gb

    # Blended target rate: older/colder data assumed to land in the cheaper tier.
    monthly_now = archivable * SP_RATE
    monthly_after = version_gb * ADLS_COOL + cold_gb * ADLS_COLD
    monthly_saving = monthly_now - monthly_after

    # Priority score — what to archive first (higher = do sooner).
    score = W_VERSION * version_gb + W_COLD * cold_gb

    return {
        "name": site.get("name", "Site"),
        "archivable_gb": _round(archivable, 3),
        "monthly_saving_usd": _round(monthly_saving),
        "annual_saving_usd": _round(monthly_saving * 12),
        "priority_score": _round(score, 3),
    }


@app.route(route="intelligence", methods=["POST", "OPTIONS"])
def intelligence(req: func.HttpRequest) -> func.HttpResponse:
    cors = {
        "Access-Control-Allow-Origin": "*",
        "Access-Control-Allow-Methods": "POST, OPTIONS",
        "Access-Control-Allow-Headers": "Content-Type",
    }
    if req.method == "OPTIONS":
        return func.HttpResponse("", status_code=204, headers=cors)

    try:
        body = req.get_json()
    except ValueError:
        return func.HttpResponse(
            json.dumps({"status": "error", "message": "Invalid JSON body"}),
            status_code=400, mimetype="application/json", headers=cors)

    # ---- Licence gate (the moat) -------------------------------------
    if not _licence_ok((body.get("licence_key") or "").strip()):
        return func.HttpResponse(
            json.dumps({"status": "error",
                        "message": "Invalid or missing licence key."}),
            status_code=403, mimetype="application/json", headers=cors)

    summary = body.get("summary", {}) or {}
    sites = body.get("sites", []) or []

    # ================================================================
    # MODE: "usage"  — the fast path. The client agent sends RAW report
    # numbers (used GB, seat count, per-site bytes) and WE apply the
    # quota formula + pricing (the USP). The client holds none of this.
    # ================================================================
    if (body.get("mode") or "").lower() == "usage":
        org_used_gb = float(summary.get("org_used_gb", 0) or 0)
        total_gb = float(summary.get("total_used_gb", org_used_gb) or 0)
        seat_count = int(summary.get("seat_count", 0) or 0)
        storage_addon_gb = float(summary.get("storage_addon_gb", 0) or 0)

        # Quota formula (USP):
        #   1 TB base
        # + 10 GB per pool-qualifying licensed seat
        # + any extra storage purchased outright (SHAREPOINTSTORAGE add-on,
        #   billed per GB — tenants near their cap often hold tens of TB of
        #   this, and omitting it was our single biggest quota error).
        licence_pool_gb = 1024 + seat_count * 10
        org_quota_gb = licence_pool_gb + storage_addon_gb
        org_unused_gb = max(0.0, org_quota_gb - org_used_gb)
        org_used_pct = (round(org_used_gb / org_quota_gb * 100, 1)
                        if org_quota_gb > 0 else 0.0)

        # Per-site monthly cost at our SP rate (USP pricing).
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
            # What the purchased add-on is already costing them per year —
            # a headline the customer usually hasn't seen itemised anywhere.
            "storage_addon_yearly_usd": _round(storage_addon_gb * SP_RATE * 12),
            "org_unused_gb": _round(org_unused_gb),
            "org_used_pct": org_used_pct,
            "quota_source": "formula" if seat_count else "unavailable",
            "total_monthly_cost_usd": _round(org_used_gb * SP_RATE),
            "total_yearly_cost_usd": _round(org_used_gb * SP_RATE * 12),
            "sp_rate_per_gb_month": SP_RATE,
        })
        return func.HttpResponse(
            json.dumps({"status": "success", "summary": out_summary,
                        "sites": priced_sites}, indent=2),
            mimetype="application/json", headers=cors)

    # ---- Tenant-level savings (deep-scan mode) -----------------------
    version_gb = summary.get("version_storage_gb", 0) or 0
    cold_gb = summary.get("cold_storage_gb", 0) or 0
    archivable = version_gb + cold_gb
    monthly_now = archivable * SP_RATE
    monthly_after = version_gb * ADLS_COOL + cold_gb * ADLS_COLD
    monthly_saving = monthly_now - monthly_after

    # ---- Per-site ranking (recommendations) --------------------------
    ranked = sorted(
        (_site_savings(s) for s in sites),
        key=lambda x: x["priority_score"], reverse=True)

    top = ranked[:10]
    recommendations = [
        {
            "rank": i + 1,
            "site": r["name"],
            "action": "Archive old versions + cold files to ADLS",
            "annual_saving_usd": r["annual_saving_usd"],
        }
        for i, r in enumerate(top) if r["archivable_gb"] > 0
    ]

    result = {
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
    return func.HttpResponse(json.dumps(result, indent=2),
                             mimetype="application/json", headers=cors)


@app.route(route="health", methods=["GET"])
def health(req: func.HttpRequest) -> func.HttpResponse:
    return func.HttpResponse(
        json.dumps({"status": "ok", "service": "storageiq-intelligence"}),
        mimetype="application/json")
