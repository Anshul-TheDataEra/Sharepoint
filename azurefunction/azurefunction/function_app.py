import azure.functions as func
import json
import logging
import os
import requests
import datetime

from azure.identity import ClientSecretCredential
from azure.storage.filedatalake import DataLakeServiceClient


# =========================
# FUNCTION APP INIT
# =========================
app = func.FunctionApp(
    http_auth_level=func.AuthLevel.ANONYMOUS
)


# =========================
# ENV VARIABLES
# =========================
TENANT_ID = os.environ.get("TENANT_ID")
CLIENT_ID = os.environ.get("CLIENT_ID")
CLIENT_SECRET = os.environ.get("CLIENT_SECRET")

# Target site:
# https://dataeraconsultingpvtltd640.sharepoint.com/sites/DataEraConsultingPvtLtd
# Library: Shared Documents (root of default Documents library)
SHAREPOINT_HOSTNAME = os.environ.get(
    "SHAREPOINT_HOSTNAME",
    "dataeraconsultingpvtltd640.sharepoint.com"
)
SHAREPOINT_SITE_PATH = os.environ.get(
    "SHAREPOINT_SITE_PATH",
    "/sites/DataEraConsultingPvtLtd"
)

# Cached site ID env var still honored if provided
_SHAREPOINT_SITE_ID_ENV = os.environ.get("SHAREPOINT_SITE_ID")

ADLS_CONN_STRING = os.environ.get("STORAGE_CONN_STRING")

FILE_SYSTEM = "sp-archive-hot"

# Empty string = root of the default document library
# (Shared Documents). Set to a folder name to scope to a
# subfolder, e.g. "SharepointTest".
TARGET_FOLDER = os.environ.get("TARGET_FOLDER", "").strip("/")


# Path segment for the target folder, used inside Graph URLs.
# - When TARGET_FOLDER is empty  -> ""        (library root)
# - When TARGET_FOLDER is set     -> "Folder"  (no leading/trailing slash)
# Helpers below build the full URL so we never emit a stray "//".
def _children_url():
    # Lists items in the target folder (or root).
    if TARGET_FOLDER:
        return (
            f"https://graph.microsoft.com/v1.0/sites/"
            f"{get_site_id()}/drive/root:/{TARGET_FOLDER}:/children"
        )
    return (
        f"https://graph.microsoft.com/v1.0/sites/"
        f"{get_site_id()}/drive/root/children"
    )


def _file_path_url(file_name, suffix=""):
    # Builds .../drive/root:/<folder>/<file><suffix> with no double slash.
    # suffix examples: "" (get item), ":/content" (upload/download)
    if TARGET_FOLDER:
        path = f"{TARGET_FOLDER}/{file_name}"
    else:
        path = file_name
    return (
        f"https://graph.microsoft.com/v1.0/sites/"
        f"{get_site_id()}/drive/root:/{path}{suffix}"
    )


# =========================
# SITE ID RESOLUTION
# Resolve site ID once from hostname + path.
# =========================
_resolved_site_id = None


def get_site_id():
    global _resolved_site_id

    if _resolved_site_id:
        return _resolved_site_id

    if _SHAREPOINT_SITE_ID_ENV:
        _resolved_site_id = _SHAREPOINT_SITE_ID_ENV
        return _resolved_site_id

    url = (
        f"https://graph.microsoft.com/v1.0/sites/"
        f"{SHAREPOINT_HOSTNAME}:{SHAREPOINT_SITE_PATH}"
    )

    response = requests.get(
        url,
        headers={"Authorization": f"Bearer {get_graph_token()}"}
    )

    response.raise_for_status()
    _resolved_site_id = response.json()["id"]
    return _resolved_site_id


# =========================
# GRAPH AUTH
# =========================
def get_graph_token():

    credential = ClientSecretCredential(
        tenant_id=TENANT_ID,
        client_id=CLIENT_ID,
        client_secret=CLIENT_SECRET
    )

    token = credential.get_token(
        "https://graph.microsoft.com/.default"
    )

    return token.token


def get_headers():

    return {
        "Authorization": f"Bearer {get_graph_token()}"
    }


# =========================
# ADLS CLIENT
# =========================
def get_adls_client():

    return DataLakeServiceClient.from_connection_string(
        ADLS_CONN_STRING
    )


def upload_to_adls(folder, file_name, data_bytes):

    service_client = get_adls_client()

    file_system_client = (
        service_client.get_file_system_client(FILE_SYSTEM)
    )

    directory_client = (
        file_system_client.get_directory_client(folder)
    )

    try:
        directory_client.create_directory()
    except:
        pass

    file_client = directory_client.get_file_client(file_name)

    file_client.upload_data(
        data_bytes,
        overwrite=True
    )

    return f"{folder}/{file_name}"


# =========================
# SHAREPOINT HELPERS
# =========================
def list_files():

    url = _children_url()

    response = requests.get(
        url,
        headers=get_headers()
    )

    return response.json().get("value", [])


def get_versions(file_id):

    url = (
        f"https://graph.microsoft.com/v1.0/sites/"
        f"{get_site_id()}/drive/items/"
        f"{file_id}/versions"
    )

    response = requests.get(
        url,
        headers=get_headers()
    )

    return response.json().get("value", [])


def download_bytes(url):

    response = requests.get(
        url,
        headers=get_headers()
    )

    if response.status_code == 200:
        return response.content

    return None


# =========================
# SCHEDULE CONFIG HELPERS
# Stored as schedule/config.json in the ADLS file system.
# =========================
_SCHEDULE_PATH = "schedule/config.json"

_SCHEDULE_DEFAULT = {
    "enabled": False,
    "frequency": "weekly",   # "daily" | "weekly" | "monthly"
    "day_of_week": 0,        # 0=Mon … 6=Sun  (used when frequency=weekly)
    "day_of_month": 1,       # 1-28           (used when frequency=monthly)
    "hour": 2,               # 0-23 UTC
    "keep_latest": 2,
    "last_run": None,
    "last_run_result": None,
}


def _read_schedule() -> dict:
    try:
        svc = DataLakeServiceClient.from_connection_string(ADLS_CONN_STRING)
        fc = svc.get_file_system_client(FILE_SYSTEM).get_file_client(_SCHEDULE_PATH)
        return json.loads(fc.download_file().readall())
    except Exception:
        return dict(_SCHEDULE_DEFAULT)


def _write_schedule(cfg: dict) -> None:
    svc = DataLakeServiceClient.from_connection_string(ADLS_CONN_STRING)
    fsc = svc.get_file_system_client(FILE_SYSTEM)
    try:
        fsc.get_directory_client("schedule").create_directory()
    except Exception:
        pass
    fc = fsc.get_file_client(_SCHEDULE_PATH)
    fc.upload_data(json.dumps(cfg, indent=2).encode("utf-8"), overwrite=True)


def _is_archive_due(cfg: dict, now: datetime.datetime) -> bool:
    """Return True if the schedule is enabled and it is time to run."""
    if not cfg.get("enabled"):
        return False
    if now.hour != cfg.get("hour", 2):
        return False

    freq = cfg.get("frequency", "weekly")
    if freq == "daily":
        return True
    if freq == "weekly":
        return now.weekday() == cfg.get("day_of_week", 0)
    if freq == "monthly":
        return now.day == cfg.get("day_of_month", 1)
    return False


def _run_archival(keep_latest: int = 2) -> dict:
    """Run the full-library archival and return a result summary."""
    files = list_files()
    results = []
    for file in files:
        if "file" not in file:
            continue
        file_id   = file["id"]
        file_name = file["name"]
        versions          = get_versions(file_id)
        versions_to_keep  = versions[:keep_latest]
        versions_to_archive = versions[keep_latest:]
        file_result = {
            "file_name": file_name,
            "kept_versions": [v["id"] for v in versions_to_keep],
            "archived_versions": [],
        }
        for version in versions_to_archive:
            version_id = version["id"]
            version_url = (
                f"https://graph.microsoft.com/v1.0/sites/"
                f"{get_site_id()}/drive/items/"
                f"{file_id}/versions/{version_id}/content"
            )
            version_data = download_bytes(version_url)
            if not version_data:
                file_result["archived_versions"].append(
                    {"version_id": version_id, "status": "download_failed"}
                )
                continue
            safe_version = version_id.replace(".", "_")
            adls_path = upload_to_adls(
                "versions", f"{safe_version}_{file_name}", version_data
            )
            delete_url = (
                f"https://graph.microsoft.com/v1.0/sites/"
                f"{get_site_id()}/drive/items/"
                f"{file_id}/versions/{version_id}"
            )
            del_resp = requests.delete(delete_url, headers=get_headers())
            file_result["archived_versions"].append({
                "version_id": version_id,
                "status": "archived",
                "adls_path": adls_path,
                "size": len(version_data),
                "deleted_from_sharepoint": del_resp.status_code in (200, 204),
            })
        results.append(file_result)

    total_archived = sum(len(r["archived_versions"]) for r in results)
    return {
        "files_processed": len(results),
        "versions_archived": total_archived,
        "results": results,
    }


# =========================
# SCHEDULE CONFIG ENDPOINT
# GET  /api/schedule  — return current schedule config
# POST /api/schedule  — save new schedule config
# =========================
@app.route(route="schedule", methods=["GET", "POST", "OPTIONS"])
def schedule_endpoint(req: func.HttpRequest) -> func.HttpResponse:
    cors = {"Access-Control-Allow-Origin": "*"}

    if req.method == "OPTIONS":
        return func.HttpResponse("", status_code=204, headers={
            **cors,
            "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
            "Access-Control-Allow-Headers": "Content-Type",
        })

    try:
        if req.method == "POST":
            body = req.get_json()
            cfg = _read_schedule()
            allowed = {"enabled", "frequency", "day_of_week",
                       "day_of_month", "hour", "keep_latest"}
            for k in allowed:
                if k in body:
                    cfg[k] = body[k]
            _write_schedule(cfg)
            return func.HttpResponse(
                json.dumps({"status": "ok", "schedule": cfg}),
                mimetype="application/json", status_code=200, headers=cors
            )
        else:
            cfg = _read_schedule()
            return func.HttpResponse(
                json.dumps({"status": "ok", "schedule": cfg}),
                mimetype="application/json", status_code=200, headers=cors
            )
    except Exception as e:
        logging.exception("schedule_endpoint failed")
        return func.HttpResponse(
            json.dumps({"status": "error", "message": str(e)}),
            mimetype="application/json", status_code=500, headers=cors
        )


# =========================
# SCHEDULED ARCHIVE TIMER
# Runs at the top of every hour (UTC).
# Checks the stored schedule config and runs
# archival only when frequency + day + hour match.
# =========================
@app.timer_trigger(
    schedule="0 0 * * * *",   # every hour at :00
    arg_name="timer",
    run_on_startup=False,
)
def scheduled_archive(timer: func.TimerRequest) -> None:
    now = datetime.datetime.now(datetime.timezone.utc)
    logging.info(f"scheduled_archive tick — {now.isoformat()}")
    try:
        cfg = _read_schedule()
        if not _is_archive_due(cfg, now):
            logging.info("Schedule not due — skipping.")
            return

        logging.info("Schedule due — starting archival.")
        result = _run_archival(keep_latest=cfg.get("keep_latest", 2))

        cfg["last_run"] = now.isoformat()
        cfg["last_run_result"] = {
            "files_processed": result["files_processed"],
            "versions_archived": result["versions_archived"],
        }
        _write_schedule(cfg)
        logging.info(
            f"Scheduled archival complete — "
            f"{result['files_processed']} files, "
            f"{result['versions_archived']} versions archived."
        )
    except Exception:
        logging.exception("scheduled_archive failed")


# =========================
# SITE-LEVEL SAVINGS ROLLUP
# Scans the target library, aggregates per-file savings,
# and projects what additional savings are still on the table.
# =========================
@app.route(route="sitesavings")
def sitesavings(req: func.HttpRequest) -> func.HttpResponse:

    SP_RATE = 0.20    # $/GB/mo (SharePoint overage)
    ADLS_RATE = 0.01  # $/GB/mo (ADLS Cool LRS, May 2026)
    NET_RATE = SP_RATE - ADLS_RATE

    try:
        # The forecast policy is "keep N latest, archive the rest".
        # Default 2 matches the current archival default.
        try:
            keep_latest = int(req.params.get("keep_latest", "2"))
        except ValueError:
            keep_latest = 2
        if keep_latest < 1:
            keep_latest = 1

        # Build a map of already-archived filenames+versions from ADLS,
        # so we can decide what's archived vs only-live without per-file
        # ADLS calls.
        service_client = DataLakeServiceClient.from_connection_string(
            ADLS_CONN_STRING)
        fsc = service_client.get_file_system_client(FILE_SYSTEM)

        archived_map = {}   # {file_name: {version_id: size_bytes}}
        try:
            for path in fsc.get_paths(path="versions"):
                short = path.name.split("/")[-1]
                # Pattern: {version_with_underscore}_{file_name}
                # e.g. "1_0_TestReport.xlsx.xlsx"
                # The version label is up to the first "_<file_name_first_char>".
                # We don't know that boundary cheaply, so try splitting at "_"
                # and reconstruct: version = first 2 segments joined by "."
                segs = short.split("_")
                if len(segs) >= 3:
                    version_id = f"{segs[0]}.{segs[1]}"
                    file_name = "_".join(segs[2:])
                    archived_map.setdefault(file_name, {})[version_id] = (
                        path.content_length or 0
                    )
        except Exception as e:
            logging.warning(f"ADLS scan partial: {e}")

        files = list_files()

        per_file = []
        total_archived_bytes = 0
        total_live_bytes = 0
        total_could_archive_bytes = 0
        total_files = 0
        total_versions = 0
        total_archived_versions = 0

        for f in files:
            if "file" not in f:
                continue
            total_files += 1
            fname = f["name"]
            fid = f["id"]

            versions = get_versions(fid)
            n_versions = len(versions)
            total_versions += n_versions

            archived_for_file = archived_map.get(fname, {})

            file_live_bytes = 0
            file_archived_bytes = 0

            # Compute live vs archived from SP-visible versions
            for v in versions:
                size = v.get("size") or 0
                vid = v.get("id", "")
                if vid in archived_for_file:
                    # Shouldn't normally happen (archive deletes), but handle
                    file_archived_bytes += size
                else:
                    file_live_bytes += size

            # Add archived versions that are ONLY in ADLS
            sp_ids = {v.get("id", "") for v in versions}
            for vid, size in archived_for_file.items():
                if vid not in sp_ids:
                    file_archived_bytes += size
                    total_archived_versions += 1

            # Forecast: if we apply keep_latest, how much MORE could move?
            # versions[:keep_latest] stay; versions[keep_latest:] could move
            could_archive_bytes = sum(
                (v.get("size") or 0) for v in versions[keep_latest:]
            )

            total_archived_bytes += file_archived_bytes
            total_live_bytes += file_live_bytes
            total_could_archive_bytes += could_archive_bytes

            per_file.append({
                "file_name": fname,
                "live_versions": n_versions,
                "archived_versions": len(archived_for_file),
                "live_mb": round(file_live_bytes / (1024 * 1024), 2),
                "archived_mb": round(file_archived_bytes / (1024 * 1024), 2),
                "could_archive_mb": round(could_archive_bytes / (1024 * 1024), 2),
                "monthly_saved_usd": round(
                    file_archived_bytes / (1024 ** 3) * NET_RATE, 4),
                "monthly_potential_usd": round(
                    could_archive_bytes / (1024 ** 3) * NET_RATE, 4),
            })

        archived_gb = total_archived_bytes / (1024 ** 3)
        could_gb = total_could_archive_bytes / (1024 ** 3)

        summary = {
            "files_scanned": total_files,
            "total_versions": total_versions,
            "archived_versions": total_archived_versions,
            "live_mb": round(total_live_bytes / (1024 * 1024), 2),
            "archived_mb": round(total_archived_bytes / (1024 * 1024), 2),
            "could_archive_mb": round(
                total_could_archive_bytes / (1024 * 1024), 2),
            "monthly_saved_usd": round(archived_gb * NET_RATE, 4),
            "yearly_saved_usd": round(archived_gb * NET_RATE * 12, 4),
            "monthly_potential_usd": round(could_gb * NET_RATE, 4),
            "yearly_potential_usd": round(could_gb * NET_RATE * 12, 4),
            "sp_rate_per_gb_month": SP_RATE,
            "adls_rate_per_gb_month": ADLS_RATE,
            "keep_latest_policy": keep_latest
        }

        # Sort per-file by largest savings opportunity
        per_file.sort(
            key=lambda x: x["monthly_saved_usd"] + x["monthly_potential_usd"],
            reverse=True)

        return func.HttpResponse(
            json.dumps({
                "status": "success",
                "summary": summary,
                "files": per_file
            }, indent=2),
            mimetype="application/json",
            status_code=200
        )

    except Exception as e:
        logging.exception("sitesavings failed")
        return func.HttpResponse(
            json.dumps({"status": "error", "message": str(e)}),
            mimetype="application/json",
            status_code=500
        )


# =========================
# TENANT SITE USAGE METRICS
# Pulls per-site storage usage from Microsoft Graph's
# usage reports (getSharePointSiteUsageDetail). This is
# the live data source for the StorageIQ dashboard's
# "sites" table — real GB-per-site instead of demo data.
#
# Notes:
#  - The report endpoint returns CSV, not JSON. We parse it.
#  - Requires Reports.Read.All (Application) on the Entra app.
#  - Site/owner names may be ANONYMIZED unless the tenant admin
#    disables concealment (M365 Admin Center -> Settings ->
#    Org settings -> Reports -> uncheck "Display concealed names").
# =========================
@app.route(route="usagemetrics", methods=["GET", "POST", "OPTIONS"])
def usagemetrics(req: func.HttpRequest) -> func.HttpResponse:

    import csv
    import io

    # CORS preflight (browser sends OPTIONS before a POST with JSON body).
    if req.method == "OPTIONS":
        return func.HttpResponse(
            "",
            status_code=204,
            headers={
                "Access-Control-Allow-Origin": "*",
                "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
                "Access-Control-Allow-Headers": "Content-Type",
            },
        )

    # --- Multi-tenant credential pass-through -------------------------
    # A user can supply their OWN tenant/client/secret so the dashboard
    # shows THEIR SharePoint data. Credentials are used only to mint a
    # token for this single request and are NEVER stored. If not
    # supplied, we fall back to the function's own env credentials.
    body = {}
    if req.method == "POST":
        try:
            body = req.get_json()
        except ValueError:
            body = {}

    def _param(*names):
        for n in names:
            v = (req.params.get(n) or body.get(n) or "").strip()
            if v:
                return v
        return ""

    u_tenant = _param("tenant_id", "tenantId", "tenant")
    u_client = _param("client_id", "clientId", "client")
    u_secret = _param("client_secret", "clientSecret", "secret")

    # Aggregation period: D7 | D30 | D90 | D180. Default D30.
    period = (_param("period") or "D30").upper()
    if period not in ("D7", "D30", "D90", "D180"):
        period = "D30"

    # Build auth headers from user creds (if all three given) else env.
    if u_tenant and u_client and u_secret:
        try:
            cred = ClientSecretCredential(
                tenant_id=u_tenant,
                client_id=u_client,
                client_secret=u_secret,
            )
            token = cred.get_token(
                "https://graph.microsoft.com/.default"
            ).token
            req_headers = {"Authorization": f"Bearer {token}"}
        except Exception as e:
            return func.HttpResponse(
                json.dumps({
                    "status": "error",
                    "message": "Could not authenticate with the "
                               "supplied credentials.",
                    "detail": str(e),
                }),
                mimetype="application/json",
                status_code=401,
                headers={"Access-Control-Allow-Origin": "*"},
            )
    else:
        req_headers = get_headers()

    # Cost rates reused from the archival product for the
    # dashboard's savings math (public Azure list pricing).
    SP_RATE = 0.20    # $/GB/mo (SharePoint overage)

    try:
        url = (
            f"https://graph.microsoft.com/v1.0/reports/"
            f"getSharePointSiteUsageDetail(period='{period}')"
        )

        # Graph 302-redirects to a CSV blob; requests follows it.
        response = requests.get(url, headers=req_headers)
        response.raise_for_status()

        # Response body is CSV text. Parse into dict rows.
        text = response.content.decode("utf-8-sig")
        reader = csv.DictReader(io.StringIO(text))

        sites = []
        total_bytes = 0
        total_files = 0
        total_active_files = 0

        for row in reader:
            # Column names per Graph CSV schema. Be defensive:
            # the API occasionally shifts header casing/spacing.
            def col(*names, default=""):
                for n in names:
                    if n in row and row[n] != "":
                        return row[n]
                return default

            used_bytes = int(col("Storage Used (Byte)", default="0") or 0)
            file_count = int(col("File Count", default="0") or 0)
            active_files = int(col("Active File Count", default="0") or 0)
            allocated = int(col("Storage Allocated (Byte)", default="0") or 0)

            total_bytes += used_bytes
            total_files += file_count
            total_active_files += active_files

            used_gb = used_bytes / (1024 ** 3)

            raw_url = col("Site URL", "Owner Principal Name")
            raw_owner = col("Owner Display Name", "Owner Principal Name")

            # When the M365 tenant has "Conceal names in reports" enabled,
            # Graph returns 32-char hex hashes instead of real URLs/names.
            # Detect and label them so the frontend can display a clean note.
            import re as _re
            _is_hash = bool(_re.fullmatch(r"[0-9A-F]{32}", raw_url.upper()))
            site_url   = "" if _is_hash else raw_url
            owner_name = "Anonymised (enable report display names in M365 Admin)" \
                         if _is_hash else raw_owner

            sites.append({
                "site_url": site_url,
                "owner": owner_name,
                "anonymised": _is_hash,
                "used_bytes": used_bytes,
                "used_gb": round(used_gb, 2),
                "used_mb": round(used_bytes / (1024 * 1024), 2),
                "allocated_gb": round(allocated / (1024 ** 3), 2),
                "file_count": file_count,
                "active_file_count": active_files,
                "last_activity": col("Last Activity Date"),
                # Rough monthly storage cost at SP overage rate,
                # so the dashboard can rank sites by spend.
                "monthly_cost_usd": round(used_gb * SP_RATE, 2),
            })

        # Largest sites first — that's what the dashboard ranks on.
        sites.sort(key=lambda s: s["used_bytes"], reverse=True)

        total_gb = total_bytes / (1024 ** 3)

        # ── Org-level storage from the dedicated storage trend report ──────
        # getSharePointSiteUsageStorage returns one row per day per Site Type
        # ("SharePoint" / "OneDrive" / "All").  We pick the "SharePoint" rows
        # and keep the highest Storage Used (Byte) value, which corresponds to
        # the most recent report date within the period.
        org_sp_used_bytes = 0
        try:
            storage_url = (
                f"https://graph.microsoft.com/v1.0/reports/"
                f"getSharePointSiteUsageStorage(period='{period}')"
            )
            storage_resp = requests.get(storage_url, headers=req_headers)
            storage_resp.raise_for_status()
            storage_text = storage_resp.content.decode("utf-8-sig")
            storage_reader = csv.DictReader(io.StringIO(storage_text))
            for srow in storage_reader:
                site_type = (srow.get("Site Type") or "").strip().lower()
                if site_type != "sharepoint":
                    continue
                used = int(srow.get("Storage Used (Byte)") or 0)
                if used > org_sp_used_bytes:
                    org_sp_used_bytes = used
        except Exception as e:
            logging.warning(
                f"getSharePointSiteUsageStorage failed ({e}); "
                "falling back to per-site sum."
            )
            org_sp_used_bytes = total_bytes

        # If the storage trend report returned 0 for the SharePoint site type
        # (can happen when the report hasn't refreshed yet, or when the tenant
        # has report anonymisation enabled and the row is suppressed), fall back
        # to the sum of per-site bytes from the detail report.
        if org_sp_used_bytes == 0:
            logging.warning(
                "getSharePointSiteUsageStorage returned 0 for 'sharepoint' "
                "site type — falling back to per-site detail sum."
            )
            org_sp_used_bytes = total_bytes

        org_sp_used_gb = org_sp_used_bytes / (1024 ** 3)

        # ── Tenant quota from licensed seats ──────────────────────────────
        # Microsoft's published formula: 1 TB base + 10 GB × (E3/E5 seats).
        # subscribedSkus requires Organization.Read.All or Directory.Read.All.
        # The call is best-effort — if the permission is missing the quota
        # field is omitted and the frontend shows a graceful "—".
        POOL_SKUS = {"ENTERPRISEPACK", "ENTERPRISEPREMIUM", "SPE_E3", "SPE_E5"}
        seat_count = 0
        quota_source = "formula"
        try:
            skus_resp = requests.get(
                "https://graph.microsoft.com/v1.0/subscribedSkus",
                headers=req_headers
            )
            if skus_resp.status_code == 200:
                for sku in skus_resp.json().get("value", []):
                    if sku.get("skuPartNumber") in POOL_SKUS:
                        seat_count += sku.get("consumedUnits", 0)
            else:
                quota_source = "unavailable"
                logging.warning(
                    f"subscribedSkus returned {skus_resp.status_code}. "
                    "Add Organization.Read.All to the app registration for quota data."
                )
        except Exception as e:
            quota_source = "unavailable"
            logging.warning(f"subscribedSkus failed: {e}")

        org_quota_gb  = 1024 + seat_count * 10   # 1 TB base + 10 GB/seat
        org_unused_gb = max(0.0, org_quota_gb - org_sp_used_gb)
        org_used_pct  = (
            round(org_sp_used_gb / org_quota_gb * 100, 1)
            if org_quota_gb > 0 else 0.0
        )

        summary = {
            "period": period,
            "site_count": len(sites),
            # Authoritative org-wide totals (getSharePointSiteUsageStorage)
            "org_used_gb":   round(org_sp_used_gb, 2),
            "org_quota_gb":  round(org_quota_gb, 2),
            "org_unused_gb": round(org_unused_gb, 2),
            "org_used_pct":  org_used_pct,
            "seat_count":    seat_count,
            "quota_source":  quota_source,
            # Per-site sum cross-check (should match org_used_gb closely)
            "total_used_gb":       round(total_gb, 2),
            "total_used_tb":       round(total_gb / 1024, 3),
            "total_files":         total_files,
            "total_active_files":  total_active_files,
            "total_monthly_cost_usd": round(org_sp_used_gb * SP_RATE, 2),
            "total_yearly_cost_usd":  round(org_sp_used_gb * SP_RATE * 12, 2),
            "sp_rate_per_gb_month":   SP_RATE,
        }

        return func.HttpResponse(
            json.dumps({
                "status": "success",
                "summary": summary,
                "sites": sites,
            }, indent=2),
            mimetype="application/json",
            status_code=200,
            headers={"Access-Control-Allow-Origin": "*"},
        )

    except requests.HTTPError as e:
        # Most common cause: Reports.Read.All not granted, or
        # the app lacks admin consent for it.
        logging.exception("usagemetrics HTTP error")
        return func.HttpResponse(
            json.dumps({
                "status": "error",
                "message": str(e),
                "hint": (
                    "If this is 403, grant 'Reports.Read.All' "
                    "(Application) to the Entra app and admin-consent it."
                ),
            }),
            mimetype="application/json",
            status_code=getattr(e.response, "status_code", 500),
            headers={"Access-Control-Allow-Origin": "*"},
        )

    except Exception as e:
        logging.exception("usagemetrics failed")
        return func.HttpResponse(
            json.dumps({"status": "error", "message": str(e)}),
            mimetype="application/json",
            status_code=500,
            headers={"Access-Control-Allow-Origin": "*"},
        )


# =========================
# DEEP SCAN — fully live per-site analytics
# Goes INSIDE each site's document library, reads real file
# versions + sizes + modified dates. Produces the numbers the
# usage report cannot: real avg versions/file, real version
# (bloat) storage, real cold files (>90 days). No estimates.
#
# Trade-off: this is slower than usagemetrics because it walks
# files and their version history. Capped to keep it bounded.
# =========================
@app.route(route="deepscan", methods=["GET", "POST", "OPTIONS"])
def deepscan(req: func.HttpRequest) -> func.HttpResponse:
    import datetime

    if req.method == "OPTIONS":
        return func.HttpResponse(
            "", status_code=204,
            headers={
                "Access-Control-Allow-Origin": "*",
                "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
                "Access-Control-Allow-Headers": "Content-Type",
            },
        )

    body = {}
    if req.method == "POST":
        try:
            body = req.get_json()
        except ValueError:
            body = {}

    def _p(*names):
        for n in names:
            v = (req.params.get(n) or body.get(n) or "").strip()
            if v:
                return v
        return ""

    u_tenant = _p("tenant_id", "tenantId", "tenant")
    u_client = _p("client_id", "clientId", "client")
    u_secret = _p("client_secret", "clientSecret", "secret")
    # Safety caps so a huge tenant can't run forever.
    try:
        max_sites = int(_p("max_sites") or "25")
    except ValueError:
        max_sites = 25
    try:
        max_files = int(_p("max_files_per_site") or "200")
    except ValueError:
        max_files = 200

    SP_RATE = 0.20      # $/GB/mo
    ADLS_COOL = 0.003   # $/GB/mo
    COLD_DAYS = 90

    try:
        if u_tenant and u_client and u_secret:
            cred = ClientSecretCredential(
                tenant_id=u_tenant, client_id=u_client,
                client_secret=u_secret,
            )
            token = cred.get_token(
                "https://graph.microsoft.com/.default").token
        else:
            token = get_graph_token()
    except Exception as e:
        return func.HttpResponse(
            json.dumps({"status": "error",
                        "message": "Auth failed", "detail": str(e)}),
            mimetype="application/json", status_code=401,
            headers={"Access-Control-Allow-Origin": "*"})

    H = {"Authorization": f"Bearer {token}"}
    now = datetime.datetime.now(datetime.timezone.utc)

    def g(url):
        r = requests.get(url, headers=H)
        if r.status_code != 200:
            return None
        return r.json()

    try:
        # 1) Enumerate sites in the tenant.
        sites_resp = g("https://graph.microsoft.com/v1.0/sites?search=*")
        if sites_resp is None:
            return func.HttpResponse(
                json.dumps({"status": "error",
                            "message": "Could not list sites. Check "
                            "Sites.Read.All is granted."}),
                mimetype="application/json", status_code=403,
                headers={"Access-Control-Allow-Origin": "*"})

        all_sites = sites_resp.get("value", [])[:max_sites]

        out_sites = []
        tot_used = tot_version = tot_cold = tot_active = 0
        tot_files = tot_versions = 0

        for site in all_sites:
            site_id = site.get("id")
            site_name = site.get("displayName") or site.get("name") or "Site"
            if not site_id:
                continue

            drives = g(f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives")
            if not drives:
                continue

            s_used = s_version = s_cold = s_active = 0
            s_files = s_versions = 0

            for drive in drives.get("value", []):
                drive_id = drive.get("id")
                if not drive_id:
                    continue
                root = g(f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root/children")
                if not root:
                    continue

                count = 0
                for item in root.get("value", []):
                    if "file" not in item:
                        continue          # skip folders (shallow scan)
                    if count >= max_files:
                        break
                    count += 1
                    size = item.get("size", 0) or 0
                    s_used += size
                    s_files += 1

                    # Cold? based on last modified.
                    lm = item.get("lastModifiedDateTime")
                    if lm:
                        try:
                            dt = datetime.datetime.fromisoformat(
                                lm.replace("Z", "+00:00"))
                            if (now - dt).days > COLD_DAYS:
                                s_cold += size
                            else:
                                s_active += size
                        except Exception:
                            s_active += size
                    else:
                        s_active += size

                    # Real versions for this file.
                    vers = g(f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item['id']}/versions")
                    if vers:
                        vlist = vers.get("value", [])
                        s_versions += len(vlist)
                        # Older versions (beyond the current one) = bloat.
                        if len(vlist) > 1:
                            older = sorted(
                                vlist,
                                key=lambda v: v.get("lastModifiedDateTime", ""),
                                reverse=True)[1:]
                            s_version += sum(v.get("size", 0) or 0 for v in older)

            if s_files == 0:
                continue

            avg_ver = round(s_versions / s_files, 1) if s_files else 0
            out_sites.append({
                "name": site_name,
                "used_gb": round(s_used / (1024**3), 4),
                "version_gb": round(s_version / (1024**3), 4),
                "cold_gb": round(s_cold / (1024**3), 4),
                "active_gb": round(s_active / (1024**3), 4),
                "file_count": s_files,
                "avg_versions": avg_ver,
            })
            tot_used += s_used
            tot_version += s_version
            tot_cold += s_cold
            tot_active += s_active
            tot_files += s_files
            tot_versions += s_versions

        gb = lambda b: round(b / (1024**3), 4)
        total_gb = gb(tot_used)
        version_gb = gb(tot_version)
        archivable_gb = version_gb + gb(tot_cold)
        monthly_saving = archivable_gb * (SP_RATE - ADLS_COOL)

        summary = {
            "sites_scanned": len(out_sites),
            "total_used_gb": total_gb,
            "version_storage_gb": version_gb,
            "cold_storage_gb": gb(tot_cold),
            "active_storage_gb": gb(tot_active),
            "total_files": tot_files,
            "total_versions": tot_versions,
            "avg_versions_per_file": round(tot_versions / tot_files, 1) if tot_files else 0,
            "archivable_gb": round(archivable_gb, 4),
            "monthly_saving_usd": round(monthly_saving, 2),
            "annual_saving_usd": round(monthly_saving * 12, 2),
        }

        return func.HttpResponse(
            json.dumps({"status": "success",
                        "summary": summary, "sites": out_sites}, indent=2),
            mimetype="application/json", status_code=200,
            headers={"Access-Control-Allow-Origin": "*"})

    except Exception as e:
        logging.exception("deepscan failed")
        return func.HttpResponse(
            json.dumps({"status": "error", "message": str(e)}),
            mimetype="application/json", status_code=500,
            headers={"Access-Control-Allow-Origin": "*"})


# =========================
# MAIN FUNCTION
# =========================
@app.route(route="sharepointfunction")
def sharepointfunction(
    req: func.HttpRequest
) -> func.HttpResponse:

    logging.info(
        "SharePoint Version Archival Started"
    )

    try:

        # How many latest versions to keep in SharePoint.
        # Everything older is copied to ADLS and DELETED from SharePoint.
        try:
            keep_latest = int(req.params.get("keep_latest", "2"))
        except ValueError:
            keep_latest = 2

        if keep_latest < 1:
            keep_latest = 1

        # Optional: archive a single file only (used by the UI button).
        # If omitted, the whole library is processed (scheduled run).
        single_file = req.params.get("file_name")

        if single_file:
            headers = get_headers()
            file_url = _file_path_url(single_file)
            file_resp = requests.get(file_url, headers=headers)
            if file_resp.status_code != 200:
                return func.HttpResponse(
                    json.dumps({
                        "status": "error",
                        "message": f"File not found: {single_file}"
                    }),
                    mimetype="application/json",
                    status_code=404
                )
            files = [file_resp.json()]
        else:
            files = list_files()

        results = []

        for file in files:

            # Skip folders
            if "file" not in file:
                continue

            file_id = file["id"]
            file_name = file["name"]

            logging.info(
                f"Processing File: {file_name} "
                f"(keep_latest={keep_latest})"
            )

            file_result = {
                "file_name": file_name,
                "keep_latest": keep_latest,
                "kept_versions": [],
                "archived_versions": []
            }

            # =========================
            # GET FILE VERSIONS
            # Graph returns versions newest-first.
            # versions[:keep_latest]  -> stay in SharePoint
            # versions[keep_latest:]  -> copy to ADLS + delete from SP
            # =========================
            versions = get_versions(file_id)

            versions_to_keep = versions[:keep_latest]
            versions_to_archive = versions[keep_latest:]

            file_result["kept_versions"] = [
                v["id"] for v in versions_to_keep
            ]

            for version in versions_to_archive:

                version_id = version["id"]

                logging.info(
                    f"Archiving Version: {version_id}"
                )

                version_url = (
                    f"https://graph.microsoft.com/v1.0/sites/"
                    f"{get_site_id()}/drive/items/"
                    f"{file_id}/versions/"
                    f"{version_id}/content"
                )

                version_data = download_bytes(
                    version_url
                )

                if not version_data:
                    file_result["archived_versions"].append({
                        "version_id": version_id,
                        "status": "download_failed"
                    })
                    continue

                safe_version = (
                    version_id.replace(".", "_")
                )

                version_file = (
                    f"{safe_version}_{file_name}"
                )

                adls_path = upload_to_adls(
                    "versions",
                    version_file,
                    version_data
                )

                # =========================
                # DELETE FROM SHAREPOINT
                # This is what actually saves storage space.
                # =========================
                delete_url = (
                    f"https://graph.microsoft.com/v1.0/sites/"
                    f"{get_site_id()}/drive/items/"
                    f"{file_id}/versions/{version_id}"
                )

                delete_response = requests.delete(
                    delete_url,
                    headers=get_headers()
                )

                deleted_from_sp = delete_response.status_code in (
                    200, 204
                )

                file_result["archived_versions"].append({
                    "version_id": version_id,
                    "status": "archived",
                    "adls_path": adls_path,
                    "size": len(version_data),
                    "deleted_from_sharepoint": deleted_from_sp,
                    "delete_status_code": delete_response.status_code
                })

            results.append(file_result)

        return func.HttpResponse(
            json.dumps({
                "status": "success",
                "files_processed": len(results),
                "results": results
            }, indent=2),
            mimetype="application/json",
            status_code=200
        )

    except Exception as e:

        logging.error(str(e))

        return func.HttpResponse(
            json.dumps({
                "status": "error",
                "message": str(e)
            }),
            mimetype="application/json",
            status_code=500
        )
    

# ===========================================
#===============================================================
#========================================================
# =========================
# RESTORE VERSION FUNCTION
# ==========================================
# SAFE VERSION RESTORE API
# ==========================================

@app.route(route="listversions")
def listversions(req: func.HttpRequest) -> func.HttpResponse:

    try:

        file_name = req.params.get("file_name")

        if not file_name:
            return func.HttpResponse(
                json.dumps({"status": "error", "message": "file_name required"}),
                mimetype="application/json",
                status_code=400
            )

        # ==========================================
        # GET LIVE SHAREPOINT VERSIONS VIA GRAPH
        # ==========================================

        token = get_graph_token()
        headers = {"Authorization": f"Bearer {token}"}

        # Find the file item ID
        file_url = _file_path_url(file_name)
        file_response = requests.get(file_url, headers=headers)
        file_data = file_response.json()
        file_id = file_data.get("id")

        sp_versions = []
        if file_id:
            versions_url = (
                f"https://graph.microsoft.com/v1.0/sites/"
                f"{get_site_id()}/drive/items/{file_id}/versions"
            )
            versions_response = requests.get(versions_url, headers=headers)
            sp_versions = versions_response.json().get("value", [])

        # ==========================================
        # GET ARCHIVED VERSIONS FROM ADLS
        # ==========================================

        service_client = DataLakeServiceClient.from_connection_string(ADLS_CONN_STRING)
        file_system_client = service_client.get_file_system_client(FILE_SYSTEM)
        directory_client = file_system_client.get_directory_client("versions")

        archived_versions = {}
        suffix = f"_{file_name}"
        try:
            paths = file_system_client.get_paths(path="versions")
            for path in paths:
                path_name = path.name.split("/")[-1]
                if path_name.endswith(suffix):
                    safe_version = path_name[: -len(suffix)]
                    version_id = safe_version.replace("_", ".")
                    archived_versions[version_id] = {
                        "name": path_name,
                        "size": path.content_length or 0
                    }
        except Exception:
            pass

        # ==========================================
        # MERGE: SP live versions + ADLS archived versions
        # ==========================================

        sp_version_ids = set()
        result_versions = []

        for v in sp_versions:
            vid = v.get("id", "")
            sp_version_ids.add(vid)
            result_versions.append({
                "label": vid,
                "modifiedBy": (v.get("lastModifiedBy") or {}).get("user", {}).get("displayName", "Unknown"),
                "modifiedAt": (v.get("lastModifiedDateTime") or "")[:10],
                "sizeMB": round((v.get("size") or 0) / (1024 * 1024), 2),
                "comment": v.get("fields", {}).get("Comment", "") if v.get("fields") else "",
                "isArchived": vid in archived_versions,
            })

        # Add versions that exist only in ADLS (fully archived, removed from SharePoint)
        for vid, adls_info in archived_versions.items():
            if vid not in sp_version_ids:
                result_versions.append({
                    "label": vid,
                    "modifiedBy": "Archived",
                    "modifiedAt": "",
                    "sizeMB": round(adls_info["size"] / (1024 * 1024), 2),
                    "comment": "",
                    "isArchived": True,
                })

        # Sort by version number descending
        def version_sort_key(v):
            try:
                return float(v["label"])
            except Exception:
                return 0.0

        result_versions.sort(key=version_sort_key, reverse=True)

        # =========================
        # COST SAVINGS SUMMARY
        # Rough $/GB rates (public Azure list pricing, May 2026):
        #   SharePoint overage : $0.20  per GB/month
        #   ADLS Cool (LRS)    : $0.01  per GB/month
        # Net per-GB saving = $0.19/month per archived GB.
        # =========================
        SP_RATE_PER_GB_MONTH = 0.20
        ADLS_RATE_PER_GB_MONTH = 0.01

        archived_bytes_total = 0
        live_bytes_total = 0
        for v in result_versions:
            size_b = (v.get("sizeMB") or 0) * 1024 * 1024
            if v.get("isArchived"):
                archived_bytes_total += size_b
            else:
                live_bytes_total += size_b

        archived_gb = archived_bytes_total / (1024 ** 3)
        net_rate = SP_RATE_PER_GB_MONTH - ADLS_RATE_PER_GB_MONTH
        monthly_saving = archived_gb * net_rate
        yearly_saving = monthly_saving * 12

        savings = {
            "archived_bytes": int(archived_bytes_total),
            "live_bytes": int(live_bytes_total),
            "archived_mb": round(archived_bytes_total / (1024 * 1024), 2),
            "monthly_saving_usd": round(monthly_saving, 4),
            "yearly_saving_usd": round(yearly_saving, 4),
            "sp_rate_per_gb_month": SP_RATE_PER_GB_MONTH,
            "adls_rate_per_gb_month": ADLS_RATE_PER_GB_MONTH
        }

        return func.HttpResponse(
            json.dumps({
                "status": "success",
                "versions": result_versions,
                "savings": savings
            }, indent=2),
            mimetype="application/json",
            status_code=200
        )

    except Exception as e:
        logging.exception("listversions failed")
        return func.HttpResponse(
            json.dumps({"status": "error", "message": str(e)}),
            mimetype="application/json",
            status_code=500
        )


@app.route(route="restoreversion")
def restoreversion(req: func.HttpRequest) -> func.HttpResponse:

    import requests
    import json
    import logging
    import time

    try:

        # ==========================================
        # REQUEST PARAMS
        # ==========================================

        file_name = req.params.get("file_name")
        version_id = req.params.get("version_id")

        if not file_name or not version_id:

            return func.HttpResponse(
                json.dumps({
                    "status": "error",
                    "message": "file_name and version_id required"
                }),
                mimetype="application/json",
                status_code=400
            )

        logging.info(
            f"Starting restore for "
            f"{file_name} version {version_id}"
        )

        # ==========================================
        # GRAPH TOKEN
        # ==========================================

        token = get_graph_token()

        headers_json = {
            "Authorization": f"Bearer {token}"
        }

        headers_upload = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/octet-stream"
        }

        # ==========================================
        # DOWNLOAD ARCHIVED VERSION FROM ADLS
        # ==========================================

        service_client = DataLakeServiceClient.from_connection_string(
            ADLS_CONN_STRING
        )

        file_system_client = (
            service_client.get_file_system_client(FILE_SYSTEM)
        )

        archived_file_path = (
            f"versions/"
            f"{version_id.replace('.', '_')}_{file_name}"
        )

        logging.info(
            f"Reading archived file: "
            f"{archived_file_path}"
        )

        file_client = file_system_client.get_file_client(
            archived_file_path
        )

        archived_bytes = (
            file_client.download_file().readall()
        )

        # ==========================================
        # OVERWRITE ORIGINAL FILE DIRECTLY
        # Uploading to the existing file path creates a new
        # version in place (no temp file needed). SharePoint
        # may briefly lock the file (resourceLocked); retry
        # with backoff before giving up.
        # ==========================================

        original_upload_url = _file_path_url(file_name, ":/content")

        logging.info("Updating original SharePoint file")

        max_attempts = 5
        restore_response = None

        for attempt in range(1, max_attempts + 1):
            restore_response = requests.put(
                original_upload_url,
                headers=headers_upload,
                data=archived_bytes,
                timeout=300
            )

            if restore_response.status_code in (200, 201):
                break

            # Retry only on lock; other errors fail fast.
            is_locked = (
                restore_response.status_code in (423, 409)
                or "resourceLocked" in restore_response.text
                or "locked" in restore_response.text.lower()
            )

            logging.warning(
                f"Restore attempt {attempt} failed "
                f"(status {restore_response.status_code}, "
                f"locked={is_locked})"
            )

            if not is_locked or attempt == max_attempts:
                break

            # Exponential-ish backoff: 5s, 10s, 15s, 20s
            time.sleep(5 * attempt)

        if restore_response.status_code not in (200, 201):
            return func.HttpResponse(
                json.dumps({
                    "status": "error",
                    "message": (
                        "Final restore failed. The file may be open "
                        "in Excel/Word — close it and try again."
                    ),
                    "graph_status": restore_response.status_code,
                    "graph_response": restore_response.text
                }, indent=2),
                mimetype="application/json",
                status_code=500
            )

        logging.info("Original file restored successfully")

        return func.HttpResponse(
            json.dumps({
                "status": "success",
                "message": "Archived version restored successfully",
                "file_name": file_name,
                "restored_version": version_id,
                "new_sharepoint_version_created": True,
                "adls_archive_preserved": True
            }, indent=2),
            mimetype="application/json",
            status_code=200
        )

    except Exception as e:

        logging.exception("Restore failed")

        return func.HttpResponse(
            json.dumps({
                "status": "error",
                "message": str(e)
            }, indent=2),
            mimetype="application/json",
            status_code=500
        )


# ==========================================
# PREVIEW ARCHIVED VERSION
# Streams the archived file bytes back to the
# browser. For Excel files we return an
# Office Online embed URL instead so it can be
# viewed inline in the version history modal.
# ==========================================
@app.route(route="previewversion")
def previewversion(req: func.HttpRequest) -> func.HttpResponse:

    import mimetypes
    import urllib.parse

    try:

        file_name = req.params.get("file_name")
        version_id = req.params.get("version_id")
        mode = (req.params.get("mode") or "download").lower()

        if not file_name or not version_id:
            return func.HttpResponse(
                json.dumps({
                    "status": "error",
                    "message": "file_name and version_id required"
                }),
                mimetype="application/json",
                status_code=400
            )

        archived_file_path = (
            f"versions/"
            f"{version_id.replace('.', '_')}_{file_name}"
        )

        service_client = DataLakeServiceClient.from_connection_string(
            ADLS_CONN_STRING
        )

        file_system_client = (
            service_client.get_file_system_client(FILE_SYSTEM)
        )

        file_client = file_system_client.get_file_client(
            archived_file_path
        )

        archived_bytes = (
            file_client.download_file().readall()
        )

        # =========================
        # MODE: office (Excel/Word/PPT preview URL)
        # Returns an Office Online viewer URL the
        # frontend can embed in an iframe.
        # =========================
        if mode == "office":

            # Re-upload to a temp location in SharePoint so
            # Office Online can render it. The temp file is
            # marked with a PREVIEW_ prefix so cleanup is easy.
            token = get_graph_token()

            headers_upload = {
                "Authorization": f"Bearer {token}",
                "Content-Type": "application/octet-stream"
            }

            preview_name = (
                f"PREVIEW_{version_id.replace('.', '_')}_{file_name}"
            )

            upload_url = _file_path_url(preview_name, ":/content")

            upload_response = requests.put(
                upload_url,
                headers=headers_upload,
                data=archived_bytes,
                timeout=300
            )

            if upload_response.status_code not in (200, 201):
                return func.HttpResponse(
                    json.dumps({
                        "status": "error",
                        "message": "Preview upload failed",
                        "graph_response": upload_response.text
                    }, indent=2),
                    mimetype="application/json",
                    status_code=500
                )

            item = upload_response.json()
            item_id = item.get("id")

            # Ask Graph for an embeddable view link
            preview_url_endpoint = (
                f"https://graph.microsoft.com/v1.0/sites/"
                f"{get_site_id()}/drive/items/"
                f"{item_id}/preview"
            )

            preview_response = requests.post(
                preview_url_endpoint,
                headers={
                    "Authorization": f"Bearer {token}",
                    "Content-Type": "application/json"
                },
                json={}
            )

            embed_url = None
            if preview_response.status_code == 200:
                embed_url = preview_response.json().get("getUrl")

            return func.HttpResponse(
                json.dumps({
                    "status": "success",
                    "embed_url": embed_url,
                    "preview_file": preview_name,
                    "preview_item_id": item_id,
                    "size": len(archived_bytes)
                }, indent=2),
                mimetype="application/json",
                status_code=200
            )

        # =========================
        # MODE: download (default)
        # Streams raw bytes so the browser can open
        # the file in Excel / native handler.
        # =========================
        content_type, _ = mimetypes.guess_type(file_name)
        if not content_type:
            content_type = "application/octet-stream"

        safe_file_name = urllib.parse.quote(file_name)

        return func.HttpResponse(
            body=archived_bytes,
            status_code=200,
            mimetype=content_type,
            headers={
                "Content-Disposition": (
                    f"attachment; filename*=UTF-8''{safe_file_name}"
                ),
                "Access-Control-Allow-Origin": "*"
            }
        )

    except Exception as e:

        logging.exception("Preview failed")

        return func.HttpResponse(
            json.dumps({
                "status": "error",
                "message": str(e)
            }, indent=2),
            mimetype="application/json",
            status_code=500
        )


# ==========================================
# CLEANUP PREVIEW TEMP FILES
# Deletes any PREVIEW_* temp files created
# by office-mode previews. Call this from the
# frontend when the user closes the panel.
# ==========================================
@app.route(route="cleanuppreview")
def cleanuppreview(req: func.HttpRequest) -> func.HttpResponse:

    try:

        preview_item_id = req.params.get("preview_item_id")

        if not preview_item_id:
            return func.HttpResponse(
                json.dumps({
                    "status": "error",
                    "message": "preview_item_id required"
                }),
                mimetype="application/json",
                status_code=400
            )

        token = get_graph_token()

        delete_url = (
            f"https://graph.microsoft.com/v1.0/sites/"
            f"{get_site_id()}/drive/items/"
            f"{preview_item_id}"
        )

        response = requests.delete(
            delete_url,
            headers={"Authorization": f"Bearer {token}"}
        )

        return func.HttpResponse(
            json.dumps({
                "status": "success",
                "deleted": response.status_code in (200, 204),
                "status_code": response.status_code
            }),
            mimetype="application/json",
            status_code=200
        )

    except Exception as e:

        logging.exception("Cleanup failed")

        return func.HttpResponse(
            json.dumps({
                "status": "error",
                "message": str(e)
            }),
            mimetype="application/json",
            status_code=500
        )
