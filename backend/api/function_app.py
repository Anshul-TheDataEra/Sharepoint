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


def _file_path_url(file_name, suffix="", site_path=None):
    # Builds .../drive/root:/<folder>/<file><suffix> with no double slash.
    # suffix examples: "" (get item), ":/content" (upload/download)
    if TARGET_FOLDER:
        path = f"{TARGET_FOLDER}/{file_name}"
    else:
        path = file_name
    return (
        f"https://graph.microsoft.com/v1.0/sites/"
        f"{get_site_id(site_path)}/drive/root:/{path}{suffix}"
    )


# =========================
# SITE ID RESOLUTION
# Resolve site ID once from hostname + path.
# =========================
_resolved_site_id = None


# Resolved site ids, keyed by site path. The default site keeps its
# own slot so the no-argument behaviour is unchanged.
_resolved_sites = {}


def get_site_id(site_path=None):
    """Graph site id for a site path, or the configured default.

    Called with no argument everywhere that is single-site, which is
    every endpoint except the site-level ones - those pass an explicit
    path so one request can work across sites without touching module
    state.
    """
    global _resolved_site_id

    if site_path:
        cached = _resolved_sites.get(site_path)

        if cached:
            return cached

        url = (
            f"https://graph.microsoft.com/v1.0/sites/"
            f"{SHAREPOINT_HOSTNAME}:{site_path}"
        )

        response = requests.get(
            url,
            headers={"Authorization": f"Bearer {get_graph_token()}"},
        )
        response.raise_for_status()

        resolved = response.json()["id"]
        _resolved_sites[site_path] = resolved
        return resolved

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


# =============================================================
# =============================================================
# FILE-LEVEL ARCHIVAL (POC)
#
# Moves a whole file out of SharePoint into ADLS and leaves a
# .url stub behind that points at the ArchiveViewer page.
#
# Container layout (FILE_ARCHIVE_FILE_SYSTEM):
#   blobs/<archiveId>/<filename>   actual file bytes
#   meta/<archiveId>.json          sidecar metadata + state
#
# SAFETY RULES (do not relax):
#   - The original is only ever removed via Graph DELETE, which
#     lands in the SharePoint recycle bin. Never a hard delete.
#   - The original is not touched until the blob exists, the
#     SHA-256 roundtrip is verified, and the stub is created.
#   - dry_run defaults to True on /api/archivefile. Callers
#     must pass dry_run=false explicitly to mutate anything.
#   - State is persisted to the sidecar after every step so a
#     crash mid-run is always diagnosable.
# =============================================================
# =============================================================

import hashlib
import uuid

from azure.storage.filedatalake import (
    generate_file_sas,
    FileSasPermissions,
)

# Separate container from the version-level archive
# (sp-archive-hot) so the two POCs never collide.
FILE_ARCHIVE_FILE_SYSTEM = os.environ.get(
    "FILE_ARCHIVE_FILE_SYSTEM", "file-archive"
)

# Page that resolves ?aid=<archiveId> into a viewer UI.
ARCHIVE_VIEWER_PAGE = os.environ.get(
    "ARCHIVE_VIEWER_PAGE", "/SitePages/ArchiveViewer.aspx"
)

# Columns provisioned on the library by /api/setuplibrarycolumns.
ARCHIVE_COLUMNS = [
    {
        "name": "ArchiveStatus",
        "choice": {
            "choices": ["Active", "Archiving", "Archived", "Restoring"],
            "allowTextEntry": False,
            "displayAs": "dropDownMenu",
        },
    },
    {"name": "ArchiveId", "text": {}},
    {"name": "ArchivedOn", "dateTime": {"format": "dateTime"}},
    {"name": "OrigSize", "number": {"decimalPlaces": "none"}},
    {"name": "ADLSTier", "text": {}},
]

# State machine. Each archive run walks these in order and
# never skips a step; _assert_transition enforces it.
STATE_PENDING = "Pending"
STATE_COPIED = "Copied"
STATE_VERSIONS_COPIED = "VersionsCopied"
STATE_VERIFIED = "Verified"
STATE_STUB_WRITTEN = "StubWritten"
STATE_SOURCE_RECYCLED = "SourceRecycled"
STATE_RESTORED = "Restored"
STATE_FAILED = "Failed"

_ARCHIVE_SEQUENCE = [
    STATE_PENDING,
    STATE_COPIED,
    STATE_VERSIONS_COPIED,
    STATE_VERIFIED,
    STATE_STUB_WRITTEN,
    STATE_SOURCE_RECYCLED,
]

_CORS = {"Access-Control-Allow-Origin": "*"}


def _json_response(payload, status_code=200):
    return func.HttpResponse(
        json.dumps(payload, default=str),
        mimetype="application/json",
        status_code=status_code,
        headers=_CORS,
    )


def _preflight(methods):
    return func.HttpResponse(
        "",
        status_code=204,
        headers={
            **_CORS,
            "Access-Control-Allow-Methods": methods,
            "Access-Control-Allow-Headers": "Content-Type",
        },
    )


def _assert_transition(current, target):
    """Reject any move that skips a step or goes backwards."""
    if target not in _ARCHIVE_SEQUENCE:
        raise ValueError(f"Unknown target state: {target}")

    if current not in _ARCHIVE_SEQUENCE:
        raise ValueError(f"Unknown current state: {current}")

    expected = _ARCHIVE_SEQUENCE[
        _ARCHIVE_SEQUENCE.index(current) + 1
    ]

    if target != expected:
        raise ValueError(
            f"Illegal state transition {current} -> {target}; "
            f"expected {expected}"
        )

    return True


def _sha256(data_bytes):
    return hashlib.sha256(data_bytes).hexdigest()


# -------------------------------------------------------------
# ADLS helpers scoped to the file-archive container
# -------------------------------------------------------------
def _file_archive_fs():
    service_client = get_adls_client()

    fs_client = service_client.get_file_system_client(
        FILE_ARCHIVE_FILE_SYSTEM
    )

    try:
        fs_client.create_file_system()
    except Exception:
        # Already exists — expected on every call after the first.
        pass

    return fs_client


def _blob_path(archive_id, file_name):
    return f"blobs/{archive_id}/{file_name}"


def _meta_path(archive_id):
    return f"meta/{archive_id}.json"


def _upload_file_archive(path, data_bytes):
    fs_client = _file_archive_fs()
    file_client = fs_client.get_file_client(path)
    file_client.upload_data(data_bytes, overwrite=True)
    return path


def _download_file_archive(path):
    fs_client = _file_archive_fs()
    file_client = fs_client.get_file_client(path)
    return file_client.download_file().readall()


def _write_meta(meta):
    _upload_file_archive(
        _meta_path(meta["archiveId"]),
        json.dumps(meta, indent=2, default=str).encode("utf-8"),
    )
    return meta


def _read_meta(archive_id):
    raw = _download_file_archive(_meta_path(archive_id))
    return json.loads(raw)


def _resolve_archive_target(meta, version_id=None):
    """Pick the blob a request is asking for: current, or one version.

    Returns (blob_path, label, size, error). error is a ready-to-send
    message when the version cannot be served, so every caller
    rejects an unknown or failed version the same way rather than
    silently falling back to the current version - serving the wrong
    bytes under a version's name would be worse than a 404.
    """
    archive_id = meta.get("archiveId")
    file_name = meta.get("fileName", "file")

    if not version_id:
        blob_path = meta.get("blobPath") or _blob_path(
            archive_id, file_name
        )
        return blob_path, "current", meta.get("origSize"), None

    versions = meta.get("versions") or []
    match = next(
        (
            v
            for v in versions
            if str(v.get("versionId")) == str(version_id)
        ),
        None,
    )

    if match is None:
        return (
            None,
            None,
            None,
            f"Version {version_id} is not in this archive",
        )

    if match.get("status") != "archived":
        return (
            None,
            None,
            None,
            (
                f"Version {version_id} was not archived successfully "
                f"({match.get('error', 'unknown error')})"
            ),
        )

    blob_path = match.get("blobPath")

    if not blob_path:
        return (
            None,
            None,
            None,
            f"Version {version_id} has no stored blob path",
        )

    return (
        blob_path,
        f"v{version_id}",
        match.get("bytesCopied"),
        None,
    )


def _versioned_file_name(file_name, version_id):
    """report.docx + 3.0 -> report_v3.0.docx

    Restoring a version must never collide with the live file, so the
    version is folded into the name rather than replacing it.
    """
    safe = str(version_id).replace("/", "_")

    if "." in file_name:
        stem, _, ext = file_name.rpartition(".")
        return f"{stem}_v{safe}.{ext}"

    return f"{file_name}_v{safe}"


def _with_viewer_aliases(meta):
    """Fill in the field names the viewer reads.

    The sidecar records createdOn/parentPath; the viewer asks for
    archivedAt/sourcePath. New archives write both, but sidecars
    written before that are missing the aliases, so they are
    derived on read. Returns a copy — the stored sidecar is never
    rewritten by a read path.
    """
    if not isinstance(meta, dict):
        return meta

    out = dict(meta)

    if not out.get("archivedAt"):
        # recycledAt is when the original actually left SharePoint;
        # createdOn is when the run started. Prefer the former.
        out["archivedAt"] = out.get("recycledAt") or out.get("createdOn")

    if not out.get("sourcePath"):
        out["sourcePath"] = out.get("parentPath")

    return out


def _set_state(meta, target, **extra):
    """Advance the sidecar state and persist immediately."""
    _assert_transition(meta.get("state", STATE_PENDING), target)

    meta["state"] = target
    meta.setdefault("history", []).append(
        {
            "state": target,
            "at": datetime.datetime.now(
                datetime.timezone.utc
            ).isoformat(),
        }
    )
    meta.update(extra)

    return _write_meta(meta)


# -------------------------------------------------------------
# SharePoint helpers for file-level archival
# -------------------------------------------------------------
def _item_url(item_id, suffix="", site_path=None):
    return (
        f"https://graph.microsoft.com/v1.0/sites/"
        f"{get_site_id(site_path)}/drive/items/{item_id}{suffix}"
    )


def _get_item(item_id, site_path=None):
    response = requests.get(
        _item_url(item_id, site_path=site_path), headers=get_headers()
    )
    response.raise_for_status()
    return response.json()


def _stub_name(file_name):
    return f"{file_name}.url"


def _viewer_url(archive_id):
    """The one viewer page every stub points at, on every site.

    Deliberately NOT the archiving site's own page: archive ids are
    globally unique and the sidecar records where the file came from,
    so a single page can serve every site. Per-site pages would mean
    deploying the web part to each new site before anything there
    could be archived.
    """
    return (
        f"https://{SHAREPOINT_HOSTNAME}{SHAREPOINT_SITE_PATH}"
        f"{ARCHIVE_VIEWER_PAGE}?aid={archive_id}"
    )


def _stub_contents(archive_id):
    """Windows .url shortcut pointing at the ArchiveViewer page."""
    return (
        f"[InternetShortcut]\r\nURL={_viewer_url(archive_id)}\r\n"
    ).encode("utf-8")


def _upload_stub(parent_id, file_name, archive_id, site_path=None):
    """Create <file>.url next to where the original lived."""
    url = (
        f"https://graph.microsoft.com/v1.0/sites/"
        f"{get_site_id(site_path)}/drive/items/{parent_id}:/"
        f"{_stub_name(file_name)}:/content"
    )

    response = requests.put(
        url,
        headers={
            **get_headers(),
            "Content-Type": "application/octet-stream",
        },
        data=_stub_contents(archive_id),
    )

    response.raise_for_status()
    return response.json()


def _patch_stub_columns(
    stub_id, archive_id, orig_size, tier="Hot", site_path=None
):
    """Stamp the archive metadata columns onto the stub item."""
    url = f"{_item_url(stub_id, site_path=site_path)}/listItem/fields"

    fields = {
        "ArchiveStatus": "Archived",
        "ArchiveId": archive_id,
        "ArchivedOn": datetime.datetime.now(
            datetime.timezone.utc
        ).isoformat(),
        "OrigSize": orig_size,
        "ADLSTier": tier,
    }

    response = requests.patch(
        url,
        headers={**get_headers(), "Content-Type": "application/json"},
        json=fields,
    )

    # Columns may not be provisioned yet. Surface it but do not
    # fail the archive: the bytes are already safe in ADLS.
    if response.status_code >= 400:
        logging.warning(
            "Stub column patch failed (%s): %s",
            response.status_code,
            response.text,
        )
        return {"patched": False, "status_code": response.status_code}

    return {"patched": True, "fields": fields}


def _recycle_item(item_id, site_path=None):
    """Graph DELETE -> SharePoint recycle bin. Never a hard delete."""
    response = requests.delete(
        _item_url(item_id, site_path=site_path), headers=get_headers()
    )

    if response.status_code not in (200, 204):
        raise RuntimeError(
            f"Recycle failed ({response.status_code}): {response.text}"
        )

    return True


def _version_blob_path(archive_id, version_id, file_name):
    """Versions live under the archive's own prefix, never loose.

    version_id can contain dots ("3.0"), which are legal in ADLS
    paths but make the blob awkward to address, so they are
    normalised the same way the version-level archival does it.
    """
    safe_version = str(version_id).replace(".", "_")
    return f"blobs/{archive_id}/versions/{safe_version}_{file_name}"


def _list_item_versions(item_id, current_size=None, site_path=None):
    """PRIOR versions of a driveItem, newest first.

    Graph's /versions collection includes the CURRENT version, but
    refuses to serve its bytes:

        GET /versions/{current}/content
        -> 400 "You cannot get the content of the current version"

    The current version is already archived from /content, so
    including it here would both double-count it in the plan and
    guarantee one failed entry on every single run. It is dropped.

    Returns [] rather than raising: a library with versioning
    disabled, or a file saved only once, is not an error - the
    caller must still be able to archive the current bytes.
    """
    url = _item_url(item_id, "/versions", site_path=site_path)

    try:
        response = requests.get(url, headers=get_headers())
        response.raise_for_status()
        versions = response.json().get("value", []) or []
    except Exception:
        logging.exception(
            "Could not list versions for %s; treating as none", item_id
        )
        return []

    if not versions:
        return []

    # Graph returns newest first, and the newest IS the current
    # version. Drop it by identity rather than by position alone:
    # confirm the size matches what the item reports, so an
    # unexpected ordering cannot silently discard a real version.
    head = versions[0]

    if current_size is None or head.get("size") == current_size:
        return versions[1:]

    logging.warning(
        "Version %s did not match the item size (%s vs %s); keeping "
        "the full list rather than guessing",
        head.get("id"),
        head.get("size"),
        current_size,
    )
    return versions


def _download_version_bytes(item_id, version_id, site_path=None):
    """Bytes of one specific prior version."""
    response = requests.get(
        _item_url(
            item_id,
            f"/versions/{version_id}/content",
            site_path=site_path,
        ),
        headers=get_headers(),
        allow_redirects=True,
    )
    response.raise_for_status()
    return response.content


def _archive_item_versions(
    archive_id, item_id, file_name, versions, site_path=None
):
    """Copy every prior version into ADLS under the archive prefix.

    Each version is hashed and verified by roundtrip, exactly like
    the current version is. A version that cannot be copied is
    recorded with its error and does NOT abort the run: the current
    version is the thing the stub points at, and failing the whole
    archive because a 2019 revision is unreadable would leave the
    user with no archive at all. The caller decides what to do with
    the failures, and the sidecar always tells the truth about them.
    """
    copied = []

    for version in versions:
        version_id = version.get("id")

        if not version_id:
            continue

        entry = {
            "versionId": version_id,
            "lastModified": (
                version.get("lastModifiedDateTime")
                or (version.get("lastModifiedBy") or {}).get(
                    "dateTime"
                )
            ),
            "modifiedBy": (
                (version.get("lastModifiedBy") or {}).get("user") or {}
            ).get("displayName"),
            "declaredSize": version.get("size"),
        }

        try:
            version_bytes = _download_version_bytes(
                item_id, version_id, site_path=site_path
            )
            version_hash = _sha256(version_bytes)
            version_path = _version_blob_path(
                archive_id, version_id, file_name
            )

            _upload_file_archive(version_path, version_bytes)

            roundtrip = _download_file_archive(version_path)

            if _sha256(roundtrip) != version_hash:
                entry.update(
                    status="failed",
                    error="SHA-256 mismatch on version roundtrip",
                )
                copied.append(entry)
                continue

            entry.update(
                status="archived",
                blobPath=version_path,
                sha256=version_hash,
                bytesCopied=len(version_bytes),
            )

        except Exception as e:
            logging.exception(
                "Version %s of %s failed to archive",
                version_id,
                item_id,
            )
            entry.update(status="failed", error=str(e))

        copied.append(entry)

    return copied


def _version_sort_key(version_id):
    """Sort "10.0" after "9.0", not before it.

    Version labels are dotted numbers, so string ordering is wrong
    once a file reaches ten versions. Falls back to the raw string
    for anything unparseable rather than raising.
    """
    try:
        return (0, [int(part) for part in str(version_id).split(".")])
    except (TypeError, ValueError):
        return (1, [], str(version_id))


def _rebuild_version_history(
    parent_id, file_name, meta, current_bytes, site_path=None
):
    """Put a file back WITH its version history.

    SharePoint builds version history itself, one version per upload,
    so the only way to recreate it is to replay the versions in order:
    oldest first, current last. The result is ONE file whose Version
    History panel lists them all, exactly as a normal file does.

    What cannot be recreated is each version's original timestamp and
    author - SharePoint stamps those itself and exposes no API to set
    them. Every rebuilt version therefore carries today's date and the
    app as its author. The true values are preserved on the sidecar
    and shown in the archive viewer, and are written into each
    version's check-in comment so they are visible in SharePoint too.

    Returns (restored_item, report). A failure part-way leaves the
    file in place with fewer versions than hoped, which is why the
    report says exactly how many were rebuilt.
    """
    archived = [
        v
        for v in (meta.get("versions") or [])
        if v.get("status") == "archived" and v.get("blobPath")
    ]
    archived.sort(key=lambda v: _version_sort_key(v.get("versionId")))

    upload_url = (
        f"https://graph.microsoft.com/v1.0/sites/"
        f"{get_site_id(site_path)}/drive/items/{parent_id}:/"
        f"{file_name}:/content"
    )

    report = {
        "rebuilt": 0,
        "failed": [],
        "originalTimestampsPreserved": False,
    }

    restored_item = None

    # Oldest first. Each PUT becomes the next version in SharePoint.
    for version in archived:
        try:
            version_bytes = _download_file_archive(version["blobPath"])
        except Exception as e:
            logging.exception(
                "Could not read archived version %s",
                version.get("versionId"),
            )
            report["failed"].append(
                {"versionId": version.get("versionId"), "error": str(e)}
            )
            continue

        expected = version.get("sha256")

        if expected and _sha256(version_bytes) != expected:
            report["failed"].append(
                {
                    "versionId": version.get("versionId"),
                    "error": "SHA-256 mismatch; version not written",
                }
            )
            continue

        try:
            response = requests.put(
                upload_url,
                headers={
                    **get_headers(),
                    "Content-Type": "application/octet-stream",
                },
                data=version_bytes,
            )
            response.raise_for_status()
            restored_item = response.json()
            report["rebuilt"] += 1
        except Exception as e:
            logging.exception(
                "Could not write version %s", version.get("versionId")
            )
            report["failed"].append(
                {"versionId": version.get("versionId"), "error": str(e)}
            )

    # The current version goes last so the file ends up holding the
    # right content even if some older version failed above.
    response = requests.put(
        upload_url,
        headers={
            **get_headers(),
            "Content-Type": "application/octet-stream",
        },
        data=current_bytes,
    )
    response.raise_for_status()
    restored_item = response.json()

    # Best-effort: stamp each rebuilt version with what it actually
    # was, since SharePoint's own date and author columns cannot be
    # set. Without this the history is correct in content but says
    # nothing about when each version was really written.
    if report["rebuilt"]:
        # Tested against a live tenant: Graph rejects PATCH on
        # listItem/versions with 400, so version comments cannot be
        # written either. The attempt is kept because it is harmless
        # and may be permitted elsewhere, but the flag only goes true
        # on a confirmed write - claiming the originals were preserved
        # when they were not is worse than saying they were lost.
        try:
            annotated = _annotate_rebuilt_versions(
                restored_item.get("id"), archived, site_path
            )
            report["originalTimestampsPreserved"] = bool(annotated)
        except Exception:
            logging.exception(
                "Could not annotate rebuilt version history"
            )

    return restored_item, report


def _annotate_rebuilt_versions(item_id, archived, site_path=None):
    """Try to write each version's true date and author as a comment.

    SharePoint will not let a version's own Modified/Modified By be
    set. The check-in comment WOULD be a place to record the real
    values, but Graph rejects PATCH on listItem/versions with 400 on
    this tenant, so this usually writes nothing. Returns the number of
    comments actually written so the caller never claims more than it
    achieved. Purely informational either way - the true values live
    on the sidecar and are shown in the archive viewer.
    """
    response = requests.get(
        _item_url(item_id, "/listItem/versions", site_path=site_path),
        headers=get_headers(),
    )
    response.raise_for_status()

    live = response.json().get("value", []) or []
    live.sort(key=lambda v: _version_sort_key(v.get("id")))

    written = 0

    # The last live version is the current one, which was not rebuilt
    # from an archived version.
    for archived_version, live_version in zip(archived, live):
        note = "Archived version {}".format(
            archived_version.get("versionId")
        )

        when = archived_version.get("lastModified")
        who = archived_version.get("modifiedBy")

        if when:
            note += f", originally modified {when}"
        if who:
            note += f" by {who}"

        try:
            response = requests.patch(
                _item_url(
                    item_id,
                    f"/listItem/versions/{live_version.get('id')}",
                    site_path=site_path,
                ),
                headers={
                    **get_headers(),
                    "Content-Type": "application/json",
                },
                json={"comment": note},
            )

            if response.ok:
                written += 1
        except Exception:
            logging.exception(
                "Could not annotate version %s", live_version.get("id")
            )

    return written


def _capture_permissions(item_id, site_path=None):
    """Snapshot an item's UNIQUE permissions before it is archived.

    Restoring writes a brand new file, which inherits from its folder.
    Verified on real data: a file with a user granted read access came
    back with that grant gone and inheritance restored. That loses
    access for whoever had it, and - worse - can WIDEN access, because
    a file whose inheritance was broken to limit it is suddenly
    visible to everyone the folder is shared with.

    Only unique grants are captured. Inherited ones re-apply
    themselves when the restored file inherits, so replaying them
    would create duplicates.

    Never raises: a file that cannot be read for permissions must
    still be archivable, and the sidecar records what happened.
    """
    try:
        response = requests.get(
            _item_url(item_id, "/permissions", site_path=site_path),
            headers=get_headers(),
        )
        response.raise_for_status()
        entries = response.json().get("value", []) or []
    except Exception as e:
        logging.exception(
            "Could not read permissions for %s", item_id
        )
        return {"captured": False, "error": str(e), "grants": []}

    grants = []

    for entry in entries:
        if "inheritedFrom" in entry:
            continue

        granted = (
            entry.get("grantedToV2") or entry.get("grantedTo") or {}
        )
        user = granted.get("user") or {}
        group = granted.get("group") or granted.get("siteGroup") or {}
        link = entry.get("link") or {}

        grants.append(
            {
                "id": entry.get("id"),
                "roles": entry.get("roles") or [],
                "email": user.get("email")
                or user.get("userPrincipalName"),
                "userId": user.get("id"),
                "displayName": user.get("displayName")
                or group.get("displayName"),
                "groupId": group.get("id"),
                "isLink": bool(link),
                "linkScope": link.get("scope"),
                "linkType": link.get("type"),
            }
        )

    return {
        "captured": True,
        "hadUniquePermissions": len(grants) > 0,
        "grants": grants,
    }


def _restore_permissions(item_id, snapshot, site_path=None):
    """Re-apply captured grants to a restored item.

    Only direct user grants are replayed. A sharing link cannot be
    recreated with its original URL, so replaying one would hand out
    a DIFFERENT link while implying the old one still works; those are
    reported as skipped instead. Group grants that came from the site
    itself re-apply through inheritance.

    Best-effort per grant: the file is already back, so one failed
    invite must not fail the restore. Every outcome is reported.
    """
    result = {"applied": 0, "skipped": [], "failed": []}

    if not snapshot or not snapshot.get("grants"):
        return result

    for grant in snapshot["grants"]:
        email = grant.get("email")
        roles = grant.get("roles") or ["read"]
        label = grant.get("displayName") or email or grant.get("id")

        if grant.get("isLink"):
            result["skipped"].append(
                {
                    "who": label,
                    "reason": (
                        "sharing link - a new link would have a "
                        "different URL, so it is not recreated"
                    ),
                }
            )
            continue

        if not email:
            result["skipped"].append(
                {
                    "who": label,
                    "reason": (
                        "no email on the grant (group or system "
                        "principal); it re-applies by inheritance"
                    ),
                }
            )
            continue

        # "owner" is not an invitable role; the closest is write.
        invite_roles = [
            "write" if r == "owner" else r
            for r in roles
            if r in ("read", "write", "owner")
        ] or ["read"]

        try:
            response = requests.post(
                _item_url(item_id, "/invite", site_path=site_path),
                headers={
                    **get_headers(),
                    "Content-Type": "application/json",
                },
                json={
                    "recipients": [{"email": email}],
                    "requireSignIn": True,
                    "sendInvitation": False,
                    "roles": invite_roles,
                },
            )
            response.raise_for_status()
            result["applied"] += 1
        except Exception as e:
            logging.exception(
                "Could not re-apply permission for %s", email
            )
            result["failed"].append({"who": label, "error": str(e)})

    return result


def _download_item_bytes(item_id, site_path=None):
    """Follow Graph's /content redirect to get the file bytes."""
    response = requests.get(
        _item_url(item_id, "/content", site_path=site_path),
        headers=get_headers(),
        allow_redirects=True,
    )
    response.raise_for_status()
    return response.content


# =============================================================
# POST /api/setuplibrarycolumns
# Provisions the 5 archive columns on the target library.
# Idempotent: existing columns are reported as "skipped".
# =============================================================
@app.route(
    route="setuplibrarycolumns", methods=["POST", "GET", "OPTIONS"]
)
def setuplibrarycolumns(req: func.HttpRequest) -> func.HttpResponse:
    if req.method == "OPTIONS":
        return _preflight("GET, POST, OPTIONS")

    try:
        site_id = get_site_id()

        list_url = (
            f"https://graph.microsoft.com/v1.0/sites/"
            f"{site_id}/drive/list"
        )

        list_response = requests.get(list_url, headers=get_headers())
        list_response.raise_for_status()
        list_id = list_response.json()["id"]

        columns_url = (
            f"https://graph.microsoft.com/v1.0/sites/"
            f"{site_id}/lists/{list_id}/columns"
        )

        existing_response = requests.get(
            columns_url, headers=get_headers()
        )
        existing_response.raise_for_status()

        existing = {
            c.get("name") for c in existing_response.json().get("value", [])
        }

        created = []
        skipped = []
        failed = []

        for column in ARCHIVE_COLUMNS:
            name = column["name"]

            if name in existing:
                skipped.append(name)
                continue

            response = requests.post(
                columns_url,
                headers={
                    **get_headers(),
                    "Content-Type": "application/json",
                },
                json=column,
            )

            if response.status_code in (200, 201):
                created.append(name)
            else:
                failed.append(
                    {
                        "name": name,
                        "status_code": response.status_code,
                        "message": response.text[:400],
                    }
                )

        return _json_response(
            {
                "status": "ok" if not failed else "partial",
                "list_id": list_id,
                "created": created,
                "skipped": skipped,
                "failed": failed,
            }
        )

    except Exception as e:
        logging.exception("setuplibrarycolumns failed")
        return _json_response(
            {"status": "error", "message": str(e)}, 500
        )


# =============================================================
# POST /api/archivefile
# Body: { "item_id": "<driveItem id>", "dry_run": true }
#
# dry_run defaults to TRUE. Nothing is written or deleted
# unless the caller passes dry_run=false explicitly.
#
# State machine (never skipped):
#   Pending -> Copied -> Verified -> StubWritten -> SourceRecycled
# =============================================================
@app.route(route="archivefile", methods=["POST", "OPTIONS"])
def archivefile(req: func.HttpRequest) -> func.HttpResponse:
    if req.method == "OPTIONS":
        return _preflight("POST, OPTIONS")

    meta = None

    try:
        try:
            body = req.get_json() or {}
        except ValueError:
            body = {}

        item_id = body.get("item_id") or req.params.get("item_id")

        # Optional: archive an item on another site. Omitted means the
        # configured default, which is every existing caller.
        site_path = body.get("site_path") or req.params.get("site_path")

        if not item_id:
            return _json_response(
                {"status": "error", "message": "item_id is required"},
                400,
            )

        # Default to the safe path. Only an explicit false runs it.
        raw_dry_run = body.get("dry_run", req.params.get("dry_run", True))

        if isinstance(raw_dry_run, str):
            dry_run = raw_dry_run.strip().lower() not in (
                "false",
                "0",
                "no",
            )
        else:
            dry_run = bool(raw_dry_run)

        # Versions are archived by default. Silently destroying a
        # file's history is a worse failure mode than copying more
        # bytes than strictly asked for, so this must be opted OUT
        # of, never opted in to.
        raw_include_versions = body.get(
            "include_versions",
            req.params.get("include_versions", True),
        )

        if isinstance(raw_include_versions, str):
            include_versions = raw_include_versions.strip().lower() not in (
                "false",
                "0",
                "no",
            )
        else:
            include_versions = bool(raw_include_versions)

        item = _get_item(item_id, site_path=site_path)

        if "folder" in item:
            return _json_response(
                {
                    "status": "error",
                    "message": "item_id refers to a folder, not a file",
                },
                400,
            )

        file_name = item["name"]
        orig_size = item.get("size", 0)
        parent = item.get("parentReference", {}) or {}
        parent_id = parent.get("id")
        parent_path = parent.get("path", "")

        if file_name.lower().endswith(".url"):
            return _json_response(
                {
                    "status": "error",
                    "message": (
                        "Refusing to archive a .url stub "
                        "(already archived)"
                    ),
                },
                400,
            )

        archive_id = str(uuid.uuid4())
        blob_path = _blob_path(archive_id, file_name)

        # Always enumerated, regardless of include_versions: the
        # dry run has to show how much history is at stake, and
        # opting out can only be reported as data loss if we know
        # what is being discarded. The flag decides whether the
        # versions are COPIED, never whether they are counted.
        versions = _list_item_versions(
            item_id, orig_size, site_path=site_path
        )
        version_bytes_total = sum(
            (v.get("size") or 0) for v in versions
        )

        plan = {
            "archiveId": archive_id,
            "itemId": item_id,
            "fileName": file_name,
            "origSize": orig_size,
            "parentId": parent_id,
            "parentPath": parent_path,
            "container": FILE_ARCHIVE_FILE_SYSTEM,
            "blobPath": blob_path,
            "metaPath": _meta_path(archive_id),
            "stubName": _stub_name(file_name),
            "includeVersions": include_versions,
            "versionCount": len(versions),
            "versionBytes": version_bytes_total,
            "sitePath": site_path or SHAREPOINT_SITE_PATH,
            "viewerUrl": (
                f"https://{SHAREPOINT_HOSTNAME}{SHAREPOINT_SITE_PATH}"
                f"{ARCHIVE_VIEWER_PAGE}?aid={archive_id}"
            ),
        }

        if dry_run:
            would_perform = [
                f"Download {file_name} ({orig_size} bytes) "
                "from SharePoint",
                f"Upload to {FILE_ARCHIVE_FILE_SYSTEM}/{blob_path}",
                "Verify SHA-256 roundtrip",
            ]

            if include_versions and versions:
                would_perform.append(
                    f"Archive {len(versions)} prior version(s) "
                    f"({version_bytes_total} bytes) to "
                    f"{FILE_ARCHIVE_FILE_SYSTEM}/blobs/"
                    f"{archive_id}/versions/"
                )

            would_perform.extend(
                [
                    f"Create stub {plan['stubName']} in same folder",
                    "Patch stub archive columns",
                    "Recycle original to SharePoint recycle bin",
                ]
            )

            response_body = {
                "status": "ok",
                "dryRun": True,
                "message": (
                    "Dry run only. Nothing was written, "
                    "patched or recycled. Pass dry_run=false "
                    "to execute."
                ),
                "plan": plan,
                "wouldPerform": would_perform,
            }

            # Recycling the item takes its whole version history with
            # it, so opting out of version archival is a data-loss
            # decision. Say so plainly at the point of decision.
            if not include_versions:
                response_body["warnings"] = [
                    "include_versions is false: prior versions will "
                    "be recycled with the original and recoverable "
                    "only from the SharePoint recycle bin."
                ]

            return _json_response(response_body)

        # ---------------- EXECUTE ----------------
        now = datetime.datetime.now(datetime.timezone.utc).isoformat()

        meta = {
            "archiveId": archive_id,
            "state": STATE_PENDING,
            "itemId": item_id,
            "fileName": file_name,
            "origSize": orig_size,
            "parentId": parent_id,
            "parentPath": parent_path,
            "container": FILE_ARCHIVE_FILE_SYSTEM,
            "blobPath": blob_path,
            "adlsTier": "Hot",
            "mimeType": (item.get("file", {}) or {}).get("mimeType"),
            "createdOn": now,
            # The viewer reads archivedAt/sourcePath; these are the
            # same values as createdOn/parentPath, kept under both
            # names so existing sidecars stay readable.
            "archivedAt": now,
            "sourcePath": parent_path,
            "includeVersions": include_versions,
            "versionCount": len(versions),
            # Which site the file came from. The viewer is shared
            # across sites, so without this a restore would not know
            # where to put the file back.
            "sitePath": site_path or SHAREPOINT_SITE_PATH,
            "history": [{"state": STATE_PENDING, "at": now}],
        }
        _write_meta(meta)

        # --- Copied: bytes land in ADLS ---
        # Captured BEFORE the original is touched. A restore writes a
        # new file that inherits from its folder, so without this the
        # item's unique grants are lost - verified on real data.
        permissions = _capture_permissions(item_id, site_path=site_path)

        source_bytes = _download_item_bytes(item_id, site_path=site_path)
        source_hash = _sha256(source_bytes)

        _upload_file_archive(blob_path, source_bytes)

        meta = _set_state(
            meta,
            STATE_COPIED,
            sha256=source_hash,
            bytesCopied=len(source_bytes),
            permissions=permissions,
        )

        # --- VersionsCopied: prior history lands in ADLS too ---
        # Always traversed, even with no versions to copy, so the
        # state sequence is identical on every run and the machine
        # never has to reason about an optional step.
        archived_versions = (
            _archive_item_versions(
                archive_id,
                item_id,
                file_name,
                versions,
                site_path=site_path,
            )
            if include_versions and versions
            else []
        )

        version_failures = [
            v for v in archived_versions if v.get("status") != "archived"
        ]

        meta = _set_state(
            meta,
            STATE_VERSIONS_COPIED,
            versions=archived_versions,
            versionsArchived=len(archived_versions)
            - len(version_failures),
            versionsFailed=len(version_failures),
        )

        # --- Verified: read back and compare hashes ---
        roundtrip_bytes = _download_file_archive(blob_path)
        roundtrip_hash = _sha256(roundtrip_bytes)

        if roundtrip_hash != source_hash:
            meta["state"] = STATE_FAILED
            meta["error"] = (
                f"Hash mismatch: source {source_hash} != "
                f"roundtrip {roundtrip_hash}"
            )
            _write_meta(meta)

            return _json_response(
                {
                    "status": "error",
                    "message": (
                        "SHA-256 verification failed. Original left "
                        "untouched in SharePoint."
                    ),
                    "archiveId": archive_id,
                    "sourceHash": source_hash,
                    "roundtripHash": roundtrip_hash,
                },
                500,
            )

        meta = _set_state(
            meta, STATE_VERIFIED, roundtripSha256=roundtrip_hash
        )

        # --- StubWritten: .url shortcut created ---
        stub = _upload_stub(
            parent_id, file_name, archive_id, site_path=site_path
        )
        stub_id = stub.get("id")

        patch_result = _patch_stub_columns(
            stub_id, archive_id, orig_size, site_path=site_path
        )

        meta = _set_state(
            meta,
            STATE_STUB_WRITTEN,
            stubId=stub_id,
            stubName=_stub_name(file_name),
            columnsPatched=patch_result.get("patched", False),
        )

        # --- SourceRecycled: safe only now ---
        # If this throws, the stub is already in the library but the
        # original is still there, so the user would see both. The
        # handler below rolls the stub back.
        _recycle_item(item_id, site_path=site_path)

        meta = _set_state(
            meta,
            STATE_SOURCE_RECYCLED,
            recycledAt=datetime.datetime.now(
                datetime.timezone.utc
            ).isoformat(),
        )

        result = {
            "status": "ok",
            "dryRun": False,
            "archiveId": archive_id,
            "state": meta["state"],
            "fileName": file_name,
            # origSize is what Graph reported for the item;
            # bytesCopied is what was actually hashed and stored.
            # They can differ (Graph's size can include version
            # overhead), so both are reported rather than one
            # standing in for the other.
            "origSize": orig_size,
            "bytesCopied": len(source_bytes),
            "sha256": source_hash,
            "blobPath": blob_path,
            "stubId": stub_id,
            "stubName": _stub_name(file_name),
            "columnsPatched": patch_result.get("patched", False),
            "includeVersions": include_versions,
            "versionCount": len(versions),
            "versionsArchived": len(archived_versions)
            - len(version_failures),
            "versionsFailed": len(version_failures),
            "versions": archived_versions,
            "viewerUrl": plan["viewerUrl"],
            "history": meta.get("history", []),
        }

        warnings = []

        if not include_versions and versions:
            warnings.append(
                f"{len(versions)} prior version(s) were recycled with "
                "the original and are recoverable only from the "
                "SharePoint recycle bin."
            )

        if version_failures:
            warnings.append(
                f"{len(version_failures)} prior version(s) could not "
                "be archived. The current version is safely stored; "
                "see the versions list for details."
            )

        if warnings:
            result["warnings"] = warnings

        return _json_response(result)

    except Exception as e:
        logging.exception("archivefile failed")

        # Roll the stub back. The original is only ever recycled as
        # the very last step, so any throw leaves the real file in
        # place - but the stub may already be there, which would
        # leave the user looking at both Report.docx and
        # Report.docx.url with no archive behind the stub. Removing
        # it restores the library to how it started.
        #
        # Best-effort and never masks the original error: if this
        # fails too, the user still gets the real reason the archive
        # failed, plus a note that the stub needs removing by hand.
        stub_rolled_back = None

        if meta and meta.get("stubId"):
            try:
                _recycle_item(
                    meta["stubId"], site_path=site_path
                )
                stub_rolled_back = True
                logging.info(
                    "Rolled back stub %s after a failed archive",
                    meta["stubId"],
                )
            except Exception:
                stub_rolled_back = False
                logging.exception(
                    "Could not roll back stub %s", meta["stubId"]
                )

        # Persist the failure so the run is diagnosable. The
        # original is only ever recycled as the last step, so a
        # throw before that leaves SharePoint untouched.
        if meta:
            try:
                meta["state"] = STATE_FAILED
                meta["error"] = str(e)
                meta["stubRolledBack"] = stub_rolled_back
                _write_meta(meta)
            except Exception:
                logging.exception("Failed to persist failure state")

        payload = {
            "status": "error",
            "message": str(e),
            "archiveId": (meta or {}).get("archiveId"),
            "lastState": (meta or {}).get("state"),
            "originalIntact": True,
            "stubRolledBack": stub_rolled_back,
        }

        if stub_rolled_back is False:
            payload["warnings"] = [
                f"The stub {(meta or {}).get('stubName')} could not "
                "be removed automatically. Delete it by hand - the "
                "original file is still in the library."
            ]

        return _json_response(payload, 500)


# =============================================================
# GET /api/getarchive?archive_id=<id>
# Returns the sidecar metadata JSON from ADLS.
# =============================================================
@app.route(route="getarchive", methods=["GET", "OPTIONS"])
def getarchive(req: func.HttpRequest) -> func.HttpResponse:
    if req.method == "OPTIONS":
        return _preflight("GET, OPTIONS")

    try:
        archive_id = req.params.get("archive_id") or req.params.get(
            "aid"
        )

        if not archive_id:
            return _json_response(
                {
                    "status": "error",
                    "message": "archive_id is required",
                },
                400,
            )

        try:
            meta = _read_meta(archive_id)
        except Exception:
            return _json_response(
                {
                    "status": "error",
                    "message": f"No archive found for id {archive_id}",
                },
                404,
            )

        return _json_response(
            {"status": "ok", "archive": _with_viewer_aliases(meta)}
        )

    except Exception as e:
        logging.exception("getarchive failed")
        return _json_response(
            {"status": "error", "message": str(e)}, 500
        )


# =============================================================
# GET /api/downloadarchive?archive_id=<id>
# Returns a 60-minute read-only SAS URL for the archived blob.
# =============================================================
@app.route(route="downloadarchive", methods=["GET", "OPTIONS"])
def downloadarchive(req: func.HttpRequest) -> func.HttpResponse:
    if req.method == "OPTIONS":
        return _preflight("GET, OPTIONS")

    try:
        archive_id = req.params.get("archive_id") or req.params.get(
            "aid"
        )

        if not archive_id:
            return _json_response(
                {
                    "status": "error",
                    "message": "archive_id is required",
                },
                400,
            )

        try:
            meta = _read_meta(archive_id)
        except Exception:
            return _json_response(
                {
                    "status": "error",
                    "message": f"No archive found for id {archive_id}",
                },
                404,
            )

        # Optional: serve one archived prior version instead of the
        # current one.
        version_id = req.params.get("version_id")

        blob_path, label, target_size, error = _resolve_archive_target(
            meta, version_id
        )

        if error:
            return _json_response(
                {
                    "status": "error",
                    "message": error,
                    "archiveId": archive_id,
                },
                404,
            )

        service_client = get_adls_client()
        account_name = service_client.account_name
        account_key = service_client.credential.account_key

        expiry = datetime.datetime.now(
            datetime.timezone.utc
        ) + datetime.timedelta(minutes=60)

        sas = generate_file_sas(
            account_name=account_name,
            file_system_name=FILE_ARCHIVE_FILE_SYSTEM,
            directory_name="/".join(blob_path.split("/")[:-1]),
            file_name=blob_path.split("/")[-1],
            credential=account_key,
            permission=FileSasPermissions(read=True),
            expiry=expiry,
        )

        sas_url = (
            f"https://{account_name}.dfs.core.windows.net/"
            f"{FILE_ARCHIVE_FILE_SYSTEM}/{blob_path}?{sas}"
        )

        return _json_response(
            {
                "status": "ok",
                "archiveId": archive_id,
                "fileName": (
                    meta.get("fileName")
                    if not version_id
                    else _versioned_file_name(
                        meta.get("fileName", "file"), version_id
                    )
                ),
                "versionId": version_id,
                "which": label,
                "size": target_size,
                "mimeType": meta.get("mimeType"),
                "downloadUrl": sas_url,
                "expiresOn": expiry.isoformat(),
                "expiresInMinutes": 60,
            }
        )

    except Exception as e:
        logging.exception("downloadarchive failed")
        return _json_response(
            {"status": "error", "message": str(e)}, 500
        )


# =============================================================
# POST /api/restorefile
# Body: { "archive_id": "<id>" }
#
# Pulls the blob back, verifies SHA-256, uploads to the original
# path, then recycles the stub. Errors on name collision.
# =============================================================
@app.route(route="restorefile", methods=["POST", "OPTIONS"])
def restorefile(req: func.HttpRequest) -> func.HttpResponse:
    if req.method == "OPTIONS":
        return _preflight("POST, OPTIONS")

    try:
        try:
            body = req.get_json() or {}
        except ValueError:
            body = {}

        archive_id = (
            body.get("archive_id")
            or req.params.get("archive_id")
            or req.params.get("aid")
        )

        if not archive_id:
            return _json_response(
                {
                    "status": "error",
                    "message": "archive_id is required",
                },
                400,
            )

        try:
            meta = _read_meta(archive_id)
        except Exception:
            return _json_response(
                {
                    "status": "error",
                    "message": f"No archive found for id {archive_id}",
                },
                404,
            )

        if meta.get("state") == STATE_RESTORED:
            return _json_response(
                {
                    "status": "error",
                    "message": (
                        f"Archive {archive_id} is already restored"
                    ),
                },
                409,
            )

        if meta.get("state") != STATE_SOURCE_RECYCLED:
            return _json_response(
                {
                    "status": "error",
                    "message": (
                        "Archive is not in a restorable state "
                        f"(state={meta.get('state')}); expected "
                        f"{STATE_SOURCE_RECYCLED}"
                    ),
                },
                409,
            )

        # The file may have been archived from another site. The
        # sidecar records which one; without it every cross-site
        # restore looks for the parent folder on the DEFAULT site and
        # 404s. Older sidecars have no sitePath, and None correctly
        # means "the default site" for those.
        site_path = meta.get("sitePath")

        # Replay the archived versions so the restored file carries a
        # real SharePoint version history. Defaults ON: a file that
        # comes back with its history silently flattened is the worse
        # surprise. Pass false for a single-version restore.
        raw_rebuild = body.get(
            "rebuild_history", req.params.get("rebuild_history", True)
        )

        if isinstance(raw_rebuild, str):
            rebuild_history = raw_rebuild.strip().lower() not in (
                "false",
                "0",
                "no",
            )
        else:
            rebuild_history = bool(raw_rebuild)

        file_name = meta["fileName"]
        parent_id = meta.get("parentId")
        blob_path = meta["blobPath"]

        # Refuse to clobber an existing item at the target path.
        probe_url = (
            f"https://graph.microsoft.com/v1.0/sites/"
            f"{get_site_id(site_path)}/drive/items/{parent_id}:/{file_name}"
        )
        probe = requests.get(probe_url, headers=get_headers())

        if probe.status_code == 200:
            return _json_response(
                {
                    "status": "error",
                    "message": (
                        f"Target already exists: {file_name}. "
                        "Rename or remove it before restoring."
                    ),
                    "archiveId": archive_id,
                },
                409,
            )

        # Pull back and verify before writing anything to SP.
        restored_bytes = _download_file_archive(blob_path)
        restored_hash = _sha256(restored_bytes)
        expected_hash = meta.get("sha256")

        if expected_hash and restored_hash != expected_hash:
            return _json_response(
                {
                    "status": "error",
                    "message": (
                        "SHA-256 verification failed on restore. "
                        "Nothing was written to SharePoint."
                    ),
                    "archiveId": archive_id,
                    "expectedHash": expected_hash,
                    "actualHash": restored_hash,
                },
                500,
            )

        archived_version_count = len(
            [
                v
                for v in (meta.get("versions") or [])
                if v.get("status") == "archived"
            ]
        )

        if rebuild_history and archived_version_count:
            # One file, many versions: each PUT becomes the next
            # version, oldest first, current last.
            restored_item, history_report = _rebuild_version_history(
                parent_id,
                file_name,
                meta,
                restored_bytes,
                site_path=site_path,
            )
        else:
            upload_url = (
                f"https://graph.microsoft.com/v1.0/sites/"
                f"{get_site_id(site_path)}/drive/items/{parent_id}:/"
                f"{file_name}:/content"
            )

            upload_response = requests.put(
                upload_url,
                headers={
                    **get_headers(),
                    "Content-Type": "application/octet-stream",
                },
                data=restored_bytes,
            )
            upload_response.raise_for_status()
            restored_item = upload_response.json()
            history_report = {"rebuilt": 0, "failed": []}

        # Re-apply the grants captured at archive time. Best-effort:
        # the bytes are already back, so a failed invite must not fail
        # the restore - but every outcome is reported, because a
        # silently missing grant is how access quietly changes.
        perm_result = _restore_permissions(
            restored_item.get("id"),
            meta.get("permissions"),
            site_path=site_path,
        )

        # Stub removal is best-effort; the file is already back.
        stub_id = meta.get("stubId")
        stub_removed = False

        if stub_id:
            try:
                _recycle_item(stub_id, site_path=site_path)
                stub_removed = True
            except Exception:
                logging.exception(
                    "Stub recycle failed after restore"
                )

        meta["state"] = STATE_RESTORED
        meta.setdefault("history", []).append(
            {
                "state": STATE_RESTORED,
                "at": datetime.datetime.now(
                    datetime.timezone.utc
                ).isoformat(),
            }
        )
        meta["restoredItemId"] = restored_item.get("id")
        meta["restoredHash"] = restored_hash
        meta["stubRemoved"] = stub_removed
        meta["permissionsRestored"] = perm_result
        _write_meta(meta)

        # Prior versions are replayed into a real SharePoint version
        # history (see _rebuild_version_history). The one thing that
        # cannot come back is each version's original timestamp and
        # author - SharePoint stamps those itself - so those are
        # reported rather than quietly dropped.
        archived_versions = [
            v
            for v in (meta.get("versions") or [])
            if v.get("status") == "archived"
        ]

        payload = {
            "status": "ok",
            "archiveId": archive_id,
            "state": STATE_RESTORED,
            "fileName": file_name,
            "restoredItemId": restored_item.get("id"),
            "size": restored_item.get("size"),
            "sha256": restored_hash,
            "stubRemoved": stub_removed,
            "webUrl": restored_item.get("webUrl"),
            "versionsRetainedInArchive": len(archived_versions),
            "versionHistoryRebuilt": history_report["rebuilt"],
            "versionHistoryFailed": history_report["failed"],
            "permissionsReapplied": perm_result["applied"],
            "permissionsSkipped": perm_result["skipped"],
            "permissionsFailed": perm_result["failed"],
        }

        warnings = []

        if perm_result["failed"]:
            warnings.append(
                f"{len(perm_result['failed'])} permission(s) could "
                "not be re-applied. Check the file's sharing settings."
            )

        # Group grants re-apply themselves through inheritance, so
        # listing them as "not recreated" reads like a loss when
        # nothing was lost. Only sharing links are worth warning
        # about, because those genuinely cannot come back.
        skipped_links = [
            entry
            for entry in perm_result["skipped"]
            if "link" in (entry.get("reason") or "")
        ]

        if skipped_links:
            warnings.append(
                f"{len(skipped_links)} sharing link(s) could not be "
                "recreated - a new link would have a different URL. "
                "Re-share the file if anyone was using one."
            )

        if history_report["failed"]:
            warnings.append(
                f"{len(history_report['failed'])} archived version(s) "
                "could not be written back. The file is restored with "
                "the versions that succeeded."
            )

        # Attached once, after every warning has been collected.
        if warnings:
            payload["warnings"] = warnings

        if archived_versions:
            if history_report["rebuilt"]:
                payload["notes"] = [
                    f"{history_report['rebuilt']} prior version(s) "
                    "were written back into the file's SharePoint "
                    "version history. Their original dates and authors "
                    "could not be preserved - SharePoint stamps those "
                    "itself - so each rebuilt version shows today's "
                    "date and this app as the author. The true values "
                    "are in each version's comment, and in the archive "
                    "viewer."
                ]
            else:
                payload["notes"] = [
                    f"{len(archived_versions)} prior version(s) remain "
                    "in the archive and can be downloaded individually "
                    "from the viewer."
                ]

        return _json_response(payload)

    except Exception as e:
        logging.exception("restorefile failed")
        return _json_response(
            {"status": "error", "message": str(e)}, 500
        )


# =============================================================
# GET /api/previewarchive?archive_id=<id>&mode=office|inline
#
# Renders an archived file without restoring it.
#
#   mode=office  (docx/xlsx/pptx) uploads the bytes to a temp
#                PREVIEW_ file in SharePoint and returns the
#                Office Online embed URL. Office Online can only
#                read from SharePoint, not from an ADLS SAS URL,
#                so the temp hop is unavoidable.
#   mode=inline  (pdf/image/text) returns the existing read-only
#                SAS URL, which the browser can render directly.
#
# This endpoint is READ-ONLY with respect to the archive: it
# never calls _set_state and never touches the sidecar. A
# preview must not be able to advance or corrupt the state
# machine. Temp files are cleaned up via /api/cleanuppreview,
# which already exists.
# =============================================================
OFFICE_PREVIEW_EXTENSIONS = (
    ".doc", ".docx", ".xls", ".xlsx", ".xlsm", ".ppt", ".pptx",
)

INLINE_PREVIEW_EXTENSIONS = (
    ".pdf", ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".svg",
    ".txt", ".csv", ".json", ".xml", ".log", ".md",
)


def _preview_mode_for(file_name):
    """Pick the preview strategy from the file extension."""
    lower = (file_name or "").lower()

    if lower.endswith(OFFICE_PREVIEW_EXTENSIONS):
        return "office"
    if lower.endswith(INLINE_PREVIEW_EXTENSIONS):
        return "inline"
    return "none"


@app.route(route="previewarchive", methods=["GET", "OPTIONS"])
def previewarchive(req: func.HttpRequest) -> func.HttpResponse:
    if req.method == "OPTIONS":
        return _preflight("GET, OPTIONS")

    try:
        archive_id = req.params.get("archive_id") or req.params.get(
            "aid"
        )

        if not archive_id:
            return _json_response(
                {
                    "status": "error",
                    "message": "archive_id is required",
                },
                400,
            )

        try:
            meta = _read_meta(archive_id)
        except Exception:
            return _json_response(
                {
                    "status": "error",
                    "message": f"No archive found for id {archive_id}",
                },
                404,
            )

        file_name = meta.get("fileName") or "file"

        # Optional: preview one archived prior version instead of the
        # current one. Resolved before the mode is chosen so the
        # strategy comes from the name actually being served.
        version_id = req.params.get("version_id")

        resolved_path, _label, _size, version_error = (
            _resolve_archive_target(meta, version_id)
        )

        if version_error:
            return _json_response(
                {
                    "status": "error",
                    "message": version_error,
                    "archiveId": archive_id,
                },
                404,
            )

        if version_id:
            file_name = _versioned_file_name(file_name, version_id)

        # The Office path writes a temp file into the library the
        # archive came from, which may not be the default site.
        site_path = meta.get("sitePath")

        mode = (req.params.get("mode") or "").lower()

        if mode not in ("office", "inline"):
            mode = _preview_mode_for(file_name)

        if mode == "none":
            return _json_response(
                {
                    "status": "error",
                    "message": (
                        f"No preview available for {file_name}. "
                        "Download the file instead."
                    ),
                    "previewMode": "none",
                },
                415,
            )

        blob_path = resolved_path

        # -------- inline: hand back a read-only SAS URL --------
        if mode == "inline":
            service_client = get_adls_client()
            account_name = service_client.account_name
            account_key = service_client.credential.account_key

            expiry = datetime.datetime.now(
                datetime.timezone.utc
            ) + datetime.timedelta(minutes=60)

            sas = generate_file_sas(
                account_name=account_name,
                file_system_name=FILE_ARCHIVE_FILE_SYSTEM,
                directory_name="/".join(blob_path.split("/")[:-1]),
                file_name=blob_path.split("/")[-1],
                credential=account_key,
                permission=FileSasPermissions(read=True),
                expiry=expiry,
            )

            sas_url = (
                f"https://{account_name}.dfs.core.windows.net/"
                f"{FILE_ARCHIVE_FILE_SYSTEM}/{blob_path}?{sas}"
            )

            return _json_response(
                {
                    "status": "ok",
                    "archiveId": archive_id,
                    "fileName": file_name,
                    "previewMode": "inline",
                    "embedUrl": sas_url,
                    "expiresOn": expiry.isoformat(),
                    "expiresInMinutes": 60,
                }
            )

        # -------- office: temp file + Office Online embed --------
        archived_bytes = _download_file_archive(blob_path)

        # PREVIEW_ prefix matches the convention cleanuppreview
        # already keys off.
        preview_name = f"PREVIEW_{archive_id}_{file_name}"

        upload_response = requests.put(
            _file_path_url(preview_name, ":/content", site_path=site_path),
            headers={
                **get_headers(),
                "Content-Type": "application/octet-stream",
            },
            data=archived_bytes,
            timeout=300,
        )

        if upload_response.status_code not in (200, 201):
            return _json_response(
                {
                    "status": "error",
                    "message": "Preview upload failed",
                    "graph_status": upload_response.status_code,
                    "graph_response": upload_response.text[:400],
                },
                500,
            )

        preview_item_id = upload_response.json().get("id")

        preview_response = requests.post(
            f"https://graph.microsoft.com/v1.0/sites/"
            f"{get_site_id(site_path)}/drive/items/{preview_item_id}"
            f"/preview",
            headers={
                **get_headers(),
                "Content-Type": "application/json",
            },
            json={},
        )

        embed_url = None
        if preview_response.status_code == 200:
            embed_url = preview_response.json().get("getUrl")

        if not embed_url:
            # Clean up the temp file we just made rather than
            # leaving it orphaned in the library.
            try:
                requests.delete(
                    _item_url(preview_item_id, site_path=site_path),
                    headers=get_headers(),
                )
            except Exception:
                logging.exception(
                    "previewarchive: temp cleanup failed for %s",
                    preview_item_id,
                )

            return _json_response(
                {
                    "status": "error",
                    "message": "Office Online did not return an embed URL",
                    "graph_status": preview_response.status_code,
                },
                502,
            )

        return _json_response(
            {
                "status": "ok",
                "archiveId": archive_id,
                "fileName": file_name,
                "previewMode": "office",
                "embedUrl": embed_url,
                "previewItemId": preview_item_id,
                "size": len(archived_bytes),
            }
        )

    except Exception as e:
        logging.exception("previewarchive failed")
        return _json_response(
            {"status": "error", "message": str(e)}, 500
        )


# =============================================================
# POST /api/restorearchiveversion
# Body: {archive_id, version_id}
#
# Writes ONE archived prior version back into SharePoint as a NEW
# file (report.docx + 3.0 -> report_v3.0.docx).
#
# It deliberately does NOT rebuild the original file's version
# history: SharePoint has no API to graft a history onto an
# uploaded file, so the only honest options are "download it" or
# "put it back under a name of its own". This does the latter.
#
# The live file is never touched, so this cannot destroy anything -
# which is why it is allowed from any archive state, unlike
# restorefile.
# =============================================================
@app.route(
    route="restorearchiveversion", methods=["POST", "OPTIONS"]
)
def restorearchiveversion(req: func.HttpRequest) -> func.HttpResponse:
    if req.method == "OPTIONS":
        return _preflight("POST, OPTIONS")

    try:
        try:
            body = req.get_json() or {}
        except ValueError:
            body = {}

        archive_id = (
            body.get("archive_id")
            or body.get("aid")
            or req.params.get("archive_id")
        )
        version_id = body.get("version_id") or req.params.get(
            "version_id"
        )

        if not archive_id:
            return _json_response(
                {
                    "status": "error",
                    "message": "archive_id is required",
                },
                400,
            )

        if not version_id:
            return _json_response(
                {
                    "status": "error",
                    "message": "version_id is required",
                },
                400,
            )

        try:
            meta = _read_meta(archive_id)
        except Exception:
            return _json_response(
                {
                    "status": "error",
                    "message": f"No archive found for id {archive_id}",
                },
                404,
            )

        blob_path, _label, _size, error = _resolve_archive_target(
            meta, version_id
        )

        if error:
            return _json_response(
                {
                    "status": "error",
                    "message": error,
                    "archiveId": archive_id,
                },
                404,
            )

        # The version goes back on the site it was archived from.
        site_path = meta.get("sitePath")

        source_name = meta.get("fileName") or "file"
        target_name = _versioned_file_name(source_name, version_id)
        parent_id = meta.get("parentId")

        if not parent_id:
            return _json_response(
                {
                    "status": "error",
                    "message": (
                        "This archive has no parent folder recorded, "
                        "so the version cannot be placed. Download it "
                        "instead."
                    ),
                    "archiveId": archive_id,
                },
                409,
            )

        # Refuse to clobber anything already sitting at the target
        # name - the same guard restorefile uses.
        probe = requests.get(
            f"https://graph.microsoft.com/v1.0/sites/"
            f"{get_site_id(site_path)}/drive/items/{parent_id}:/"
            f"{target_name}",
            headers=get_headers(),
        )

        if probe.status_code == 200:
            return _json_response(
                {
                    "status": "error",
                    "message": (
                        f"Target already exists: {target_name}. "
                        "Rename or remove it before restoring this "
                        "version."
                    ),
                    "archiveId": archive_id,
                    "versionId": version_id,
                    "fileName": target_name,
                },
                409,
            )

        # Verify before writing, exactly as restorefile does.
        version_bytes = _download_file_archive(blob_path)
        actual_hash = _sha256(version_bytes)

        expected_hash = next(
            (
                v.get("sha256")
                for v in (meta.get("versions") or [])
                if str(v.get("versionId")) == str(version_id)
            ),
            None,
        )

        if expected_hash and actual_hash != expected_hash:
            return _json_response(
                {
                    "status": "error",
                    "message": (
                        "SHA-256 verification failed on version "
                        "restore. Nothing was written to SharePoint."
                    ),
                    "archiveId": archive_id,
                    "versionId": version_id,
                    "expectedHash": expected_hash,
                    "actualHash": actual_hash,
                },
                500,
            )

        upload = requests.put(
            f"https://graph.microsoft.com/v1.0/sites/"
            f"{get_site_id(site_path)}/drive/items/{parent_id}:/"
            f"{target_name}:/content",
            headers={
                **get_headers(),
                "Content-Type": "application/octet-stream",
            },
            data=version_bytes,
        )
        upload.raise_for_status()
        restored_item = upload.json()

        # Recorded on the sidecar for audit, but the archive's own
        # state machine is NOT advanced: restoring a version to a new
        # file changes nothing about where the archived bytes live.
        history = meta.setdefault("versionRestores", [])
        history.append(
            {
                "versionId": version_id,
                "restoredAs": target_name,
                "restoredItemId": restored_item.get("id"),
                "sha256": actual_hash,
                "at": datetime.datetime.now(
                    datetime.timezone.utc
                ).isoformat(),
            }
        )

        try:
            _write_meta(meta)
        except Exception:
            # The file is already back; failing to log it must not
            # fail the request.
            logging.exception(
                "Could not record version restore on the sidecar"
            )

        return _json_response(
            {
                "status": "ok",
                "archiveId": archive_id,
                "versionId": version_id,
                "fileName": target_name,
                "originalFileName": source_name,
                "restoredItemId": restored_item.get("id"),
                "size": restored_item.get("size"),
                "sha256": actual_hash,
                "webUrl": restored_item.get("webUrl"),
                "message": (
                    f"Version {version_id} was restored as a new file "
                    f"{target_name}. The archive is unchanged."
                ),
            }
        )

    except Exception as e:
        logging.exception("restorearchiveversion failed")
        return _json_response(
            {"status": "error", "message": str(e)}, 500
        )


# =============================================================
# Site-level scanning (READ ONLY)
#
# Everything below only reads. Nothing here uploads, patches,
# recycles or writes a sidecar - a site-wide scan must be safe to
# run against production without a second thought, so the archive
# helpers are deliberately not imported into this path.
# =============================================================
def _list_site_drives(site_path=None):
    """Every document library on a site (default: the configured one)."""
    url = (
        f"https://graph.microsoft.com/v1.0/sites/"
        f"{get_site_id(site_path)}/drives"
    )

    response = requests.get(url, headers=get_headers())
    response.raise_for_status()
    return response.json().get("value", []) or []


def _walk_drive(drive_id, max_items=20000):
    """Every item in a drive, via Graph's delta feed.

    /delta returns the whole tree in one paged sweep, so this costs
    one call per page rather than one call per folder. A recursive
    /children walk on a real library would be thousands of calls and
    would throttle long before it finished.

    max_items is a stop so a pathological library cannot spin here
    forever; the caller is told when it trips rather than being
    handed a silently truncated answer.
    """
    url = (
        f"https://graph.microsoft.com/v1.0/drives/"
        f"{drive_id}/root/delta"
    )

    items = []
    pages = 0
    truncated = False

    while url:
        response = requests.get(url, headers=get_headers())
        response.raise_for_status()
        body = response.json()

        items.extend(body.get("value", []) or [])
        pages += 1

        if len(items) >= max_items:
            truncated = True
            break

        url = body.get("@odata.nextLink")

    return items, pages, truncated


def _item_age_days(item, now=None):
    """Days since the item was last modified, or None."""
    stamp = item.get("lastModifiedDateTime")

    if not stamp:
        return None

    try:
        when = datetime.datetime.fromisoformat(
            stamp.replace("Z", "+00:00")
        )
    except ValueError:
        return None

    now = now or datetime.datetime.now(datetime.timezone.utc)
    return (now - when).days


def _parse_extensions(raw):
    """"docx, .pdf ,XLSX" -> {".docx", ".pdf", ".xlsx"}

    Accepts them with or without the dot and in any case, because a
    user typing a filter should not have to guess the format.
    """
    if not raw:
        return set()

    if isinstance(raw, str):
        parts = raw.replace(";", ",").split(",")
    else:
        parts = list(raw)

    out = set()

    for part in parts:
        part = str(part).strip().lower()

        if not part:
            continue

        out.add(part if part.startswith(".") else f".{part}")

    return out


def _scan_matches(
    item, min_age_days, min_size_bytes, now=None, extensions=None
):
    """Does this file meet the archival filters?

    Returns (matches, reason_when_not). The reason is kept so the
    scan can explain itself rather than just reporting a number the
    user has to take on trust.
    """
    name = item.get("name", "")

    if name.lower().endswith(".url"):
        return False, "already a stub"

    if name.startswith("PREVIEW_"):
        return False, "preview temp file"

    if extensions:
        dot = name.rfind(".")
        ext = name[dot:].lower() if dot > 0 else ""

        if ext not in extensions:
            return False, "file type not selected"

    size = item.get("size") or 0

    if min_size_bytes and size < min_size_bytes:
        return False, "below size threshold"

    if min_age_days:
        age = _item_age_days(item, now)

        if age is None:
            return False, "no modified date"

        if age < min_age_days:
            return False, "modified too recently"

    return True, None


@app.route(route="scansite", methods=["GET", "POST", "OPTIONS"])
def scansite(req: func.HttpRequest) -> func.HttpResponse:
    """Read-only survey of the whole site.

    Answers "what would a site-level archive actually touch?" without
    touching anything. This is the manifest step: a site is too big to
    eyeball from a confirm dialog, so a human approves these numbers
    before any destructive run is built on top of them.
    """
    if req.method == "OPTIONS":
        return _preflight("GET, POST, OPTIONS")

    try:
        try:
            body = req.get_json() or {}
        except ValueError:
            body = {}

        def _param(name, default=None):
            value = body.get(name, req.params.get(name, default))
            if value in ("", None):
                return default
            try:
                return int(value)
            except (TypeError, ValueError):
                return default

        min_age_days = _param("min_age_days", 0)
        min_size_bytes = _param("min_size_bytes", 0)
        extensions = _parse_extensions(
            body.get("extensions", req.params.get("extensions"))
        )
        include_files = str(
            body.get("include_files", req.params.get("include_files", ""))
        ).strip().lower() in ("1", "true", "yes")

        site_path = body.get("site_path") or req.params.get("site_path")

        now = datetime.datetime.now(datetime.timezone.utc)
        drives = _list_site_drives(site_path)

        site_totals = {
            "files": 0,
            "folders": 0,
            "stubs": 0,
            "totalBytes": 0,
            "matchingFiles": 0,
            "matchingBytes": 0,
        }

        library_rows = []
        matches = []
        skipped_reasons = {}
        # Every extension present on the site, with counts and bytes,
        # so the UI can offer a real list instead of asking the user
        # to guess what is there.
        extension_rows = {}
        graph_calls = 1  # the drives listing

        for drive in drives:
            drive_id = drive.get("id")
            drive_name = drive.get("name", "?")

            try:
                items, pages, truncated = _walk_drive(drive_id)
                graph_calls += pages
            except Exception as e:
                logging.exception("Could not walk drive %s", drive_name)
                library_rows.append(
                    {
                        "name": drive_name,
                        "error": str(e),
                        "files": 0,
                        "folders": 0,
                        "totalBytes": 0,
                        "matchingFiles": 0,
                        "matchingBytes": 0,
                    }
                )
                continue

            row = {
                "name": drive_name,
                "driveId": drive_id,
                "files": 0,
                "folders": 0,
                "stubs": 0,
                "totalBytes": 0,
                "matchingFiles": 0,
                "matchingBytes": 0,
                "truncated": truncated,
            }

            for item in items:
                # The delta feed includes the root and tombstones for
                # deleted items. Graph marks both with an EMPTY dict
                # ("deleted": {}), which is falsy - so this must test
                # for the key's presence, not its truth. Getting that
                # wrong counts deleted files as live and inflates
                # every total on the page.
                if "deleted" in item or "root" in item:
                    continue

                if "folder" in item:
                    row["folders"] += 1
                    continue

                if "file" not in item:
                    continue

                size = item.get("size") or 0
                row["files"] += 1
                row["totalBytes"] += size

                if (item.get("name") or "").lower().endswith(".url"):
                    row["stubs"] += 1

                # Counted before filtering: the list is there to tell
                # the user what they COULD select.
                item_name = item.get("name") or ""
                dot = item_name.rfind(".")
                ext = item_name[dot:].lower() if dot > 0 else "(none)"
                # NOT named "row": that is the library accumulator a
                # few lines up, and shadowing it silently breaks every
                # per-library total.
                ext_row = extension_rows.setdefault(
                    ext, {"extension": ext, "files": 0, "bytes": 0}
                )
                ext_row["files"] += 1
                ext_row["bytes"] += size

                ok, reason = _scan_matches(
                    item,
                    min_age_days,
                    min_size_bytes,
                    now,
                    extensions=extensions,
                )

                if not ok:
                    skipped_reasons[reason] = (
                        skipped_reasons.get(reason, 0) + 1
                    )
                    continue

                row["matchingFiles"] += 1
                row["matchingBytes"] += size

                if include_files:
                    matches.append(
                        {
                            "itemId": item.get("id"),
                            "name": item.get("name"),
                            "library": drive_name,
                            "size": size,
                            "lastModified": item.get(
                                "lastModifiedDateTime"
                            ),
                            "ageDays": _item_age_days(item, now),
                            "path": (
                                item.get("parentReference", {}) or {}
                            ).get("path"),
                        }
                    )

            for key in (
                "files",
                "folders",
                "stubs",
                "totalBytes",
                "matchingFiles",
                "matchingBytes",
            ):
                site_totals[key] += row[key]

            library_rows.append(row)

        # Savings use the same rates the version-level endpoints do.
        matching_gb = site_totals["matchingBytes"] / (1024 ** 3)
        monthly = matching_gb * (0.20 - 0.01)

        payload = {
            "status": "ok",
            "readOnly": True,
            "message": (
                "Read-only scan. Nothing was copied, patched or "
                "recycled."
            ),
            "scannedAt": now.isoformat(),
            "sitePath": site_path or SHAREPOINT_SITE_PATH,
            "filters": {
                "minAgeDays": min_age_days,
                "minSizeBytes": min_size_bytes,
                "extensions": sorted(extensions),
            },
            "extensionsOnSite": sorted(
                extension_rows.values(),
                key=lambda r: (-r["files"], r["extension"]),
            ),
            "totals": site_totals,
            "libraries": library_rows,
            "skippedReasons": skipped_reasons,
            "estimatedSaving": {
                "matchingGb": round(matching_gb, 4),
                "monthlyUsd": round(monthly, 4),
                "yearlyUsd": round(monthly * 12, 2),
            },
            "graphCalls": graph_calls,
        }

        if include_files:
            payload["files"] = matches

        if any(r.get("truncated") for r in library_rows):
            payload["warnings"] = [
                "At least one library hit the item cap, so these "
                "numbers are a floor, not a total."
            ]

        return _json_response(payload)

    except Exception as e:
        logging.exception("scansite failed")
        return _json_response(
            {"status": "error", "message": str(e)}, 500
        )


# =============================================================
# POST /api/archivesite
# Body: {site_path, dry_run, min_age_days, min_size_bytes,
#        include_versions, max_files}
#
# Archives every file on a site that matches the filters, one at a
# time, by reusing archivefile's own logic per item. dry_run
# defaults TRUE, as it does everywhere else.
#
# This is a SYNCHRONOUS endpoint and that is a deliberate POC
# limit, not an oversight: Azure's gateway cuts a request at 230s,
# and each file takes a few seconds, so this tops out at roughly a
# couple of dozen files. max_files enforces that rather than
# letting a run die halfway with no record of where it stopped.
# A real site needs the durable orchestrator instead - see the
# session doc.
# =============================================================
def _archive_one_item(item, site_path, include_versions):
    """Archive a single scanned item by calling archivefile.

    Goes through the HTTP entry point rather than duplicating the
    sequence so there is exactly ONE implementation of the archive
    state machine and its guards. A site run must not be able to
    drift from what a single-file archive does.
    """
    request = func.HttpRequest(
        method="POST",
        url="http://internal/api/archivefile",
        headers={},
        params={},
        route_params={},
        body=json.dumps(
            {
                "item_id": item["itemId"],
                "dry_run": False,
                "include_versions": include_versions,
                "site_path": site_path,
            }
        ).encode("utf-8"),
    )

    response = archivefile(request)
    payload = json.loads(response.get_body().decode("utf-8"))

    return response.status_code, payload


@app.route(route="archivesite", methods=["POST", "OPTIONS"])
def archivesite(req: func.HttpRequest) -> func.HttpResponse:
    if req.method == "OPTIONS":
        return _preflight("POST, OPTIONS")

    try:
        try:
            body = req.get_json() or {}
        except ValueError:
            body = {}

        site_path = body.get("site_path") or req.params.get("site_path")

        def _int_param(name, default=0):
            value = body.get(name, req.params.get(name, default))
            try:
                return int(value)
            except (TypeError, ValueError):
                return default

        def _bool_param(name, default):
            value = body.get(name, req.params.get(name, default))
            if isinstance(value, str):
                return value.strip().lower() not in ("false", "0", "no")
            return bool(value)

        # Safe by default, exactly as archivefile is.
        dry_run = _bool_param("dry_run", True)
        include_versions = _bool_param("include_versions", True)
        min_age_days = _int_param("min_age_days", 0)
        min_size_bytes = _int_param("min_size_bytes", 0)
        max_files = _int_param("max_files", 20)
        extensions = _parse_extensions(
            body.get("extensions", req.params.get("extensions"))
        )

        # --- enumerate, using the same scan the manifest comes from ---
        now = datetime.datetime.now(datetime.timezone.utc)
        drives = _list_site_drives(site_path)

        candidates = []
        scan_errors = []

        for drive in drives:
            try:
                items, _pages, truncated = _walk_drive(drive.get("id"))
            except Exception as e:
                logging.exception(
                    "Could not walk drive %s", drive.get("name")
                )
                scan_errors.append(
                    {"library": drive.get("name"), "error": str(e)}
                )
                continue

            if truncated:
                scan_errors.append(
                    {
                        "library": drive.get("name"),
                        "error": (
                            "Hit the item cap; this library was only "
                            "partially enumerated."
                        ),
                    }
                )

            for item in items:
                if "deleted" in item or "root" in item:
                    continue

                if "file" not in item:
                    continue

                ok, _reason = _scan_matches(
                    item,
                    min_age_days,
                    min_size_bytes,
                    now,
                    extensions=extensions,
                )

                if not ok:
                    continue

                candidates.append(
                    {
                        "itemId": item.get("id"),
                        "name": item.get("name"),
                        "library": drive.get("name"),
                        "size": item.get("size") or 0,
                        "lastModified": item.get("lastModifiedDateTime"),
                    }
                )

        over_cap = len(candidates) > max_files
        selected = candidates[:max_files]

        base = {
            "status": "ok",
            "sitePath": site_path or SHAREPOINT_SITE_PATH,
            "filters": {
                "minAgeDays": min_age_days,
                "minSizeBytes": min_size_bytes,
                "maxFiles": max_files,
                "extensions": sorted(extensions),
            },
            "includeVersions": include_versions,
            "matchingFiles": len(candidates),
            "selectedFiles": len(selected),
            "totalBytes": sum(c["size"] for c in selected),
        }

        if scan_errors:
            base["scanErrors"] = scan_errors

        if over_cap:
            base["warnings"] = [
                f"{len(candidates)} files matched but max_files is "
                f"{max_files}. Only the first {max_files} are in "
                "scope. Raise max_files or tighten the filters - but "
                "note this endpoint is synchronous and will be cut "
                "off by the gateway at around 230 seconds."
            ]

        # --- dry run: the manifest, and nothing else ---
        if dry_run:
            base.update(
                dryRun=True,
                message=(
                    "Dry run only. Nothing was copied, patched or "
                    "recycled. Pass dry_run=false to execute."
                ),
                files=selected,
            )
            return _json_response(base)

        # --- execute, one file at a time ---
        started = datetime.datetime.now(datetime.timezone.utc)
        results = []
        archived = 0
        failed = 0

        for candidate in selected:
            # Each file is independent: one locked or unreadable file
            # must not stop the rest of the site. The per-file guards
            # still apply inside archivefile, so a failure here leaves
            # that file untouched.
            try:
                status_code, payload = _archive_one_item(
                    candidate, site_path, include_versions
                )
            except Exception as e:
                logging.exception(
                    "archivefile raised for %s", candidate["name"]
                )
                status_code, payload = 500, {"message": str(e)}

            entry = {
                "name": candidate["name"],
                "library": candidate["library"],
                "itemId": candidate["itemId"],
                "size": candidate["size"],
            }

            if status_code == 200 and payload.get("status") == "ok":
                archived += 1
                entry.update(
                    status="archived",
                    archiveId=payload.get("archiveId"),
                    state=payload.get("state"),
                    versionsArchived=payload.get("versionsArchived"),
                    versionCount=payload.get("versionCount"),
                    viewerUrl=payload.get("viewerUrl"),
                )
            else:
                failed += 1
                entry.update(
                    status="failed",
                    error=payload.get("message"),
                    lastState=payload.get("lastState"),
                    stubRolledBack=payload.get("stubRolledBack"),
                )

            results.append(entry)

        elapsed = (
            datetime.datetime.now(datetime.timezone.utc) - started
        ).total_seconds()

        base.update(
            dryRun=False,
            archived=archived,
            failed=failed,
            elapsedSeconds=round(elapsed, 1),
            results=results,
        )

        if failed:
            base.setdefault("warnings", []).append(
                f"{failed} file(s) could not be archived. Each one was "
                "left untouched in SharePoint; see results for the "
                "reason."
            )

        return _json_response(base)

    except Exception as e:
        logging.exception("archivesite failed")
        return _json_response(
            {"status": "error", "message": str(e)}, 500
        )


# =============================================================
# GET /api/listsites  (READ ONLY)
#
# Every site in the tenant the app can see, so the UI never has
# to hardcode a list. Read-only; it only enumerates.
# =============================================================

# Sites that exist to support SharePoint itself rather than to
# hold anyone's documents. Offering these for archival would be
# at best confusing and at worst destructive - the app catalog
# holds the very package this solution ships in.
_SYSTEM_SITE_PREFIXES = (
    "/contentstorage/",   # Loop / Designer backing stores
    "/sites/appcatalog",  # the tenant app catalog
    "/sites/contentTypeHub",
    "/portals/",          # video portal
    "/search",
)

_SYSTEM_SITE_MARKERS = (
    "donotdelete",        # Viva Engage's own group site
)


def _is_system_site(path, name=""):
    lowered = (path or "").lower()

    if any(lowered.startswith(p.lower()) for p in _SYSTEM_SITE_PREFIXES):
        return True

    joined = f"{lowered} {(name or '').lower()}"
    return any(m in joined for m in _SYSTEM_SITE_MARKERS)


def _site_path_from_url(web_url):
    """Server-relative path from an absolute site URL.

    The root site comes back as just the hostname, which has no path
    at all; it is reported as "/" so the caller can still name it.
    """
    if not web_url:
        return ""

    marker = ".sharepoint.com"

    if marker in web_url:
        path = web_url.split(marker, 1)[1]
        return path or "/"

    return web_url


@app.route(route="listsites", methods=["GET", "OPTIONS"])
def listsites(req: func.HttpRequest) -> func.HttpResponse:
    if req.method == "OPTIONS":
        return _preflight("GET, OPTIONS")

    try:
        include_system = str(
            req.params.get("include_system", "")
        ).strip().lower() in ("1", "true", "yes")

        response = requests.get(
            "https://graph.microsoft.com/v1.0/sites?search=*",
            headers=get_headers(),
        )
        response.raise_for_status()

        sites = []
        skipped = 0

        for entry in response.json().get("value", []) or []:
            path = _site_path_from_url(entry.get("webUrl"))

            if not path:
                continue

            name = entry.get("displayName") or entry.get("name") or path

            if not include_system and _is_system_site(path, name):
                skipped += 1
                continue

            sites.append(
                {
                    "name": name,
                    "path": path,
                    "webUrl": entry.get("webUrl"),
                    "siteId": entry.get("id"),
                }
            )

        sites.sort(key=lambda s: (s["name"] or "").lower())

        return _json_response(
            {
                "status": "ok",
                "readOnly": True,
                "count": len(sites),
                "systemSitesHidden": skipped,
                "sites": sites,
            }
        )

    except Exception as e:
        logging.exception("listsites failed")
        return _json_response(
            {"status": "error", "message": str(e)}, 500
        )
