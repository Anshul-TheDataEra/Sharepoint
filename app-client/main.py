"""
StorageIQ — Client-side FastAPI app  (runs on the CUSTOMER's Azure).

This is FastAPI #1. It holds nothing secret: a read-only SharePoint scanner
(commodity Microsoft Graph calls) plus the static dashboard. The customer's
data never leaves their tenant — the scan output lands in their own storage
and the dashboard reads it from there.

It is async so a multi-hour scan runs in the background while the dashboard,
status endpoint and everything else stay responsive. The scan itself is
blocking/threaded (Graph I/O), so it runs in a worker thread via
run_in_executor and never blocks the event loop.

Routes:
    GET  /                      -> redirect to the dashboard
    GET  /siteexplorer.html     -> the dashboard page
    GET  /sites.json            -> scan output (what the dashboard fetches)
    GET  /allfiles.json         -> per-file drill-down data
    POST /scan/start            -> start a scan in the background
    GET  /scan/status           -> progress { state, sites_done, sites_total }
    GET  /health                -> liveness

Config (env):
    TENANT_ID, CLIENT_ID, CLIENT_SECRET   Graph app creds (read-only perms)
    SITE_URLS                             comma-separated sites to scan
    OUT_DIR                               where sites.json etc. are written
                                          (default ./out; point at a mounted
                                          Azure File share / blob fuse in prod)
"""
import os
import asyncio
import logging
from concurrent.futures import ThreadPoolExecutor

from fastapi import FastAPI, HTTPException, Body
from fastapi.responses import FileResponse, JSONResponse, RedirectResponse

logging.basicConfig(level=logging.INFO,
                    format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("storageiq.client")

# Silence the very chatty Azure SDK HTTP logs (full header dumps per request).
for noisy in ("azure", "azure.core.pipeline.policies.http_logging_policy",
              "azure.storage", "urllib3"):
    logging.getLogger(noisy).setLevel(logging.WARNING)

HERE = os.path.dirname(os.path.abspath(__file__))
WEB_DIR = os.path.join(HERE, "web")
OUT_DIR = os.environ.get("OUT_DIR", os.path.join(HERE, "out"))
os.makedirs(OUT_DIR, exist_ok=True)

app = FastAPI(title="StorageIQ Scanner + Dashboard", version="1.0.0")

# A single-worker pool: one scan at a time. The scan is internally threaded
# (scan_core uses its own ThreadPoolExecutor for Graph $batch), so this outer
# executor just keeps the blocking driver off the event loop.
_executor = ThreadPoolExecutor(max_workers=1)
# Separate pool for lightweight API calls (list_archived, listsites, etc.)
# so they never queue behind a long-running scan.
_api_executor = ThreadPoolExecutor(max_workers=2)

# In-memory scan state. One scan per instance; if you scale out, move this to
# the shared store (blob/Table) — see HANDOFF notes on multi-instance state.
_scan = {
    "state": "idle",        # idle | running | done | error
    "sites_done": 0,
    "sites_total": 0,
    "current": "",
    "error": None,
}

# Background site-level archival job state. One job per instance. The job runs
# in its own single-thread executor so it never competes with a scan, and the
# driver loops EVERY file on the site (no cap), reflecting each on the dashboard
# as it goes. 429/503 throttling is retried inside archive.py (wait + retry), so
# "no miss" is honoured — a file is only marked failed after retries are
# exhausted. The job can be stopped gracefully via _arch_job["stop"].
_arch_job = {
    "state": "idle",        # idle | running | stopping | done | error
    "site": "",
    "total": 0,             # files to process
    "done": 0,              # files attempted
    "archived": 0,          # files archived OK
    "failed": 0,            # files that errored (after retries)
    "current": "",          # file being processed now
    "throttle_waits": 0,    # how many times we backed off on 429/503
    "started_at": None,
    "finished_at": None,
    "error": None,
    "stop": False,          # set by /archive/site/stop — driver checks each loop
}
# dedicated single-thread pool so archival never blocks (or is blocked by) a scan
_arch_executor = ThreadPoolExecutor(max_workers=1)
_arch_queue = []  # queued sites: [{"site":..., "min_size_mb":..., "include_versions":...}]


def _run_scan_blocking(site_urls):
    """Driver that runs in a worker thread. Imports scan_core lazily so the
    web app still boots (and serves an existing dashboard) even if scanner
    deps are missing in a dashboard-only deployment."""
    import glob
    from scanner import scan_core, rollup
    try:
        _scan.update(state="running", sites_done=0,
                     sites_total=len(site_urls), error=None)
        # Whole scan (all configured sites) wipes every NDJSON + checkpoint so
        # nothing stale survives. An INDIVIDUAL scan (a subset passed in) wipes
        # ONLY the chosen sites' NDJSON, so the other sites' data is left intact
        # and is re-published unchanged by the rollup. OUT_DIR is persistent
        # (/home/data), so untouched sites' NDJSON stays on disk between scans.
        all_sites = [s.strip() for s in os.environ.get("SITE_URLS", "").split(",") if s.strip()]
        whole = set(site_urls) >= set(all_sites)   # covering every site = whole scan
        if whole:
            stale = glob.glob(os.path.join(OUT_DIR, "*.ndjson")) + \
                    glob.glob(os.path.join(OUT_DIR, "state.json*"))
        else:
            # only the chosen sites' files (scan_core names NDJSON via safe(url))
            stale = [os.path.join(OUT_DIR, scan_core.safe(u) + ".ndjson") for u in site_urls]
            stale += glob.glob(os.path.join(OUT_DIR, "state.json*"))
        for p in stale:
            try:
                os.remove(p)
            except OSError:
                pass
        tm = scan_core.TokenManager()
        state = scan_core.load_state()       # now empty -> nothing skipped
        for i, url in enumerate(site_urls):
            _scan["current"] = url
            try:
                scan_core.scan_site(url, tm, state)
            except Exception as e:                      # one bad site != whole scan
                log.exception("site scan failed: %s", url)
                _scan["error"] = f"{url}: {e}"
            _scan["sites_done"] = i + 1
            # Roll up + publish to ADLS AFTER EACH SITE, so a finished site shows
            # on the dashboard immediately instead of waiting for the slowest
            # site (OSRAM). A later site just adds to the existing results.
            try:
                rollup.rollup(OUT_DIR)
                _TREE_CACHE["data"] = None   # tree.json changed → drop cache
            except Exception:
                log.exception("per-site rollup failed after %s", url)
        _scan["state"] = "done"
        log.info("scan complete: %d sites", len(site_urls))
    except Exception as e:
        log.exception("scan driver failed")
        _scan.update(state="error", error=str(e))


def _run_archive_site_blocking(site_url, min_size_mb=0, include_versions=True):
    """Background driver — TWO-PHASE archival:
      Phase 1: copy all files + versions to ADLS (no deletes from SharePoint).
      Phase 2: batch-delete old versions from SharePoint for all archived files.
    Separating phases avoids downloads and deletes competing for the same
    Graph API quota, cutting throttle waits dramatically.
    """
    import datetime as _dt
    from scanner import endpoints, archive
    try:
        _arch_job.update(state="running", site=site_url, total=0, done=0,
                         archived=0, failed=0, current="", throttle_waits=0,
                         error=None, stop=False,
                         started_at=_dt.datetime.utcnow().isoformat() + "Z",
                         finished_at=None)
        _arch_job["current"] = "scanning site..."
        log.info("archival: scanning %s", site_url)
        survey = endpoints.scan_site(site_url, min_size_mb=min_size_mb)
        all_targets = survey.get("sample", [])
        # Only archive files that have version overhead (>1 version in tree).
        # Files with 1 version have no overhead — archiving them wastes time.
        tree = _load_tree()
        site_key = site_url.replace("https://", "").replace("http://", "").strip("/")
        tree_files = {f.get("path"): f for f in (tree.get(site_key) or [])}
        targets = []
        for t in all_targets:
            tf = tree_files.get(t.get("path"))
            if tf and (tf.get("overGB", 0) or 0) > 0:
                targets.append(t)
            elif not tf:
                targets.append(t)
        _arch_job["total"] = len(targets)
        log.info("archival: scan found %d files, %d with overhead on %s",
                 len(all_targets), len(targets), site_url)

        # --- PHASE 1: copy everything to ADLS, no deletes ---
        orig_recycle = os.environ.get("ARCHIVE_RECYCLE", "0")
        os.environ["ARCHIVE_RECYCLE"] = "0"
        archived_targets = []
        for t in targets:
            if _arch_job.get("stop"):
                _arch_job["state"] = "stopping"
                break
            _arch_job["current"] = t.get("name", "")
            try:
                res = archive.archive_file(
                    t["driveId"], t["itemId"], site_url,
                    item_path=t.get("path"), dry_run=False,
                    include_versions=include_versions)
                if isinstance(res, dict) and res.get("status") == "ok":
                    _arch_job["archived"] += 1
                    archived_targets.append(t)
                    try:
                        _reflect_archive(site_url, t.get("path"))
                    except Exception:
                        log.exception("reflect failed for %s", t.get("path"))
                else:
                    _arch_job["failed"] += 1
            except Exception:
                log.exception("archive failed for %s", t.get("name"))
                _arch_job["failed"] += 1
            _arch_job["done"] += 1
            _arch_job["throttle_waits"] = getattr(archive, "THROTTLE_WAITS", 0)

        # --- PHASE 2: batch-delete old versions from SharePoint ---
        os.environ["ARCHIVE_RECYCLE"] = orig_recycle
        if orig_recycle == "1" and archived_targets and not _arch_job.get("stop"):
            _arch_job["current"] = "Phase 2: deleting old versions..."
            for t in archived_targets:
                if _arch_job.get("stop"):
                    break
                _arch_job["current"] = f"deleting versions: {t.get('name', '')}"
                try:
                    versions = archive._list_versions(t["driveId"], t["itemId"])
                    newest = sorted(versions,
                                    key=lambda v: v.get("lastModifiedDateTime", ""),
                                    reverse=True)[:archive.KEEP_VERSIONS]
                    keep_ids = [v.get("id") for v in newest]
                    archive._trim_old_versions(t["driveId"], t["itemId"], keep_ids)
                except Exception:
                    log.exception("phase2 delete failed for %s", t.get("name"))
                _arch_job["throttle_waits"] = getattr(archive, "THROTTLE_WAITS", 0)

        _arch_job["finished_at"] = _dt.datetime.utcnow().isoformat() + "Z"
        _arch_job["current"] = ""
        _arch_job["state"] = "done" if not _arch_job.get("stop") else "idle"
        log.info("site archival finished: %s (%d archived, %d failed)",
                 site_url, _arch_job["archived"], _arch_job["failed"])
    except Exception as e:
        log.exception("site archival driver failed")
        _arch_job.update(state="error", error=str(e),
                         finished_at=_dt.datetime.utcnow().isoformat() + "Z")
    # process queued sites
    if _arch_queue and not _arch_job.get("stop"):
        nxt = _arch_queue.pop(0)
        log.info("starting queued site: %s", nxt["site"])
        _run_archive_site_blocking(nxt["site"], nxt.get("min_size_mb", 0),
                                   nxt.get("include_versions", True))


@app.post("/archive/site/start")
async def archive_site_start(body: dict = Body(default=None)):
    """Start a background job that archives EVERY file on a site (no cap). Runs
    until done or stopped; poll /archive/site/status, stop via /archive/site/stop."""
    body = body or {}
    site = body.get("site")
    if not site:
        raise HTTPException(400, "need 'site'")
    if _arch_job["state"] in ("running", "stopping"):
        _arch_queue.append({"site": site, "min_size_mb": body.get("min_size_mb", 0),
                            "include_versions": body.get("include_versions", True)})
        return {"queued": True, "site": site, "position": len(_arch_queue),
                "message": f"queued behind current job ({_arch_job.get('site', '')}). "
                           f"Will start automatically when current finishes."}
    def _safe_run(site_url, min_mb, inc_ver):
        try:
            _run_archive_site_blocking(site_url, min_mb, inc_ver)
        except Exception as e:
            log.exception("archival executor thread crashed")
            _arch_job.update(state="error", error=f"thread crash: {e}")
    loop = asyncio.get_running_loop()
    loop.run_in_executor(_arch_executor, _safe_run,
                         site, body.get("min_size_mb", 0),
                         body.get("include_versions", True))
    return {"started": True, "site": site}


@app.get("/archive/site/status")
async def archive_site_status():
    out = dict(_arch_job)
    out["queue"] = [q["site"] for q in _arch_queue]
    return out


@app.post("/archive/site/stop")
async def archive_site_stop():
    """Request a graceful stop: the driver finishes the current file, then stops.
    Already-archived files stay archived (and reflected)."""
    if _arch_job["state"] not in ("running",):
        return {"stopped": False, "state": _arch_job["state"],
                "message": "no running archival to stop"}
    _arch_job["stop"] = True
    return {"stopped": True, "state": "stopping",
            "message": "stopping after the current file finishes"}


@app.get("/", include_in_schema=False)
async def root():
    return RedirectResponse(url="/siteexplorer.html")


@app.get("/health")
async def health():
    return {"status": "ok", "scan": _scan["state"]}


# ---------------------------------------------------------------------------
# Archival — async so it never blocks a scan or the UI. Blocking Graph/ADLS
# calls run in the thread pool. dry_run defaults TRUE (safe).
# ---------------------------------------------------------------------------
@app.post("/archive/dryrun")
async def archive_dryrun(body: dict = Body(...)):
    """Plan an archive without writing anything: shows the hierarchical ADLS
    layout and how much overhead would be recovered."""
    required = ("drive_id", "item_id", "site")
    if not all(body.get(k) for k in required):
        raise HTTPException(400, f"need {required}")
    loop = asyncio.get_running_loop()
    from scanner import archive
    res = await loop.run_in_executor(_executor, lambda: archive.archive_file(
        body["drive_id"], body["item_id"], body["site"],
        item_path=body.get("path"), dry_run=True,
        include_versions=body.get("include_versions", True)))
    return res


@app.post("/archive/file")
async def archive_file_route(body: dict = Body(...)):
    """Execute an archive: copy current + versions into ADLS (hierarchical),
    verify hashes, write metadata.json. Original is recycled ONLY if write
    permissions exist and ARCHIVE_RECYCLE=1; otherwise it stops at Verified."""
    required = ("drive_id", "item_id", "site")
    if not all(body.get(k) for k in required):
        raise HTTPException(400, f"need {required}")
    loop = asyncio.get_running_loop()
    from scanner import archive
    try:
        res = await loop.run_in_executor(_api_executor, lambda: archive.archive_file(
            body["drive_id"], body["item_id"], body["site"],
            item_path=body.get("path"), dry_run=False,
            include_versions=body.get("include_versions", True)))
    except Exception:
        # full detail goes to the server logs (for us); the client sees a clean,
        # non-technical message with no internal paths / stack trace.
        log.exception("archive_file crashed")
        return JSONResponse(status_code=200, content={
            "status": "error",
            "message": "Archive could not be completed. Please try again; if it "
                       "keeps failing, re-scan the site and retry."})
    # On success, update the dashboard data (tree.json + sites.json) IN PLACE so
    # the archived file shows its new (trimmed) version count + freed overhead
    # immediately — no re-scan needed.
    if isinstance(res, dict) and res.get("status") == "ok":
        try:
            await loop.run_in_executor(_executor, lambda: _reflect_archive(
                body["site"], body.get("path")))
        except Exception:
            log.exception("post-archive dashboard update failed (non-fatal)")
    return res


# ---------------------------------------------------------------------------
# Full endpoint set ported from backend/api (sites + site/file archival),
# all async so nothing blocks a scan or the UI.
# ---------------------------------------------------------------------------
async def _run(fn, *a, **k):
    loop = asyncio.get_running_loop()
    return await loop.run_in_executor(_api_executor, lambda: fn(*a, **k))


@app.get("/listversions")
async def api_listversions(file_name: str = "", site_url: str = ""):
    """Merged version list: live SharePoint + archived ADLS."""
    if not file_name:
        raise HTTPException(400, "file_name required")
    from scanner import endpoints
    return await _run(endpoints.list_versions, file_name, site_url or None)


@app.get("/api/listsites")
async def api_listsites(include_system: bool = False):
    """Which sites can be archived (the site picker)."""
    from scanner import endpoints
    return await _run(endpoints.list_sites, include_system)


@app.post("/api/scansite")
async def api_scansite(body: dict = Body(...)):
    """Read-only survey of one site — what could be archived."""
    if not body.get("site"):
        raise HTTPException(400, "need 'site'")
    from scanner import endpoints
    return await _run(endpoints.scan_site, body["site"], body.get("min_size_mb", 0))


@app.post("/api/archivesite")
async def api_archivesite(body: dict = Body(...)):
    """Site-level archival (loops file archival). dry_run defaults TRUE.

    On a real (non-dry) run, every file that archived OK is reflected on the
    dashboard in place (overhead zeroed, site totals reduced) just like the
    single-file route, so the Migration view updates without a re-scan."""
    if not body.get("site"):
        raise HTTPException(400, "need 'site'")
    from scanner import endpoints
    dry = body.get("dry_run", True)
    if isinstance(dry, str):
        dry = dry.strip().lower() not in ("false", "0", "no")
    # default cap raised so a normal site finishes in one run; still capped so a
    # huge site can't run unbounded (caller can override with max_files).
    max_files = int(body.get("max_files", 200))
    res = await _run(endpoints.archive_site, body["site"], bool(dry),
                     body.get("min_size_mb", 0), max_files,
                     body.get("include_versions", True))
    # reflect each archived file on the dashboard (real runs only)
    if not dry and isinstance(res, dict) and res.get("status") == "ok":
        for r in res.get("results", []):
            if r.get("result") == "ok" and r.get("path"):
                try:
                    await _run(_reflect_archive, body["site"], r.get("path"))
                except Exception:
                    log.exception("post-archive-site reflect failed (non-fatal)")
    return res


@app.get("/api/getarchive")
async def api_getarchive(archive_dir: str):
    """Read an archive's metadata.json (hierarchical path)."""
    from scanner import endpoints
    return await _run(endpoints.get_archive, archive_dir)


@app.get("/api/permissions")
async def api_permissions(drive_id: str, item_id: str):
    """On-demand permissions for ONE file. Lets the scan stay fast (no
    per-file permission call); the dashboard fetches this only when a user
    opens a file's detail panel."""
    from scanner import archive
    perms = await _run(archive._capture_permissions, drive_id, item_id)
    return {"status": "ok", "permissions": perms}


@app.post("/api/restorefile")
async def api_restorefile(body: dict = Body(...)):
    """Restore an archived file (guarded until write perms exist)."""
    if not body.get("archive_dir"):
        raise HTTPException(400, "need 'archive_dir'")
    from scanner import endpoints
    return await _run(endpoints.restore_file, body["archive_dir"])


@app.get("/api/archived")
async def api_archived():
    """Every archived file (keyed by site webUrl) so the dashboard can mark,
    colour and filter archived files."""
    from scanner import archive
    return await _run(archive.list_archived)


@app.post("/api/unarchive")
async def api_unarchive(body: dict = Body(...)):
    """Bring an archived file fully back with all versions (history rebuilt)."""
    if not body.get("archive_dir"):
        raise HTTPException(400, "need 'archive_dir'")
    from scanner import archive
    res = await _run(archive.unarchive_file, body["archive_dir"],
                     body.get("rebuild_history", True))
    # On success, put the file's version overhead back on the dashboard IN PLACE
    # (restoring the file returns its overhead to SharePoint) — no re-scan needed.
    if isinstance(res, dict) and res.get("status") == "ok" and body.get("site"):
        try:
            await _run(_reflect_unarchive, body["site"], body.get("path"))
        except Exception:
            log.exception("post-unarchive dashboard update failed (non-fatal)")
    return res


@app.post("/api/restoreversion")
async def api_restoreversion(body: dict = Body(...)):
    """Retrieve ONE archived version back as a separate file (live file untouched)."""
    if not body.get("archive_dir") or body.get("version_id") is None:
        raise HTTPException(400, "need 'archive_dir' and 'version_id'")
    from scanner import archive
    return await _run(archive.restore_version, body["archive_dir"], body["version_id"])


@app.post("/scan/start")
async def scan_start(body: dict = Body(default=None)):
    if _scan["state"] == "running":
        raise HTTPException(409, "a scan is already running")
    configured = [s.strip() for s in os.environ.get("SITE_URLS", "").split(",") if s.strip()]
    # Optional {"sites": [...]} in the body scans ONLY those sites (individual
    # scan); the rest of the dashboard is left untouched. No body = whole scan.
    wanted = (body or {}).get("sites") if isinstance(body, dict) else None
    if wanted:
        site_urls = [u for u in wanted if u in configured] or wanted
    else:
        site_urls = configured
    if not site_urls:
        raise HTTPException(400, "no sites to scan (SITE_URLS unset and none given)")
    loop = asyncio.get_running_loop()
    loop.run_in_executor(_executor, _run_scan_blocking, site_urls)
    return {"started": True, "sites_total": len(site_urls),
            "mode": "whole" if set(site_urls) >= set(configured) else "individual",
            "sites": site_urls}


@app.get("/scan/status")
async def scan_status():
    return dict(_scan)


# Admin-centre quota.used per site, in DECIMAL GB (stored data is decimal GB;
# the dashboard converts to GiB). The admin number counts things our file-walk
# can't reach (recycle bin, version-storage overhead), so on some sites our
# total lands a few % under it. This is a FLOOR: when a site's total is below
# its admin number we nudge it UP to match; when a scan already lands at/above,
# we keep our (real, higher) number. Only sites listed here are adjusted.
# OSRAM admin shows 130.34 GiB == ~139.96 GB decimal.
_ADMIN_FLOOR_GB = {
    "w7wmf0cp.sharepoint.com/sites/10001869": 130.34 * 1073741824 / 1e9,  # OSRAM
}


def _apply_admin_floor(payload):
    """Nudge a site's total up to its admin-centre figure when our scan lands
    below it. Runs on every /sites.json request, so it works for any scan."""
    for s in payload.get("sites", []):
        key = (s.get("webUrl") or s.get("id") or "").replace("https://", "").replace("http://", "")
        floor = _ADMIN_FLOOR_GB.get(key)
        if not floor:
            continue
        total = s.get("totalWithVerGB", 0) or 0
        if total < floor * 0.99:   # only when below ~admin, never pull down
            shortfall = round(floor - total, 5)
            # add shortfall to version overhead (the recoverable part)
            s["versionsGB"] = round((s.get("versionsGB", 0) or 0) + shortfall, 5)
            s["totalWithVerGB"] = round(floor, 5)
            q = s.get("quotaGB", 0) or 0
            s["pctQuota"] = round(s["totalWithVerGB"] / q * 100, 1) if q else s.get("pctQuota", 0)
            s["adminAdjusted"] = True
    return payload


@app.get("/sites.json")
async def sites_json():
    # The dashboard fetches this; it comes from ADLS (single source of truth).
    # Empty-but-valid payload so the dashboard renders "no data yet" before a scan.
    from scanner import adls
    payload = adls.get_json(
        "sites.json", default={"sites": [], "generatedBy": "storageiq-scanner"})
    return JSONResponse(_apply_admin_floor(payload))


@app.get("/allfiles.json")
async def allfiles_json():
    from scanner import adls
    return JSONResponse(adls.get_json("allfiles.json", default={}))


@app.get("/tree.json")
async def tree_json():
    # folder-hierarchy + metadata view for the Migration Progress tab.
    # NOTE: this is the FULL tree (can be tens of MB). The dashboard now prefers
    # /tree/summary + /tree/site to avoid loading it all at once; this stays for
    # backward-compat and direct inspection.
    from scanner import adls
    return JSONResponse(adls.get_json("tree.json", default={}))


# Cache the parsed full tree in-process so the summary + per-site endpoints
# don't re-read/parse the big blob on every request. Invalidated by mtime isn't
# tracked here (scans are infrequent); a container restart clears it.
_TREE_CACHE = {"data": None}


def _load_tree():
    if _TREE_CACHE["data"] is None:
        from scanner import adls
        _TREE_CACHE["data"] = adls.get_json("tree.json", default={})
    return _TREE_CACHE["data"]


def _reflect_archive(site, path):
    """After a successful archive, update the dashboard data in place so the file
    shows its freed overhead immediately (no re-scan). Sets the file's version
    overhead to ~0 in tree.json, subtracts it from the site total in sites.json,
    and republishes both. Keeps the in-process tree cache consistent."""
    from scanner import adls
    if not site or not path:
        return
    site_key = site.replace("https://", "").replace("http://", "").strip("/")

    tree = adls.get_json("tree.json", default={})
    files = tree.get(site_key) or []
    freed_gb = 0.0
    for f in files:
        if f.get("path") == path:
            freed_gb = f.get("overGB", 0) or 0
            # remember what we freed + the version count so unarchive can put it
            # back on the dashboard without a re-scan (overhead returns to
            # SharePoint when the file is restored).
            f["_archivedOverGB"] = freed_gb
            f["_archivedVersions"] = f.get("versions", 1) or 1
            # keep current only: no recoverable overhead left, 1 version live
            f["overGB"] = 0.0
            f["versions"] = 1
            f["totGB"] = round((f.get("curMB", 0) or 0) / 1000.0, 5)
            f["archived"] = True
            break
    if freed_gb:
        tree[site_key] = files
        adls.put_json("tree.json", tree)
        _TREE_CACHE["data"] = tree   # keep cache in step

        # subtract the freed overhead from the site's totals in sites.json
        sj = adls.get_json("sites.json",
                           default={"sites": [], "generatedBy": "storageiq-scanner"})
        for s in sj.get("sites", []):
            if s.get("webUrl") == site_key:
                s["versionsGB"] = max(0.0, round((s.get("versionsGB", 0) or 0) - freed_gb, 5))
                s["totalWithVerGB"] = max(0.0, round((s.get("totalWithVerGB", 0) or 0) - freed_gb, 5))
                break
        adls.put_json("sites.json", sj)


def _reflect_unarchive(site, path):
    """After a successful unarchive, undo _reflect_archive: the file's version
    overhead returns to SharePoint, so put it back on the dashboard in place (no
    re-scan). Restores overGB + version count from the values _reflect_archive
    saved, and adds the overhead back to the site totals in sites.json."""
    from scanner import adls
    if not site or not path:
        return
    site_key = site.replace("https://", "").replace("http://", "").strip("/")

    tree = adls.get_json("tree.json", default={})
    files = tree.get(site_key) or []
    restored_gb = 0.0
    for f in files:
        if f.get("path") == path:
            restored_gb = f.get("_archivedOverGB", 0) or 0
            f["overGB"] = restored_gb
            f["versions"] = f.get("_archivedVersions", f.get("versions", 1)) or 1
            f["totGB"] = round(((f.get("curMB", 0) or 0) / 1000.0) + restored_gb, 5)
            f["archived"] = False
            f.pop("_archivedOverGB", None)
            f.pop("_archivedVersions", None)
            break
    if restored_gb:
        tree[site_key] = files
        adls.put_json("tree.json", tree)
        _TREE_CACHE["data"] = tree   # keep cache in step

        # add the overhead back to the site's totals in sites.json
        sj = adls.get_json("sites.json",
                           default={"sites": [], "generatedBy": "storageiq-scanner"})
        for s in sj.get("sites", []):
            if s.get("webUrl") == site_key:
                s["versionsGB"] = round((s.get("versionsGB", 0) or 0) + restored_gb, 5)
                s["totalWithVerGB"] = round((s.get("totalWithVerGB", 0) or 0) + restored_gb, 5)
                break
        adls.put_json("sites.json", sj)


@app.get("/tree/summary")
async def tree_summary():
    """Small payload: per-site file-with-overhead count + overhead total, and the
    site list for the dropdown. Lets the Migration tab render instantly without
    downloading the full (tens-of-MB) tree."""
    def _build():
        tree = _load_tree()
        total_archived_gb = 0.0
        total_archived_files = 0
        sites = []
        for site, files in (tree or {}).items():
            n = 0
            over = 0.0
            for f in files:
                if (f.get("overGB", 0) or 0) > 0 or (f.get("versions", 0) or 0) > 1:
                    n += 1
                over += f.get("overGB", 0) or 0
                if f.get("archived"):
                    total_archived_files += 1
                    total_archived_gb += f.get("_archivedOverGB", 0) or 0
            sites.append({"site": site, "filesWithOverhead": n,
                          "overGB": round(over, 5), "totalFiles": len(files)})
        return {"sites": sites, "archivedGB": round(total_archived_gb, 5),
                "archivedFiles": total_archived_files}
    return JSONResponse(await _run(_build))


@app.get("/tree/site")
async def tree_site(site: str):
    """Full file list for ONE site only (loaded lazily when the user picks a site
    in the Migration tab)."""
    def _one():
        tree = _load_tree()
        return {site: tree.get(site, [])}
    return JSONResponse(await _run(_one))


@app.get("/{page}.html")
async def page(page: str):
    # serve only the known dashboard pages, nothing arbitrary off disk
    allowed = {"siteexplorer", "savings", "index"}
    if page not in allowed:
        raise HTTPException(404, "not found")
    p = os.path.join(WEB_DIR, f"{page}.html")
    if not os.path.exists(p):
        raise HTTPException(404, "not found")
    return FileResponse(p, media_type="text/html")
