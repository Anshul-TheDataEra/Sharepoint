"""
Archival + site endpoints, ported from backend/api/function_app.py into the
client FastAPI app. Same flow, same behaviour:

  listsites        -> list SharePoint sites (the "which sites" picker)
  scansite         -> read-only survey of one site (what COULD be archived)
  archivefile      -> archive one file         (file-level)
  archivesite      -> archive a whole site     (site-level, loops archivefile)
  getarchive       -> read an archive's metadata.json
  listversions     -> list a file's versions (Live + Archived)
  restorefile      -> bring an archived file back (with permissions + history)

Reuses the helpers in scanner/archive.py (auth, ADLS, graph). Write operations
(recycle / stub) stay guarded by ARCHIVE_RECYCLE until write perms are granted.
"""
import os
import re
import logging

import requests

from . import archive

log = logging.getLogger("endpoints")
GRAPH = "https://graph.microsoft.com/v1.0"

# system/hidden sites we don't offer for archival by default
_SYSTEM_RE = re.compile(
    r"(appcatalog|contentTypeHub|/sites/[a-z]+hub$|^/$|search|mysite|"
    r"personal/|portals/|-public$)", re.I)


def _site_path_from_url(web_url):
    if not web_url:
        return ""
    m = re.search(r"sharepoint\.com(/sites/[^/?#]+|/teams/[^/?#]+)?", web_url, re.I)
    if not m:
        return ""
    return m.group(1) or "/"


def _is_system_site(path, name):
    return bool(_SYSTEM_RE.search(path or "") or _SYSTEM_RE.search(name or ""))


# ---------------------------------------------------------------------------
# listsites  — "which sites" picker, like backend/api listsites
# ---------------------------------------------------------------------------
def list_sites(include_system=False):
    r = requests.get(f"{GRAPH}/sites?search=*", headers=archive._h(), timeout=60)
    r.raise_for_status()
    sites, skipped = [], 0
    for e in r.json().get("value", []) or []:
        path = _site_path_from_url(e.get("webUrl"))
        if not path:
            continue
        name = e.get("displayName") or e.get("name") or path
        if not include_system and _is_system_site(path, name):
            skipped += 1
            continue
        sites.append({"name": name, "path": path,
                      "webUrl": e.get("webUrl"), "siteId": e.get("id")})
    sites.sort(key=lambda s: (s["name"] or "").lower())
    return {"status": "ok", "readOnly": True, "count": len(sites),
            "systemSitesHidden": skipped, "sites": sites}


# ---------------------------------------------------------------------------
# site helpers
# ---------------------------------------------------------------------------
def _graph_get_with_retry(url, label="graph"):
    """GET with retry on 429/503/509 and network errors."""
    import time
    for attempt in range(6):
        try:
            r = requests.get(url, headers=archive._h(), timeout=60)
        except (requests.exceptions.ConnectionError,
                requests.exceptions.Timeout) as exc:
            log.warning("%s retry %d/6 (network): %s", label, attempt + 1, exc)
            time.sleep(min(2 ** attempt, 30))
            continue
        if r.status_code in (429, 503, 509):
            wait = int(r.headers.get("Retry-After", 0)) or (2 ** attempt)
            log.warning("%s retry %d/6 (http %d), wait %ds",
                        label, attempt + 1, r.status_code, wait)
            time.sleep(min(wait, 30))
            continue
        return r
    raise RuntimeError(f"{label}: failed after 6 attempts")


def _site_id(site_url):
    sel = site_url.replace("https://", "").replace("http://", "")
    host = sel.split("/")[0]
    rel = "/".join(sel.split("/")[1:])
    url = f"{GRAPH}/sites/{host}:/{rel}" if rel else f"{GRAPH}/sites/{host}"
    r = _graph_get_with_retry(url, "site_id")
    r.raise_for_status()
    return r.json()["id"]


def _site_drives(site_id):
    r = _graph_get_with_retry(
        f"{GRAPH}/sites/{site_id}/drives?$select=id,name", "site_drives")
    r.raise_for_status()
    return r.json().get("value", [])


def _walk(drive_id, folder="root"):
    """Yield (item_id, name, size, path) for every file in a drive."""
    import time
    stack = [(folder, "")]
    while stack:
        fid, base = stack.pop()
        url = (f"{GRAPH}/drives/{drive_id}/items/{fid}/children?$top=200"
               "&$select=id,name,size,file,folder,parentReference")
        while url:
            data = None
            for attempt in range(6):
                try:
                    r = requests.get(url, headers=archive._h(), timeout=60)
                except (requests.exceptions.ConnectionError,
                        requests.exceptions.Timeout) as exc:
                    log.warning("_walk retry %d/6 (network): %s", attempt + 1, exc)
                    time.sleep(min(2 ** attempt, 30))
                    continue
                if r.status_code in (429, 503, 509):
                    wait = int(r.headers.get("Retry-After", 0)) or (2 ** attempt)
                    log.warning("_walk retry %d/6 (http %d), wait %ds",
                                attempt + 1, r.status_code, wait)
                    time.sleep(min(wait, 30))
                    continue
                if r.status_code != 200:
                    log.warning("_walk skip folder %s (http %d)", fid, r.status_code)
                    break
                data = r.json()
                break
            if data is None:
                log.error("_walk giving up on folder %s after 6 attempts", fid)
                break
            for it in data.get("value", []):
                if "folder" in it:
                    stack.append((it["id"], base + "/" + it["name"]))
                elif "file" in it:
                    yield it["id"], it["name"], it.get("size", 0), base + "/" + it["name"]
            url = data.get("@odata.nextLink")


# ---------------------------------------------------------------------------
# scansite — read-only survey (what COULD be archived on a site)
# ---------------------------------------------------------------------------
def scan_site(site_url, min_size_mb=0):
    sid = _site_id(site_url)
    drives = _site_drives(sid)
    files, total_cur, total_over = 0, 0, 0
    threshold = min_size_mb * 1_000_000
    sample = []
    for d in drives:
        for item_id, name, size, path in _walk(d["id"]):
            if size < threshold:
                continue
            files += 1
            total_cur += size
            sample.append({"itemId": item_id, "driveId": d["id"],
                           "name": name, "size": size, "path": path})
    return {"status": "ok", "readOnly": True, "site": site_url,
            "drives": len(drives), "files": files,
            "currentBytes": total_cur, "sample": sample,
            "message": "Read-only survey. Nothing archived."}


# ---------------------------------------------------------------------------
# archivefile / archivesite — delegate to archive.archive_file
# ---------------------------------------------------------------------------
def archive_file(drive_id, item_id, site, path=None, dry_run=True, include_versions=True):
    return archive.archive_file(drive_id, item_id, site, item_path=path,
                                dry_run=dry_run, include_versions=include_versions)


def archive_site(site_url, dry_run=True, min_size_mb=0, max_files=20, include_versions=True):
    """Archive every matching file on a site (loops archive_file). max_files
    caps one run; a real site needs batching. dry_run plans only."""
    survey = scan_site(site_url, min_size_mb=min_size_mb)
    targets = survey["sample"][:max_files]
    results = []
    for t in targets:
        res = archive.archive_file(t["driveId"], t["itemId"], site_url,
                                   item_path=t["path"], dry_run=dry_run,
                                   include_versions=include_versions)
        results.append({"name": t["name"], "path": t.get("path"),
                        "result": res.get("status"),
                        "state": res.get("state"), "archiveDir": res.get("archiveDir"),
                        "plan": res.get("plan")})
    return {"status": "ok", "dryRun": dry_run, "site": site_url,
            "filesConsidered": survey["files"], "filesProcessed": len(results),
            "maxFiles": max_files, "results": results,
            "warning": (f"Capped at {max_files} files. A full site needs batched runs."
                        if survey["files"] > max_files else None)}


# ---------------------------------------------------------------------------
# getarchive / restorefile
# ---------------------------------------------------------------------------
def get_archive(archive_dir):
    """Read an archive's metadata.json from ADLS (hierarchical path)."""
    import json
    try:
        data = archive._adls_get(f"{archive_dir}/metadata.json")
        return {"status": "ok", "metadata": json.loads(data)}
    except Exception as e:
        return {"status": "error", "message": f"not found: {e}"}


def restore_file(archive_dir):
    """Restore a file from ADLS back to SharePoint. Needs write perms; guarded
    like archival. Returns the plan until ARCHIVE_RECYCLE/write perms exist."""
    import json
    try:
        meta = json.loads(archive._adls_get(f"{archive_dir}/metadata.json"))
    except Exception as e:
        return {"status": "error", "message": f"metadata not found: {e}"}
    if os.environ.get("ARCHIVE_RECYCLE", "0") != "1":
        return {"status": "ok", "dryRun": True, "metadata": meta,
                "message": "Restore needs write permissions (ARCHIVE_RECYCLE). "
                           "Showing what would be restored."}
    # real restore (upload current + replay versions + reapply permissions)
    # added when write perms land — same flow as backend/api restorefile
    return {"status": "error", "message": "write-path restore not enabled yet"}


# ---------------------------------------------------------------------------
# listversions — merge live SharePoint versions + archived ADLS versions
# ---------------------------------------------------------------------------
def list_versions(file_name, site_url=None):
    """Return merged version list (live SP + archived ADLS) for a file."""
    import json

    if not file_name:
        return {"status": "error", "message": "file_name required"}

    headers = archive._h()

    # --- find the file across drives ---
    file_id = None
    drive_id = None

    if site_url:
        sid = _site_id(site_url)
        drives = _site_drives(sid)
    else:
        search_url = (f"{GRAPH}/search/query")
        body = {"requests": [{"entityTypes": ["driveItem"],
                               "query": {"queryString": f"filename:{file_name}"},
                               "from": 0, "size": 5}]}
        r = requests.post(search_url, headers=headers, json=body, timeout=30)
        if r.status_code == 200:
            hits = r.json().get("value", [{}])[0].get("hitsContainers", [{}])[0].get("hits", [])
            for hit in hits:
                res = hit.get("resource", {})
                if res.get("name") == file_name:
                    file_id = res.get("id")
                    pr = res.get("parentReference", {})
                    drive_id = pr.get("driveId")
                    break
        if not file_id:
            drives = []
            import os as _os
            for su in (_os.environ.get("SITE_URLS") or "").split(","):
                su = su.strip()
                if not su:
                    continue
                try:
                    sid = _site_id(su)
                    drives.extend(_site_drives(sid))
                except Exception:
                    pass

    if not file_id:
        for d in (drives if 'drives' in dir() else []):
            try:
                url = f"{GRAPH}/drives/{d['id']}/root:/{file_name}"
                r = _graph_get_with_retry(url, "find_file")
                if r.status_code == 200:
                    file_id = r.json().get("id")
                    drive_id = d["id"]
                    break
            except Exception:
                continue

    # --- live SharePoint versions ---
    sp_versions = []
    if file_id and drive_id:
        try:
            vurl = f"{GRAPH}/drives/{drive_id}/items/{file_id}/versions"
            r = _graph_get_with_retry(vurl, "versions")
            if r.status_code == 200:
                sp_versions = r.json().get("value", [])
        except Exception:
            pass

    # --- archived versions from ADLS ---
    archived_versions = {}
    suffix = f"_{file_name}"
    try:
        fs = archive._fs()
        paths = fs.get_paths(path="versions", recursive=True)
        for p in paths:
            pname = p.name.split("/")[-1]
            if pname.endswith(suffix):
                safe_v = pname[: -len(suffix)]
                vid = safe_v.replace("_", ".")
                archived_versions[vid] = {
                    "name": pname,
                    "size": p.content_length or 0
                }
    except Exception:
        pass

    # also check per-site archive dirs for versions
    try:
        fs = archive._fs()
        all_paths = fs.get_paths(recursive=True)
        for p in all_paths:
            if "/versions/" in p.name:
                pname = p.name.split("/")[-1]
                if pname.endswith(suffix):
                    safe_v = pname[: -len(suffix)]
                    vid = safe_v.replace("_", ".")
                    if vid not in archived_versions:
                        archived_versions[vid] = {
                            "name": pname,
                            "size": p.content_length or 0
                        }
    except Exception:
        pass

    # --- merge ---
    sp_ids = set()
    result = []

    for v in sp_versions:
        vid = v.get("id", "")
        sp_ids.add(vid)
        result.append({
            "label": vid,
            "modifiedBy": (v.get("lastModifiedBy") or {}).get("user", {}).get("displayName", "Unknown"),
            "modifiedAt": (v.get("lastModifiedDateTime") or "")[:10],
            "sizeMB": round((v.get("size") or 0) / (1024 * 1024), 2),
            "comment": v.get("fields", {}).get("Comment", "") if v.get("fields") else "",
            "isArchived": vid in archived_versions,
        })

    for vid, info in archived_versions.items():
        if vid not in sp_ids:
            result.append({
                "label": vid,
                "modifiedBy": "Archived",
                "modifiedAt": "",
                "sizeMB": round(info["size"] / (1024 * 1024), 2),
                "comment": "",
                "isArchived": True,
            })

    def _vkey(v):
        try:
            return float(v["label"])
        except Exception:
            return 0.0
    result.sort(key=_vkey, reverse=True)

    # --- savings ---
    SP_RATE = 0.20
    ADLS_RATE = 0.01
    arch_bytes = sum((v["sizeMB"] or 0) * 1024 * 1024 for v in result if v.get("isArchived"))
    live_bytes = sum((v["sizeMB"] or 0) * 1024 * 1024 for v in result if not v.get("isArchived"))
    arch_gb = arch_bytes / (1024 ** 3)
    monthly = arch_gb * (SP_RATE - ADLS_RATE)

    savings = {
        "archived_bytes": int(arch_bytes),
        "live_bytes": int(live_bytes),
        "archived_mb": round(arch_bytes / (1024 * 1024), 2),
        "monthly_saving_usd": round(monthly, 4),
        "yearly_saving_usd": round(monthly * 12, 4),
        "sp_rate_per_gb_month": SP_RATE,
        "adls_rate_per_gb_month": ADLS_RATE
    }

    return {"status": "success", "versions": result, "savings": savings}
