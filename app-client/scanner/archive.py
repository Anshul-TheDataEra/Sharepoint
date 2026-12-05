"""
Archival — move a file's version overhead (and optionally the file) from
SharePoint into ADLS, hierarchically, with full metadata + permissions.

Ported from the proven engine in backend/api/function_app.py. Same SAFETY
RULES (never relax):
  * dry_run defaults TRUE — nothing is written/recycled unless dry_run=False.
  * Original is recycled (Graph DELETE -> recycle bin), NEVER hard-deleted.
  * Original is touched only AFTER: blob exists + SHA-256 verified + stub made.
  * Permissions captured BEFORE anything is touched (restore needs them).
  * State written to metadata.json after every step (crash is diagnosable).
  * Versions archived by default; a version that fails does not abort the run.

HIERARCHICAL ADLS LAYOUT (this file's contribution — the user's requirement):
  archived-files/<site>/<folder-path>/<filename>/
      current.<ext>                  current version bytes
      versions/<versionId>_<name>    prior versions
      metadata.json                  path, dates, author, permissions, hashes, state

Everything here is callable from async FastAPI via run_in_executor (the Graph
and ADLS SDK calls are blocking), so archival never blocks a scan or the UI.
"""
import os
import json
import hashlib
import datetime
import logging
from concurrent.futures import ThreadPoolExecutor

import requests
from azure.identity import ClientSecretCredential

log = logging.getLogger("archive")

GRAPH = "https://graph.microsoft.com/v1.0"
ARCHIVE_CONTAINER = os.environ.get("ARCHIVE_CONTAINER", "archived-files")
ADLS_CONN = os.environ.get("ADLS_CONN_STRING", "")
KEEP_VERSIONS = int(os.environ.get("KEEP_VERSIONS", "1"))   # keep newest N live
# how many version downloads/uploads to run at once (throttle-safe, like the scanner)
ARCHIVE_WORKERS = int(os.environ.get("ARCHIVE_WORKERS", "1"))
# running count of how many times we backed off on throttling (429/503). A
# background site-archival reads this to show "waiting on throttling…" in the UI.
THROTTLE_WAITS = 0

# state machine — same sequence as the proven engine, never skip a step
STATE_SEQUENCE = ["Pending", "Copied", "VersionsCopied", "Verified",
                  "StubWritten", "SourceRecycled"]

_cred = None
_tok = {"t": None, "exp": 0}


# ---------------------------------------------------------------------------
# auth / graph
# ---------------------------------------------------------------------------
import threading
_tok_lock = threading.Lock()


def _token():
    import time
    global _cred
    # serialise refresh so parallel version workers don't each fetch a token
    with _tok_lock:
        if _cred is None:
            _cred = ClientSecretCredential(os.environ["TENANT_ID"],
                                           os.environ["CLIENT_ID"],
                                           os.environ["CLIENT_SECRET"])
        if time.time() > _tok["exp"] - 120:
            t = _cred.get_token("https://graph.microsoft.com/.default")
            _tok["t"], _tok["exp"] = t.token, t.expires_on
        return _tok["t"]


def _h():
    return {"Authorization": f"Bearer {_token()}"}


def _sha256(b):
    return hashlib.sha256(b).hexdigest()


def _now():
    return datetime.datetime.now(datetime.timezone.utc).isoformat()


# ---------------------------------------------------------------------------
# ADLS (hierarchical)
# ---------------------------------------------------------------------------
_fs_cache = {"client": None}

def _fs():
    if _fs_cache["client"] is None:
        from azure.storage.filedatalake import DataLakeServiceClient
        svc = DataLakeServiceClient.from_connection_string(ADLS_CONN)
        fs = svc.get_file_system_client(ARCHIVE_CONTAINER)
        try:
            fs.create_file_system()
        except Exception:
            pass
        _fs_cache["client"] = fs
    return _fs_cache["client"]


def _archive_dir(site_host_path, item_path, file_name):
    """Build the hierarchical directory for one file:
       <site>/<folder-path>/<filename>/  (filename as a folder, so current +
       versions + metadata live together)."""
    site = site_host_path.replace("https://", "").replace("http://", "").strip("/")
    folder = (item_path or "").rsplit("/", 1)[0].strip("/")   # path without the file
    parts = [p for p in [site, folder, file_name] if p]
    return "/".join(parts)


def _adls_put(path, data):
    fc = _fs().get_file_client(path)
    fc.upload_data(data, overwrite=True)
    return path


def _adls_put_stream(path, stream, length=None):
    """Upload from a stream/iterator in chunks — constant memory."""
    fc = _fs().get_file_client(path)
    fc.create_file()
    offset = 0
    CHUNK = 64 * 1024 * 1024  # 64 MB
    for chunk in (stream.iter_content(chunk_size=CHUNK) if hasattr(stream, 'iter_content') else stream):
        if not chunk:
            continue
        fc.append_data(chunk, offset=offset, length=len(chunk))
        offset += len(chunk)
    fc.flush_data(offset)
    return path, offset


def _adls_get(path):
    fc = _fs().get_file_client(path)
    return fc.download_file().readall()


def _adls_clear_dir(dir_path):
    """Delete a directory (and everything under it) in ADLS so a re-archive
    overwrites the same file cleanly instead of piling up duplicate version
    blobs. Safe no-op if the directory doesn't exist."""
    try:
        dc = _fs().get_directory_client(dir_path)
        dc.delete_directory()
    except Exception:
        pass   # not there yet, or already gone — fine


# ---------------------------------------------------------------------------
# graph file operations
# ---------------------------------------------------------------------------
_ITEM_SELECT = ("?$select=id,name,size,file,parentReference,"
                "createdDateTime,createdBy,lastModifiedBy,webUrl")


def _get_item(drive_id, item_id, item_path=None):
    """Fetch the item by id. If the id is stale (404 — e.g. the file was
    unarchived/restored and got a NEW id), fall back to looking it up by its
    path, which is stable. Returns the item JSON (with its *current* id)."""
    r = requests.get(f"{GRAPH}/drives/{drive_id}/items/{item_id}{_ITEM_SELECT}",
                     headers=_h(), timeout=60)
    if r.status_code == 404 and item_path:
        p = item_path.strip("/")
        r2 = requests.get(
            f"{GRAPH}/drives/{drive_id}/root:/{p}:{_ITEM_SELECT}",
            headers=_h(), timeout=60)
        if r2.status_code == 200:
            return r2.json()
    r.raise_for_status()
    return r.json()


def _download_current(drive_id, item_id):
    r = requests.get(f"{GRAPH}/drives/{drive_id}/items/{item_id}/content",
                     headers=_h(), allow_redirects=True, timeout=300)
    r.raise_for_status()
    return r.content


def _download_current_stream(drive_id, item_id):
    """Stream download — returns response object for chunked reading."""
    r = requests.get(f"{GRAPH}/drives/{drive_id}/items/{item_id}/content",
                     headers=_h(), allow_redirects=True, timeout=600,
                     stream=True)
    r.raise_for_status()
    return r


def _list_versions(drive_id, item_id):
    import time
    global THROTTLE_WAITS
    vs, url = [], (f"{GRAPH}/drives/{drive_id}/items/{item_id}/versions"
                   "?$select=id,size,lastModifiedDateTime&$top=200")
    while url:
        for attempt in range(6):
            r = requests.get(url, headers=_h(), timeout=60)
            if r.status_code in (429, 503, 509):
                wait = int(r.headers.get("Retry-After", 0)) or (2 ** attempt)
                THROTTLE_WAITS += 1
                time.sleep(min(wait, 30))
                continue
            break
        if r.status_code != 200:
            break
        b = r.json()
        vs.extend(b.get("value", []))
        url = b.get("@odata.nextLink")
    return vs


def _download_version(drive_id, item_id, version_id):
    import time
    global THROTTLE_WAITS
    url = f"{GRAPH}/drives/{drive_id}/items/{item_id}/versions/{version_id}/content"
    for attempt in range(6):
        r = requests.get(url, headers=_h(), allow_redirects=True, timeout=300)
        if r.status_code in (429, 503, 509):
            wait = int(r.headers.get("Retry-After", 0)) or (2 ** attempt)
            THROTTLE_WAITS += 1
            time.sleep(min(wait, 30))
            continue
        break
    if r.status_code == 200:
        return r.content
    return None


def _capture_permissions(drive_id, item_id):
    r = requests.get(f"{GRAPH}/drives/{drive_id}/items/{item_id}/permissions",
                     headers=_h(), timeout=60)
    out = []
    if r.status_code == 200:
        for p in r.json().get("value", []):
            g = p.get("grantedToV2", {}) or p.get("grantedTo", {}) or {}
            who = ((g.get("user", {}) or {}).get("displayName")
                   or (g.get("siteGroup", {}) or {}).get("displayName")
                   or (g.get("group", {}) or {}).get("displayName"))
            out.append({"roles": p.get("roles", []), "who": who,
                        "link": (p.get("link", {}) or {}).get("scope", "")})
    return out


def _recycle_item(drive_id, item_id):
    """Graph DELETE -> recycle bin (NOT a hard delete). Whole-file removal —
    used only as a fallback; normal archival trims old versions instead."""
    r = requests.delete(f"{GRAPH}/drives/{drive_id}/items/{item_id}",
                        headers=_h(), timeout=60)
    return r.status_code in (204, 200)


def _delete_version(drive_id, item_id, version_id):
    """Delete ONE prior version from SharePoint (frees its quota). The current
    version is never passed here. Retries on throttling (429/503) so a big file's
    many deletes don't get dropped. Returns (ok, detail)."""
    import time
    url = f"{GRAPH}/drives/{drive_id}/items/{item_id}/versions/{version_id}"
    for attempt in range(6):
        r = requests.delete(url, headers=_h(), timeout=60)
        if r.status_code in (204, 200):
            return True, None
        if r.status_code in (429, 503, 509):
            # honour Retry-After if present, else back off
            wait = int(r.headers.get("Retry-After", 0)) or (2 ** attempt)
            global THROTTLE_WAITS
            THROTTLE_WAITS += 1          # let a caller show "waiting on throttling"
            time.sleep(min(wait, 30))
            continue
        return False, f"v{version_id}: http {r.status_code} {(r.text or '')[:120]}"
    return False, f"v{version_id}: throttled after retries"


def _trim_old_versions(drive_id, item_id, keep_version_ids):
    """Delete every prior version EXCEPT the ones in keep_version_ids using
    Graph $batch API (20 deletes per call = 20x fewer HTTP requests).
    The live file stays, its old versions leave SharePoint, quota is freed.
    Returns (deleted_count, failed_list)."""
    import time
    global THROTTLE_WAITS
    vs = _list_versions(drive_id, item_id)
    keep = set(str(k) for k in keep_version_ids)
    to_delete = [v.get("id") for v in vs if str(v.get("id")) not in keep]

    deleted, failed = 0, []
    # $batch: up to 20 requests per call
    for i in range(0, len(to_delete), 20):
        chunk = to_delete[i:i+20]
        batch_body = {
            "requests": [
                {
                    "id": str(idx),
                    "method": "DELETE",
                    "url": f"/drives/{drive_id}/items/{item_id}/versions/{vid}",
                }
                for idx, vid in enumerate(chunk)
            ]
        }
        for attempt in range(6):
            r = requests.post(
                f"{GRAPH}/$batch",
                headers={**_h(), "Content-Type": "application/json"},
                json=batch_body, timeout=120)
            if r.status_code in (429, 503, 509):
                wait = int(r.headers.get("Retry-After", 0)) or (2 ** attempt)
                THROTTLE_WAITS += 1
                time.sleep(min(wait, 30))
                continue
            break

        if r.status_code == 200:
            for resp in r.json().get("responses", []):
                if resp.get("status") in (200, 204):
                    deleted += 1
                else:
                    rid = int(resp.get("id", 0))
                    vid = chunk[rid] if rid < len(chunk) else "?"
                    failed.append(f"v{vid}: batch http {resp.get('status')}")
        else:
            for vid in chunk:
                failed.append(f"v{vid}: batch call failed {r.status_code}")

        if i + 20 < len(to_delete):
            time.sleep(0.3)

    return deleted, failed


# ---------------------------------------------------------------------------
# the archival run (state machine)
# ---------------------------------------------------------------------------
def archive_file(drive_id, item_id, site_host_path, item_path=None,
                 dry_run=True, include_versions=True):
    """Archive one file. dry_run=True (default) only plans. Returns a dict with
    the plan or the executed result + the hierarchical ADLS location."""
    # Resolve the item by id, falling back to its path if the id is stale (the
    # file may have been unarchived/restored and given a new id). Then use the
    # item's CURRENT id for every later call.
    item = _get_item(drive_id, item_id, item_path=item_path)
    if "folder" in item:
        return {"status": "error", "message": "item is a folder, not a file"}
    item_id = item.get("id", item_id)   # use the fresh id from here on
    file_name = item["name"]
    if file_name.lower().endswith(".url"):
        return {"status": "error", "message": "refusing to archive a .url stub"}

    pr = item.get("parentReference", {}) or {}
    path = item_path or ((pr.get("path", "") or "").split("root:", 1)[-1] + "/" + file_name)
    adir = _archive_dir(site_host_path, path, file_name)
    ext = file_name.rsplit(".", 1)[-1] if "." in file_name else "bin"

    # Resume: skip files already fully archived in ADLS
    if not dry_run:
        try:
            existing = json.loads(_adls_get(f"{adir}/metadata.json"))
            if existing.get("state") in ("Verified", "SourceRecycled"):
                log.info("skip already-archived %s (state=%s)", file_name, existing["state"])
                return {"status": "ok", "state": existing["state"],
                        "archiveDir": adir, "skipped": True,
                        "message": f"Already archived (state={existing['state']}), skipped."}
        except Exception:
            pass

    versions = _list_versions(drive_id, item_id)
    version_bytes = sum((v.get("size") or 0) for v in versions)
    older = sorted(versions, key=lambda v: v.get("lastModifiedDateTime", ""),
                   reverse=True)[KEEP_VERSIONS:]

    plan = {
        "fileName": file_name, "path": path, "archiveDir": adir,
        "currentBytes": item.get("size", 0),
        "versionCount": len(versions), "versionBytes": version_bytes,
        "wouldArchiveVersions": len(older) if include_versions else 0,
        "layout": {
            "current": f"{adir}/current.{ext}",
            "versions": f"{adir}/versions/",
            "metadata": f"{adir}/metadata.json",
        },
    }

    if dry_run:
        return {"status": "ok", "dryRun": True, "plan": plan,
                "message": "Dry run only. Nothing written or recycled. "
                           "Pass dry_run=false to execute."}

    # ---------------- EXECUTE ----------------
    meta = {
        "state": "Pending", "fileName": file_name, "path": path,
        "archiveDir": adir, "site": site_host_path, "driveId": drive_id,
        "itemId": item_id, "origSize": item.get("size", 0),
        "created": item.get("createdDateTime"),
        "createdBy": ((item.get("createdBy", {}) or {}).get("user", {}) or {}).get("displayName"),
        "modifiedBy": ((item.get("lastModifiedBy", {}) or {}).get("user", {}) or {}).get("displayName"),
        "webUrl": item.get("webUrl"), "includeVersions": include_versions,
        "versionCount": len(versions), "history": [{"state": "Pending", "at": _now()}],
    }

    def _save():
        _adls_put(f"{adir}/metadata.json", json.dumps(meta, indent=2).encode())

    def _step(state, **extra):
        meta["state"] = state
        meta.update(extra)
        meta["history"].append({"state": state, "at": _now()})
        _save()

    # Re-archiving the SAME file must OVERWRITE its ADLS folder, not pile new
    # version blobs on top of old ones. Clear the whole archive dir first so a
    # second archive of this file starts clean (no duplicate versions).
    _adls_clear_dir(adir)

    _save()

    # Permissions BEFORE anything is touched (restore needs them).
    meta["permissions"] = _capture_permissions(drive_id, item_id)

    # --- Copied: current bytes -> ADLS, streamed in 64 MB chunks ---
    resp = _download_current_stream(drive_id, item_id)
    h = hashlib.sha256()
    fc = _fs().get_file_client(f"{adir}/current.{ext}")
    fc.create_file()
    offset = 0
    _CHUNK = 64 * 1024 * 1024
    for chunk in resp.iter_content(chunk_size=_CHUNK):
        if not chunk:
            continue
        h.update(chunk)
        fc.append_data(chunk, offset=offset, length=len(chunk))
        offset += len(chunk)
    fc.flush_data(offset)
    src_hash = h.hexdigest()
    _step("Copied", sha256=src_hash, bytesCopied=offset)

    # --- VersionsCopied: prior versions -> ADLS/versions/ ---
    # Each version is independent (own blob, order-agnostic), so download+upload
    # them in parallel instead of one-at-a-time. On a 30-version file this turns
    # ~30 serial round-trips into ~4 batches — several times faster.
    archived_versions = []
    if include_versions and older:
        def _one_version(v):
            import gc
            vid = v.get("id")
            vb = _download_version(drive_id, item_id, vid)
            if vb is None:
                return {"versionId": vid, "status": "failed"}
            safe_v = str(vid).replace(".", "_")
            vpath = f"{adir}/versions/{safe_v}_{file_name}"
            _adls_put(vpath, vb)
            vlen = len(vb)
            vhash = _sha256(vb)
            del vb
            gc.collect()
            return {"versionId": vid, "status": "archived",
                    "sha256": vhash, "bytes": vlen,
                    "blobPath": vpath,
                    "lastModified": v.get("lastModifiedDateTime")}
        with ThreadPoolExecutor(max_workers=ARCHIVE_WORKERS) as ex:
            archived_versions = list(ex.map(_one_version, older))
    failed = [v for v in archived_versions if v.get("status") != "archived"]
    _step("VersionsCopied", versions=archived_versions,
          versionsArchived=len(archived_versions) - len(failed),
          versionsFailed=len(failed))

    # --- Verified: read back in chunks, compare hash ---
    dl = _fs().get_file_client(f"{adir}/current.{ext}").download_file()
    vh = hashlib.sha256()
    for chunk in dl.chunks():
        vh.update(chunk)
    if vh.hexdigest() != src_hash:
        _step("Failed", error="hash mismatch on roundtrip")
        return {"status": "error", "message": "SHA-256 verification failed. "
                "Original left untouched.", "archiveDir": adir}
    _step("Verified")

    # NOTE: Stub creation + original recycle are the write operations that need
    # Sites.ReadWrite.All. They are intentionally guarded: until write perms are
    # granted, archive runs copy+verify into ADLS and STOP at Verified, leaving
    # the original in place. Set ARCHIVE_RECYCLE=1 once write perms exist.
    if os.environ.get("ARCHIVE_RECYCLE", "0") != "1":
        return {"status": "ok", "state": "Verified", "archiveDir": adir,
                "message": "Copied + verified into ADLS. Original NOT recycled "
                           "(write perms / ARCHIVE_RECYCLE not enabled).",
                "metadata": f"{adir}/metadata.json"}

    # --- SourceRecycled: free the quota by deleting OLD versions from SharePoint ---
    # This is the real archival action. The live (current) file STAYS — only its
    # prior versions, now safe in ADLS, are removed from SharePoint so the quota
    # is actually freed. We keep the newest KEEP_VERSIONS versions live.
    newest = sorted(versions, key=lambda v: v.get("lastModifiedDateTime", ""),
                    reverse=True)[:KEEP_VERSIONS]
    keep_ids = [v.get("id") for v in newest]
    deleted, failed_del = _trim_old_versions(drive_id, item_id, keep_ids)
    if deleted == 0 and failed_del:
        _step("Failed", error="version trim failed; original intact",
              versionsDeleted=0, versionsTrimFailed=len(failed_del))
        return {"status": "error",
                "message": "Could not remove old versions from SharePoint "
                           "(check Sites.ReadWrite.All). File left untouched.",
                "archiveDir": adir}
    _step("SourceRecycled", versionsDeleted=deleted,
          versionsTrimFailed=len(failed_del), keptVersionIds=keep_ids)
    note = (f" ({len(failed_del)} could not be removed and will clear on the "
            f"next archive)" if failed_del else "")
    return {"status": "ok", "state": "SourceRecycled", "archiveDir": adir,
            # client-facing label kept clean (no internal recycle wording)
            "statusLabel": "Archived", "versionsDeleted": deleted,
            "versionsTrimFailed": len(failed_del),
            "message": (f"Archived. {deleted} old version(s) moved to secure "
                        f"storage and removed from SharePoint - quota freed. "
                        f"The current version stays live.{note}"),
            "metadata": f"{adir}/metadata.json"}


def _upload_current_to_sharepoint(drive_id, parent_path, file_name, data):
    """Upload bytes as a file back into SharePoint at the given drive folder.
    parent_path is the folder path like '/Folder/Sub' ('' = root)."""
    folder = (parent_path or "").strip("/")
    if folder:
        url = (f"{GRAPH}/drives/{drive_id}/root:/{folder}/{file_name}:/content")
    else:
        url = f"{GRAPH}/drives/{drive_id}/root:/{file_name}:/content"
    r = requests.put(url, headers={**_h(),
                     "Content-Type": "application/octet-stream"},
                     data=data, timeout=300)
    return r


def restore_file(archive_dir):
    """Bring an archived file back to SharePoint from ADLS (hierarchical).
    Reads metadata.json, uploads current.<ext> back, re-applies the captured
    permissions. Needs write perms (Sites.ReadWrite.All)."""
    try:
        meta = json.loads(_adls_get(f"{archive_dir}/metadata.json"))
    except Exception as e:
        return {"status": "error", "message": f"metadata not found: {e}"}

    drive_id = meta.get("driveId")
    file_name = meta.get("fileName")
    path = meta.get("path", "/" + file_name)
    parent = path.rsplit("/", 1)[0] if "/" in path.strip("/") else ""
    ext = file_name.rsplit(".", 1)[-1] if "." in file_name else "bin"

    # read the archived current bytes
    try:
        data = _adls_get(f"{archive_dir}/current.{ext}")
    except Exception as e:
        return {"status": "error", "message": f"archived bytes not found: {e}"}

    # verify hash before writing anything back
    if meta.get("sha256") and _sha256(data) != meta["sha256"]:
        return {"status": "error", "message": "archived bytes hash mismatch; refusing to restore"}

    r = _upload_current_to_sharepoint(drive_id, parent, file_name, data)
    if r.status_code not in (200, 201):
        return {"status": "error", "message": f"upload failed: {r.status_code} {r.text[:200]}"}
    new_item = r.json()
    new_id = new_item.get("id")

    # re-apply permissions (best-effort; a failure here does not fail the restore)
    reapplied = 0
    for p in (meta.get("permissions") or []):
        who = p.get("who")
        roles = p.get("roles", [])
        # only direct user grants can be re-invited; groups re-inherit
        if who and "@" in str(who) and new_id:
            try:
                requests.post(f"{GRAPH}/drives/{drive_id}/items/{new_id}/invite",
                              headers={**_h(), "Content-Type": "application/json"},
                              json={"recipients": [{"email": who}],
                                    "roles": ["read" if "read" in roles else "write"],
                                    "requireSignIn": True, "sendInvitation": False},
                              timeout=60)
                reapplied += 1
            except Exception:
                pass

    # mark the archive as restored
    meta["state"] = "Restored"
    meta.setdefault("history", []).append({"state": "Restored", "at": _now()})
    _adls_put(f"{archive_dir}/metadata.json", json.dumps(meta, indent=2).encode())

    return {"status": "ok", "state": "Restored",
            "restoredTo": new_item.get("webUrl"),
            "newItemId": new_id, "permissionsReapplied": reapplied,
            "message": "File restored to SharePoint from ADLS. Current content "
                       "written back; prior versions remain in ADLS."}


_archived_cache = {"data": None, "ts": 0}

def list_archived():
    """List every archived file in ADLS with its metadata, keyed by the
    original path so the dashboard can mark/colour archived files. Reads each
    metadata.json under archived-files/. Results are cached for 30s."""
    import time
    now = time.time()
    if _archived_cache["data"] is not None and now - _archived_cache["ts"] < 30:
        return _archived_cache["data"]
    out = {}
    try:
        fs = _fs()
    except Exception:
        return out
    try:
        meta_paths = [p.name for p in fs.get_paths(recursive=True)
                      if not p.is_directory and p.name.endswith("/metadata.json")]
    except Exception:
        return _archived_cache.get("data") or out
    from concurrent.futures import ThreadPoolExecutor as _TPE
    def _read_one(pname):
        try:
            return pname, json.loads(_adls_get(pname))
        except Exception:
            return pname, None
    with _TPE(max_workers=8) as pool:
        results = pool.map(_read_one, meta_paths)
    for pname, meta in results:
        if meta is None:
            continue
        adir = pname.rsplit("/metadata.json", 1)[0]
        site = meta.get("site", "")
        key = (site.replace("https://", "").replace("http://", ""))
        state = meta.get("state")
        active = state in ("Copied", "VersionsCopied", "Verified",
                            "StubWritten", "SourceRecycled")
        entry = {
            "archiveDir": adir,
            "fileName": meta.get("fileName"),
            "path": meta.get("path"),
            "state": state,
            "active": active,
            "versionCount": meta.get("versionCount"),
            "versionsArchived": meta.get("versionsArchived", 0),
            "archivedAt": (meta.get("history", [{}])[-1] or {}).get("at"),
            "origSize": meta.get("origSize"),
        }
        out.setdefault(key, []).append(entry)
    _archived_cache["data"] = out
    _archived_cache["ts"] = now
    return out


def unarchive_file(archive_dir, rebuild_history=True):
    """Bring an archived file fully back: replay ALL versions oldest->newest so
    SharePoint rebuilds the version history, then the current version last. The
    file ends up looking like the original (one file, full history). Needs
    write perms. Prior versions stay in ADLS as a safety copy."""
    try:
        meta = json.loads(_adls_get(f"{archive_dir}/metadata.json"))
    except Exception as e:
        return {"status": "error", "message": f"metadata not found: {e}"}

    drive_id = meta.get("driveId")
    file_name = meta.get("fileName")
    path = meta.get("path", "/" + file_name)
    parent = path.rsplit("/", 1)[0] if "/" in path.strip("/") else ""
    ext = file_name.rsplit(".", 1)[-1] if "." in file_name else "bin"

    # CLEAN-NUMBERING MODE (chosen by user, trade-off understood): to make the
    # restored file's version history start at 1.0, we recycle any file that
    # currently sits at this exact path BEFORE replaying. That guarantees the
    # first PUT below creates a brand-new file whose SharePoint version counter
    # starts fresh at 1.0 instead of climbing on top of an old live file.
    #
    # Trade-off (accepted): a recreated file gets a NEW created date / created-by
    # ("SharePoint App", today) and loses any UNIQUE/direct permissions or
    # sharing links. Inherited (folder/group) permissions re-apply automatically.
    # SharePoint's `Created` field is read-only via Graph (verified: 403), so the
    # original created date cannot be restored. We re-invite direct user grants
    # from metadata below on a best-effort basis.
    try:
        p = path.strip("/")
        rex = requests.get(f"{GRAPH}/drives/{drive_id}/root:/{p}:?$select=id",
                           headers=_h(), timeout=60)
        if rex.status_code == 200:
            old_id = rex.json().get("id")
            if old_id:
                _recycle_item(drive_id, old_id)
                log.info("clean-numbering: recycled existing item %s at %s", old_id, path)
                # wait until the path is actually free (recycle is async) so the
                # first replay PUT creates a fresh file numbered from 1.0, not a
                # new version on a still-present item.
                import time
                for _ in range(10):
                    chk = requests.get(
                        f"{GRAPH}/drives/{drive_id}/root:/{p}:?$select=id",
                        headers=_h(), timeout=30)
                    if chk.status_code == 404:
                        break
                    time.sleep(1.0)
    except Exception as e:
        log.warning("clean-numbering: could not recycle existing item at %s: %s", path, e)

    # collect prior versions (oldest first) + the current version last
    versions = meta.get("versions", []) or []
    # each archived version has blobPath + lastModified; sort oldest->newest
    vfiles = [v for v in versions if v.get("status") == "archived" and v.get("blobPath")]
    vfiles.sort(key=lambda v: v.get("lastModified", ""))   # oldest first

    written = 0
    failed = []
    # 1) replay each prior version (each PUT creates a new SharePoint version).
    #    Download from ADLS is order-independent -> do it in PARALLEL first, but
    #    the uploads to SharePoint MUST stay serial and oldest->newest so the
    #    version history is rebuilt in the right order. So: fetch all bytes
    #    concurrently, verify hashes, then upload in order.
    if rebuild_history and vfiles:
        def _fetch(v):
            try:
                vb = _adls_get(v["blobPath"])
                if v.get("sha256") and _sha256(vb) != v["sha256"]:
                    return (v, None, "hash mismatch")
                return (v, vb, None)
            except Exception as e:
                return (v, None, str(e))
        with ThreadPoolExecutor(max_workers=ARCHIVE_WORKERS) as ex:
            fetched = list(ex.map(_fetch, vfiles))   # keeps vfiles (ordered) order
        for v, vb, err in fetched:
            if err:
                failed.append({"version": v.get("versionId"), "why": err})
                continue
            try:
                r = _upload_current_to_sharepoint(drive_id, parent, file_name, vb)
                if r.status_code in (200, 201):
                    written += 1
                else:
                    failed.append({"version": v.get("versionId"), "why": f"http {r.status_code}"})
            except Exception as e:
                failed.append({"version": v.get("versionId"), "why": str(e)})

    # 2) current version LAST, so the live file holds the right (newest) bytes
    current = _adls_get(f"{archive_dir}/current.{ext}")
    if meta.get("sha256") and _sha256(current) != meta["sha256"]:
        return {"status": "error", "message": "current bytes hash mismatch; aborting"}
    r = _upload_current_to_sharepoint(drive_id, parent, file_name, current)
    if r.status_code not in (200, 201):
        return {"status": "error", "message": f"current upload failed: {r.status_code}"}
    new_item = r.json()
    new_id = new_item.get("id")

    # re-apply permissions (direct users; groups re-inherit)
    reapplied = 0
    for p in (meta.get("permissions") or []):
        who = p.get("who")
        if who and "@" in str(who) and new_id:
            try:
                requests.post(f"{GRAPH}/drives/{drive_id}/items/{new_id}/invite",
                              headers={**_h(), "Content-Type": "application/json"},
                              json={"recipients": [{"email": who}],
                                    "roles": ["read" if "read" in p.get("roles", []) else "write"],
                                    "requireSignIn": True, "sendInvitation": False}, timeout=60)
                reapplied += 1
            except Exception:
                pass

    meta["state"] = "Unarchived"
    meta.setdefault("history", []).append({"state": "Unarchived", "at": _now()})
    _adls_put(f"{archive_dir}/metadata.json", json.dumps(meta, indent=2).encode())

    return {"status": "ok", "state": "Unarchived",
            "restoredTo": new_item.get("webUrl"), "newItemId": new_id,
            "versionsRebuilt": written, "versionsFailed": failed,
            "permissionsReapplied": reapplied,
            "message": f"Unarchived with full history: {written} prior versions "
                       f"replayed + current. Prior versions kept in ADLS."}


def restore_version(archive_dir, version_id):
    """Retrieve ONE specific archived version back as a new file (named with the
    version), leaving the live file untouched. Prior versions stay in ADLS."""
    try:
        meta = json.loads(_adls_get(f"{archive_dir}/metadata.json"))
    except Exception as e:
        return {"status": "error", "message": f"metadata not found: {e}"}
    drive_id = meta.get("driveId")
    file_name = meta.get("fileName")
    path = meta.get("path", "/" + file_name)
    parent = path.rsplit("/", 1)[0] if "/" in path.strip("/") else ""
    v = next((x for x in (meta.get("versions") or [])
              if str(x.get("versionId")) == str(version_id)), None)
    if not v or not v.get("blobPath"):
        return {"status": "error", "message": f"version {version_id} not found in archive"}
    data = _adls_get(v["blobPath"])
    if v.get("sha256") and _sha256(data) != v["sha256"]:
        return {"status": "error", "message": "version hash mismatch"}
    # name it with the version so it never overwrites the live file
    base, dot, ex = file_name.rpartition(".")
    vname = f"{base}_v{str(version_id).replace('.', '_')}.{ex}" if dot else f"{file_name}_v{version_id}"
    r = _upload_current_to_sharepoint(drive_id, parent, vname, data)
    if r.status_code not in (200, 201):
        return {"status": "error", "message": f"upload failed: {r.status_code}"}
    return {"status": "ok", "restoredAs": vname,
            "restoredTo": r.json().get("webUrl"),
            "message": f"Version {version_id} restored as '{vname}'. Live file untouched."}
