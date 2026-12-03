"""
StorageIQ scan worker — runs on an always-on VM under systemd (Restart=always).

Design for "set and forget":
  * Enumerate files per site/drive, FILTER to files > THRESHOLD_MB, then fetch
    version history for only those (via Graph $batch, 20 lookups per call).
  * Version lookups run in a thread pool (I/O-bound). Graph soft-throttles per
    app (~4-6 req/s) so this is capped, not unlimited — 429s are backed off.
  * Results are APPENDED to per-site NDJSON files (one JSON line per file).
    Each drive is a checkpoint: once done it is recorded in state.json and
    skipped on restart, so a crash/reboot resumes from the last finished drive.
  * Token auto-refreshes (thread-safe) for multi-day runs.

Config (env vars):
  TENANT_ID, CLIENT_ID, CLIENT_SECRET   Entra app creds (Graph app perms)
  SITE_URLS      comma-separated SharePoint site URLs to scan
  THRESHOLD_MB   only version-scan files larger than this (default 10)
  WORKERS        version-scan thread pool size (default 8)
  OUT_DIR        output directory (default ./out)
"""
import os, sys, json, time, csv, io, logging, threading
from urllib.parse import urlparse
from concurrent.futures import ThreadPoolExecutor

import requests
from azure.identity import ClientSecretCredential

logging.basicConfig(level=logging.INFO,
                    format="%(asctime)s %(levelname)s %(message)s")
# Silence the very chatty Azure SDK / HTTP logs — otherwise a multi-day run
# writes GBs of per-request header dumps and can fill the disk.
logging.getLogger("azure").setLevel(logging.WARNING)
logging.getLogger("azure.identity").setLevel(logging.WARNING)
logging.getLogger("azure.core.pipeline.policies.http_logging_policy").setLevel(logging.WARNING)
logging.getLogger("urllib3").setLevel(logging.WARNING)
log = logging.getLogger("scan")

GRAPH = "https://graph.microsoft.com/v1.0"
BATCH_URL = f"{GRAPH}/$batch"
THRESHOLD = int(os.environ.get("THRESHOLD_MB", "0")) * 1_000_000   # 0 = scan ALL files
KEEP_VERSIONS = int(os.environ.get("KEEP_VERSIONS", "1"))   # keep newest N (current only)
WORKERS = int(os.environ.get("WORKERS", "24"))   # throttle-tested: 24 threads, 0x 429, ~2x speed vs 8
OUT_DIR = os.environ.get("OUT_DIR", os.path.join(os.path.dirname(__file__), "out"))
SITE_URLS = [s.strip() for s in os.environ.get("SITE_URLS", "").split(",") if s.strip()]
COLD_DAYS = 90
MAX_RETRIES = 8
STATE_PATH = os.path.join(OUT_DIR, "state.json")
_state_lock = threading.Lock()


class TokenManager:
    def __init__(self):
        self._c = ClientSecretCredential(os.environ["TENANT_ID"],
                                         os.environ["CLIENT_ID"],
                                         os.environ["CLIENT_SECRET"])
        self._tok = None; self._exp = 0; self._lk = threading.Lock()

    def token(self):
        with self._lk:
            if not self._tok or time.time() > self._exp - 120:
                t = self._c.get_token("https://graph.microsoft.com/.default")
                self._tok, self._exp = t.token, t.expires_on
            return self._tok


def gget(url, tm):
    for a in range(MAX_RETRIES):
        r = requests.get(url, headers={"Authorization": f"Bearer {tm.token()}"},
                         timeout=90)
        if r.status_code == 200:
            return r.json()
        if r.status_code in (429, 503, 504):
            wait = int(r.headers.get("Retry-After", min(2 ** a, 60)))
            time.sleep(wait); continue
        if r.status_code == 404:
            return None
        log.warning("GET %s -> %s", url[:80], r.status_code)
        return None
    return None


def gbatch(rel_urls, tm):
    """rel_urls -> {orig_index_str: body}, 20 sub-requests per HTTP call.

    Sub-request ids ARE the caller's original indices and stay that way across
    retries, so a throttled item never comes back under a different id (that
    silently dropped results, or worse, filed them against the wrong file).
    Anything that does not return 200 is retried; whatever is still missing
    after MAX_RETRIES rounds is reported so the caller can flag it rather than
    record it as "no versions".
    """
    out = {}
    pending = list(range(len(rel_urls)))
    for attempt in range(MAX_RETRIES):
        if not pending:
            break
        failed = []
        for st in range(0, len(pending), 20):
            idxs = pending[st:st + 20]
            payload = {"requests": [
                {"id": str(i), "method": "GET", "url": rel_urls[i]} for i in idxs]}
            try:
                r = requests.post(BATCH_URL, json=payload, timeout=120,
                                  headers={"Authorization": f"Bearer {tm.token()}",
                                           "Content-Type": "application/json"})
            except Exception:
                failed.extend(idxs)
                continue
            if r.status_code != 200:
                failed.extend(idxs)
                if r.status_code in (429, 503, 504):
                    time.sleep(int(r.headers.get("Retry-After",
                                                 min(2 ** attempt, 60))))
                continue
            seen = set()
            for resp in r.json().get("responses", []):
                rid = resp.get("id")
                try:
                    i = int(rid)
                except (TypeError, ValueError):
                    continue
                seen.add(i)
                if resp.get("status") == 200:
                    out[rid] = resp.get("body", {})
                else:
                    failed.append(i)
            # ids Graph never answered at all
            failed.extend(i for i in idxs if i not in seen)
        pending = failed
        if pending:
            time.sleep(min(2 ** attempt, 30))
    if pending:
        out["_failed"] = pending
    return out


def load_state():
    try:
        with open(STATE_PATH) as f:
            return json.load(f)
    except Exception:
        return {"done_drives": []}


def save_state(s):
    with _state_lock:
        tmp = STATE_PATH + ".tmp"
        with open(tmp, "w") as f:
            json.dump(s, f)
        os.replace(tmp, STATE_PATH)


def selector(url):
    p = urlparse(url)
    return f"{p.netloc}:{p.path}" if p.path and p.path != "/" else p.netloc


def safe(name):
    return "".join(c if c.isalnum() else "_" for c in name)[:80]


def version_worker(job, tm):
    """job = list of (drive_id, item_id, size, name, lastmod).
    For each file: fetch all versions (with size + date), then compute the
    EXACT archivable bytes under a "keep newest KEEP_VERSIONS" policy =
    sum of the sizes of every version OLDER than the newest KEEP_VERSIONS.
    Returns list of (idx, version_count, total_version_bytes, archivable_bytes).
    """
    rels = [f"/drives/{rec[0]}/items/{rec[1]}/versions"
            f"?$select=id,size,lastModifiedDateTime&$top=200" for rec in job]
    bodies = gbatch(rels, tm)
    failed = set(bodies.pop("_failed", []))
    res = []
    for idx in range(len(job)):
        if idx in failed:
            # lookup never succeeded — mark it, do NOT record as "0 versions"
            res.append((idx, -1, 0, 0))
            continue
        body = bodies.get(str(idx), {})
        vs = body.get("value", []) if isinstance(body, dict) else []
        # Graph caps a versions page at 200. Files with more versions carry an
        # @odata.nextLink — follow it, or the count silently stops at 200.
        nxt = body.get("@odata.nextLink") if isinstance(body, dict) else None
        while nxt:
            page = gget(nxt, tm)
            if not page:
                break
            vs.extend(page.get("value", []))
            nxt = page.get("@odata.nextLink")
        # newest first
        vs.sort(key=lambda v: v.get("lastModifiedDateTime", ""), reverse=True)
        # Graph's /versions collection INCLUDES the current version. The current
        # file bytes are already counted as `size` (storageGB), so the version
        # OVERHEAD is every version EXCEPT the newest one (the current). Summing
        # all of them double-counted the live file as overhead — on a site with
        # ~1 version/file (e.g. LEDr OEM) that doubled the reported size.
        all_ver_bytes = sum(v.get("size", 0) or 0 for v in vs)
        current_bytes = (vs[0].get("size", 0) or 0) if vs else 0
        overhead = max(0, all_ver_bytes - current_bytes)   # older versions only
        # archivable = everything older than the newest KEEP_VERSIONS
        archivable = sum(v.get("size", 0) or 0 for v in vs[KEEP_VERSIONS:])
        # Version COUNT must match what SharePoint's "Version History" shows,
        # which is the full /versions collection (the current version is listed
        # there too). Only the OVERHEAD bytes exclude the current version, not
        # the count. Using len-1 here made every file show one version too few.
        version_count = len(vs)
        res.append((idx, version_count, overhead, archivable))
    return res


SCAN_PERMISSIONS = os.environ.get("SCAN_PERMISSIONS", "0") == "1"


def _clean_path(p):
    """Turn Graph's '/drives/{id}/root:/Folder/...' into just '/Folder/...'."""
    if not p:
        return ""
    if "root:" in p:
        p = p.split("root:", 1)[1]
    return p


def _file_permissions(did, iid, tm):
    """Fetch sharing/permissions for one file (owner/user/group/link).
    Only called when SCAN_PERMISSIONS=1 (one Graph call per file, slow at scale)."""
    body = gget(f"{GRAPH}/drives/{did}/items/{iid}/permissions", tm)
    out = []
    for p in (body.get("value", []) if body else []):
        g = p.get("grantedToV2", {}) or p.get("grantedTo", {}) or {}
        who = ((g.get("user", {}) or {}).get("displayName")
               or (g.get("siteGroup", {}) or {}).get("displayName")
               or (g.get("group", {}) or {}).get("displayName"))
        out.append({"roles": p.get("roles", []), "who": who,
                    "link": (p.get("link", {}) or {}).get("scope", "")})
    return out


def _child_url(did, cid):
    return (f"{GRAPH}/drives/{did}/items/{cid}/children?$top=200"
            f"&$select=id,name,size,file,folder,lastModifiedDateTime,createdDateTime,createdBy,lastModifiedBy,webUrl,parentReference")


def _write_results(out_fh, write_lock, site_url, lib, bigs, results, tm=None):
    if not results:
        return 0
    lines = []
    for idx, vc, vb, arch in results:
        rec = bigs[idx]
        d, i, size, name, lm = rec[0], rec[1], rec[2], rec[3], rec[4]
        it = rec[5] if len(rec) > 5 else {}
        pr = it.get("parentReference", {}) or {}
        cb = (it.get("createdBy", {}) or {}).get("user", {}) or {}
        mb = (it.get("lastModifiedBy", {}) or {}).get("user", {}) or {}
        perms = _file_permissions(d, i, tm) if (SCAN_PERMISSIONS and tm) else None
        lines.append(json.dumps({
            "site": site_url, "library": lib, "drive_id": d, "file_id": i,
            "name": name, "size": size, "versions": vc, "version_bytes": vb,
            "archivable": arch, "keep": KEEP_VERSIONS, "last_modified": lm,
            # --- metadata for archival / audit ---
            "path": _clean_path(pr.get("path", "")) + "/" + name,
            "webUrl": it.get("webUrl", ""),
            "created": it.get("createdDateTime", ""),
            "createdBy": cb.get("displayName", "") or cb.get("email", ""),
            "modifiedBy": mb.get("displayName", "") or mb.get("email", ""),
            "permissions": perms}))   # null unless SCAN_PERMISSIONS=1
    with write_lock:
        out_fh.write("\n".join(lines) + "\n")
        out_fh.flush()
    return len(results)


def scan_drive(did, lib, site_url, key, tm, state, out_path, resume_stack):
    """Parallel, incremental, checkpointed scan of ONE drive.

    WORKERS threads share a folder stack: each pops a folder, lists one page,
    pushes sub-folders + nextLink back, version-scans that page's >THRESHOLD
    files immediately and appends them to the NDJSON. A checkpoint thread
    snapshots the remaining stack every 30s so a crash resumes mid-drive.
    """
    root = (f"{GRAPH}/drives/{did}/root/children?$top=200"
            f"&$select=id,name,size,file,folder,lastModifiedDateTime,createdDateTime,createdBy,lastModifiedBy,webUrl,parentReference")
    stack = list(resume_stack) if resume_stack else [root]
    lock = threading.Lock()
    write_lock = threading.Lock()
    inflight = [0]
    attempts = {}          # url -> how many times its listing has failed
    failed = []            # folder URLs that failed even after MAX_FOLDER_RETRY
    MAX_FOLDER_RETRY = 6
    ctr = {"files": 0, "big": 0, "written": 0, "failed_folders": 0, "total_bytes": 0}
    done_evt = threading.Event()
    out_fh = open(out_path, "a")

    def worker():
        while not done_evt.is_set():
            with lock:
                if stack:
                    url = stack.pop(); inflight[0] += 1
                elif inflight[0] == 0:
                    return
                else:
                    url = None
            if url is None:
                time.sleep(0.1); continue
            subfolders = []; bigs = []; nf = 0; w = 0; tb = 0; requeue = False
            try:
                page = gget(url, tm)
                if page is None:
                    # A failed folder listing must NOT be silently dropped -
                    # that loses every file and subfolder underneath it.
                    requeue = True
                else:
                    for it in page.get("value", []):
                        if "folder" in it:
                            cid = it.get("id")
                            if cid:
                                subfolders.append(_child_url(did, cid))
                        elif "file" in it:
                            nf += 1
                            size = it.get("size", 0) or 0
                            tb += size
                            if size > THRESHOLD:
                                # keep the whole item so _write_results can
                                # record full metadata (path, dates, authors)
                                bigs.append((did, it["id"], size,
                                             it.get("name", ""),
                                             it.get("lastModifiedDateTime"),
                                             it))
                    nxt = page.get("@odata.nextLink")
                    if nxt:
                        subfolders.append(nxt)
                    results = version_worker(bigs, tm) if bigs else []
                    w = _write_results(out_fh, write_lock, site_url, lib,
                                       bigs, results, tm)
            except Exception as e:
                log.warning("page error (will retry): %s", e)
                requeue = True
            with lock:
                if requeue:
                    attempts[url] = attempts.get(url, 0) + 1
                    if attempts[url] <= MAX_FOLDER_RETRY:
                        stack.append(url)          # try this folder again
                    else:
                        failed.append(url)
                        ctr["failed_folders"] += 1
                        log.warning("FOLDER LISTING FAILED after %d tries: %s",
                                    MAX_FOLDER_RETRY, url[:120])
                else:
                    stack.extend(subfolders)
                    ctr["files"] += nf
                    ctr["big"] += len(bigs)
                    ctr["written"] += w
                    ctr["total_bytes"] += tb
                inflight[0] -= 1

    def checkpointer():
        while not done_evt.wait(30):
            with lock:
                snap = list(stack); files = ctr["files"]; written = ctr["written"]
            state["cur"] = {"key": key, "stack": snap, "files": files}
            save_state(state)
            log.info("progress '%s': %s files seen, %s version-records, %s folders queued",
                     lib, files, written, len(snap))

    def run_pool():
        done_evt.clear()
        with ThreadPoolExecutor(max_workers=WORKERS) as ex:
            futs = [ex.submit(worker) for _ in range(WORKERS)]
            for f in futs:
                f.result()
        done_evt.set()

    cpt = threading.Thread(target=checkpointer, daemon=True)
    cpt.start()
    run_pool()

    # A folder that still failed after MAX_FOLDER_RETRY tries within one pool
    # pass is not given up on — automatically requeue it for fresh rounds so
    # a transient throttling storm never permanently drops files, without any
    # manual "please retry" step.
    EXTRA_ROUNDS = 3
    rnd = 0
    while failed and rnd < EXTRA_ROUNDS:
        rnd += 1
        log.warning("auto-retry round %d/%d: %d failed folders in '%s'",
                    rnd, EXTRA_ROUNDS, len(failed), lib)
        with lock:
            stack.extend(failed)
            failed.clear()
            attempts.clear()
            ctr["failed_folders"] = 0
        run_pool()

    out_fh.close()
    return ctr


def retry_failed_versions(out_path, tm, max_rounds=3):
    """Records whose version lookup never succeeded are written with
    versions=-1 (never as a false "0 versions"). Re-fetch just those, in
    place, so a throttled batch during the main pass gets healed automatically
    instead of requiring a manual re-run."""
    for rnd in range(1, max_rounds + 1):
        try:
            with open(out_path) as f:
                recs = [json.loads(ln) for ln in f if ln.strip()]
        except FileNotFoundError:
            return
        bad = [i for i, r in enumerate(recs)
               if r.get("versions") == -1 and r.get("drive_id")]
        if not bad:
            return
        log.warning("auto-retry: %d failed version-lookups in %s (round %d/%d)",
                    len(bad), os.path.basename(out_path), rnd, max_rounds)
        job = [(recs[i]["drive_id"], recs[i]["file_id"], recs[i]["size"],
                recs[i]["name"], recs[i].get("last_modified")) for i in bad]
        results = version_worker(job, tm)
        changed = False
        for pos, (_, vc, vb, arch) in enumerate(results):
            if vc == -1:
                continue
            r = recs[bad[pos]]
            r["versions"], r["version_bytes"], r["archivable"] = vc, vb, arch
            changed = True
        if changed:
            tmp = out_path + ".tmp"
            with open(tmp, "w") as f:
                for r in recs:
                    f.write(json.dumps(r) + "\n")
            os.replace(tmp, out_path)
        still_bad = sum(1 for r in recs
                        if r.get("versions") == -1 and r.get("drive_id"))
        if still_bad == 0:
            return
        log.warning("%d version-lookups still failing after round %d", still_bad, rnd)


def reconcile_drives(out_path, drives_info, tm):
    """Cross-check: sum of scanned current-file bytes per drive vs Graph's own
    authoritative drive root.size. A drive whose scanned total falls well
    short flags that files may have been missed (not just version overhead
    methodology) — logged loudly so it can be targeted for a re-scan."""
    scanned = {}
    try:
        with open(out_path) as f:
            for ln in f:
                try:
                    r = json.loads(ln)
                except Exception:
                    continue
                did = r.get("drive_id")
                if did:
                    scanned[did] = scanned.get(did, 0) + (r.get("size") or 0)
    except FileNotFoundError:
        return
    for sid, did, lib in drives_info:
        rj = gget(f"{GRAPH}/drives/{did}/root?$select=size", tm) or {}
        root_size = rj.get("size", 0) or 0
        got = scanned.get(did, 0)
        if not root_size:
            continue
        gap = root_size - got
        if abs(gap) > max(1_000_000_000, root_size * 0.01):
            log.warning("RECONCILE MISMATCH drive '%s' (%s): graph=%.2fGB "
                        "scanned=%.2fGB gap=%.2fGB (%.1f%%)",
                        lib, did, root_size / 1e9, got / 1e9, gap / 1e9,
                        100 * gap / root_size)
        else:
            log.info("reconcile OK drive '%s': graph=%.2fGB scanned=%.2fGB",
                     lib, root_size / 1e9, got / 1e9)


def _all_webs(root_sid, tm):
    """Root site + ALL subsites (recursive BFS). Classic intranet hubs keep
    most of their storage in subsites, which /sites/{id}/drives does not
    cover — missing this is how a 13 TB site can look like 40 files."""
    webs = [root_sid]
    queue = [root_sid]
    while queue:
        cur = queue.pop()
        url = f"{GRAPH}/sites/{cur}/sites?$top=100"
        while url:
            page = gget(url, tm)
            if not page:
                break
            for s in page.get("value", []):
                s_id = s.get("id")
                if s_id:
                    webs.append(s_id)
                    queue.append(s_id)
            url = page.get("@odata.nextLink")
    return webs


def scan_site(site_url, tm, state):
    # A site whose every drive already finished in a PRIOR run needs zero
    # Graph calls to re-confirm that on restart. Under heavy throttling this
    # pre-check (site lookup + subsite BFS + drives-list, all sequential)
    # can itself take minutes per site — skipping it here is what makes a
    # restart resume instantly instead of re-walking every finished site.
    if site_url in state.get("done_sites", []):
        log.info("skip fully-done site: %s", site_url)
        return

    site = gget(f"{GRAPH}/sites/{selector(site_url)}", tm)
    if not site:
        log.warning("site not found: %s", site_url); return
    root_sid = site["id"]
    out_path = os.path.join(OUT_DIR, safe(site_url) + ".ndjson")

    webs = _all_webs(root_sid, tm)
    if len(webs) > 1:
        log.info("%s has %d webs (root + %d subsites)",
                 site_url, len(webs), len(webs) - 1)

    all_drives = []
    for sid in webs:
        drives = gget(f"{GRAPH}/sites/{sid}/drives", tm)
        if drives:
            for d in drives.get("value", []):
                all_drives.append((sid, d))
    if not all_drives:
        log.warning("no drives: %s", site_url); return

    for sid, drive in all_drives:
        did = drive.get("id")
        if not did:
            continue
        key = f"{sid}|{did}"
        if key in state["done_drives"]:
            log.info("skip done drive %s (%s)", drive.get("name"), site_url); continue
        lib = drive.get("name", "Documents")
        cur = state.get("cur") or {}
        resume_stack = cur.get("stack") if cur.get("key") == key else None
        log.info("scanning drive '%s' of %s%s", lib, site_url,
                 " (RESUMING)" if resume_stack else "")
        ctr = scan_drive(did, lib, site_url, key, tm, state, out_path, resume_stack)
        state["done_drives"].append(key)
        state.pop("cur", None)
        save_state(state)
        ff = ctr.get("failed_folders", 0)
        log.info("drive '%s' DONE: %s files, %s version-records (>%.0fMB)%s",
                 lib, ctr["files"], ctr["written"], THRESHOLD / 1e6,
                 (" *** %d FOLDERS FAILED ***" % ff) if ff else "")

    state.setdefault("done_sites", []).append(site_url)
    save_state(state)

    # Site fully scanned — automatically heal any lookups that failed
    # mid-run, then cross-check every drive against Graph's own numbers.
    # Neither step needs a human to notice a log line and re-run manually.
    retry_failed_versions(out_path, tm)
    reconcile_drives(out_path,
                     [(sid, d.get("id"), d.get("name", "Documents"))
                      for sid, d in all_drives if d.get("id")], tm)


def main():
    for v in ("TENANT_ID", "CLIENT_ID", "CLIENT_SECRET"):
        if not os.environ.get(v):
            sys.exit(f"missing env {v}")
    if not SITE_URLS:
        sys.exit("set SITE_URLS (comma-separated)")
    os.makedirs(OUT_DIR, exist_ok=True)
    tm = TokenManager()
    state = load_state()
    log.info("START scan of %s site(s), threshold=%.0fMB, workers=%s",
             len(SITE_URLS), THRESHOLD / 1e6, WORKERS)
    for url in SITE_URLS:
        try:
            scan_site(url, tm, state)
        except Exception as e:
            log.exception("site failed %s: %s", url, e)

    # Final safety net: even if a site's own retry pass got interrupted
    # (process killed mid-run, etc.), sweep every output file one more time
    # before declaring done.
    log.info("final sweep: auto-retrying any remaining failed version-lookups")
    for fn in os.listdir(OUT_DIR):
        if fn.endswith(".ndjson"):
            retry_failed_versions(os.path.join(OUT_DIR, fn), tm, max_rounds=5)

    log.info("ALL DONE. Output in %s", OUT_DIR)


if __name__ == "__main__":
    main()
