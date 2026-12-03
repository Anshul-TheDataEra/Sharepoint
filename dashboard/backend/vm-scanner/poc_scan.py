"""
StorageIQ — One-time POC scan (runs on your own machine, cost = $0).

Proves the whole pipeline end-to-end on a SMALL scope:
  Phase 1  Reports API  -> rank ALL sites by storage (1 free call)  -> SQLite
  Phase 2  Deep scan    -> ONLY the top N sites (files + versions)   -> SQLite
  Phase 3  Savings maths -> print archive candidates + $ estimate

SQLite is fine here because this is a single process, one-time run — no
serverless, no multiple workers. Graph API calls are free.

RUN (PowerShell):
    $env:TENANT_ID     = "ec1ca250-...."
    $env:CLIENT_ID     = "138cab50-...."
    $env:CLIENT_SECRET = "<your NEW secret — rotate the leaked one first>"
    $env:POC_TOP_N     = "3"          # how many top sites to deep-scan
    # optional: scan ONE specific site instead of top-N:
    # $env:POC_SITE_URL = "https://tenant.sharepoint.com/sites/Marketing"
    python poc/poc_scan.py

Requires: pip install azure-identity requests
Needs app permissions (admin-consented): Reports.Read.All, Sites.Read.All
"""
import os
import sqlite3
import time
import logging
from urllib.parse import urlparse

import requests
from azure.identity import ClientSecretCredential

logging.basicConfig(level=logging.INFO, format="%(message)s")
log = logging.getLogger("poc")

GRAPH = "https://graph.microsoft.com/v1.0"
DB = os.path.join(os.path.dirname(__file__), "poc_scan.db")
COLD_DAYS = 90
VERSION_MIN_SIZE = 1_000_000          # only version-scan files > 1 MB
TOP_N = int(os.environ.get("POC_TOP_N", "3"))
ONE_SITE = os.environ.get("POC_SITE_URL", "").strip()


# --------------------------------------------------------------------------
# Token manager — caches the token, refreshes automatically before expiry.
# --------------------------------------------------------------------------
class TokenManager:
    def __init__(self):
        self._cred = ClientSecretCredential(
            tenant_id=os.environ["TENANT_ID"],
            client_id=os.environ["CLIENT_ID"],
            client_secret=os.environ["CLIENT_SECRET"],
        )
        self._token = None
        self._exp = 0

    def get_token(self) -> str:
        if not self._token or time.time() > self._exp - 120:
            tok = self._cred.get_token("https://graph.microsoft.com/.default")
            self._token = tok.token
            self._exp = tok.expires_on
        return self._token


def graph_get(url: str, tm: TokenManager, retries: int = 5):
    for attempt in range(retries):
        r = requests.get(url, headers={"Authorization": f"Bearer {tm.get_token()}"},
                         timeout=90)
        if r.status_code == 200:
            return r.json()
        if r.status_code == 429:
            wait = int(r.headers.get("Retry-After", 30))
            log.info("  throttled, wait %ss", wait)
            time.sleep(wait)
            continue
        if r.status_code in (401, 403):
            raise PermissionError(f"{r.status_code} on {url} — check admin consent")
        if r.status_code == 404:
            return None
        time.sleep(3 * (attempt + 1))
    return None


# --------------------------------------------------------------------------
# DB
# --------------------------------------------------------------------------
def init_db():
    c = sqlite3.connect(DB)
    c.execute("PRAGMA journal_mode=WAL;")
    c.executescript("""
        CREATE TABLE IF NOT EXISTS sites (
            site_id TEXT PRIMARY KEY, site_url TEXT, site_name TEXT,
            storage_used_bytes INTEGER, file_count INTEGER,
            last_activity TEXT, tier INTEGER DEFAULT 3,
            scan_status TEXT DEFAULT 'pending');
        CREATE TABLE IF NOT EXISTS file_versions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            site_url TEXT, library_name TEXT, file_id TEXT,
            file_name TEXT, current_size_bytes INTEGER DEFAULT 0,
            version_count INTEGER DEFAULT 0, version_total_bytes INTEGER DEFAULT 0,
            last_modified TEXT, is_version_candidate INTEGER DEFAULT 0);
    """)
    c.commit()
    return c


# --------------------------------------------------------------------------
# Phase 1 — rank every site by storage (Reports API, one paginated call)
# --------------------------------------------------------------------------
def phase1_rank(c: sqlite3.Connection, tm: TokenManager):
    log.info("Phase 1: ranking all sites via Reports API ...")
    url = (f"{GRAPH}/reports/getSharePointSiteUsageDetail(period='D7')"
           f"?$format=application/json&$top=999")
    loaded = 0
    while url:
        data = graph_get(url, tm)
        if not data:
            break
        for s in data.get("value", []):
            if str(s.get("isDeleted", "")).lower() == "true":
                continue
            c.execute("""INSERT OR REPLACE INTO sites
                (site_id, site_url, site_name, storage_used_bytes,
                 file_count, last_activity) VALUES (?,?,?,?,?,?)""",
                      (s.get("siteId"), s.get("siteUrl"),
                       s.get("ownerDisplayName") or s.get("siteUrl"),
                       s.get("storageUsedInBytes", 0) or 0,
                       s.get("fileCount", 0) or 0, s.get("lastActivityDate")))
            loaded += 1
        c.commit()
        url = data.get("@odata.nextLink")
    c.execute("""UPDATE sites SET tier=1 WHERE site_id IN
                 (SELECT site_id FROM sites ORDER BY storage_used_bytes DESC LIMIT ?)""",
              (TOP_N,))
    c.commit()
    log.info("  ranked %s sites; top %s marked tier 1", loaded, TOP_N)
    return loaded


# --------------------------------------------------------------------------
# Phase 2 — deep scan the selected sites (files + versions)
# --------------------------------------------------------------------------
def _selector(site_url: str) -> str:
    p = urlparse(site_url)
    return f"{p.netloc}:{p.path}" if p.path and p.path != "/" else p.netloc


def get_version_info(drive_id: str, file_id: str, tm: TokenManager):
    url = (f"{GRAPH}/drives/{drive_id}/items/{file_id}/versions"
           f"?$top=200&$select=id,size,lastModifiedDateTime")
    res = graph_get(url, tm)
    if not res:
        return 0, 0
    versions = res.get("value", [])
    return len(versions), sum(v.get("size", 0) or 0 for v in versions)


def scan_one_site(c: sqlite3.Connection, tm: TokenManager, site_url: str, site_name: str):
    log.info("Phase 2: deep-scanning %s", site_url)
    sel = _selector(site_url)
    drives = graph_get(f"{GRAPH}/sites/{sel}/drives", tm)
    if not drives:
        log.info("  (no drives / not accessible)")
        return
    n_files = n_versions = 0
    for drive in drives.get("value", []):
        drive_id = drive.get("id")
        lib = drive.get("name", "Documents")
        if not drive_id:
            continue
        stack = [f"{GRAPH}/drives/{drive_id}/root/children"]
        while stack:
            page = graph_get(stack.pop(), tm)
            if not page:
                continue
            batch = []
            for item in page.get("value", []):
                if "folder" in item:
                    cid = item.get("id")
                    if cid:
                        stack.append(f"{GRAPH}/drives/{drive_id}/items/{cid}/children")
                    continue
                if "file" not in item:
                    continue
                size = item.get("size", 0) or 0
                n_files += 1
                vc = vb = 0
                if size > VERSION_MIN_SIZE:
                    vc, vb = get_version_info(drive_id, item["id"], tm)
                    n_versions += vc
                batch.append((site_url, lib, item.get("id"), item.get("name", ""),
                              size, vc, vb, item.get("lastModifiedDateTime"),
                              1 if vc >= 5 else 0))
            if batch:
                c.executemany("""INSERT INTO file_versions
                    (site_url, library_name, file_id, file_name, current_size_bytes,
                     version_count, version_total_bytes, last_modified,
                     is_version_candidate) VALUES (?,?,?,?,?,?,?,?,?)""", batch)
                c.commit()
            nxt = page.get("@odata.nextLink")
            if nxt:
                stack.append(nxt)
    c.execute("UPDATE sites SET scan_status='done' WHERE site_url=?", (site_url,))
    c.commit()
    log.info("  done: %s files, %s versions scanned", n_files, n_versions)


# --------------------------------------------------------------------------
# Phase 3 — savings maths
# --------------------------------------------------------------------------
def phase3_report(c: sqlite3.Connection):
    log.info("\nPhase 3: savings estimate (keep latest 3 versions)")
    row = c.execute("""
        SELECT COUNT(*), SUM(version_count),
               SUM(current_size_bytes)/1073741824.0,
               SUM(version_total_bytes)/1073741824.0,
               SUM(CASE WHEN version_count>3
                    THEN version_total_bytes*(version_count-3.0)/version_count
                    ELSE 0 END)/1073741824.0
        FROM file_versions WHERE is_version_candidate=1""").fetchone()
    files, vers, cur_gb, over_gb, arch_gb = (row[0] or 0, row[1] or 0,
                                             row[2] or 0, row[3] or 0, row[4] or 0)
    SP_RATE = 0.20        # $/GB/mo SharePoint
    ADLS_RATE = 0.01      # $/GB/mo ADLS Cool
    monthly = arch_gb * (SP_RATE - ADLS_RATE)
    log.info("  version-candidate files (>=5 vers) : %s", files)
    log.info("  total version copies               : %s", vers)
    log.info("  current-version storage            : %.2f GB", cur_gb)
    log.info("  version overhead                   : %.2f GB", over_gb)
    log.info("  archivable (keep 3)                : %.2f GB", arch_gb)
    log.info("  est. monthly saving                : $%.2f", monthly)
    log.info("  est. annual saving                 : $%.2f", monthly * 12)


def main():
    for v in ("TENANT_ID", "CLIENT_ID", "CLIENT_SECRET"):
        if not os.environ.get(v):
            raise SystemExit(f"Set env var {v} first (see file header).")
    tm = TokenManager()
    c = init_db()

    if ONE_SITE:
        c.execute("""INSERT OR REPLACE INTO sites
            (site_id, site_url, site_name, storage_used_bytes, tier)
            VALUES (?,?,?,?,1)""", (ONE_SITE, ONE_SITE, ONE_SITE, 0))
        c.commit()
        targets = [(ONE_SITE, ONE_SITE)]
    else:
        phase1_rank(c, tm)
        targets = c.execute("""SELECT site_url, site_name FROM sites
            WHERE tier=1 AND site_url IS NOT NULL
            ORDER BY storage_used_bytes DESC""").fetchall()

    for site_url, site_name in targets:
        try:
            scan_one_site(c, tm, site_url, site_name)
        except Exception as e:
            log.info("  ! %s failed: %s", site_url, e)

    phase3_report(c)
    log.info("\nDone. Full detail in %s (open with any SQLite viewer).", DB)
    c.close()


if __name__ == "__main__":
    main()
