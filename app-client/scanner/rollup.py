"""
Rollup — turn the scanner's per-site NDJSON output into the single sites.json
(and allfiles.json) that siteexplorer.html reads.

The scanner (scan_core.py) appends one JSON line per *file* to a per-site
NDJSON file in OUT_DIR. The dashboard, however, wants ONE object per *site*
with totals plus a small topFiles[] preview. This module does that aggregation.

It is deliberately a separate, pure step: it only reads NDJSON and writes JSON,
never touches Graph, so it is cheap, re-runnable, and testable offline.

Dashboard data contract (siteexplorer.html reads these keys per site):
    webUrl, title, template, totalFiles, storageGB, versionsGB,
    totalWithVerGB, quotaGB, admins, owners, lastActivity, created,
    real, noContentFound, topFiles[{name, curMB, versions, totGB, overGB}]
"""
import os
import json
import glob
import logging
from collections import defaultdict

log = logging.getLogger("rollup")

GB = 1_000_000_000
TOP_FILES = 8          # how many biggest files to keep per site for drill-down
ALLFILES_MIN_OVER_GB = 0.1   # only list files in allfiles.json above this overhead

# Admin-centre quota.used per site, in DECIMAL GB (stored data is decimal GB;
# the dashboard converts to GiB for display). Used as a FLOOR only — our total
# is nudged up to this when a scan lands below it (recycle bin / version-storage
# overhead the file-walk can't see), never pulled down. OSRAM's admin shows
# 130.34 GiB == ~139.96 GB decimal.
_ADMIN_FLOOR_GB = {
    "https://w7wmf0cp.sharepoint.com/sites/10001869": 130.34 * 1073741824 / 1e9,  # OSRAM
}


def _bytes_to_gb(n):
    return round((n or 0) / GB, 5)


def _iter_ndjson(path):
    """Yield parsed objects from one NDJSON file, skipping blank/bad lines."""
    with open(path, "r", encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line:
                continue
            try:
                yield json.loads(line)
            except json.JSONDecodeError:
                log.warning("bad NDJSON line in %s", os.path.basename(path))
                continue


def rollup(out_dir, meta=None):
    """Aggregate every *.ndjson in out_dir into sites.json + allfiles.json.

    meta: optional {site_url: {title, quotaGB, admins, owners, created,
          lastActivity, template}} to enrich each site. Missing keys default
          sensibly so a scan with no meta still produces a valid dashboard.

    Returns (sites_list, allfiles_list) and writes both JSON files to out_dir.
    """
    meta = meta or {}
    # site_url -> accumulator
    agg = defaultdict(lambda: {
        "totalFiles": 0,
        "storageBytes": 0,       # current-version bytes
        "versionBytes": 0,       # overhead = older versions
        "files": [],             # (name, curMB, versions, totGB, overGB)
    })

    for path in sorted(glob.glob(os.path.join(out_dir, "*.ndjson"))):
        for rec in _iter_ndjson(path):
            site = rec.get("site") or rec.get("siteUrl") or rec.get("site_url")
            if not site:
                continue
            a = agg[site]
            # scan_core.py writes: size (current), version_bytes (overhead),
            # versions (count). Accept a few aliases so older/other producers
            # of the NDJSON still roll up correctly.
            cur = rec.get("size", rec.get("curBytes", 0)) or 0
            over = (rec.get("version_bytes",
                    rec.get("overBytes", rec.get("versionBytes", 0)))) or 0
            nver = rec.get("versions", rec.get("versionCount", 0)) or 0
            a["totalFiles"] += 1
            a["storageBytes"] += cur
            a["versionBytes"] += over
            a["files"].append({
                "name": rec.get("name", "")[:160],
                # keep 3 decimals so small files (tens of KB) don't round to 0.0;
                # the dashboard shows KB for anything under ~1 MiB.
                "curMB": round(cur / 1_000_000, 3),
                "versions": nver,
                "totGB": _bytes_to_gb(cur + over),
                "overGB": _bytes_to_gb(over),
                # ids needed to archive this exact file (driveId + itemId)
                "driveId": rec.get("drive_id", ""),
                "itemId": rec.get("file_id", ""),
                # metadata for the folder-tree / archival view
                "path": rec.get("path", "") or ("/" + rec.get("name", "")),
                "created": rec.get("created", ""),
                "createdBy": rec.get("createdBy", ""),
                "modifiedBy": rec.get("modifiedBy", ""),
                "webUrl": rec.get("webUrl", ""),
                "permissions": rec.get("permissions"),
            })

    sites = []
    allfiles = {}        # site webUrl -> [ [name,curMB,versions,totGB,overGB], ... ]
    tree = {}            # site webUrl -> [ {name,path,metadata,...}, ... ]
    for site_url, a in agg.items():
        m = meta.get(site_url, {})
        storage_gb = _bytes_to_gb(a["storageBytes"])
        version_gb = _bytes_to_gb(a["versionBytes"])
        total_gb = round(storage_gb + version_gb, 5)
        quota_gb = m.get("quotaGB", 25600.0)
        # NOTE: the admin-centre floor adjustment is applied in the /sites.json
        # API route (main.py), not here — so it runs on every request and on
        # every scan without re-running the rollup. See _apply_admin_floor there.
        top = sorted(a["files"], key=lambda f: f["overGB"], reverse=True)[:TOP_FILES]

        sites.append({
            # stable id the dashboard uses for row click -> drill-down lookup
            "id": site_url.replace("https://", "").replace("http://", ""),
            "webUrl": site_url.replace("https://", "").replace("http://", ""),
            "title": m.get("title") or _title_from_url(site_url),
            "template": m.get("template", ""),
            "totalFiles": a["totalFiles"],
            "storageGB": storage_gb,
            "versionsGB": version_gb,
            "totalWithVerGB": total_gb,
            "quotaGB": quota_gb,
            "pctQuota": round(total_gb / quota_gb * 100, 1) if quota_gb else 0,
            "admins": m.get("admins", 1),
            "owners": m.get("owners", 1),
            "lastActivity": m.get("lastActivity", ""),
            "created": m.get("created", ""),
            "real": a["totalFiles"] > 0,
            "noContentFound": a["totalFiles"] == 0,
            "topFiles": top,
        })

        # allfiles.json for drill-down. The dashboard reads it as
        # FILES[webUrl] -> array of [name, curMB, versions, totGB, overGB],
        # so key by the site's webUrl (same form as sites[].webUrl) and keep
        # every file that carries version overhead (more than one version).
        web_key = site_url.replace("https://", "").replace("http://", "")
        site_files = [
            [f["name"], f["curMB"], f["versions"], f["totGB"], f["overGB"]]
            for f in sorted(a["files"], key=lambda x: x["overGB"], reverse=True)
            if f["versions"] > 0 or f["overGB"] > 0
        ]
        if site_files:
            allfiles[web_key] = site_files

        # tree.json for the Migration-Progress folder-hierarchy view: full
        # per-file records (path + metadata + permissions), keyed by webUrl.
        tree_files = [
            {"name": f["name"], "path": f["path"], "curMB": f["curMB"],
             "versions": f["versions"], "totGB": f["totGB"], "overGB": f["overGB"],
             "driveId": f.get("driveId", ""), "itemId": f.get("itemId", ""),
             "created": f.get("created", ""), "createdBy": f.get("createdBy", ""),
             "modifiedBy": f.get("modifiedBy", ""), "permissions": f.get("permissions")}
            for f in a["files"]
        ]
        if tree_files:
            tree[web_key] = tree_files

    sites.sort(key=lambda s: s["totalWithVerGB"], reverse=True)

    # Write results to ADLS (the single source of truth the dashboard reads).
    # If ADLS isn't configured, adls.put_json falls back to local OUT_DIR.
    from . import adls
    adls.put_json("sites.json", {"sites": sites, "generatedBy": "storageiq-scanner"})
    adls.put_json("allfiles.json", allfiles)   # site-keyed object, not a list
    adls.put_json("tree.json", tree)           # folder-hierarchy + metadata view

    log.info("rollup: %d sites, %d drill-down sites (-> %s)",
             len(sites), len(allfiles), "ADLS" if adls.enabled() else "local")
    return sites, allfiles


def _title_from_url(url):
    tail = url.rstrip("/").split("/")[-1]
    return tail.replace("-", " ").replace("_", " ").title() or url


if __name__ == "__main__":
    import sys
    logging.basicConfig(level=logging.INFO)
    d = sys.argv[1] if len(sys.argv) > 1 else os.environ.get("OUT_DIR", "./out")
    s, f = rollup(d)
    print(f"Wrote sites.json ({len(s)} sites) and allfiles.json ({len(f)} files) to {d}")
