"""Calamba rescan with the pagination bug FIXED.

The earlier scans read only the first page of /versions. Graph returns at
most 200 versions per page and signals more with @odata.nextLink -- which
the $batch tally ignored, so every file with >200 versions was under-counted.

Here: batch as before for speed, but whenever a batched response carries a
nextLink, that file is re-fetched with full paging.
"""
import json
import os
import time
import threading
from concurrent.futures import ThreadPoolExecutor

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(HERE, "creds.json")) as f:
    C = json.load(f)

G = "https://graph.microsoft.com/v1.0"
BATCH_URL = f"{G}/$batch"
BATCH_SIZE = 20
CHUNK = 100
THREADS = 4

_t = {"v": None, "e": 0}
_l = threading.Lock()
_s = requests.Session()
_s.mount("https://", requests.adapters.HTTPAdapter(
    pool_connections=16, pool_maxsize=32, max_retries=0))


def tok():
    with _l:
        if _t["v"] and time.time() < _t["e"] - 120:
            return _t["v"]
        r = requests.post(
            f"https://login.microsoftonline.com/{C['TENANT_ID']}/oauth2/v2.0/token",
            data={"grant_type": "client_credentials", "client_id": C["CLIENT_ID"],
                  "client_secret": C["CLIENT_SECRET"],
                  "scope": "https://graph.microsoft.com/.default"}, timeout=30)
        j = r.json()
        _t["v"] = j["access_token"]
        _t["e"] = time.time() + j.get("expires_in", 3600)
        return _t["v"]


def g(url, tries=6):
    for a in range(tries):
        try:
            r = _s.get(url, headers={"Authorization": f"Bearer {tok()}"},
                       timeout=120)
        except Exception:
            time.sleep(min(2 ** a, 20))
            continue
        if r.status_code == 200:
            return r.json()
        if r.status_code in (429, 503, 504):
            time.sleep(min(float(r.headers.get("Retry-After", 2 ** a)), 40))
            continue
        return None
    return None


def graph_batch(rel_urls):
    headers = {"Authorization": f"Bearer {tok()}",
               "Content-Type": "application/json"}
    out = {}
    for start in range(0, len(rel_urls), BATCH_SIZE):
        chunk = rel_urls[start:start + BATCH_SIZE]
        payload = {"requests": [{"id": str(start + i), "method": "GET", "url": u}
                                for i, u in enumerate(chunk)]}
        attempt = 0
        while True:
            try:
                r = _s.post(BATCH_URL, headers=headers, json=payload, timeout=120)
            except Exception:
                attempt += 1
                if attempt > 5:
                    break
                time.sleep(min(2 * (2 ** (attempt - 1)), 30))
                continue
            if r.status_code == 200:
                for resp in r.json().get("responses", []):
                    rid, st = resp.get("id"), resp.get("status", 200)
                    if st == 429:
                        out.setdefault("_retry", []).append(rel_urls[int(rid)])
                    elif st < 300:
                        out[rid] = (rel_urls[int(rid)], resp.get("body", {}))
                break
            if r.status_code in (429, 503, 504):
                attempt += 1
                if attempt > 5:
                    break
                ra = r.headers.get("Retry-After")
                try:
                    w = float(ra) if ra else 2 * (2 ** (attempt - 1))
                except ValueError:
                    w = 2 * (2 ** (attempt - 1))
                time.sleep(min(w, 30) + 0.1 * attempt)
                continue
            break
    return out


def all_versions(rel_url, first_body):
    """Return the complete version list, following @odata.nextLink.

    first_body is what the batch already gave us (page 1).
    """
    vl = list(first_body.get("value", []))
    nxt = first_body.get("@odata.nextLink")
    while nxt:
        d = g(nxt)
        if not d:
            break
        vl.extend(d.get("value", []))
        nxt = d.get("@odata.nextLink")
    return vl


def human(b):
    b = float(b)
    for u in ("B", "KB", "MB", "GB", "TB"):
        if b < 1024:
            return f"{b:,.2f} {u}"
        b /= 1024


def walk(did, iid="root"):
    url = (f"{G}/drives/{did}/items/{iid}/children"
           f"?$top=200&$select=id,name,size,file,folder")
    while url:
        d = g(url)
        if not d:
            return
        for it in d.get("value", []):
            if "folder" in it:
                if it.get("folder", {}).get("childCount", 0):
                    yield from walk(did, it["id"])
            elif "file" in it:
                yield it
        url = d.get("@odata.nextLink")


site = g(f"{G}/sites/w7wmf0cp.sharepoint.com:/sites/TestProductionCalamba")
did = g(f"{G}/sites/{site['id']}/drive")["id"]

print("walking files...", flush=True)
files = list(walk(did))
print(f"{len(files):,} files\n", flush=True)

rel = [f"/drives/{did}/items/{f['id']}/versions" for f in files]
by_url = {f"/drives/{did}/items/{f['id']}/versions": f for f in files}

acc = {"versions": 0, "old": 0, "current": 0}
paged_files = []
t0 = time.time()


def tally(bodies):
    for rid, pair in bodies.items():
        if rid == "_retry":
            continue
        url, body = pair
        if not isinstance(body, dict):
            continue
        if body.get("@odata.nextLink"):
            paged_files.append((url, body))   # handle after, with full paging
            continue
        vl = body.get("value", [])
        if not vl:
            continue
        acc["versions"] += len(vl)
        if len(vl) > 1:
            older = sorted(vl, key=lambda v: v.get("lastModifiedDateTime", ""),
                           reverse=True)[1:]
            acc["old"] += sum(v.get("size", 0) or 0 for v in older)


tasks = [rel[i:i + CHUNK] for i in range(0, len(rel), CHUNK)]
retry = []
with ThreadPoolExecutor(max_workers=THREADS) as ex:
    for bodies in ex.map(graph_batch, tasks):
        retry.extend(bodies.get("_retry", []))
        tally(bodies)
if retry:
    tally(graph_batch(retry))

print(f"batch pass done [{time.time()-t0:.0f}s]")
print(f"files needing pagination: {len(paged_files)}\n", flush=True)

# ---- the fix: fully page the files that had more than one page ---------
for i, (url, body) in enumerate(paged_files, 1):
    vl = all_versions(url, body)
    acc["versions"] += len(vl)
    if len(vl) > 1:
        older = sorted(vl, key=lambda v: v.get("lastModifiedDateTime", ""),
                       reverse=True)[1:]
        acc["old"] += sum(v.get("size", 0) or 0 for v in older)
    f = by_url.get(url, {})
    if i <= 10 or i % 20 == 0:
        print(f"  [{i:>3}/{len(paged_files)}] {f.get('name','?')[:34]:<36} "
              f"{len(vl):>4} versions", flush=True)

acc["current"] = sum(f.get("size", 0) for f in files)

print("\n" + "=" * 66)
print("CALAMBA -- pagination FIXED")
print("=" * 66)
print(f"  files                 : {len(files):>12,}")
print(f"  versions              : {acc['versions']:>12,}")
print(f"  current data          : {human(acc['current']):>12}")
print(f"  old versions          : {human(acc['old']):>12}")
print(f"  TOTAL enumerated      : {human(acc['current'] + acc['old']):>12}")
print(f"  admin centre          : {'159.59 GB':>12}")
cov = 100 * (acc['current'] + acc['old']) / (159.59 * 1024 ** 3)
print(f"  COVERAGE              : {cov:>11.1f}%")
print()
print("  previous (buggy) run  :   115.41 GB   72.3%")
print(f"  elapsed               : {time.time()-t0:.0f}s")

with open(os.path.join(HERE, "calamba_fixed.json"), "w") as f:
    json.dump({"files": len(files), **acc, "coverage_pct": round(cov, 2)},
              f, indent=2)
