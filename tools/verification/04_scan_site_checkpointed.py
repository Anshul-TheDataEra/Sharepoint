"""OSRAM OS ELS -- pagination FIXED, per-library checkpointed.

Same fix as calamba_fixed.py (follow @odata.nextLink on /versions), but
processes one library at a time and saves after each, so a restart resumes
instead of starting over.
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
PAGE = 500
CKPT = os.path.join(HERE, "osram_fixed_ckpt.json")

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


def scan_drive(did):
    acc = {"files": 0, "current": 0, "versions": 0, "old": 0, "paged": 0}
    page = []
    t0 = time.time()

    def count(vl):
        if not vl:
            return
        acc["versions"] += len(vl)
        if len(vl) > 1:
            older = sorted(vl, key=lambda v: v.get("lastModifiedDateTime", ""),
                           reverse=True)[1:]
            acc["old"] += sum(v.get("size", 0) or 0 for v in older)

    def flush():
        if not page:
            return
        rel = [f"/drives/{did}/items/{i}/versions" for i in page]
        tasks = [rel[i:i + CHUNK] for i in range(0, len(rel), CHUNK)]
        retry, needs_paging = [], []

        def tally(bodies):
            for rid, pair in bodies.items():
                if rid == "_retry":
                    continue
                url, body = pair
                if not isinstance(body, dict):
                    continue
                # THE FIX: a nextLink means more than one page of versions
                if body.get("@odata.nextLink"):
                    needs_paging.append((url, body))
                    continue
                count(body.get("value", []))

        with ThreadPoolExecutor(max_workers=THREADS) as ex:
            for bodies in ex.map(graph_batch, tasks):
                retry.extend(bodies.get("_retry", []))
                tally(bodies)
        if retry:
            tally(graph_batch(retry))

        for url, body in needs_paging:
            vl = list(body.get("value", []))
            nxt = body.get("@odata.nextLink")
            while nxt:
                d = g(nxt)
                if not d:
                    break
                vl.extend(d.get("value", []))
                nxt = d.get("@odata.nextLink")
            acc["paged"] += 1
            count(vl)

        page.clear()
        print(f"        ...{acc['files']:,} files, old={human(acc['old'])}, "
              f"paged={acc['paged']}  [{time.time()-t0:.0f}s]", flush=True)

    for f in walk(did):
        acc["files"] += 1
        acc["current"] += f.get("size", 0)
        page.append(f["id"])
        if len(page) >= PAGE:
            flush()
    flush()
    return acc


ckpt = {}
if os.path.exists(CKPT):
    with open(CKPT) as f:
        ckpt = json.load(f)
    print(f"resuming -- {len(ckpt)} librar(ies) done\n", flush=True)

root = g(f"{G}/sites/w7wmf0cp.sharepoint.com:/sites/10001869")


def all_sites(s):
    out = [s]
    for c in (g(f"{G}/sites/{s['id']}/sites") or {}).get("value", []):
        out.extend(all_sites(c))
    return out


sites = all_sites(root)
print(f"[OSRAM OS ELS] {len(sites)} sites incl. subsites\n", flush=True)

t_all = time.time()
for s in sites:
    for d in (g(f"{G}/sites/{s['id']}/drives") or {}).get("value", []):
        key = f"{s.get('displayName')}||{d.get('name')}"
        if key in ckpt:
            a = ckpt[key]
            if a["files"]:
                print(f"    [cached] {key.replace('||',' / ')}: "
                      f"{a['files']:,} files, old={human(a['old'])}", flush=True)
            continue
        print(f"    {s.get('displayName')} / {d.get('name')}", flush=True)
        a = scan_drive(d["id"])
        a["seconds"] = round(time.time() - t_all, 1)
        ckpt[key] = a
        with open(CKPT, "w") as f:
            json.dump(ckpt, f, indent=2)
        if a["files"]:
            print(f"      -> {a['files']:,} files, {a['versions']:,} vers, "
                  f"old={human(a['old'])}, paged={a['paged']}\n", flush=True)

T = {"files": 0, "current": 0, "versions": 0, "old": 0, "paged": 0}
for a in ckpt.values():
    for k in T:
        T[k] += a.get(k, 0)

print("=" * 70)
print("OSRAM OS ELS -- pagination FIXED")
print("=" * 70)
print(f"  files                 : {T['files']:>14,}")
print(f"  versions              : {T['versions']:>14,}")
print(f"  files needing paging  : {T['paged']:>14,}")
print(f"  current data          : {human(T['current']):>14}")
print(f"  old versions          : {human(T['old']):>14}")
print(f"  TOTAL enumerated      : {human(T['current'] + T['old']):>14}")
print(f"  admin centre          : {'130.34 GB':>14}")
cov = 100 * (T["current"] + T["old"]) / (130.34 * 1024 ** 3)
print(f"  COVERAGE              : {cov:>13.1f}%")
print()
print("  previous (buggy) run  :      122.62 GB   94.1%")
print(f"  elapsed               : {time.time()-t_all:.0f}s")
