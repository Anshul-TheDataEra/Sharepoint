"""Fetch each POC site's storage via API and compare to the Admin Center.

Primary method: SharePoint REST /_api/site/Usage -- this is the same figure
the SharePoint admin centre reports (it includes versions, recycle bin and
all hidden/system libraries), so it should match exactly.

Falls back to Graph drive quota if the SharePoint route is unavailable.
Heavy retry/backoff because Graph is currently throttling this app.
"""
import json
import os
import time

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(HERE, "creds.json")) as f:
    C = json.load(f)

HOST = "w7wmf0cp.sharepoint.com"
G = "https://graph.microsoft.com/v1.0"

TARGETS = [
    ("Test Production Calamba", "/sites/TestProductionCalamba", 159.59),
    ("LEDr OEM", "/sites/LEDrOEM", 137.87),
    ("OSRAM OS ELS", "/sites/10001869", 130.34),
]


def token(scope):
    for a in range(4):
        r = requests.post(
            f"https://login.microsoftonline.com/{C['TENANT_ID']}/oauth2/v2.0/token",
            data={"grant_type": "client_credentials",
                  "client_id": C["CLIENT_ID"],
                  "client_secret": C["CLIENT_SECRET"], "scope": scope},
            timeout=30)
        if r.status_code == 200:
            return r.json()["access_token"]
        time.sleep(2 ** a)
    return None


SPT = token(f"https://{HOST}/.default")
GT = token("https://graph.microsoft.com/.default")
SH = {"Authorization": f"Bearer {SPT}",
      "Accept": "application/json;odata=nometadata"}
GH = {"Authorization": f"Bearer {GT}"}


def get(url, headers, tries=7):
    """GET with long backoff -- Graph is throttling, SP usually is not."""
    for a in range(tries):
        try:
            r = requests.get(url, headers=headers, timeout=90)
        except Exception:
            time.sleep(min(3 * (a + 1), 30))
            continue
        if r.status_code == 200:
            try:
                return r.json(), None
            except Exception:
                return r.text, None
        if r.status_code in (429, 503, 504):
            ra = r.headers.get("Retry-After")
            wait = float(ra) if ra else min(5 * (2 ** a), 60)
            time.sleep(wait)
            continue
        return None, f"HTTP {r.status_code}: {r.text[:160]}"
    return None, "exhausted retries"


def gb(b):
    return float(b or 0) / (1024 ** 3)


rows = []
print(f"SharePoint token: {'OK' if SPT else 'FAIL'}   "
      f"Graph token: {'OK' if GT else 'FAIL'}\n")

for label, path, admin in TARGETS:
    print("=" * 76)
    print(f"{label}    (Admin Center: {admin} GB)")
    print("=" * 76)
    web = f"https://{HOST}{path}"
    row = {"site": label, "url": web, "admin_gb": admin}

    # ---------- PRIMARY: SharePoint site usage -----------------------
    u, err = get(f"{web}/_api/site/Usage", SH)
    if u:
        stor = u.get("Storage")
        quota = u.get("StorageQuota")
        pct = u.get("StoragePercentageUsed")
        print(f"  /_api/site/Usage")
        print(f"      Storage          : {gb(stor):>10.2f} GB  ({stor:,} bytes)")
        if quota:
            print(f"      StorageQuota     : {gb(quota):>10.2f} GB")
        if pct:
            print(f"      PercentageUsed   : {float(pct)*100:>10.4f} %")
        row["api_gb"] = round(gb(stor), 2)
        row["api_bytes"] = stor
        row["method"] = "SharePoint /_api/site/Usage"
    else:
        print(f"  /_api/site/Usage -> {err}")

        # ---------- FALLBACK: Graph drive quota ----------------------
        site, e2 = get(f"{G}/sites/{HOST}:{path}", GH)
        if site:
            dr, e3 = get(f"{G}/sites/{site['id']}/drives?$select=id,name,quota",
                         GH)
            if dr:
                # quota.used is reported at SITE COLLECTION level and is
                # repeated identically on every drive -- take it once, do
                # not sum, or the figure multiplies by the library count.
                quotas = []
                for d in dr.get("value", []):
                    q = (d.get("quota") or {}).get("used") or 0
                    if q:
                        quotas.append(q)
                        print(f"      {d.get('name')[:40]:<42} "
                              f"{gb(q):>10.2f} GB")
                tot = max(quotas) if quotas else 0
                n_distinct = len(set(quotas))
                print(f"      {'SITE TOTAL (quota.used, not summed)':<42} "
                      f"{gb(tot):>10.2f} GB   "
                      f"[{len(quotas)} drives, {n_distinct} distinct value(s)]")
                row["api_gb"] = round(gb(tot), 2)
                row["method"] = "Graph drive quota.used"
            else:
                print(f"      drives -> {e3}")
        else:
            print(f"      site lookup -> {e2}")

    if "api_gb" in row:
        diff = row["api_gb"] - admin
        pct = 100 * row["api_gb"] / admin if admin else 0
        print(f"\n  >>> API: {row['api_gb']:.2f} GB   vs   "
              f"Admin: {admin:.2f} GB   "
              f"({pct:.1f}% matched, diff {diff:+.2f} GB)")
    rows.append(row)
    print()

print("=" * 86)
print("FINAL COMPARISON")
print("=" * 86)
print(f"{'Site':<28} {'Admin Center':>14} {'Via API':>12} {'Match':>9}  Method")
print("-" * 86)
ta = tb = 0
for r in rows:
    a = r["admin_gb"]
    b = r.get("api_gb", 0)
    ta += a
    tb += b
    m = f"{100*b/a:.1f}%" if a else "-"
    print(f"{r['site']:<28} {a:>13.2f}G {b:>11.2f}G {m:>9}  "
          f"{r.get('method','-')}")
print("-" * 86)
print(f"{'TOTAL':<28} {ta:>13.2f}G {tb:>11.2f}G "
      f"{(100*tb/ta if ta else 0):>8.1f}%")
print("=" * 86)

with open(os.path.join(HERE, "site_sizes.json"), "w") as f:
    json.dump(rows, f, indent=2)
print("\nsaved site_sizes.json")
