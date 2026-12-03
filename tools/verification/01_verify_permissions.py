"""Verify StorageIQ app-only access against the tenant.

Checks each granted permission independently so we know exactly what works.
"""
import json
import sys
import os

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(HERE, "creds.json")) as f:
    C = json.load(f)

TENANT = C["TENANT_ID"]
CLIENT = C["CLIENT_ID"]
SECRET = C["CLIENT_SECRET"]
GRAPH = "https://graph.microsoft.com/v1.0"

OK, FAIL, WARN = "[ OK ]", "[FAIL]", "[WARN]"


def section(t):
    print("\n" + "=" * 70)
    print(t)
    print("=" * 70)


# ---------------------------------------------------------------- 1. TOKEN
section("1. TOKEN  (proves client id + secret + tenant are valid)")

tok_url = f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0/token"
r = requests.post(tok_url, data={
    "grant_type": "client_credentials",
    "client_id": CLIENT,
    "client_secret": SECRET,
    "scope": "https://graph.microsoft.com/.default",
}, timeout=30)

if r.status_code != 200:
    print(f"{FAIL} token request failed: HTTP {r.status_code}")
    print(r.text[:600])
    sys.exit(1)

tok = r.json()["access_token"]
print(f"{OK} token acquired (len={len(tok)})")

# Decode the roles claim -- tells us what consent actually landed.
import base64

payload = tok.split(".")[1]
payload += "=" * (-len(payload) % 4)
claims = json.loads(base64.urlsafe_b64decode(payload))
roles = sorted(claims.get("roles", []))
print(f"{OK} app roles in token ({len(roles)}):")
for r_ in roles:
    print(f"        - {r_}")

expected = ["Sites.Read.All", "Files.Read.All",
            "Reports.Read.All", "Organization.Read.All"]
missing = [e for e in expected if e not in roles]
if missing:
    print(f"{WARN} NOT in token: {missing}")
else:
    print(f"{OK} all four expected permissions are present")

H = {"Authorization": f"Bearer {tok}"}


def get(url, label):
    try:
        resp = requests.get(url, headers=H, timeout=60)
    except Exception as e:
        print(f"{FAIL} {label}: {e}")
        return None
    if resp.status_code == 200:
        return resp.json()
    print(f"{FAIL} {label}: HTTP {resp.status_code}")
    print("       " + resp.text[:300].replace("\n", " "))
    return None


# ---------------------------------------------------------------- 2. SITES
section("2. Sites.Read.All  (can we see the SharePoint sites?)")

data = get(f"{GRAPH}/sites?search=*&$top=50", "list sites")
sites = []
if data:
    sites = data.get("value", [])
    print(f"{OK} {len(sites)} site(s) visible:")
    for s in sites:
        print(f"        - {s.get('displayName') or s.get('name')}")
        print(f"          {s.get('webUrl')}")

# ---------------------------------------------------------------- 3. FILES
section("3. Files.Read.All  (drives, files, version history)")

target = None
for s in sites:
    nm = (s.get("displayName") or "") + (s.get("name") or "")
    if "Calamba" in nm or "OSRAM" in nm:
        target = s
        break
if not target and sites:
    target = sites[0]

if not target:
    print(f"{WARN} no site to test against")
else:
    sid = target["id"]
    print(f"  Testing on: {target.get('displayName')}  ({target.get('webUrl')})")

    drives = get(f"{GRAPH}/sites/{sid}/drives", "list drives")
    if drives:
        dl = drives.get("value", [])
        print(f"{OK} {len(dl)} document librar(ies):")
        for d in dl:
            print(f"        - {d.get('name')}  (id {d.get('id')[:20]}...)")

        if dl:
            did = dl[0]["id"]
            items = get(f"{GRAPH}/drives/{did}/root/children?$top=10",
                        "list files")
            if items:
                files = [i for i in items.get("value", [])
                         if "file" in i]
                folders = [i for i in items.get("value", []) if "folder" in i]
                print(f"{OK} root: {len(files)} file(s), "
                      f"{len(folders)} folder(s)")
                for i in items.get("value", [])[:8]:
                    kind = "DIR " if "folder" in i else "FILE"
                    size = i.get("size", 0)
                    print(f"        {kind} {i.get('name')}  ({size:,} bytes)")

                if files:
                    fid = files[0]["id"]
                    fname = files[0]["name"]
                    vers = get(f"{GRAPH}/drives/{did}/items/{fid}/versions",
                               "read version history")
                    if vers:
                        vl = vers.get("value", [])
                        tot = sum(v.get("size", 0) for v in vl)
                        print(f"{OK} version history readable for "
                              f"'{fname}': {len(vl)} version(s), "
                              f"{tot:,} bytes total")
                        for v in vl[:5]:
                            print(f"        v{v.get('id')}  "
                                  f"{v.get('size',0):,} bytes  "
                                  f"{v.get('lastModifiedDateTime','')}")
                else:
                    print(f"{WARN} no files in root to test versions on")

# ---------------------------------------------------------------- 4. REPORTS
section("4. Reports.Read.All  (SharePoint storage usage)")

rep = requests.get(
    f"{GRAPH}/reports/getSharePointSiteUsageStorage(period='D7')",
    headers=H, timeout=60)
if rep.status_code == 200:
    lines = rep.text.strip().splitlines()
    print(f"{OK} usage report returned ({len(lines)} line(s) CSV)")
    for ln in lines[:3]:
        print("        " + ln[:150])
else:
    print(f"{FAIL} usage report: HTTP {rep.status_code}")
    print("       " + rep.text[:300].replace("\n", " "))

detail = requests.get(
    f"{GRAPH}/reports/getSharePointSiteUsageDetail(period='D7')",
    headers=H, timeout=60)
if detail.status_code == 200:
    dl_ = detail.text.strip().splitlines()
    print(f"{OK} per-site usage detail returned ({len(dl_)-1} site row(s))")
else:
    print(f"{WARN} per-site detail: HTTP {detail.status_code}")

# ---------------------------------------------------------------- 5. ORG
section("5. Organization.Read.All  (tenant / licence info)")

org = get(f"{GRAPH}/organization", "read organization")
if org:
    o = org.get("value", [{}])[0]
    print(f"{OK} organization: {o.get('displayName')}")
    print(f"        tenant id: {o.get('id')}")

skus = get(f"{GRAPH}/subscribedSkus", "read subscribed SKUs")
if skus:
    sl = skus.get("value", [])
    print(f"{OK} {len(sl)} SKU(s) visible:")
    for s in sl[:8]:
        print(f"        - {s.get('skuPartNumber')}: "
              f"{s.get('consumedUnits')} consumed / "
              f"{s.get('prepaidUnits',{}).get('enabled')} enabled")

section("DONE")
