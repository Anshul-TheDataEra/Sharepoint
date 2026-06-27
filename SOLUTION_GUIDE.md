# SharePoint Version Archival — Solution Guide

**Prepared by:** Anshul Joshi
**Date:** 28 May 2026
**Status:** Deployed & tested in DataEra Consulting tenant

---

## 1. What this solves

SharePoint keeps every version of every file. Over time, a single 10 MB file
edited 10 times consumes ~10× the storage. SharePoint storage is expensive
(~$0.20/GB/month); cloud archive storage (ADLS) is ~10× cheaper.

**This solution automatically moves older file versions out of SharePoint into
cheaper Azure storage — while keeping them fully viewable and restorable by users.**

### Example
| Before | After |
|--------|-------|
| 1 file, 10 versions, ~10 MB in SharePoint | 1 file, 2 newest versions (~2 MB) in SharePoint |
| | 8 older versions safely archived in Azure (ADLS) |
| | A "View Archived Versions" button lets users see & restore them |

**Net result: ~80% SharePoint storage saved per archived file, with zero data loss.**

---

## 2. The three deliverables (the user's three asks)

| Requirement | Delivered | Where |
|-------------|-----------|-------|
| 1. Save SharePoint space | ✅ Old versions copied to ADLS **and deleted** from SharePoint | Azure Function |
| 2. UI to view archived versions | ✅ "View Archived Versions" button + version panel | SharePoint button |
| 3. Restore function | ✅ One-click restore of any archived version | Version panel |
| (bonus) View/preview archived Excel inline | ✅ Office Online preview without restoring | Version panel |

---

## 3. How it works (plain language)

```
   SharePoint (where files live)              Azure (the engine + cheap storage)
   ────────────────────────────              ──────────────────────────────────

   User opens a file's versions
   via "View Archived Versions" ──────────►  Azure Function (backend logic)
   button                                          │
                                                    ├──► Microsoft Graph
   Keeps newest 2 versions  ◄──────────────────────┤    (reads/deletes SharePoint versions)
                                                    │
   Older versions removed   ◄──────────────────────┤
   from SharePoint (space saved)                    │
                                                    └──► ADLS Storage
   Archived versions stored ───────────────────────────► (the "basement" — cheap)
   in Azure, still viewable
```

- **Frontend** (the button + popup) only talks to the Azure Function. It never
  touches storage directly — secure by design.
- **Backend** (Azure Function) does all the heavy lifting: authenticate, copy,
  delete, restore, preview.
- **ADLS** holds the archived copies. Nothing is ever permanently lost.

---

## 4. Architecture & components

| Component | Technology | Purpose | Location |
|-----------|-----------|---------|----------|
| Frontend button | SharePoint Framework (SPFx) extension | "View Archived Versions" button + version panel UI | Deployed to tenant App Catalog |
| Backend | Azure Function (Python) | Archive / list / restore / preview logic | `spversionarchival` Function App |
| Archive storage | Azure Data Lake (ADLS) | Stores archived file versions cheaply | `sp-archive-hot` container |
| Authentication | Entra ID App Registration | Lets the backend access SharePoint securely | `sp-version-archival` app |

### Backend endpoints (APIs)
| Endpoint | What it does |
|----------|-------------|
| `/api/sharepointfunction?keep_latest=N` | Archives older versions, keeps newest N, deletes archived ones from SharePoint |
| `/api/listversions?file_name=X` | Lists all versions (Live + Archived) for a file |
| `/api/restoreversion?file_name=X&version_id=Y` | Restores an archived version back to SharePoint |
| `/api/previewversion?file_name=X&version_id=Y` | Opens an archived Excel/Office file inline |
| `/api/cleanuppreview` | Cleans up temporary preview files |

---

## 5. How a user uses it (end-user guide)

1. Go to the SharePoint document library.
2. Select a file (single click).
3. Click **"View Archived Versions"** in the toolbar.
4. A panel opens showing all versions:
   - **Live** (green) = still in SharePoint
   - **Archived** (blue) = moved to Azure
5. Select an archived version, then:
   - **View** — preview the file inline (Excel/Word/PPT)
   - **Restore** — bring it back as the current version

---

## 6. Current deployment

| Item | Value |
|------|-------|
| SharePoint site | https://dataeraconsultingpvtltd640.sharepoint.com/sites/DataEraConsultingPvtLtd |
| Document library | Shared Documents (Documents) |
| Function App | `spversionarchival` (Azure, Canada Central) |
| Frontend version | 1.0.2.0 (tenant-wide, Enabled) |
| Archive policy | Keep latest 2 versions, archive the rest |

---

## 7. Test results

All core functions verified working against the live tenant:

| Test | Result |
|------|--------|
| Authentication to SharePoint | ✅ Pass |
| List versions (Live + Archived) | ✅ Pass |
| Archive old versions + delete from SharePoint | ✅ Pass (space saved) |
| Restore archived version | ✅ Pass |
| Preview archived Excel inline | ✅ Pass |
| "View Archived Versions" button appears & opens panel | ✅ Pass |

---

## 8. Known notes / next steps for production

1. **ADLS storage** currently uses a shared/borrowed storage account. For
   production, provision a dedicated ADLS account in the DataEra subscription.
2. **Client secret** expires 27 May 2028 — must be rotated before then.
3. **Archival trigger** is currently manual (HTTP call). For production, add a
   timer/schedule so it runs automatically (e.g. nightly).
4. **Scope** is tenant-wide. Can be limited to specific sites if needed.
5. Consider switching backend auth from client-secret to **Managed Identity**
   (no secret to rotate) for production hardening.

---

## 9. Contacts

| Role | Name |
|------|------|
| Developer / deployer | Anshul Joshi (anshul@thedataera.com) |
| Tenant | DataEra Consulting Pvt Ltd |
