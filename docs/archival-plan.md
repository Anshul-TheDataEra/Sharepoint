# Archival — Flow Samajh + Build Plan

Ye document batata hai: (1) existing archival engine kaise kaam karta hai,
(2) hamare naye system (24-thread scanner + ADLS + tree view) ke saath kya
reuse hoga, (3) kya badalna hai (hierarchical layout + client app), (4) risks.

Status: **PLAN — approve ke baad build.**

---

## 1. Existing archival engine — kya bana hai

Location: `backend/api/function_app.py` (~4,900 lines). Months ki mehnat, mutation-tested.
Ye POC tenant pe **verified live** ho chuka hai (HANDOFF §session-notes).

### State machine — har file in steps mein move hoti hai
```
Pending → Copied → VersionsCopied → Verified → StubWritten → SourceRecycled
```
`_assert_transition` enforce karta hai — koi step skip nahi ho sakta.

| Step | Kya hota hai |
|---|---|
| **Pending** | archiveId banaya, sidecar likha |
| **Copied** | current file bytes ADLS mein + SHA-256 + permissions capture (recycle se PEHLE) |
| **VersionsCopied** | saari purani versions ADLS mein (har ek hash-verified) |
| **Verified** | ADLS se wapas padhke hash compare — bytes sahi aaye? |
| **StubWritten** | SharePoint mein `.url` stub (file ki jagah pointer to viewer) |
| **SourceRecycled** | original Graph DELETE → recycle bin (quota free) |

### Safety rules (HANDOFF — kabhi na todein)
1. Original tabhi recycle: **blob exist + hash verify + stub bana** — teeno ke baad
2. **Hard delete kabhi nahi** — hamesha recycle bin (93 din wapas aa sake)
3. **dry_run default TRUE** — galti se kuch na mite; `dry_run=false` explicit chahiye
4. Har step ke baad state **sidecar mein save** (crash diagnose ho sake)
5. **Permissions capture original ko chhune se PEHLE** — restore pe wapas lagani
   (warna HR-only file sabko dikhने lagegi — real data-exposure bug, §12)
6. **include_versions default TRUE** — history silently na mite
7. Version fail ho to archive abort NAHI — us version ko mark karke aage

### Permissions handling (restore ke liye zaroori)
- `_capture_permissions()` — archive se pehle snapshot (owner/read/write + who)
- `_restore_permissions()` — restore pe wapas lagаye
- Sharing link recreate nahi hota (naya URL hoga — jhoot hoga)
- Group grants inheritance se wapas, direct user grants re-invite

### Current ADLS layout (jo abhi code mein hai)
```
file-archive/
  blobs/<archiveId>/<filename>              current version bytes
  blobs/<archiveId>/versions/<v>_<filename> prior versions
  meta/<archiveId>.json                     sidecar (state, hashes, permissions)
```

### Endpoints (pehle se bane, live-tested)
- `POST /archivefile` — ek file archive (dry_run default true)
- `POST /archivesite` — poora site (max_files cap, 230s gateway limit)
- `GET  /getarchive` — sidecar padho
- `POST /restorefile` — wapas SharePoint mein (permissions + history ke saath)
- `GET  /downloadarchive`, `/previewarchive` — version-aware
- `POST /restorearchiveversion` — ek version wapas

---

## 2. Kya BADALNA hai (aapke requirements)

### A. ADLS layout → hierarchical (aapka exact structure)
Abhi flat `<archiveId>` hai. Aapko real folder path chahiye:
```
archived-files/
  <site>/
    <folder>/<subfolder>/
      <filename>/
        current.<ext>
        versions/
          v3.0_<filename>
          v2.0_<filename>
        metadata.json    ← path, dates, author, ALL permissions, hashes
```
**Change:** `_blob_path()` aur `_version_blob_path()` ko archiveId ke bajaye
`<site>/<path>/<filename>/` use karna. metadata.json har file ke folder mein.

### B. Client app mein archival route
Abhi archival `backend/api` (alag Function app) mein hai. Hamara naya scanner
`app-client` mein hai. Options:
- **(B1)** archival logic ko `app-client` mein port karo (ek hi app) — simplest
  for POC, par archival logic client ke paas (IP protection ke against)
- **(B2)** Option-B split (memory [[ip-protection-split]]): archival DECISION
  hamare server pe, client sirf dumb executor (recycle X, upload Y). Logic hidden.

> **Yahan IP-protection decision wapas aata hai.** POC/test ke liye B1 theek
> (fast). Asli client deploy pe B2 (logic na jaaye). Pehle B1 se test, phir B2.

### C. Dashboard se archival trigger (Migration Progress tab)
- File/folder ke saath "Archive" button (abhi placeholder: "Archival controls
  will appear here")
- Dry-run pehle (kitna bachega dikhao) → confirm → real archive
- Progress bar asli ho jaaye (archived vs addressable)

---

## 3. Build order (approve ke baad)

1. **Hierarchical ADLS layout** — `_blob_path` + metadata.json per file
2. **Permissions already capture hoti** (scanner mein + archival mein) — bas
   metadata.json mein likhna
3. **Archival route** client app mein (B1 pehle) — `/archive/file`, `/archive/dryrun`
4. **Dashboard** — Migration tab mein Archive button + dry-run + confirm
5. **Restore** — hierarchical se wapas (permissions + history)
6. Baad mein: **B2 split** (logic server pe) asli client ke liye

---

## 4. Risks / dhyaan

- **Write permissions chahiye:** abhi app sirf READ perms rakhta (Sites.Read.All).
  Archival ko `Sites.ReadWrite.All` + `Sites.Manage.All` chahiye (HANDOFF §3).
  **Ye client se maangni padegi.**
- **SharePoint app-only CSOM ko certificate chahiye** (secret nahi chalta) kuch
  operations ke liye — HANDOFF §9.
- **Retention/legal hold:** jis file pe hold hai use recycle nahi kar sakte —
  pehle check karna (HANDOFF §14).
- **dry_run hamesha pehle** — bina dry-run ke bulk archive mat karna.
- Original engine single-site, single-file tuned hai. Site-wide pe durable
  orchestrator chahiye (230s gateway limit) — HANDOFF §"larger open question".

---

## 5. Pehla step (chhota, safe)

**Ek file pe end-to-end test** — hierarchical layout mein:
1. Calamba ki ek chhoti file (jaise report.docx, 1 version)
2. Dry-run → kitna bachega dikhao
3. Real archive → ADLS mein `<site>/<path>/<file>/current + metadata.json`
4. Verify → hash match, SharePoint mein stub, original recycle bin mein
5. Restore → wapas, permissions + content intact

Ye prove karega poora flow hierarchical layout mein kaam karta hai, phir bulk.
