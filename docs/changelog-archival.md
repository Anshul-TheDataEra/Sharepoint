# Archival — change log (latest decisions)

Short, dated record of the archival/unarchive behaviour so anyone picking up
the repo knows *why* the code looks the way it does. Newest first.

## 2026-12-03 — clean version numbering + permission-card removed

**Context.** Testing an archive/unarchive cycle on a live SharePoint file made
its version counter climb (e.g. 30 → 61 → … → 185). SharePoint never resets a
live file's version number, so the only way to make the restored file start at
`1.0` is to recycle the existing file and recreate it on unarchive.

**Decision (owner).** Enable **clean-numbering** unarchive: before replaying the
archived versions, recycle any file currently at the target path, then replay so
the new file's history starts at `1.0`.

**Trade-offs (accepted, documented so no one is surprised):**

| What | After a clean-numbering unarchive |
|------|-----------------------------------|
| Version number | starts fresh at **1.0** (the goal) |
| File content + full version history | **preserved** (replayed oldest→newest) |
| Created date | **new** (today) — SharePoint `Created` is read-only via Graph (verified: `PATCH` → `403 "Field 'Created' is read-only"`), so the original date **cannot** be restored |
| Created by | becomes **"SharePoint App"** (the app identity that re-uploads) |
| Unique / direct permissions + sharing links | **lost** — only inherited (folder/group) permissions re-apply automatically; direct user grants are re-invited best-effort from captured metadata |
| ADLS copies | **kept** — prior versions stay in ADLS as a safety copy; nothing is hard-deleted |

**Why the created-date can't be kept.** Microsoft Graph treats the SharePoint
`Created`/`Modified` list fields as read-only; a `PATCH` is rejected with 403.
(Legacy CSOM with `AllowUnsafeUpdates` could override it, but that is not
reliable with an app-only token cross-subscription, and is out of scope here.)

**UI change.** The **"Access / Permissions"** card was removed from the file
detail panel in the Migration-Progress view (`app-client/web/siteexplorer.html`).
After a clean-numbering unarchive the file is recreated, so Graph reports
"SharePoint App" / inherited-only permissions — showing that to the client is
misleading. The panel now shows **Storage**, **Ownership**, and **Archival**
only. The `api/permissions` endpoint still exists; it's just no longer called
from this panel.

**Code touch-points.**
- `app-client/scanner/archive.py` → `unarchive_file()`: recycles the existing
  item at the path and waits (up to ~10s) for the path to free before replaying,
  so the first upload creates a fresh file numbered from 1.0.
- `app-client/web/siteexplorer.html`: Access/Permissions card removed from the
  detail panel.

---

## Earlier (same work stream)

- **Version trimming on archive.** Archiving a file now deletes its *old*
  versions from SharePoint (`_trim_old_versions`, Graph
  `DELETE …/versions/{id}`, 204) instead of only recycling the whole file, so
  version overhead is actually reclaimed. Throttling (429/503) is retried with a
  capped worker pool.
- **Overwrite same ADLS path.** Each archive clears the file's archive dir first
  (`_adls_clear_dir`) so re-archiving overwrites in place rather than piling up.
- **Dashboard reflects archive without a re-scan** (`_reflect_archive` in
  `main.py`): the archived file's overhead is zeroed and the site totals are
  adjusted in `sites.json`/`tree.json` immediately.
- **Client-facing wording.** "recycle bin" wording removed from client-facing
  text; the engine still recycles (safe, reversible) under the hood.
- **`KEEP_VERSIONS` default = 1** (current only).
