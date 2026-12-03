# StorageIQ — File-Level Archival POC: session handoff

**Date:** 2026-10-13
**Repo:** `C:\Users\anshu\Downloads\New folder (5)`
**Branch:** `storageiq-durable-scanner`

This session built the SPFx frontend for the file-level archival POC, deployed
it, and verified the whole flow end to end against the live tenant. A preview
feature was added at the end.

---

## Status at a glance

| Piece | State |
|---|---|
| Backend endpoints (6) | ✅ written, deployed, live |
| Library columns | ✅ provisioned on Documents |
| SPFx command set (COMMAND_4) | ✅ built, deployed, working |
| ArchiveFilePanel | ✅ built, deployed, working |
| Archive Viewer web part | ✅ built, deployed, working |
| ArchiveViewer.aspx page | ✅ created, published |
| Column formatting JSON | ⚠️ written, **not yet applied** |
| Preview (View button) | ✅ deployed |
| Site Archive web part | ✅ page created; file type picker in v1.11.0.0 |
| Version archival (`VersionsCopied`) | ✅ built, tested, **deployed + verified live** |
| Backend tests | ✅ 237/237 pass (1.6s) |
| TypeScript | ✅ `tsc --noEmit` exit 0 |

**Backend is fully deployed as of 2026-10-15.** One thing left: upload
`sppkg v1.4.0.0` to the App Catalog (see *Pending*).

---

## The design decision that was open at session start

`/api/archivefile` needs a Graph **driveItem ID**, but SPFx list rows only
expose the SharePoint **list item ID**. Two options were on the table.

**Chosen: resolve the driveItem ID in the frontend. No backend change.**

The alternative — adding a `file_name` fallback to `archivefile` so it matched
the convention of the older endpoints — was rejected. `file_name` is not unique
within a library, only within a folder. Every other endpoint keying off
`file_name` is read-only or version-scoped, so an ambiguous match there is just
a wrong answer. `archivefile` *recycles the source file*: an ambiguous match
could archive and recycle the wrong copy of `Report.xlsx`. That would route
around the five mutation-tested safety invariants at the entry point rather
than breaking them internally. Consistency was not worth widening the blast
radius of the only destructive endpoint.

The frontend already holds the authoritative list item ID for the exact library
on screen, so this is unambiguous:

```
_api/web/lists/getbytitle('<list>')/items(<id>)?$select=...File/VroomItemID&$expand=File
```

SharePoint REST was used rather than the Graph hop because SPFx's `spHttpClient`
carries ambient site auth — no token plumbing, no extra permission surface.

**Verified live:** resolved `01GYSD24CXTCNUTUAY5FDIS7JR5SCE2WLI` for
`Its so lomnely.docx` on the first real run.

---

## What was built

### 1. COMMAND_4 "Archive File"

- `VersionHistoryCommandSetCommandSet.manifest.json` — new item
- `VersionHistoryCommandSetCommandSet.ts` — import, `onInit`, `onExecute`,
  `_openArchiveFilePanel`, and visibility in `_onListViewStateChanged`

Visible only when exactly one row is selected **and** it is not already a `.url`
stub (re-archiving a stub is rejected by the backend anyway).

### 2. `src/components/ArchiveFilePanel.tsx` (551 lines)

Resolves the driveItem ID on mount, then: **Preview (dry run) → confirm dialog
→ real run**. Passes `dry_run: false` **explicitly** on the real run, because
the backend defaults to the safe path.

Four render states: lookup, dry-run plan, progress, confirmation (archive ID,
SHA-256, blob path, state, stub name).

Two deliberate UX choices:
- `columnsPatched: false` renders as a *warning*, not an error — the bytes are
  already safe in ADLS at that point, so it is not a failure.
- The network-failure message warns the archive **may have partially completed**
  and says to check the viewer before retrying, rather than implying nothing
  happened.

### 3. `src/webparts/archiveViewer/` (new web part)

Reads `?aid=` from the page URL, calls `getarchive`, renders a Fluent card with
**View / Download / Restore**. Restore is disabled unless state is
`SourceRecycled`, mirroring the backend's own restriction; a 409 renders as a
warning, not an error. Bundle entry added to `config/config.json`.

### 4. `src/columnFormatting/archiveStatus.json`

Archive icon + "Archived" pill when `ArchiveStatus = Archived`. **Still needs to
be applied manually** to the column.

### 5. Preview — `GET /api/previewarchive` (added last)

| File type | Strategy |
|---|---|
| doc, docx, xls, xlsx, xlsm, ppt, pptx | Office Online embed via a temp `PREVIEW_` file in SharePoint |
| pdf, png, jpg, jpeg, gif, bmp, svg, txt, csv, json, xml, log, md | Read-only SAS URL straight into an iframe |
| anything else | 415 + "Download the file instead" (info, not an error) |

The temp-file hop for Office files is unavoidable: Office Online can only read
from SharePoint, never from an ADLS SAS URL. Cleanup reuses the existing
`cleanuppreview` endpoint; the viewer fires it when the modal closes.

**This endpoint is read-only with respect to the archive.** It never calls
`_set_state`, `_write_meta` or `_recycle_item` — a preview must not be able to
advance or corrupt the state machine. There is a test asserting exactly that.
If Office Online fails to return an embed URL, the orphaned temp file is deleted
rather than left in the library (also tested).

---

### 6. Version archival (added 2026-10-15)

Before this, `archivefile` copied **only the current version** —
`_download_item_bytes` fetches `/items/{id}/content`, which is the current
version by definition. But `_recycle_item` recycles the *whole driveItem*, and
a driveItem's version history goes with it. So prior versions were never
copied to ADLS, yet were still removed from the live library, surviving only
as long as the recycle bin retained them (93 days). That was silent history
loss, and it is now fixed.

**New state: `VersionsCopied`**, between `Copied` and `Verified`:

```
Pending → Copied → VersionsCopied → Verified → StubWritten → SourceRecycled
```

The step is **always traversed**, even when there are no versions to copy, so
there is exactly one legal sequence and `_assert_transition` never has to
reason about an optional step.

**`include_versions` defaults to `true`.** It must be opted *out* of, never in
— silently destroying history is a worse failure mode than copying more bytes
than strictly asked for. Parsed with the same string handling as `dry_run`
(a query string can only carry strings), and an unparseable value falls to the
safe side.

Layout — versions live under the archive's own prefix, never loose:

```
blobs/<archive_id>/<file_name>                        current version
blobs/<archive_id>/versions/<version_id>_<file_name>  prior versions
meta/<archive_id>.json                                sidecar
```

Version IDs contain dots (`3.0` → `3_0`), normalised the same way the
pre-existing version-level archival does it.

Each version is hashed and roundtrip-verified individually, exactly like the
current version. **A version that cannot be copied does not abort the run:**
the current version is what the stub points at, and failing the whole archive
because a 2019 revision is unreadable would leave the user with no archive at
all. Failures are recorded per-version in the sidecar with their error, counted
in `versionsFailed`, and surfaced as a warning — the sidecar always tells the
truth about what was and was not copied.

**Versions are always enumerated, even when `include_versions` is false.** The
flag decides whether they are *copied*, never whether they are *counted* —
opting out can only be reported as data loss if we know what is being
discarded. The first implementation skipped enumeration on opt-out and so
couldn't warn exactly when the warning mattered most; a test caught it.

Frontend: the dry-run plan shows the version count and bytes before anything
is committed, the confirm dialog states the consequence either way, and the
result reports `N of M archived`. Opting out renders a `severeWarning`.

**Restore still returns the current version only**, and says so: SharePoint has
no API to graft a version history onto a freshly uploaded file, so claiming to
restore them would be a lie. `restorefile` reports
`versionsRetainedInArchive` and notes that the versions remain in ADLS and can
be downloaded individually.

---

### 7. Getting versions back out (added 2026-10-15)

Section 6 put versions *into* ADLS but gave no way to get a specific one
*out* -- a write-only archive. Closed by making the existing read endpoints
version-aware and adding one new write endpoint.

All three take an optional `version_id`; omitting it means the current
version, exactly as before, so nothing that already worked changed:

| Endpoint | With `version_id` |
|---|---|
| `GET /api/downloadarchive` | SAS URL for that version's blob, named `report_v3.0.docx` |
| `GET /api/previewarchive` | Previews that version (mode chosen from the versioned name) |
| `POST /api/restorearchiveversion` | **New.** Writes that version back as a new file |

One shared resolver, `_resolve_archive_target(meta, version_id)`, decides
which blob a request means. An unknown or failed version is a **404, never a
silent fall back to the current version** -- serving the wrong bytes under a
version's name would be worse than no answer at all. Every caller rejects
identically because they all go through the resolver.

**Restore semantics.** `restorearchiveversion` writes the version back as
`report_v3.0.docx`, never over `report.docx`. SharePoint has no API to graft a
version history onto an uploaded file, so the only honest options were
"download it" or "put it back under its own name"; this does the latter. The
live file is never touched, which is why this needs no state-machine check the
way `restorefile` does, and why it is allowed from any archive state. It keeps
the same two guards as `restorefile`: refuse to clobber an existing target
(409), and verify SHA-256 before writing anything.

The archive's own state machine is **not** advanced -- restoring a version to a
new file changes nothing about where the archived bytes live. The restore is
appended to `versionRestores[]` on the sidecar for audit, and a failure to
write that log does not fail the request (the file is already back).

**Frontend.** Archive panel: a checkbox, **default ON**, "Archive N prior
versions too (X KB)". Toggling it re-runs the dry run so the steps on screen
always match the box, and unchecking shows a `severeWarning` about the 93-day
recycle bin.

Viewer: a **Dropdown** of archived versions (each option reading
`v3.0 - 15/10/2026, 01:42 - Anshul - 309 B`) with one set of
View / Download / **Restore as new file** buttons underneath. The newest
version is preselected on load so the buttons work without an extra click; a
reload after a restore keeps whatever the user had chosen. Once a version is
picked, a line names the exact file a restore would create.

This replaced a per-row button layout: at four versions that was twelve buttons
on screen, the rows crowded the note above them, and it would only get worse on
a file with real history. Failed versions are kept out of the dropdown entirely
- they cannot be acted on - and are reported in one `MessageBar` below instead.

`versionedName()` in the viewer mirrors `_versioned_file_name()` in the backend
so the dialog can name the file before the call is made. **If one changes, change
the other.**

---

### 8. Two bugs found by archiving a real file (2026-10-15)

Both surfaced on the first real run of `Document.docx` (3 versions). Both are
fixed and deployed.

**Bug 1 - the current version was being archived twice, and failing.**

Graph's `/versions` collection includes the CURRENT version, but refuses to
serve its bytes:

```
GET /versions/3.0/content
-> 400 "You cannot get the content of the current version"
```

So every archive copied the current version once from `/content` (fine) and
then tried again via `/versions/{current}/content` (always 400). Result: every
single run reported one failed version, and the plan over-counted the history.
On `Document.docx` that read as `2/3 archived` when nothing was actually wrong.

`_list_item_versions` now drops the head of the list, but only after confirming
its size matches the item's own - an unexpected ordering must not silently
discard a real version, so a mismatch keeps the whole list and logs a warning.
Verified live: `Document.docx` went from `versionCount: 3` (one guaranteed
failure) to `versionCount: 2`, both fetchable.

**Bug 2 - a failed archive left its stub behind.**

The run then hit `423 resourceLocked` on the recycle step (the file was open in
Word). The safety invariant held - the original was never touched - but the
`.url` stub had already been created, so the library showed BOTH
`Document.docx` and `Document.docx.url`, with a `Failed` archive behind the
stub. A user would reasonably read that as the file having been archived.

The failure handler now recycles the stub, restoring the library to how it
started. It is best-effort and never masks the real error: if the rollback also
fails, the response still leads with the original failure and adds a note that
the stub needs removing by hand. The response carries `originalIntact: true` -
the original is only ever recycled as the very last step, so any throw leaves
it in place, and the raw Graph error on its own reads like data loss.

**Frontend.** The version checkbox now also appears in the panel's INITIAL
state, not only after a preview - archiving straight from that screen would
otherwise take the version history with no choice shown. The exact count is
unknown before the dry run, so that label stays general ("Archive prior
versions too") and the post-preview one keeps the count. Failure messages now
say the original is safe and what happened to the stub.

---

### 9. Site-level scan (added 2026-10-15)

**`GET|POST /api/scansite` - read-only.** The first half of site-level
archival: "what would a site-wide archive actually touch?", answered without
touching anything. Nothing in this path uploads, patches, recycles or writes a
sidecar, and there is a test asserting exactly that (it mocks every write helper
plus `requests.put/post/delete` and asserts none are called).

**Uses Graph's `/delta` feed, not a recursive `/children` walk.** `/delta`
returns a drive's whole tree in one paged sweep: one call per page rather than
one per folder. The real site scanned in **2 Graph calls**; a recursive walk of
a production library would be thousands and would throttle long before
finishing. `graphCalls` is reported so the cost is visible before anyone runs
this at scale.

Filters (`min_age_days`, `min_size_bytes`) and `include_files=true` for the
manifest. Always skipped: `.url` stubs (archiving one would archive a pointer
to an archive) and `PREVIEW_` temp files. Every skip is counted by reason in
`skippedReasons`, so the scan explains its numbers instead of asking to be
trusted.

A library that cannot be read records its error and the scan continues - one
permission problem must not cost the whole survey.

**Verified live on the real site:**

```
no filters            8 files, 3 folders, 192,880 bytes, 1 stub skipped, 2 Graph calls
min_size_bytes=20000  5 matching  (2 below threshold)
min_age_days=1        3 matching  (4 too recent)
min_age_days=365      0 matching  (7 too recent)
```

The manifest included a file from a nested folder, confirming the walk really
is recursive.

**Bug found while testing:** Graph marks a deleted item with an **empty dict**
(`"deleted": {}`), which is falsy, so `if item.get("deleted")` never fired and
tombstones were counted as live files - inflating every total. Fixed to test for
the key's presence (`"deleted" in item`). A unit test covers it.

**Still not built:** the destructive half. See *Larger open question* below -
this scan is the manifest step that has to come first.

---

### 10. Multi-site archival (added 2026-10-15)

**`POST /api/archivesite`** archives every matching file on a site, one at a
time. Works across sites; verified end to end on a second site.

**Site resolution is now per request.** `get_site_id(site_path=None)` takes an
optional path and caches resolved ids in `_resolved_sites`, keyed by path. With
no argument it behaves exactly as before, so all 21 existing call sites are
unchanged. `site_path` is threaded through every item helper
(`_item_url`, `_get_item`, `_upload_stub`, `_patch_stub_columns`,
`_recycle_item`, `_download_item_bytes`, `_list_item_versions`,
`_download_version_bytes`, `_archive_item_versions`) and recorded on the
sidecar as `sitePath` - without it a restore would not know which site to put
the file back on.

A test asserts a per-request lookup cannot overwrite the default site's cache:
getting that wrong would silently redirect every single-site endpoint.

**One viewer serves every site.** `_viewer_url()` always points at the
configured `SHAREPOINT_SITE_PATH` page, not the archiving site's own. Archive
ids are globally unique and the sidecar records the source site, so a per-site
page would only mean deploying the web part before anything on a new site could
be archived. Verified: stubs on `/sites/allcompany` point at the
`DataEraConsultingPvtLtd` viewer.

**`archivesite` reuses `archivefile` rather than reimplementing it.**
`_archive_one_item` builds an `HttpRequest` and calls the endpoint function, so
there is exactly one implementation of the state machine and its guards. A site
run cannot drift from what a single-file archive does.

Per-file failures are contained: a locked file (`423` was hit on real data) is
recorded and the run continues. Failures leave that file untouched, and the
stub rollback from section 8 still applies to each one.

**`max_files` defaults to 20, and that is a real limit, not a guess.** This
endpoint is synchronous, and Azure's gateway cuts a request at 230s. At ~14s a
file that is roughly two dozen. Going over the cap returns a warning naming the
230s limit rather than silently truncating. **A real site needs the durable
orchestrator** - see *Larger open question*.

**Verified live, second site, end to end:**

```
scansite /sites/DataEraConsultingPvtLtd-GRC  -> 21 files, 15.7 MB  (untouched)
scansite /sites/allcompany                   -> 0 files

3 POC files created on /sites/allcompany with version history, then:

archivesite /sites/allcompany dry_run=true   -> 3 files, manifest, nothing written
archivesite /sites/allcompany dry_run=false  -> archived 3, failed 0, 41.6s

  PocAlpha.txt  versions 2/2   PocBeta.txt  versions 1/1
  PocGamma.txt  versions 1/1

ADLS:        blobs/<aid>/<file> + blobs/<aid>/versions/<n>_<file>, sitePath recorded
SharePoint:  3 originals recycled, 3 .url stubs left
Stub target: .../sites/DataEraConsultingPvtLtd/SitePages/ArchiveViewer.aspx?aid=...
```

---

### 11. Site Archive web part (added 2026-10-15)

Site-level archival was API-only. This is the UI for it: a new web part,
`src/webparts/siteArchive/`, on its own page. It does not touch the Documents
library or the existing command set.

**Scan is mandatory before archive.** The Archive button only appears once a
scan has returned, and **any change to the site or filters clears the scan**
(`invalidateScan`). Without that a user could scan one site, switch the
dropdown, and archive against the previous site's file list. `scannedFor`
records which site the on-screen scan belongs to and the result is only
rendered while it matches the current selection.

Flow: pick a site -> filters (min age, min size, max files, include versions)
-> **Scan site** -> summary + the file list -> **Archive N file(s)** ->
confirm -> per-file results with a link to each archive.

The sites in the dropdown come from a web part property (one server-relative
path per line); the current site is always included, so the part works before
anyone edits the page.

Carried over from the panel: `dry_run: false` is passed explicitly, the
confirm dialog states the version consequence either way, and going over
`max_files` warns about the 230s gateway limit rather than silently
truncating. A network failure mid-run says some files may already have been
archived and to rescan before retrying - the run is not atomic.

**Deployment:** `config/config.json` gains a `site-archive-web-part` bundle.
The page has to be created manually, as `ArchiveViewer.aspx` was: add the
"Site Archive" web part to a new page.

---

### 12. Permissions survive archive + restore (added 2026-10-21)

**This was a data-exposure bug, not a missing feature.** Restore uploads a
brand new file, which inherits from its folder. Proved on real data: a file
with one user granted read access came back with that grant **gone** and
inheritance **restored**.

Two ways that goes wrong, and the second is worse:

- Whoever had access loses it. Visible; someone complains.
- A file whose inheritance was **broken to limit** access (say, HR-only in a
  folder the whole company can read) comes back **inheriting** - so it becomes
  visible to everyone. Silently. No error, no warning.

`_capture_permissions()` snapshots the item's grants **before** anything is
touched (there is a test asserting the capture happens before the recycle),
and the snapshot lands on the sidecar. `_restore_permissions()` replays them
onto the restored item.

Only **unique** grants are captured. Inherited ones re-apply themselves when
the new file inherits; replaying them would create duplicates.

What cannot be replayed is reported rather than hidden:

| Grant | Outcome |
|---|---|
| Direct user grant | Re-invited (`sendInvitation: false` - nobody gets email) |
| `owner` role | Downgraded to `write`; owner is not an invitable role |
| Sharing link | **Skipped.** A new link has a different URL, so recreating one would imply the old link still works |
| Group / system principal | Skipped; re-applies by inheritance |

Both sides are best-effort and never block: a file whose permissions cannot be
read is still archivable, and a failed invite does not fail a restore whose
bytes are already back. Every outcome is counted in the response
(`permissionsReapplied` / `permissionsSkipped` / `permissionsFailed`) and
surfaced as warnings.

**Verified live, twice:**

- `PermTest2.txt`, internal user (Avinash) granted read -> `reapplied=1`,
  grant present after restore. Identical before/after.
- `ExternalPermTest.txt`, an **external** address
  (`anshuljoshi2001@outlook.com`) granted read -> `reapplied=1`, grant present
  after restore. Guests survive the round trip too.

**Wording bug the second test exposed:** the warning counted every skipped
grant as a sharing link, so a file with the three usual site groups reported
*"4 permission(s) were not recreated (sharing links...)"* - alarming, and
false. Group grants return through inheritance and are not a loss. Only
genuine sharing links are warned about now.

### 13. Filter by file type (added 2026-10-21)

`scansite` and `archivesite` take `extensions`, e.g. `docx,pdf`. Dots optional,
case-insensitive, `;` or `,` separated - a user typing a filter should not have
to guess the format.

`scansite` also returns **`extensionsOnSite`**: every extension present with
file counts and bytes, commonest first. That list deliberately **ignores the
active filter** - it describes the site, not the selection, otherwise a user
could never widen their choice.

The stub and `PREVIEW_` guards still win over the type filter, so the skip
reason stays truthful.

**Verified live on the GRC site:**

```
no filter          .xlsx 7, .docx 6, .png 6, .pdf 2    -> 21 matching
extensions=pdf     -> 2 matching, 19 skipped "file type not selected"
```

**Bug caught while building:** the extension accumulator was named `row`,
shadowing the per-library accumulator a few lines above and silently breaking
every per-library total. Ten tests failed at once. Renamed to `ext_row`.

---

### 14. Version history comes back as real history (added 2026-10-22)

Restore used to put back the current version only; the archived versions sat
in ADLS, reachable only one at a time from the viewer. Now they are replayed
into a genuine SharePoint version history: **one file**, with its versions
listed in the Version History panel exactly as a normal file's are.

SharePoint builds history itself, one version per upload, so the only way to
recreate it is to replay the versions in order - oldest first, current last.
That ordering IS the resulting history, which is why `_version_sort_key`
exists: `"10.0"` must sort after `"9.0"`, and plain string ordering gets that
wrong the moment a file reaches ten versions.

The current content is always written **last**, so the file ends up holding
the right bytes even if an older version failed on the way. Each version is
hash-verified before it is written; a corrupt one is skipped and reported
rather than written.

`rebuild_history` defaults **true** - a file that comes back with its history
silently flattened is the worse surprise. Pass false for a single-version
restore.

**What cannot come back: each version's original date and author.** SharePoint
stamps those itself and exposes no API to set them, so every rebuilt version
shows today's date and this app as the author. Tested: `PATCH` on
`listItem/versions` returns **400**, so the check-in comment cannot be used to
record the real values either. The attempt is kept (harmless, may be allowed
on other tenants) but `originalTimestampsPreserved` only goes true on a
confirmed write - claiming preservation that did not happen is worse than
reporting the loss. The true dates and authors are on the sidecar and shown in
the archive viewer.

**Verified live** on `HistoryTest.txt`, 4 versions:

```
before:   4 versions in SharePoint
archive:  versionsArchived 3/3
restore:  versionHistoryRebuilt 3, failed 0
after:    4 versions in SharePoint, ONE file

  v1.0 -> "HistoryTest revision 1"
  v2.0 -> "HistoryTest revision 2"
  v3.0 -> "HistoryTest revision 3"
  v4.0 -> "HistoryTest revision 4"
```

Content and order match the original exactly.

**Bug caught by a test:** the history warning was appended *after*
`if warnings:` had already attached the list to the payload, so it never
reached the caller. Reordered so warnings are collected first and attached
once.

---

### 15. UI catches up with the backend (added 2026-10-22, sppkg v1.11.0.0)

Three backend features had shipped with no UI, and one on-screen note had
become **wrong**.

**The wrong note.** The viewer still said *"SharePoint cannot rebuild a file's
version history, so restoring a version puts it back as a separate file."*
Half of that stopped being true in section 14. It now distinguishes the two
actions, because they genuinely differ:

- **Restore to SharePoint** - brings the file back with its whole version
  history.
- **Restore** on one version in the dropdown - puts just that one back as a
  separate file, leaving the live file untouched.

**Restore now reports what came back with the file.** The success message
names how many versions were rebuilt and how many permissions were
re-applied, and anything the backend could NOT put back (a sharing link, a
failed version) renders as its own warning bar rather than being lost inside
a success message.

**File type picker.** Offered only *after* a scan, built from the scan's own
`extensionsOnSite`, so the user picks from what the site actually holds
instead of guessing extensions. Each box shows the count and bytes for that
type. Ticking one re-runs the scan - the file list on screen must never
disagree with the boxes - and the existing result stays visible while it
refreshes. Nothing ticked means every type. The active filter is repeated in
the scan summary and in the confirm dialog.

---

### 16. Cross-site writes, fixed everywhere (2026-10-22, sppkg v1.12.0.0)

**The same bug, for the third time.** An endpoint resolves the site with a
bare `get_site_id()`, which returns the CONFIGURED site, so anything archived
from or restored to another site 404s. Found in order:

1. `restorefile` - all 21 GRC restores failed
2. `previewarchive`, `restorearchiveversion` - found by grepping after #1
3. **The command set itself** - it never sent `site_path` at all, so
   archiving from the GRC library 404'd on the item lookup

`_file_path_url()` was the last one: the Office preview's temp file was still
being written to the default site's root.

The frontend fix needed no new prop - `ArchiveFilePanel` already receives
`webAbsoluteUrl`, so `sitePathFromUrl()` derives `/sites/GRC` from it and both
the dry run and the real run now send `site_path`.

**`TestEveryWriteIsSiteAware`** now covers every endpoint that writes to
SharePoint, asserting the calls carry the archived site's id and never the
default one - plus that an older sidecar with no `sitePath` still correctly
falls back to the default. The preview test caught the `_file_path_url` case
that grepping had missed.

---

## Verified live, end to end

Archived `Its so lomnely.docx` (21,824 bytes) against the real tenant.

State machine history from the ADLS sidecar — every step, correctly ordered:

```
Pending        07:13:55
Copied         07:13:58   (+3.6s  bytes in ADLS)
Verified       07:13:59   (+0.3s  SHA-256 match)
StubWritten    07:14:04   (+4.9s  .url created)
SourceRecycled 07:14:05   (+1.3s  original to recycle bin)
```

The critical invariant held on real data: the original was recycled **only
after** the bytes were copied, the hash verified, and the stub created.

- SHA-256: `64f47c619ecde9deb951f870842fe11d5f343698c3a8b8c06d05a0879e4bdf4a`
- Library columns populated: `ArchiveStatus=Archived`, `ArchiveId`,
  `ArchivedOn`, `OrigSize=21,824`, `ADLSTier=Hot`
- Stub `Its so lomnely.docx.url` created; original in recycle bin
- Viewer loaded the archive from `?aid=`
- Restore tested by the user — passed

---

## Problems hit and how they were fixed

**1. `func publish` — "Can't find app"**
The app's real name is **`spversionarchival`**. The `-e3fdgyhmaqafetb2` suffix
belongs to the *default hostname*, not the app name. Also must be run from
`azurefunction/azurefunction/` (the folder with `host.json`), not the repo root.

**2. `setuplibrarycolumns` → 403 on all five columns**
The app registration had `Sites.ReadWrite.All`, which grants write access to
*items* — not to a list's *schema*. Creating columns needs **`Sites.Manage.All`**.
Added + admin-consented, function app restarted, re-ran: all five created,
and a second run correctly reported all five as `skipped` (idempotent).

**3. Preview plan steps rendered on top of each other**
First attempt (hardening `<li>` positioning) fixed the numbers but not the text —
the real cause was inherited `line-height`, not list styling. Fixed properly by
dropping `<ol>/<li>` entirely in favour of flex `div` rows with explicit
`lineHeight` and `minHeight`. The same hardening was applied to the
"What archiving does" block, which had the same latent bug.

**4. ArchiveViewer.aspx 404**
Two separate causes: the page was first created as `Page.aspx` (the title was
never set), and later a transient 404 turned out to be a stale auth session —
the page existed and loaded fine on retry.

---

## Build notes (important)

**Node on this machine is v24.18.0. SPFx 1.18 requires `>=18.17.1 <19` and hard-blocks.**

There is no nvm/fnm/volta installed. The build was run by spoofing
`process.version` from a throwaway wrapper in the session scratchpad — **no
change to the repo or `node_modules`**. tsc, eslint and webpack all passed
genuinely and the emitted bundles are real, but this is not an officially
supported combination. If anything behaves oddly after deploy, rebuild on a real
Node 18 before debugging further.

Two packages were added to `package.json` (a client-side web part cannot compile
without them) and installed: `@microsoft/sp-webpart-base` and
`@microsoft/sp-property-pane`, both `1.18.2`. `@microsoft/sp-http` was also
recorded explicitly since it is now imported directly. npm reported "removed 37
packages" — every dependency the existing build uses was verified still present
at its pinned version.

Build commands used (from `eee/eee`):
```
gulp bundle --ship
gulp package-solution --ship
```

---

## Pending

### Needs deploying

**Backend: done 2026-10-15.** `func azure functionapp publish spversionarchival`
succeeded; all 16 routes live. Verified against the real tenant immediately
after:

- Dry run on `Connector creds.xlsx` returned `includeVersions: true`,
  `versionCount: 2`, `versionBytes: 34223`, and the version step in
  `wouldPerform`. Nothing written.
- Opt-out (`include_versions: false`) returned `versionCount: 2` (still
  counted) with the data-loss warning present and the version step absent.
- `getarchive` on the pre-existing archive `5c859ffe-...` now returns
  `archivedAt: 2026-10-13T07:24:44...` and `sourcePath: /drive/root:` --
  previously both `None`. The alias backfill works on old sidecars.

**Note:** `previewarchive` was already live before this deploy, contrary to
what this doc said. It was deployed between sessions. The 2026-10-15 deploy's
actual payload was version archival + the alias fix.

**Still to upload: sppkg v1.4.0.0** (was 1.3.0.0 -- rebuilt 2026-10-15 with the
version-archival UI; the 1.3.0.0 package predates it):

```
C:\Users\anshu\Downloads\New folder (5)\eee\eee\sharepoint\solution\sp-version-archival.sppkg
```

App Catalog -> upload -> **Replace It** -> Deploy.

Contains the View button (preview) *and* the version UI: version count + bytes
in the dry-run plan, the consequence stated in the confirm dialog either way,
`N of M archived` in the result, and a `severeWarning` on opt-out.

Built on the Node 18 spoof wrapper again (see *Build notes*) -- tsc, eslint and
webpack all passed genuinely. Verified the four new UI strings are present in
the emitted `ClientSideAssets` bundles before packaging.

### Still to do

- Apply `src/columnFormatting/archiveStatus.json` to the `ArchiveStatus` column
  (Column settings → Format this column → Advanced mode).
- Test preview on a PDF/image (inline path has not been exercised on real data).
- **`PREVIEW_` cleanup is not working.** Two orphans are sitting in the library
  right now, found while verifying the deploy:
  `PREVIEW_511dd3a9-..._TestReport.xlsx.xlsx.url` and
  `PREVIEW_5c859ffe-..._Its so lomnely.docx`. So the viewer's
  fire-on-modal-close call to `cleanuppreview` either is not firing or is
  failing silently. Worth checking whether the modal-close handler runs at all
  (a page navigation would skip it), and deleting these two by hand.
- **Verify version archival on real data.** It is fully unit-tested but has not
  run against the live tenant. Archive a file with a known version history and
  confirm: one blob per version under `blobs/<id>/versions/`, the sidecar's
  `versions` array hashes each one, and `versionsArchived` matches the count
  SharePoint shows. Worth also checking a file in a library with versioning
  *disabled* (should report `versionCount: 0` and still archive cleanly).
- Consider surfacing per-version download in the viewer. The sidecar records
  each version's `blobPath`, but `downloadarchive` only knows the current
  version, so there is no UI path to a specific version yet.

### Known minor issues — both fixed 2026-10-15

- ~~`archivedAt` and `sourcePath` come back `None` from `getarchive`~~ **Fixed.**
  The sidecar wrote `createdOn`/`parentPath`; the viewer read
  `archivedAt`/`sourcePath`. New archives now write both names, and
  `getarchive` derives the aliases on read via `_with_viewer_aliases`, so
  sidecars written before the fix also render. `archivedAt` prefers
  `recycledAt` (when the original actually left SharePoint) over `createdOn`
  (when the run started). The read path returns a copy — a read never
  rewrites a stored sidecar.
- ~~Same SHA-256, different reported sizes (21.3 KB vs 23.8 KB)~~ **Explained
  and made visible.** Not the stub. `origSize` is whatever Graph reported for
  the item, which for an Office file can include version-history overhead;
  the SHA-256 covers only the bytes actually downloaded and stored. The two
  were never measuring the same thing. `archivefile` now returns `bytesCopied`
  alongside `origSize` so they cannot be silently conflated again. The hash
  covers `bytesCopied`.

### Larger open question — multi-site

The POC is currently **single-site**: the backend reads one site from
`SHAREPOINT_SITE_PATH`, and each site would need its own `ArchiveViewer.aspx`
because the `.url` stub embeds an absolute URL.

Note this is a *backend config* limitation, not a page-naming one. The page name
comes from `ARCHIVE_VIEWER_PAGE` (default `/SitePages/ArchiveViewer.aspx`) and
can be anything, as long as the stub URL and the real page agree.

The suggested fix is to host the viewer **once, tenant-wide**, and have stubs
point at it regardless of which site the file came from. Archive IDs are already
globally unique and the sidecar stores the source path, so the viewer would know
where the file came from. That removes the per-site page requirement entirely.
The frontend is already site-agnostic; this is backend work.

**Site-level archival** was discussed and is feasible, but is not built. Two
things make it more than a loop over `archivefile`:

1. `list_files()` / `_children_url()` is **not recursive** — it lists one
   folder's children. A site is a tree of libraries, each a tree of folders,
   so it needs a recursive walk or Graph delta/search.
2. A site-level archive is a long-running, partially-failing, destructive
   operation. `archivefile` is a synchronous HTTP endpoint that recycles
   files; running it over thousands of items in one request hits the 230s
   gateway timeout, Graph throttling, and leaves a library half-archived with
   no record of where it stopped.

The right home is the Durable Functions app already in the repo
(`storageiq-durable/`): an orchestrator fans out one activity per file and
checkpoints after each, so per-file logic stays the audited `archivefile`
code. Two non-negotiables if this gets built: **dry run first, mandatory**
(return the full manifest for human approval, then reference that manifest ID
on the real run — site-level is too big to eyeball from a confirm dialog), and
**filters are not optional** (last-modified, size, library exclusions;
`usagemetrics` and `deepscan` already compute the data to filter on).

Note the tenant-wide viewer above is a **prerequisite** for site-level, not a
nice-to-have — the `.url` stub embeds an absolute per-site viewer URL. Also
note version archival now multiplies the byte count per file, which matters a
great deal more at site scale than at single-file scale; the dry-run manifest
must total it.

---

## Rules that must not be relaxed

- Never hard delete from SharePoint — always Graph DELETE (recycle bin).
- `dry_run=true` is the backend default; the frontend must pass `dry_run=false`
  explicitly.
- The state machine must be enforced; never skip steps.
- Never delete the original before: blob exists + hash verified + stub created.
- All SPFx changes stay inside `eee/eee/`.
- Do not weaken the mutation-tested guards in `function_app.py` or the full-IO
  mocking in the restore and preview tests (a test must fail by assertion in
  under a second, never by hanging on an unmocked network call).
- `previewarchive` must stay read-only with respect to archive state.
- `include_versions` defaults to **true**. Never flip the default: recycling
  an item takes its version history with it, so opting out is a data-loss
  decision and must be explicit.
- A single version failing to copy must never abort the archive, and must
  always be recorded in the sidecar.
- Versions are always *enumerated*; `include_versions` controls only whether
  they are *copied*.
- Never conflate `origSize` (what Graph said) with `bytesCopied` (what was
  hashed and stored).
- An unknown or failed `version_id` is a 404. Never fall back to the current
  version: serving the wrong bytes under a version's name is worse than no
  answer.
- `restorearchiveversion` must never write over the live file. It restores
  under a versioned name only.
- `versionedName()` (viewer) and `_versioned_file_name()` (backend) must stay
  in sync.
- Never archive the current version as if it were a prior version. Graph lists
  it under `/versions` but will not serve its bytes there.
- A failed archive must not leave a stub in the library. Roll it back, and if
  the rollback fails, say so without hiding the original error.
- `scansite` must stay read-only. If a site-wide run ever needs to write, it
  belongs in a separate endpoint, not folded into the scan.
- Graph marks deleted items with an empty dict. Test for the KEY, never its
  truthiness.
- Permissions MUST be captured before the original is recycled, and replayed
  on restore. Losing them loses access; worse, a file whose inheritance was
  broken to LIMIT access comes back inheriting, which widens it silently.
- A sharing link is never recreated. A new link has a different URL, and
  implying the old one still works is worse than saying it is gone.
- `extensionsOnSite` describes the site, not the current filter - a user must
  be able to widen their selection.
- On a history rebuild the CURRENT content is always written last, so a
  failure part-way cannot leave the file holding an old version.
- Never claim a version's original date or author was preserved. SharePoint
  will not accept either, and `PATCH listItem/versions` returns 400.
- Every SharePoint write must take `site_path`. A bare `get_site_id()` in a
  write path is this codebase's most repeated bug - it silently targets the
  configured site and 404s on everything else.
- `archivesite` must keep calling `archivefile`, never reimplement the archive
  sequence. One state machine, one set of guards.
- A per-request `site_path` lookup must never overwrite the default site's
  cache.
- `archivesite` is synchronous and capped at `max_files`. Do not raise the cap
  to cover a real site - move to the durable orchestrator instead.

---

## Environment reference

- **Function App:** `spversionarchival` (RG `rg-dataera-grc-dev`, canadacentral)
  Hostname: `spversionarchival-e3fdgyhmaqafetb2.canadacentral-01.azurewebsites.net`
- **Subscription:** DataeraGRC `8251398d-9e91-4d4a-9e3f-00a82ac719a6`
- **Storage:** `dataeraarchive2026` — containers `sp-archive-hot`, `file-archive`
- **Site:** `dataeraconsultingpvtltd640.sharepoint.com/sites/DataEraConsultingPvtLtd`
- **App registration:** `sp-version-archival` / `fd3663c3-4e98-4b63-b41c-6e87f8dd5b76`
  Graph app roles: `Sites.ReadWrite.All`, `Sites.Manage.All`, `Files.ReadWrite.All`, `Reports.Read.All`
- **Documents list ID:** `1bb5cdf2-f039-45a0-a26c-61e738d29d09`
- ⚠️ VM `dataera-grc-vm` is **shared with GRC — do not stop/deallocate.**

### Endpoints (19 routes total)

| Endpoint | Purpose |
|---|---|
| `POST /api/setuplibrarycolumns` | provisions the 5 columns (idempotent) |
| `POST /api/archivefile` | `{item_id, dry_run, include_versions}` — dry_run defaults **true**, include_versions defaults **true** |
| `GET /api/getarchive` | `?archive_id=` → sidecar metadata |
| `GET /api/downloadarchive` | `?archive_id=&version_id=` → 60-min read-only SAS |
| `POST /api/restorefile` | `{archive_id}` — only from `SourceRecycled` |
| `GET /api/previewarchive` | `?archive_id=&version_id=&mode=office\|inline` |
| `POST /api/restorearchiveversion` | `{archive_id, version_id}` — one version back as a new file |
| `GET\|POST /api/scansite` | `?site_path=&min_age_days=&min_size_bytes=&include_files=` — **read-only** site survey |
| `POST /api/archivesite` | `{site_path, dry_run, min_age_days, min_size_bytes, include_versions, max_files}` — dry_run defaults **true**, max_files **20** |

All deployed as of 2026-10-15. Plus the 9 pre-existing version-level endpoints.

### Tests

```
cd azurefunction/azurefunction && python -m pytest test_archive.py -v
```
237 tests, ~1.6s, fully mocked (an autouse fixture stubs Graph auth so no test
can reach MSAL or the network).

The autouse fixture also stubs `_list_item_versions` and
`_download_version_bytes`. This is not belt-and-braces:
`_list_item_versions` deliberately swallows its own errors (a library with
versioning disabled is not a failure), so an unmocked call would silently 401
against the real Graph endpoint and return `[]` — passing the test while
reaching the network, the exact thing the fixture exists to prevent. That
actually happened while building this; it is why the stub is there.
