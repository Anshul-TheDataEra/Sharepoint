"""Unit tests for the file-level archival POC endpoints.

Everything is mocked — no Azure, SharePoint or network access is
needed. Run from this directory:

    python -m pytest test_archive.py -v
"""

import contextlib
import datetime
import importlib
import json
import os
import sys
from unittest import mock

import pytest

# Env must be populated before import: function_app reads these at
# module level.
os.environ.setdefault("TENANT_ID", "test-tenant")
os.environ.setdefault("CLIENT_ID", "test-client")
os.environ.setdefault("CLIENT_SECRET", "test-secret")
os.environ.setdefault("SHAREPOINT_HOSTNAME", "contoso.sharepoint.com")
os.environ.setdefault("SHAREPOINT_SITE_PATH", "/sites/TestSite")
os.environ.setdefault("SHAREPOINT_SITE_ID", "test-site-id")
os.environ.setdefault(
    "STORAGE_CONN_STRING",
    "DefaultEndpointsProtocol=https;AccountName=testacct;"
    "AccountKey=dGVzdGtleQ==;EndpointSuffix=core.windows.net",
)

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import azure.functions as func  # noqa: E402

fa = importlib.import_module("function_app")

# Captured before any fixture patches it, for the tests that exercise
# the real implementation.
_REAL_LIST_ITEM_VERSIONS = fa._list_item_versions
_REAL_GET_SITE_ID = fa.get_site_id


# ---------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------
def make_request(method="POST", body=None, params=None):
    """Build an HttpRequest the way the Functions host would."""
    return func.HttpRequest(
        method=method,
        url="http://localhost/api/test",
        headers={},
        params=params or {},
        route_params={},
        body=json.dumps(body).encode("utf-8") if body is not None else b"",
    )


def parse(response):
    return json.loads(response.get_body().decode("utf-8"))


# ---------------------------------------------------------------
# Global auth stub: no test may reach MSAL or the network.
# ---------------------------------------------------------------
@pytest.fixture(autouse=True)
def _stub_graph_auth():
    """No test may reach MSAL or the network.

    _list_item_versions and _download_version_bytes are stubbed here
    too. _list_item_versions deliberately swallows its own errors
    (a library with versioning off is not a failure), which means an
    unmocked call would silently 401 and return [] instead of failing
    the test — the exact thing this fixture exists to prevent. Tests
    that care about versions override these locally.
    """
    with mock.patch.object(fa, "get_graph_token", return_value="fake-token"),          mock.patch.object(
             fa, "get_headers", return_value={"Authorization": "Bearer fake"}
         ),          mock.patch.object(fa, "get_site_id", return_value="test-site-id"),          mock.patch.object(fa, "_list_item_versions", return_value=[]),          mock.patch.object(
             fa, "_download_version_bytes", return_value=b"version-bytes"
         ),          mock.patch.object(
             fa,
             "_capture_permissions",
             return_value={"captured": True, "hadUniquePermissions": False, "grants": []},
         ),          mock.patch.object(
             fa,
             "_restore_permissions",
             return_value={"applied": 0, "skipped": [], "failed": []},
         ):
        yield


SAMPLE_VERSIONS = [
    {
        "id": "3.0",
        "size": 2048,
        "lastModifiedDateTime": "2026-02-01T10:00:00Z",
        "lastModifiedBy": {"user": {"displayName": "Ada"}},
    },
    {
        "id": "2.0",
        "size": 1024,
        "lastModifiedDateTime": "2026-01-15T09:00:00Z",
        "lastModifiedBy": {"user": {"displayName": "Grace"}},
    },
]


SAMPLE_ITEM = {
    "id": "ITEM123",
    "name": "report.docx",
    "size": 2048,
    "file": {
        "mimeType": (
            "application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document"
        )
    },
    "parentReference": {
        "id": "PARENT456",
        "path": "/drive/root:/Documents",
    },
}

FILE_BYTES = b"hello archive world"
VERSION_BYTES = b"an older revision"


# ---------------------------------------------------------------
# State machine
# ---------------------------------------------------------------
class TestStateMachine:
    def test_full_sequence_is_legal(self):
        seq = fa._ARCHIVE_SEQUENCE
        for current, target in zip(seq, seq[1:]):
            assert fa._assert_transition(current, target) is True

    def test_cannot_skip_a_step(self):
        with pytest.raises(ValueError, match="Illegal state transition"):
            fa._assert_transition(fa.STATE_PENDING, fa.STATE_VERIFIED)

    def test_cannot_jump_straight_to_recycled(self):
        with pytest.raises(ValueError, match="Illegal state transition"):
            fa._assert_transition(
                fa.STATE_COPIED, fa.STATE_SOURCE_RECYCLED
            )

    def test_cannot_go_backwards(self):
        with pytest.raises(ValueError, match="Illegal state transition"):
            fa._assert_transition(fa.STATE_VERIFIED, fa.STATE_COPIED)

    def test_unknown_target_rejected(self):
        with pytest.raises(ValueError, match="Unknown target state"):
            fa._assert_transition(fa.STATE_PENDING, "Teleported")

    def test_set_state_appends_history_and_persists(self):
        meta = {"archiveId": "A1", "state": fa.STATE_PENDING}

        with mock.patch.object(fa, "_write_meta", side_effect=lambda m: m):
            result = fa._set_state(meta, fa.STATE_COPIED, sha256="abc")

        assert result["state"] == fa.STATE_COPIED
        assert result["sha256"] == "abc"
        assert result["history"][-1]["state"] == fa.STATE_COPIED
        assert "at" in result["history"][-1]


# ---------------------------------------------------------------
# Pure helpers
# ---------------------------------------------------------------
class TestHelpers:
    def test_sha256_is_stable_and_correct(self):
        import hashlib

        assert fa._sha256(FILE_BYTES) == hashlib.sha256(
            FILE_BYTES
        ).hexdigest()

    def test_paths_are_namespaced_by_archive_id(self):
        assert fa._blob_path("AID", "a.txt") == "blobs/AID/a.txt"
        assert fa._meta_path("AID") == "meta/AID.json"

    def test_stub_name_appends_url_extension(self):
        assert fa._stub_name("report.docx") == "report.docx.url"

    def test_stub_contents_is_valid_internet_shortcut(self):
        content = fa._stub_contents("AID789").decode("utf-8")
        assert content.startswith("[InternetShortcut]")
        assert "aid=AID789" in content
        assert fa.ARCHIVE_VIEWER_PAGE in content
        # CRLF line endings are required by the .url format.
        assert "\r\n" in content

    def test_archive_columns_cover_the_five_required_fields(self):
        names = {c["name"] for c in fa.ARCHIVE_COLUMNS}
        assert names == {
            "ArchiveStatus",
            "ArchiveId",
            "ArchivedOn",
            "OrigSize",
            "ADLSTier",
        }

    def test_file_archive_container_is_separate_from_versions(self):
        assert fa.FILE_ARCHIVE_FILE_SYSTEM == "file-archive"
        assert fa.FILE_SYSTEM == "sp-archive-hot"
        assert fa.FILE_ARCHIVE_FILE_SYSTEM != fa.FILE_SYSTEM


# ---------------------------------------------------------------
# archivefile — dry run
# ---------------------------------------------------------------
class TestArchiveFileDryRun:
    def test_dry_run_is_the_default_when_omitted(self):
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta") as write_meta, \
             mock.patch.object(fa, "_recycle_item") as recycle:
            response = fa.archivefile(
                make_request(body={"item_id": "ITEM123"})
            )

        data = parse(response)
        assert response.status_code == 200
        assert data["dryRun"] is True
        # Nothing may be written or deleted on a dry run.
        write_meta.assert_not_called()
        recycle.assert_not_called()

    def test_dry_run_plan_describes_the_real_targets(self):
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM):
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": True}
                )
            )

        plan = parse(response)["plan"]
        assert plan["fileName"] == "report.docx"
        assert plan["origSize"] == 2048
        assert plan["container"] == "file-archive"
        assert plan["stubName"] == "report.docx.url"
        assert plan["blobPath"].startswith("blobs/")
        assert "aid=" in plan["viewerUrl"]

    def test_string_false_is_treated_as_execute(self):
        """A query string can only carry strings."""
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa, "_upload_file_archive"), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa, "_upload_stub", return_value={"id": "STUB1"}
             ), \
             mock.patch.object(
                 fa, "_patch_stub_columns", return_value={"patched": True}
             ), \
             mock.patch.object(fa, "_recycle_item", return_value=True):
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": "false"}
                )
            )

        assert parse(response)["dryRun"] is False

    def test_arbitrary_string_stays_safe(self):
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM):
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": "maybe"}
                )
            )

        assert parse(response)["dryRun"] is True


# ---------------------------------------------------------------
# archivefile — version archival
# ---------------------------------------------------------------
class TestVersionArchival:
    def _execute_patches(self, uploads, versions=None):
        """Full IO surface, recording every ADLS upload path."""
        return [
            mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM),
            mock.patch.object(fa, "_write_meta", side_effect=lambda m: m),
            mock.patch.object(
                fa, "_download_item_bytes", return_value=FILE_BYTES
            ),
            mock.patch.object(
                fa,
                "_upload_file_archive",
                side_effect=lambda path, data: (
                    uploads.append(path),
                    path,
                )[1],
            ),
            mock.patch.object(
                fa,
                "_download_file_archive",
                side_effect=lambda path: (
                    FILE_BYTES
                    if "/versions/" not in path
                    else VERSION_BYTES
                ),
            ),
            mock.patch.object(
                fa, "_upload_stub", return_value={"id": "STUB1"}
            ),
            mock.patch.object(
                fa, "_patch_stub_columns", return_value={"patched": True}
            ),
            mock.patch.object(fa, "_recycle_item", return_value=True),
            mock.patch.object(
                fa,
                "_list_item_versions",
                return_value=(
                    SAMPLE_VERSIONS if versions is None else versions
                ),
            ),
            mock.patch.object(
                fa, "_download_version_bytes", return_value=VERSION_BYTES
            ),
        ]

    def _run(self, body, uploads, versions=None):
        with contextlib.ExitStack() as stack:
            for patch in self._execute_patches(uploads, versions):
                stack.enter_context(patch)
            return fa.archivefile(make_request(body=body))

    # --- defaults ---

    def test_versions_are_included_by_default(self):
        """Opt-out, never opt-in: history must not vanish silently."""
        uploads = []
        response = self._run(
            {"item_id": "ITEM123", "dry_run": False}, uploads
        )

        data = parse(response)
        assert data["includeVersions"] is True
        assert data["versionsArchived"] == 2
        assert data["versionsFailed"] == 0

    def test_each_version_lands_under_the_archive_prefix(self):
        uploads = []
        response = self._run(
            {"item_id": "ITEM123", "dry_run": False}, uploads
        )

        archive_id = parse(response)["archiveId"]
        version_uploads = [u for u in uploads if "/versions/" in u]

        assert len(version_uploads) == 2
        for path in version_uploads:
            assert path.startswith("blobs/" + archive_id + "/versions/")

    def test_version_ids_with_dots_are_normalised(self):
        uploads = []
        self._run({"item_id": "ITEM123", "dry_run": False}, uploads)

        names = [
            u.rsplit("/", 1)[-1] for u in uploads if "/versions/" in u
        ]

        assert "3_0_report.docx" in names
        assert "2_0_report.docx" in names

    def test_each_version_is_hashed_and_recorded(self):
        uploads = []
        response = self._run(
            {"item_id": "ITEM123", "dry_run": False}, uploads
        )

        versions = parse(response)["versions"]
        assert len(versions) == 2

        for entry in versions:
            assert entry["status"] == "archived"
            assert entry["sha256"] == fa._sha256(VERSION_BYTES)
            assert entry["blobPath"].startswith("blobs/")
            assert entry["versionId"] in ("3.0", "2.0")

        # Provenance is carried through from Graph.
        assert versions[0]["modifiedBy"] == "Ada"
        assert versions[0]["lastModified"] == "2026-02-01T10:00:00Z"

    # --- opting out ---

    def test_include_versions_false_skips_them(self):
        uploads = []
        response = self._run(
            {
                "item_id": "ITEM123",
                "dry_run": False,
                "include_versions": False,
            },
            uploads,
        )

        data = parse(response)
        assert data["includeVersions"] is False
        assert data["versionsArchived"] == 0
        # Counted but not copied.
        assert data["versionCount"] == 2
        assert [u for u in uploads if "/versions/" in u] == []

    def test_opting_out_warns_about_data_loss(self):
        """Recycling takes the history with it. Say so."""
        uploads = []
        response = self._run(
            {
                "item_id": "ITEM123",
                "dry_run": False,
                "include_versions": False,
            },
            uploads,
            versions=SAMPLE_VERSIONS,
        )

        warnings = parse(response).get("warnings", [])
        assert any("recycle bin" in w for w in warnings)

    def test_include_versions_string_false_is_honoured(self):
        """Query strings can only carry strings."""
        uploads = []
        response = self._run(
            {
                "item_id": "ITEM123",
                "dry_run": False,
                "include_versions": "false",
            },
            uploads,
        )

        assert parse(response)["includeVersions"] is False

    def test_arbitrary_string_keeps_versions(self):
        """Unparseable input must fall to the safe side."""
        uploads = []
        response = self._run(
            {
                "item_id": "ITEM123",
                "dry_run": False,
                "include_versions": "maybe",
            },
            uploads,
        )

        assert parse(response)["includeVersions"] is True

    # --- state machine ---

    def test_state_sequence_is_identical_with_no_versions(self):
        """The step is always traversed, so there is one sequence."""
        states = []
        uploads = []

        patches = self._execute_patches(uploads, versions=[])
        patches[1] = mock.patch.object(
            fa,
            "_write_meta",
            side_effect=lambda m: (states.append(m["state"]), m)[1],
        )

        with contextlib.ExitStack() as stack:
            for patch in patches:
                stack.enter_context(patch)
            fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        assert states == [
            fa.STATE_PENDING,
            fa.STATE_COPIED,
            fa.STATE_VERSIONS_COPIED,
            fa.STATE_VERIFIED,
            fa.STATE_STUB_WRITTEN,
            fa.STATE_SOURCE_RECYCLED,
        ]

    def test_versions_are_copied_before_the_original_is_recycled(self):
        """The whole point: history must be safe before the delete."""
        order = []
        uploads = []

        patches = self._execute_patches(uploads)
        patches[3] = mock.patch.object(
            fa,
            "_upload_file_archive",
            side_effect=lambda path, data: order.append(
                "version_upload"
                if "/versions/" in path
                else "current_upload"
            ),
        )
        patches[7] = mock.patch.object(
            fa,
            "_recycle_item",
            side_effect=lambda *a, **kw: order.append("recycle"),
        )

        with contextlib.ExitStack() as stack:
            for patch in patches:
                stack.enter_context(patch)
            fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        assert order.index("recycle") == len(order) - 1
        assert order.count("version_upload") == 2
        assert order.index("current_upload") < order.index(
            "version_upload"
        )

    # --- partial failure ---

    def test_one_bad_version_does_not_abort_the_archive(self):
        """A 2019 revision failing must not cost the whole archive."""
        uploads = []

        def flaky(item_id, version_id, site_path=None):
            if version_id == "2.0":
                raise RuntimeError("version content gone")
            return VERSION_BYTES

        patches = self._execute_patches(uploads)
        patches[-1] = mock.patch.object(
            fa, "_download_version_bytes", side_effect=flaky
        )

        with contextlib.ExitStack() as stack:
            for patch in patches:
                stack.enter_context(patch)
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        data = parse(response)
        assert response.status_code == 200
        assert data["status"] == "ok"
        assert data["state"] == fa.STATE_SOURCE_RECYCLED
        assert data["versionsArchived"] == 1
        assert data["versionsFailed"] == 1

        failed = [v for v in data["versions"] if v["status"] == "failed"]
        assert failed[0]["versionId"] == "2.0"
        assert "version content gone" in failed[0]["error"]
        assert any("could not" in w for w in data["warnings"])

    def test_a_corrupt_version_roundtrip_is_recorded_as_failed(self):
        uploads = []
        patches = self._execute_patches(uploads)
        patches[4] = mock.patch.object(
            fa,
            "_download_file_archive",
            side_effect=lambda path: (
                FILE_BYTES if "/versions/" not in path else b"CORRUPT"
            ),
        )

        with contextlib.ExitStack() as stack:
            for patch in patches:
                stack.enter_context(patch)
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        data = parse(response)
        assert data["versionsFailed"] == 2
        assert all(
            "mismatch" in v["error"].lower() for v in data["versions"]
        )

    def test_no_versions_is_not_an_error(self):
        """Versioning may be disabled; that is not a failure."""
        uploads = []
        response = self._run(
            {"item_id": "ITEM123", "dry_run": False}, uploads, versions=[]
        )

        data = parse(response)
        assert response.status_code == 200
        assert data["versionCount"] == 0
        assert data["versionsArchived"] == 0

    # --- dry run ---

    def test_dry_run_reports_the_version_count_and_bytes(self):
        """The user must see the history cost before committing."""
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(
                 fa, "_list_item_versions", return_value=SAMPLE_VERSIONS
             ):
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": True}
                )
            )

        data = parse(response)
        assert data["plan"]["versionCount"] == 2
        assert data["plan"]["versionBytes"] == 3072
        assert data["plan"]["includeVersions"] is True
        assert any(
            "prior version" in step for step in data["wouldPerform"]
        )

    def test_dry_run_writes_nothing_when_versions_exist(self):
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(
                 fa, "_list_item_versions", return_value=SAMPLE_VERSIONS
             ), \
             mock.patch.object(fa, "_write_meta") as write_meta, \
             mock.patch.object(fa, "_upload_file_archive") as upload, \
             mock.patch.object(
                 fa, "_download_version_bytes"
             ) as download_version, \
             mock.patch.object(fa, "_recycle_item") as recycle:
            fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": True}
                )
            )

        write_meta.assert_not_called()
        upload.assert_not_called()
        download_version.assert_not_called()
        recycle.assert_not_called()

    def test_dry_run_warns_when_opting_out(self):
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(
                 fa, "_list_item_versions", return_value=SAMPLE_VERSIONS
             ):
            response = fa.archivefile(
                make_request(
                    body={
                        "item_id": "ITEM123",
                        "dry_run": True,
                        "include_versions": False,
                    }
                )
            )

        data = parse(response)
        # The versions are still COUNTED when opting out - that is
        # what makes the warning meaningful - they are just not
        # copied.
        assert data["plan"]["versionCount"] == 2
        assert data["plan"]["includeVersions"] is False
        assert not any(
            "prior version" in step for step in data["wouldPerform"]
        )
        assert any("recycle bin" in w for w in data.get("warnings", []))

    # --- helper units ---

    def test_version_blob_path_is_scoped_to_the_archive(self):
        path = fa._version_blob_path("A1", "3.0", "report.docx")
        assert path == "blobs/A1/versions/3_0_report.docx"

    def test_list_versions_returns_empty_on_error(self):
        """A listing failure must not take the archive down."""
        with mock.patch.object(
            fa.requests, "get", side_effect=RuntimeError("boom")
        ):
            assert fa._list_item_versions("ITEM123") == []


# ---------------------------------------------------------------
# scansite — read-only survey of the whole site
# ---------------------------------------------------------------
def _delta_page(items, next_link=None):
    body = {"value": items}
    if next_link:
        body["@odata.nextLink"] = next_link
    response = mock.Mock(status_code=200)
    response.json.return_value = body
    response.raise_for_status = mock.Mock()
    return response


def _file(name, size, days_old=400, item_id=None):
    when = datetime.datetime.now(
        datetime.timezone.utc
    ) - datetime.timedelta(days=days_old)
    return {
        "id": item_id or f"ID_{name}",
        "name": name,
        "size": size,
        "file": {"mimeType": "application/octet-stream"},
        "lastModifiedDateTime": when.isoformat().replace(
            "+00:00", "Z"
        ),
        "parentReference": {"path": "/drive/root:"},
    }


class TestScanFilters:
    def test_old_and_large_file_matches(self):
        ok, reason = fa._scan_matches(
            _file("big.docx", 5_000_000, days_old=800), 365, 1_000_000
        )
        assert ok is True
        assert reason is None

    def test_recently_modified_file_is_skipped(self):
        ok, reason = fa._scan_matches(
            _file("new.docx", 5_000_000, days_old=10), 365, 0
        )
        assert ok is False
        assert "recently" in reason

    def test_small_file_is_skipped(self):
        ok, reason = fa._scan_matches(
            _file("tiny.txt", 100, days_old=800), 0, 1_000_000
        )
        assert ok is False
        assert "size" in reason

    def test_an_existing_stub_is_never_rearchived(self):
        """Archiving a stub would archive a pointer to an archive."""
        ok, reason = fa._scan_matches(
            _file("report.docx.url", 175, days_old=800), 0, 0
        )
        assert ok is False
        assert "stub" in reason

    def test_preview_temp_files_are_skipped(self):
        ok, reason = fa._scan_matches(
            _file("PREVIEW_abc_report.docx", 20000, days_old=800), 0, 0
        )
        assert ok is False
        assert "preview" in reason

    def test_no_filters_matches_an_ordinary_file(self):
        ok, _reason = fa._scan_matches(_file("a.docx", 10), 0, 0)
        assert ok is True

    def test_a_file_with_no_date_cannot_pass_an_age_filter(self):
        item = _file("x.docx", 10)
        del item["lastModifiedDateTime"]
        ok, reason = fa._scan_matches(item, 365, 0)
        assert ok is False
        assert "no modified date" in reason


class TestScanSite:
    DRIVES = [{"id": "DRIVE1", "name": "Documents"}]

    def _run(self, items, params=None, drives=None, pages=None):
        """pages, when given, is a list of delta pages to serve in
        order so paging can be exercised."""
        drives_response = mock.Mock(status_code=200)
        drives_response.json.return_value = {
            "value": drives if drives is not None else self.DRIVES
        }
        drives_response.raise_for_status = mock.Mock()

        responses = [drives_response]
        if pages is not None:
            responses.extend(pages)
        else:
            responses.append(_delta_page(items))

        with mock.patch.object(
            fa.requests, "get", side_effect=responses
        ):
            return fa.scansite(
                make_request(method="GET", params=params or {})
            )

    def test_counts_files_and_folders(self):
        items = [
            {"id": "ROOT", "root": {}, "name": "root"},
            {"id": "F1", "name": "General", "folder": {}},
            _file("a.docx", 1000),
            _file("b.docx", 2000),
        ]
        data = parse(self._run(items))

        assert data["status"] == "ok"
        assert data["totals"]["files"] == 2
        assert data["totals"]["folders"] == 1
        assert data["totals"]["totalBytes"] == 3000

    def test_the_root_and_deleted_items_are_not_counted(self):
        items = [
            {"id": "ROOT", "root": {}, "name": "root"},
            {"id": "D1", "name": "gone.docx", "deleted": {}, "file": {}},
            _file("a.docx", 1000),
        ]
        data = parse(self._run(items))

        assert data["totals"]["files"] == 1

    def test_filters_are_applied_and_explained(self):
        items = [
            _file("old-big.docx", 5_000_000, days_old=800),
            _file("new-big.docx", 5_000_000, days_old=5),
            _file("old-small.txt", 10, days_old=800),
        ]
        data = parse(
            self._run(
                items,
                {"min_age_days": "365", "min_size_bytes": "1000000"},
            )
        )

        assert data["totals"]["files"] == 3
        assert data["totals"]["matchingFiles"] == 1
        assert data["totals"]["matchingBytes"] == 5_000_000
        # The scan explains itself rather than just reporting a number.
        assert data["skippedReasons"]["modified too recently"] == 1
        assert data["skippedReasons"]["below size threshold"] == 1

    def test_stubs_are_counted_but_never_matched(self):
        items = [_file("a.docx.url", 175), _file("b.docx", 1000)]
        data = parse(self._run(items))

        assert data["totals"]["stubs"] == 1
        assert data["totals"]["matchingFiles"] == 1

    def test_paging_is_followed(self):
        pages = [
            _delta_page([_file("a.docx", 1000)], next_link="NEXT"),
            _delta_page([_file("b.docx", 2000)]),
        ]
        data = parse(self._run(None, pages=pages))

        assert data["totals"]["files"] == 2
        assert data["totals"]["totalBytes"] == 3000

    def test_file_list_is_opt_in(self):
        """A site scan could return thousands of rows; the caller asks
        for them explicitly."""
        items = [_file("a.docx", 1000)]

        assert "files" not in parse(self._run(items))
        assert "files" in parse(
            self._run(items, {"include_files": "true"})
        )

    def test_a_broken_library_does_not_fail_the_whole_scan(self):
        drives = [
            {"id": "DRIVE1", "name": "Documents"},
            {"id": "DRIVE2", "name": "Broken"},
        ]
        drives_response = mock.Mock(status_code=200)
        drives_response.json.return_value = {"value": drives}
        drives_response.raise_for_status = mock.Mock()

        with mock.patch.object(
            fa.requests,
            "get",
            side_effect=[
                drives_response,
                _delta_page([_file("a.docx", 1000)]),
                RuntimeError("permission denied"),
            ],
        ):
            response = fa.scansite(make_request(method="GET"))

        data = parse(response)
        assert response.status_code == 200
        assert data["totals"]["files"] == 1
        broken = [l for l in data["libraries"] if l["name"] == "Broken"][0]
        assert "permission denied" in broken["error"]

    def test_savings_use_the_matching_bytes_only(self):
        items = [
            _file("match.docx", 1024 ** 3, days_old=800),
            _file("skip.docx", 1024 ** 3, days_old=1),
        ]
        data = parse(self._run(items, {"min_age_days": "365"}))

        # 1 GB at (0.20 - 0.01) per GB/month.
        assert data["estimatedSaving"]["matchingGb"] == 1.0
        assert data["estimatedSaving"]["monthlyUsd"] == 0.19

    def test_the_scan_writes_absolutely_nothing(self):
        """The core safety property of a site-wide survey."""
        items = [_file("a.docx", 1000), _file("b.docx", 2000)]

        with mock.patch.object(fa, "_upload_file_archive") as upload, \
             mock.patch.object(fa, "_write_meta") as write_meta, \
             mock.patch.object(fa, "_recycle_item") as recycle, \
             mock.patch.object(fa, "_upload_stub") as stub, \
             mock.patch.object(fa.requests, "put") as put, \
             mock.patch.object(fa.requests, "delete") as delete, \
             mock.patch.object(fa.requests, "post") as post:
            self._run(items)

        upload.assert_not_called()
        write_meta.assert_not_called()
        recycle.assert_not_called()
        stub.assert_not_called()
        put.assert_not_called()
        delete.assert_not_called()
        post.assert_not_called()

    def test_the_response_says_it_is_read_only(self):
        data = parse(self._run([_file("a.docx", 1000)]))

        assert data["readOnly"] is True
        assert "nothing was copied" in data["message"].lower()

    def test_graph_calls_are_reported(self):
        """So the cost of a scan is visible before it is run at
        scale."""
        pages = [
            _delta_page([_file("a.docx", 1)], next_link="NEXT"),
            _delta_page([_file("b.docx", 1)]),
        ]
        data = parse(self._run(None, pages=pages))

        # 1 drives listing + 2 delta pages.
        assert data["graphCalls"] == 3


# ---------------------------------------------------------------
# Filtering by file type
# ---------------------------------------------------------------
class TestParseExtensions:
    def test_a_plain_list(self):
        assert fa._parse_extensions("docx,pdf") == {".docx", ".pdf"}

    def test_dots_are_optional(self):
        assert fa._parse_extensions(".docx, pdf") == {".docx", ".pdf"}

    def test_case_and_spacing_do_not_matter(self):
        assert fa._parse_extensions(" DOCX ; .PDF ") == {
            ".docx",
            ".pdf",
        }

    def test_empty_means_no_filter(self):
        assert fa._parse_extensions("") == set()
        assert fa._parse_extensions(None) == set()

    def test_a_real_list_is_accepted_too(self):
        assert fa._parse_extensions(["docx", ".pdf"]) == {
            ".docx",
            ".pdf",
        }


class TestExtensionFilter:
    def test_a_selected_type_matches(self):
        ok, _reason = fa._scan_matches(
            _file("report.docx", 1000), 0, 0, extensions={".docx"}
        )
        assert ok is True

    def test_an_unselected_type_is_skipped(self):
        ok, reason = fa._scan_matches(
            _file("sheet.xlsx", 1000), 0, 0, extensions={".docx"}
        )
        assert ok is False
        assert "file type" in reason

    def test_no_extensions_means_everything_matches(self):
        for name in ("a.docx", "b.xlsx", "c.pdf"):
            ok, _r = fa._scan_matches(_file(name, 1000), 0, 0)
            assert ok is True

    def test_matching_ignores_case(self):
        ok, _r = fa._scan_matches(
            _file("REPORT.DOCX", 1000), 0, 0, extensions={".docx"}
        )
        assert ok is True

    def test_only_the_last_dot_counts(self):
        ok, _r = fa._scan_matches(
            _file("archive.tar.gz", 1000), 0, 0, extensions={".gz"}
        )
        assert ok is True

    def test_a_file_with_no_extension(self):
        ok, reason = fa._scan_matches(
            _file("README", 1000), 0, 0, extensions={".docx"}
        )
        assert ok is False
        assert "file type" in reason

    def test_stubs_are_still_skipped_as_stubs(self):
        """The stub guard must win over the type filter, so the
        reason stays truthful."""
        ok, reason = fa._scan_matches(
            _file("report.docx.url", 175), 0, 0, extensions={".url"}
        )
        assert ok is False
        assert "stub" in reason


class TestScanSiteExtensions:
    DRIVES = [{"id": "DRIVE1", "name": "Documents"}]

    def _run(self, items, params=None):
        drives = mock.Mock(status_code=200)
        drives.json.return_value = {"value": self.DRIVES}
        drives.raise_for_status = mock.Mock()

        with mock.patch.object(
            fa.requests,
            "get",
            side_effect=[drives, _delta_page(items)],
        ):
            return fa.scansite(
                make_request(method="GET", params=params or {})
            )

    def test_the_filter_narrows_the_matches(self):
        items = [
            _file("a.docx", 1000),
            _file("b.xlsx", 2000),
            _file("c.docx", 3000),
        ]
        data = parse(self._run(items, {"extensions": "docx"}))

        assert data["totals"]["files"] == 3
        assert data["totals"]["matchingFiles"] == 2
        assert data["skippedReasons"]["file type not selected"] == 1

    def test_the_site_reports_every_type_it_holds(self):
        """So the UI can offer a real list instead of asking the user
        to guess what is there."""
        items = [
            _file("a.docx", 1000),
            _file("b.docx", 1500),
            _file("c.xlsx", 2000),
            _file("README", 50),
        ]
        data = parse(self._run(items))

        rows = {r["extension"]: r for r in data["extensionsOnSite"]}
        assert rows[".docx"]["files"] == 2
        assert rows[".docx"]["bytes"] == 2500
        assert rows[".xlsx"]["files"] == 1
        assert rows["(none)"]["files"] == 1

    def test_the_type_list_ignores_the_filter(self):
        """It describes the site, not the selection - otherwise the
        user could never widen their choice."""
        items = [_file("a.docx", 1000), _file("b.xlsx", 2000)]
        data = parse(self._run(items, {"extensions": "docx"}))

        exts = {r["extension"] for r in data["extensionsOnSite"]}
        assert exts == {".docx", ".xlsx"}

    def test_the_types_come_back_commonest_first(self):
        items = [
            _file("a.xlsx", 10),
            _file("b.docx", 10),
            _file("c.docx", 10),
            _file("d.docx", 10),
        ]
        data = parse(self._run(items))

        assert data["extensionsOnSite"][0]["extension"] == ".docx"

    def test_the_applied_filter_is_echoed_back(self):
        data = parse(
            self._run([_file("a.docx", 10)], {"extensions": "DOCX, pdf"})
        )

        assert data["filters"]["extensions"] == [".docx", ".pdf"]


class TestArchiveSiteExtensions:
    DRIVES = [{"id": "DRIVE1", "name": "Documents"}]

    def _run(self, items, body):
        drives = mock.Mock(status_code=200)
        drives.json.return_value = {"value": self.DRIVES}
        drives.raise_for_status = mock.Mock()

        with mock.patch.object(
            fa.requests,
            "get",
            side_effect=[drives, _delta_page(items)],
        ):
            return fa.archivesite(make_request(body=body))

    def test_only_the_selected_type_is_in_scope(self):
        items = [
            _file("a.docx", 1000),
            _file("b.xlsx", 2000),
            _file("c.pdf", 3000),
        ]
        data = parse(self._run(items, {"extensions": "docx,pdf"}))

        assert data["matchingFiles"] == 2
        names = {f["name"] for f in data["files"]}
        assert names == {"a.docx", "c.pdf"}

    def test_the_filter_is_echoed_back(self):
        data = parse(
            self._run([_file("a.docx", 10)], {"extensions": "docx"})
        )

        assert data["filters"]["extensions"] == [".docx"]


class TestWalkDriveCap:
    def test_the_item_cap_is_reported_not_hidden(self):
        """A truncated answer must never look like a total."""
        page = _delta_page(
            [_file(f"f{i}.docx", 10) for i in range(10)],
            next_link="NEXT",
        )

        with mock.patch.object(
            fa.requests, "get", return_value=page
        ):
            items, pages, truncated = fa._walk_drive(
                "DRIVE1", max_items=25
            )

        assert truncated is True
        assert len(items) >= 25


# ---------------------------------------------------------------
# listsites — the tenant's sites, so no UI hardcodes a list
# ---------------------------------------------------------------
class TestSitePathFromUrl:
    def test_a_normal_site(self):
        assert fa._site_path_from_url(
            "https://contoso.sharepoint.com/sites/Marketing"
        ) == "/sites/Marketing"

    def test_the_root_site_becomes_a_slash(self):
        """The root site's URL is just the hostname - it has no path."""
        assert fa._site_path_from_url(
            "https://contoso.sharepoint.com"
        ) == "/"

    def test_an_empty_url(self):
        assert fa._site_path_from_url("") == ""


class TestSystemSiteFilter:
    def test_ordinary_sites_are_kept(self):
        assert fa._is_system_site("/sites/Marketing", "Marketing") is False
        assert fa._is_system_site("/", "Communication site") is False

    def test_the_app_catalog_is_hidden(self):
        """It holds the very package this solution ships in."""
        assert fa._is_system_site("/sites/appcatalog", "Apps") is True

    def test_content_storage_is_hidden(self):
        assert fa._is_system_site(
            "/contentstorage/abc123", "My workspace"
        ) is True

    def test_the_content_type_hub_is_hidden(self):
        assert fa._is_system_site(
            "/sites/contentTypeHub", "Team Site"
        ) is True

    def test_viva_engage_group_is_hidden(self):
        assert fa._is_system_site(
            "/sites/groupforanswersinvivaengagedonotdelete1833",
            "Group for Answers in Viva Engage",
        ) is True

    def test_matching_is_case_insensitive(self):
        assert fa._is_system_site("/SITES/APPCATALOG", "Apps") is True


class TestListSites:
    SITES = [
        {
            "displayName": "Marketing",
            "webUrl": "https://contoso.sharepoint.com/sites/Marketing",
            "id": "SITE1",
        },
        {
            "displayName": "Apps",
            "webUrl": "https://contoso.sharepoint.com/sites/appcatalog",
            "id": "SITE2",
        },
        {
            "displayName": "All Company",
            "webUrl": "https://contoso.sharepoint.com/sites/allcompany",
            "id": "SITE3",
        },
    ]

    def _run(self, params=None, sites=None):
        response = mock.Mock(status_code=200)
        response.json.return_value = {
            "value": self.SITES if sites is None else sites
        }
        response.raise_for_status = mock.Mock()

        with mock.patch.object(
            fa.requests, "get", return_value=response
        ):
            return fa.listsites(
                make_request(method="GET", params=params or {})
            )

    def test_real_sites_are_returned(self):
        data = parse(self._run())

        paths = [s["path"] for s in data["sites"]]
        assert "/sites/Marketing" in paths
        assert "/sites/allcompany" in paths

    def test_system_sites_are_hidden_by_default(self):
        data = parse(self._run())

        assert "/sites/appcatalog" not in [
            s["path"] for s in data["sites"]
        ]
        assert data["systemSitesHidden"] == 1

    def test_system_sites_can_be_asked_for(self):
        data = parse(self._run({"include_system": "true"}))

        assert "/sites/appcatalog" in [s["path"] for s in data["sites"]]

    def test_sites_come_back_sorted_by_name(self):
        data = parse(self._run())

        names = [s["name"] for s in data["sites"]]
        assert names == sorted(names, key=lambda n: n.lower())

    def test_an_entry_with_no_url_is_skipped(self):
        data = parse(
            self._run(sites=[{"displayName": "Broken", "id": "X"}])
        )

        assert data["count"] == 0

    def test_the_endpoint_is_read_only(self):
        with mock.patch.object(fa.requests, "put") as put,              mock.patch.object(fa.requests, "post") as post,              mock.patch.object(fa.requests, "delete") as delete:
            self._run()

        put.assert_not_called()
        post.assert_not_called()
        delete.assert_not_called()

    def test_a_graph_failure_is_reported(self):
        with mock.patch.object(
            fa.requests, "get", side_effect=RuntimeError("graph down")
        ):
            response = fa.listsites(make_request(method="GET"))

        assert response.status_code == 500
        assert "graph down" in parse(response)["message"]


# ---------------------------------------------------------------
# Multi-site: resolving a site per request
# ---------------------------------------------------------------
class TestPerRequestSiteResolution:
    @pytest.fixture(autouse=True)
    def _use_the_real_resolver(self):
        """The global fixture stubs get_site_id; this class tests that
        function itself, so put the real one back."""
        with mock.patch.object(
            fa, "get_site_id", _REAL_GET_SITE_ID
        ):
            yield

    def test_no_path_uses_the_configured_default(self):
        with mock.patch.object(fa, "_resolved_site_id", "DEFAULT_SITE"):
            assert fa.get_site_id() == "DEFAULT_SITE"

    def test_a_path_resolves_that_site_instead(self):
        response = mock.Mock(status_code=200)
        response.json.return_value = {"id": "SITE_B"}
        response.raise_for_status = mock.Mock()

        with mock.patch.dict(fa._resolved_sites, {}, clear=True), \
             mock.patch.object(
                 fa, "get_graph_token", return_value="tok"
             ), \
             mock.patch.object(
                 fa.requests, "get", return_value=response
             ):
            assert fa.get_site_id("/sites/TestB") == "SITE_B"

    def test_resolved_sites_are_cached_per_path(self):
        response = mock.Mock(status_code=200)
        response.json.return_value = {"id": "SITE_B"}
        response.raise_for_status = mock.Mock()

        with mock.patch.dict(fa._resolved_sites, {}, clear=True), \
             mock.patch.object(
                 fa, "get_graph_token", return_value="tok"
             ), \
             mock.patch.object(
                 fa.requests, "get", return_value=response
             ) as get:
            fa.get_site_id("/sites/TestB")
            fa.get_site_id("/sites/TestB")

        assert get.call_count == 1

    def test_one_site_does_not_poison_another(self):
        """The default site's cache must not be overwritten by a
        per-request lookup - that would silently redirect every
        single-site endpoint."""
        response = mock.Mock(status_code=200)
        response.json.return_value = {"id": "SITE_B"}
        response.raise_for_status = mock.Mock()

        with mock.patch.dict(fa._resolved_sites, {}, clear=True), \
             mock.patch.object(fa, "_resolved_site_id", "DEFAULT_SITE"), \
             mock.patch.object(
                 fa, "get_graph_token", return_value="tok"
             ), \
             mock.patch.object(
                 fa.requests, "get", return_value=response
             ):
            fa.get_site_id("/sites/TestB")

            assert fa.get_site_id() == "DEFAULT_SITE"

    def test_the_item_url_targets_the_requested_site(self):
        with mock.patch.object(
            fa, "get_site_id", side_effect=lambda p=None: (
                "SITE_B" if p else "DEFAULT_SITE"
            )
        ):
            assert "SITE_B" in fa._item_url(
                "ITEM1", site_path="/sites/TestB"
            )
            assert "DEFAULT_SITE" in fa._item_url("ITEM1")


# ---------------------------------------------------------------
# Permissions survive archive + restore
# ---------------------------------------------------------------
_REAL_CAPTURE = fa._capture_permissions
_REAL_RESTORE_PERMS = fa._restore_permissions


class TestCapturePermissions:
    """Verified on real data: a file with a user granted read access
    came back from restore with that grant GONE and inheritance
    restored - losing access for that user, and potentially widening
    access on a file whose inheritance had been broken to limit it."""

    @pytest.fixture(autouse=True)
    def _use_the_real_one(self):
        with mock.patch.object(fa, "_capture_permissions", _REAL_CAPTURE):
            yield

    def _perms(self, entries):
        r = mock.Mock(status_code=200)
        r.json.return_value = {"value": entries}
        r.raise_for_status = mock.Mock()
        return r

    def test_a_unique_user_grant_is_captured(self):
        entries = [{
            "id": "P1",
            "roles": ["read"],
            "grantedToV2": {"user": {
                "email": "ada@example.com",
                "displayName": "Ada",
                "id": "U1",
            }},
        }]

        with mock.patch.object(
            fa.requests, "get", return_value=self._perms(entries)
        ):
            snap = fa._capture_permissions("ITEM1")

        assert snap["captured"] is True
        assert snap["hadUniquePermissions"] is True
        assert snap["grants"][0]["email"] == "ada@example.com"
        assert snap["grants"][0]["roles"] == ["read"]

    def test_inherited_grants_are_skipped(self):
        """They re-apply themselves when the restored file inherits;
        replaying them would create duplicates."""
        entries = [
            {
                "id": "P1",
                "roles": ["write"],
                "inheritedFrom": {"id": "ROOT"},
                "grantedToV2": {"siteGroup": {"displayName": "Members"}},
            },
            {
                "id": "P2",
                "roles": ["read"],
                "grantedToV2": {"user": {"email": "ada@example.com"}},
            },
        ]

        with mock.patch.object(
            fa.requests, "get", return_value=self._perms(entries)
        ):
            snap = fa._capture_permissions("ITEM1")

        assert len(snap["grants"]) == 1
        assert snap["grants"][0]["email"] == "ada@example.com"

    def test_a_file_with_only_inherited_grants_has_none_unique(self):
        entries = [{
            "id": "P1",
            "roles": ["write"],
            "inheritedFrom": {"id": "ROOT"},
            "grantedToV2": {"siteGroup": {"displayName": "Members"}},
        }]

        with mock.patch.object(
            fa.requests, "get", return_value=self._perms(entries)
        ):
            snap = fa._capture_permissions("ITEM1")

        assert snap["hadUniquePermissions"] is False
        assert snap["grants"] == []

    def test_sharing_links_are_marked(self):
        entries = [{
            "id": "P1",
            "roles": ["read"],
            "link": {"scope": "organization", "type": "view"},
        }]

        with mock.patch.object(
            fa.requests, "get", return_value=self._perms(entries)
        ):
            snap = fa._capture_permissions("ITEM1")

        assert snap["grants"][0]["isLink"] is True
        assert snap["grants"][0]["linkScope"] == "organization"

    def test_a_failure_never_blocks_the_archive(self):
        """A file whose permissions cannot be read must still be
        archivable; the sidecar records why."""
        with mock.patch.object(
            fa.requests, "get", side_effect=RuntimeError("403")
        ):
            snap = fa._capture_permissions("ITEM1")

        assert snap["captured"] is False
        assert "403" in snap["error"]
        assert snap["grants"] == []


class TestRestorePermissions:
    @pytest.fixture(autouse=True)
    def _use_the_real_one(self):
        with mock.patch.object(
            fa, "_restore_permissions", _REAL_RESTORE_PERMS
        ):
            yield

    def _ok(self):
        r = mock.Mock(status_code=200)
        r.raise_for_status = mock.Mock()
        return r

    def test_a_user_grant_is_reinvited(self):
        snap = {"grants": [{
            "email": "ada@example.com",
            "roles": ["read"],
            "displayName": "Ada",
            "isLink": False,
        }]}

        with mock.patch.object(
            fa.requests, "post", return_value=self._ok()
        ) as post:
            result = fa._restore_permissions("NEW1", snap)

        assert result["applied"] == 1
        body = post.call_args.kwargs["json"]
        assert body["recipients"][0]["email"] == "ada@example.com"
        assert body["roles"] == ["read"]
        # An invite that emails people would be a surprise.
        assert body["sendInvitation"] is False

    def test_owner_is_downgraded_to_write(self):
        """owner is not an invitable role."""
        snap = {"grants": [{
            "email": "ada@example.com",
            "roles": ["owner"],
            "isLink": False,
        }]}

        with mock.patch.object(
            fa.requests, "post", return_value=self._ok()
        ) as post:
            fa._restore_permissions("NEW1", snap)

        assert post.call_args.kwargs["json"]["roles"] == ["write"]

    def test_sharing_links_are_skipped_with_a_reason(self):
        """Recreating one would hand out a DIFFERENT url while
        implying the old one still works."""
        snap = {"grants": [{
            "isLink": True,
            "displayName": "Anyone link",
            "roles": ["read"],
        }]}

        with mock.patch.object(fa.requests, "post") as post:
            result = fa._restore_permissions("NEW1", snap)

        post.assert_not_called()
        assert result["applied"] == 0
        assert "link" in result["skipped"][0]["reason"]

    def test_a_grant_without_an_email_is_skipped(self):
        snap = {"grants": [{
            "displayName": "Site Members",
            "groupId": "G1",
            "roles": ["write"],
            "isLink": False,
        }]}

        with mock.patch.object(fa.requests, "post") as post:
            result = fa._restore_permissions("NEW1", snap)

        post.assert_not_called()
        assert len(result["skipped"]) == 1

    def test_one_failed_invite_does_not_stop_the_rest(self):
        snap = {"grants": [
            {"email": "a@x.com", "roles": ["read"], "isLink": False},
            {"email": "b@x.com", "roles": ["read"], "isLink": False},
        ]}

        with mock.patch.object(
            fa.requests,
            "post",
            side_effect=[RuntimeError("boom"), self._ok()],
        ):
            result = fa._restore_permissions("NEW1", snap)

        assert result["applied"] == 1
        assert len(result["failed"]) == 1

    def test_no_snapshot_is_a_no_op(self):
        """Archives written before this feature have no snapshot."""
        with mock.patch.object(fa.requests, "post") as post:
            result = fa._restore_permissions("NEW1", None)

        post.assert_not_called()
        assert result["applied"] == 0


class TestPermissionsEndToEnd:
    def _archive_patches(self):
        return [
            mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM),
            mock.patch.object(
                fa, "_download_item_bytes", return_value=FILE_BYTES
            ),
            mock.patch.object(fa, "_upload_file_archive"),
            mock.patch.object(
                fa, "_download_file_archive", return_value=FILE_BYTES
            ),
            mock.patch.object(
                fa, "_upload_stub", return_value={"id": "STUB1"}
            ),
            mock.patch.object(
                fa, "_patch_stub_columns", return_value={"patched": True}
            ),
        ]

    def test_archivefile_captures_before_recycling(self):
        """The capture must happen while the original still exists."""
        order = []

        with contextlib.ExitStack() as stack:
            for patch in self._archive_patches():
                stack.enter_context(patch)
            stack.enter_context(
                mock.patch.object(
                    fa, "_write_meta", side_effect=lambda m: m
                )
            )
            stack.enter_context(
                mock.patch.object(
                    fa,
                    "_capture_permissions",
                    side_effect=lambda *a, **k: (
                        order.append("capture"),
                        {"captured": True, "grants": []},
                    )[1],
                )
            )
            stack.enter_context(
                mock.patch.object(
                    fa,
                    "_recycle_item",
                    side_effect=lambda *a, **k: order.append("recycle"),
                )
            )
            fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        assert order == ["capture", "recycle"]

    def test_the_snapshot_lands_on_the_sidecar(self):
        saved = {}
        snap = {
            "captured": True,
            "hadUniquePermissions": True,
            "grants": [{"email": "ada@example.com", "roles": ["read"]}],
        }

        with contextlib.ExitStack() as stack:
            for patch in self._archive_patches():
                stack.enter_context(patch)
            stack.enter_context(
                mock.patch.object(
                    fa,
                    "_write_meta",
                    side_effect=lambda m: (saved.update(m), m)[1],
                )
            )
            stack.enter_context(
                mock.patch.object(
                    fa, "_capture_permissions", return_value=snap
                )
            )
            stack.enter_context(
                mock.patch.object(fa, "_recycle_item", return_value=True)
            )
            fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        assert (
            saved["permissions"]["grants"][0]["email"]
            == "ada@example.com"
        )

    def _restore_run(self, perm_result):
        meta = {
            "archiveId": "AID1",
            "state": "SourceRecycled",
            "fileName": "report.docx",
            "parentId": "P1",
            "blobPath": "blobs/AID1/report.docx",
            "permissions": {"grants": [
                {"email": "ada@example.com", "roles": ["read"],
                 "isLink": False}
            ]},
        }
        probe = mock.Mock(status_code=404)
        upload = mock.Mock(status_code=200)
        upload.json.return_value = {"id": "NEW1", "size": 10}
        upload.raise_for_status = mock.Mock()

        with mock.patch.object(fa, "_read_meta", return_value=meta), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=b"bytes"
             ), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(fa.requests, "get", return_value=probe), \
             mock.patch.object(fa.requests, "put", return_value=upload), \
             mock.patch.object(
                 fa, "_restore_permissions", return_value=perm_result
             ) as restore_perms:
            response = fa.restorefile(
                make_request(body={"archive_id": "AID1"})
            )

        return response, restore_perms

    def test_restorefile_reapplies_and_reports(self):
        response, restore_perms = self._restore_run(
            {"applied": 1, "skipped": [], "failed": []}
        )

        data = parse(response)
        assert data["permissionsReapplied"] == 1
        # It must be handed the NEW item, not the archived one.
        assert restore_perms.call_args[0][0] == "NEW1"

    def test_failures_are_surfaced_as_warnings(self):
        response, _ = self._restore_run(
            {"applied": 0, "skipped": [],
             "failed": [{"who": "Ada", "error": "403"}]}
        )

        data = parse(response)
        assert any(
            "could not be re-applied" in w for w in data["warnings"]
        )

    def test_a_skipped_sharing_link_is_warned_about(self):
        response, _ = self._restore_run(
            {"applied": 0,
             "skipped": [{"who": "Anyone link",
                          "reason": "sharing link - a new link would have a "
                                    "different URL"}],
             "failed": []}
        )

        data = parse(response)
        assert any("sharing link" in w for w in data["warnings"])

    def test_skipped_groups_are_not_warned_about(self):
        """Group grants come back through inheritance, so calling them
        "not recreated" reads like a loss when nothing was lost."""
        response, _ = self._restore_run(
            {"applied": 1,
             "skipped": [
                 {"who": "Site Members",
                  "reason": "no email on the grant (group or system "
                            "principal); it re-applies by inheritance"},
                 {"who": "Site Owners",
                  "reason": "no email on the grant (group or system "
                            "principal); it re-applies by inheritance"},
             ],
             "failed": []}
        )

        data = parse(response)
        assert "warnings" not in data


# ---------------------------------------------------------------
# Restoring a real SharePoint version history
# ---------------------------------------------------------------
class TestVersionSortKey:
    def test_numeric_order_not_string_order(self):
        """"10.0" sorts AFTER "9.0". String ordering would put it
        first and replay the versions in the wrong sequence."""
        ids = ["10.0", "9.0", "2.0", "1.0"]
        assert sorted(ids, key=fa._version_sort_key) == [
            "1.0",
            "2.0",
            "9.0",
            "10.0",
        ]

    def test_unparseable_labels_sort_last_without_raising(self):
        ids = ["2.0", "draft", "1.0"]
        ordered = sorted(ids, key=fa._version_sort_key)
        assert ordered[0] == "1.0"
        assert ordered[-1] == "draft"


class TestRebuildVersionHistory:
    META = {
        "archiveId": "AID1",
        "fileName": "report.docx",
        "versions": [
            {
                "versionId": "3.0",
                "status": "archived",
                "blobPath": "b/3",
                "sha256": None,
                "lastModified": "2026-03-01T10:00:00Z",
                "modifiedBy": "Ada",
            },
            {
                "versionId": "1.0",
                "status": "archived",
                "blobPath": "b/1",
                "sha256": None,
            },
            {
                "versionId": "2.0",
                "status": "archived",
                "blobPath": "b/2",
                "sha256": None,
            },
            {
                "versionId": "0.9",
                "status": "failed",
                "error": "gone",
            },
        ],
    }

    def _run(self, meta=None, download=None, put=None):
        uploads = []

        def fake_put(url, **kw):
            uploads.append(kw.get("data"))
            r = mock.Mock(status_code=200)
            r.json.return_value = {"id": "NEW1", "size": 10}
            r.raise_for_status = mock.Mock()
            return r

        with mock.patch.object(
            fa,
            "_download_file_archive",
            side_effect=download
            or (lambda path: f"bytes-{path}".encode()),
        ), mock.patch.object(
            fa.requests, "put", side_effect=put or fake_put
        ), mock.patch.object(
            fa, "_annotate_rebuilt_versions"
        ):
            item, report = fa._rebuild_version_history(
                "PARENT1",
                "report.docx",
                meta or self.META,
                b"CURRENT",
            )

        return item, report, uploads

    def test_versions_are_replayed_oldest_first(self):
        """SharePoint builds history one upload at a time, so the
        order of the PUTs IS the resulting history."""
        _item, _report, uploads = self._run()

        assert uploads == [
            b"bytes-b/1",
            b"bytes-b/2",
            b"bytes-b/3",
            b"CURRENT",
        ]

    def test_the_current_content_is_written_last(self):
        """So the file holds the right bytes even if an older version
        failed."""
        _item, _report, uploads = self._run()

        assert uploads[-1] == b"CURRENT"

    def test_only_archived_versions_are_replayed(self):
        _item, report, uploads = self._run()

        # 3 archived + the current one. The "failed" version is not
        # replayed.
        assert report["rebuilt"] == 3
        assert len(uploads) == 4

    def test_a_corrupt_version_is_skipped_not_written(self):
        meta = {
            "fileName": "report.docx",
            "versions": [{
                "versionId": "1.0",
                "status": "archived",
                "blobPath": "b/1",
                "sha256": "expected-hash",
            }],
        }

        _item, report, uploads = self._run(meta=meta)

        assert report["rebuilt"] == 0
        assert "mismatch" in report["failed"][0]["error"]
        # Only the current version was written.
        assert uploads == [b"CURRENT"]

    def test_an_unreadable_version_does_not_stop_the_rest(self):
        def flaky(path):
            if path == "b/2":
                raise RuntimeError("blob gone")
            return f"bytes-{path}".encode()

        _item, report, uploads = self._run(download=flaky)

        assert report["rebuilt"] == 2
        assert report["failed"][0]["versionId"] == "2.0"
        assert b"CURRENT" in uploads

    def test_a_file_with_no_archived_versions_writes_once(self):
        meta = {"fileName": "report.docx", "versions": []}

        _item, report, uploads = self._run(meta=meta)

        assert report["rebuilt"] == 0
        assert uploads == [b"CURRENT"]


class TestRestoreRebuildsHistory:
    META = {
        "archiveId": "AID1",
        "state": "SourceRecycled",
        "fileName": "report.docx",
        "parentId": "P1",
        "blobPath": "blobs/AID1/report.docx",
        "versions": [
            {"versionId": "1.0", "status": "archived", "blobPath": "b/1"},
            {"versionId": "2.0", "status": "archived", "blobPath": "b/2"},
        ],
    }

    def _run(self, body=None, meta=None):
        probe = mock.Mock(status_code=404)

        with mock.patch.object(
            fa, "_read_meta", return_value=dict(meta or self.META)
        ), mock.patch.object(
            fa, "_download_file_archive", return_value=b"bytes"
        ), mock.patch.object(
            fa, "_write_meta", side_effect=lambda m: m
        ), mock.patch.object(
            fa.requests, "get", return_value=probe
        ), mock.patch.object(
            fa,
            "_rebuild_version_history",
            return_value=(
                {"id": "NEW1", "size": 10},
                {"rebuilt": 2, "failed": []},
            ),
        ) as rebuild, mock.patch.object(
            fa.requests, "put"
        ) as plain_put:
            response = fa.restorefile(
                make_request(body=body or {"archive_id": "AID1"})
            )

        return response, rebuild, plain_put

    def test_history_is_rebuilt_by_default(self):
        """A file that comes back with its history silently flattened
        is the worse surprise."""
        response, rebuild, plain_put = self._run()

        rebuild.assert_called_once()
        plain_put.assert_not_called()
        assert parse(response)["versionHistoryRebuilt"] == 2

    def test_it_can_be_turned_off(self):
        response, rebuild, plain_put = self._run(
            {"archive_id": "AID1", "rebuild_history": False}
        )

        rebuild.assert_not_called()
        assert parse(response)["versionHistoryRebuilt"] == 0

    def test_a_string_false_is_honoured(self):
        _response, rebuild, _put = self._run(
            {"archive_id": "AID1", "rebuild_history": "false"}
        )

        rebuild.assert_not_called()

    def test_an_archive_with_no_versions_takes_the_simple_path(self):
        meta = dict(self.META, versions=[])

        _response, rebuild, plain_put = self._run(meta=meta)

        rebuild.assert_not_called()
        plain_put.assert_called_once()

    def test_the_note_explains_what_could_not_be_preserved(self):
        """Dates and authors cannot come back, and saying so is the
        whole point of the note."""
        response, _rebuild, _put = self._run()

        notes = " ".join(parse(response)["notes"])
        assert "version history" in notes
        assert "original dates" in notes

    def test_failures_are_warned_about(self):
        probe = mock.Mock(status_code=404)

        with mock.patch.object(
            fa, "_read_meta", return_value=dict(self.META)
        ), mock.patch.object(
            fa, "_download_file_archive", return_value=b"bytes"
        ), mock.patch.object(
            fa, "_write_meta", side_effect=lambda m: m
        ), mock.patch.object(
            fa.requests, "get", return_value=probe
        ), mock.patch.object(
            fa,
            "_rebuild_version_history",
            return_value=(
                {"id": "NEW1", "size": 10},
                {
                    "rebuilt": 1,
                    "failed": [{"versionId": "2.0", "error": "boom"}],
                },
            ),
        ):
            response = fa.restorefile(
                make_request(body={"archive_id": "AID1"})
            )

        data = parse(response)
        assert any(
            "could not be written back" in w for w in data["warnings"]
        )


class TestRestoreIsSiteAware:
    """Regression: restorefile ignored the sidecar's sitePath and always
    looked on the DEFAULT site, so every cross-site restore 404'd. Hit on
    real data - 21 GRC files failed in a row."""

    META = {
        "archiveId": "AID1",
        "state": "SourceRecycled",
        "fileName": "report.docx",
        "parentId": "PARENT_ON_OTHER_SITE",
        "blobPath": "blobs/AID1/report.docx",
        "sha256": None,
        "sitePath": "/sites/OtherSite",
    }

    def _run(self, meta):
        seen = {"get": [], "put": []}

        probe = mock.Mock(status_code=404)
        upload = mock.Mock(status_code=200)
        upload.json.return_value = {"id": "NEW1", "size": 10}
        upload.raise_for_status = mock.Mock()

        def fake_get(url, **kw):
            seen["get"].append(url)
            return probe

        def fake_put(url, **kw):
            seen["put"].append(url)
            return upload

        with mock.patch.object(fa, "_read_meta", return_value=dict(meta)),              mock.patch.object(
                 fa, "_download_file_archive", return_value=b"bytes"
             ),              mock.patch.object(fa, "_write_meta", side_effect=lambda m: m),              mock.patch.object(fa, "_recycle_item") as recycle,              mock.patch.object(fa.requests, "get", side_effect=fake_get),              mock.patch.object(fa.requests, "put", side_effect=fake_put),              mock.patch.object(
                 fa,
                 "get_site_id",
                 side_effect=lambda p=None: (
                     "OTHER_SITE_ID" if p else "DEFAULT_SITE_ID"
                 ),
             ):
            response = fa.restorefile(
                make_request(body={"archive_id": "AID1"})
            )

        return response, seen, recycle

    def test_the_probe_targets_the_archived_site(self):
        _r, seen, _recycle = self._run(self.META)

        assert any("OTHER_SITE_ID" in u for u in seen["get"])
        assert not any("DEFAULT_SITE_ID" in u for u in seen["get"])

    def test_the_upload_targets_the_archived_site(self):
        _r, seen, _recycle = self._run(self.META)

        assert seen["put"], "no upload was attempted"
        assert "OTHER_SITE_ID" in seen["put"][0]

    def test_the_stub_is_recycled_on_that_site_too(self):
        meta = dict(self.META, stubId="STUB1")
        _r, _seen, recycle = self._run(meta)

        assert recycle.call_args.kwargs["site_path"] == "/sites/OtherSite"

    def test_a_sidecar_without_a_sitepath_uses_the_default(self):
        """Archives written before multi-site have no sitePath, and the
        default site is the right answer for them."""
        meta = dict(self.META)
        del meta["sitePath"]

        _r, seen, _recycle = self._run(meta)

        assert any("DEFAULT_SITE_ID" in u for u in seen["get"])


class TestEveryWriteIsSiteAware:
    """This bug has now appeared three times: restorefile, then
    previewarchive and restorearchiveversion, then the command set
    itself. Each one defaulted to the configured site and 404'd on a
    file archived from anywhere else - hit on real data from the GRC
    site. One test per endpoint that writes to SharePoint.
    """

    META = {
        "archiveId": "AID1",
        "state": "SourceRecycled",
        "fileName": "report.docx",
        "parentId": "PARENT1",
        "blobPath": "blobs/AID1/report.docx",
        "sitePath": "/sites/OtherSite",
        "versions": [{
            "versionId": "2.0",
            "status": "archived",
            "blobPath": "b/2",
            "sha256": None,
        }],
    }

    def _site_ids(self):
        return mock.patch.object(
            fa,
            "get_site_id",
            side_effect=lambda p=None: (
                "OTHER_SITE_ID" if p else "DEFAULT_SITE_ID"
            ),
        )

    def test_restorearchiveversion_targets_the_archived_site(self):
        seen = []
        probe = mock.Mock(status_code=404)
        upload = mock.Mock(status_code=200)
        upload.json.return_value = {"id": "NEW1", "size": 10}
        upload.raise_for_status = mock.Mock()

        with mock.patch.object(fa, "_read_meta", return_value=dict(self.META)), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=b"bytes"
             ), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa.requests, "get",
                 side_effect=lambda url, **kw: (seen.append(url), probe)[1],
             ), \
             mock.patch.object(
                 fa.requests, "put",
                 side_effect=lambda url, **kw: (seen.append(url), upload)[1],
             ), \
             self._site_ids():
            response = fa.restorearchiveversion(
                make_request(
                    body={"archive_id": "AID1", "version_id": "2.0"}
                )
            )

        assert response.status_code == 200
        assert seen, "no SharePoint call was made"
        assert all("OTHER_SITE_ID" in u for u in seen)
        assert not any("DEFAULT_SITE_ID" in u for u in seen)

    def test_previewarchive_office_path_targets_that_site(self):
        """The Office preview writes a temp file into the library the
        archive came from."""
        meta = dict(self.META, fileName="report.docx")
        seen = []

        upload = mock.Mock(status_code=200)
        upload.json.return_value = {"id": "PREVIEW1"}
        upload.raise_for_status = mock.Mock()

        preview = mock.Mock(status_code=200)
        preview.json.return_value = {"getUrl": "https://office/embed"}
        preview.raise_for_status = mock.Mock()

        with mock.patch.object(fa, "_read_meta", return_value=meta), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=b"bytes"
             ), \
             mock.patch.object(
                 fa.requests, "put",
                 side_effect=lambda url, **kw: (seen.append(url), upload)[1],
             ), \
             mock.patch.object(
                 fa.requests, "post",
                 side_effect=lambda url, **kw: (seen.append(url), preview)[1],
             ), \
             self._site_ids():
            fa.previewarchive(
                make_request(
                    method="GET",
                    params={"archive_id": "AID1", "mode": "office"},
                )
            )

        assert seen, "no SharePoint call was made"
        assert all("OTHER_SITE_ID" in u for u in seen)

    def test_an_archive_with_no_sitepath_still_uses_the_default(self):
        """Archives written before multi-site have no sitePath, and
        the default site is the right answer for those."""
        meta = dict(self.META)
        del meta["sitePath"]

        seen = []
        probe = mock.Mock(status_code=404)
        upload = mock.Mock(status_code=200)
        upload.json.return_value = {"id": "NEW1", "size": 10}
        upload.raise_for_status = mock.Mock()

        with mock.patch.object(fa, "_read_meta", return_value=meta), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=b"bytes"
             ), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa.requests, "get",
                 side_effect=lambda url, **kw: (seen.append(url), probe)[1],
             ), \
             mock.patch.object(
                 fa.requests, "put",
                 side_effect=lambda url, **kw: (seen.append(url), upload)[1],
             ), \
             self._site_ids():
            fa.restorearchiveversion(
                make_request(
                    body={"archive_id": "AID1", "version_id": "2.0"}
                )
            )

        assert any("DEFAULT_SITE_ID" in u for u in seen)

    def test_archivefile_accepts_a_site_path_from_the_caller(self):
        """The command set sends it; without that, archiving from any
        non-default site 404s on the item lookup."""
        seen = {}

        with mock.patch.object(
            fa, "_get_item",
            side_effect=lambda i, site_path=None: (
                seen.update(site_path=site_path),
                SAMPLE_ITEM,
            )[1],
        ):
            fa.archivefile(
                make_request(
                    body={
                        "item_id": "ITEM123",
                        "dry_run": True,
                        "site_path": "/sites/OtherSite",
                    }
                )
            )

        assert seen["site_path"] == "/sites/OtherSite"


class TestSharedViewerUrl:
    def test_every_stub_points_at_the_same_viewer(self):
        """One viewer serves all sites: archive ids are globally
        unique, so a per-site page would just mean more deployment."""
        a = fa._viewer_url("AID1")
        b = fa._viewer_url("AID2")

        assert a.rsplit("?", 1)[0] == b.rsplit("?", 1)[0]
        assert a.endswith("?aid=AID1")

    def test_the_stub_body_carries_that_url(self):
        body = fa._stub_contents("AID1").decode("utf-8")

        assert "[InternetShortcut]" in body
        assert "aid=AID1" in body


# ---------------------------------------------------------------
# archivesite — the whole site, one file at a time
# ---------------------------------------------------------------
class TestArchiveSite:
    DRIVES = [{"id": "DRIVE1", "name": "Documents"}]

    def _setup(self, items, drives=None):
        drives_response = mock.Mock(status_code=200)
        drives_response.json.return_value = {
            "value": drives if drives is not None else self.DRIVES
        }
        drives_response.raise_for_status = mock.Mock()
        return [drives_response, _delta_page(items)]

    def _run(self, items, body=None, archive_results=None):
        """archive_results, when given, is a list of (status, payload)
        returned by successive _archive_one_item calls."""
        responses = self._setup(items)

        patches = [
            mock.patch.object(fa.requests, "get", side_effect=responses)
        ]

        if archive_results is not None:
            patches.append(
                mock.patch.object(
                    fa,
                    "_archive_one_item",
                    side_effect=archive_results,
                )
            )

        with contextlib.ExitStack() as stack:
            for patch in patches:
                stack.enter_context(patch)
            return fa.archivesite(make_request(body=body or {}))

    # --- dry run ---

    def test_dry_run_is_the_default(self):
        data = parse(self._run([_file("a.docx", 5000)]))

        assert data["dryRun"] is True
        assert "nothing was copied" in data["message"].lower()

    def test_dry_run_writes_nothing(self):
        with mock.patch.object(fa, "_archive_one_item") as archive:
            self._run([_file("a.docx", 5000)])

        archive.assert_not_called()

    def test_dry_run_returns_the_manifest(self):
        items = [_file("a.docx", 5000), _file("b.docx", 6000)]
        data = parse(self._run(items))

        assert data["matchingFiles"] == 2
        assert {f["name"] for f in data["files"]} == {"a.docx", "b.docx"}
        assert data["totalBytes"] == 11000

    def test_filters_apply_to_the_site_run(self):
        items = [
            _file("old.docx", 5_000_000, days_old=800),
            _file("new.docx", 5_000_000, days_old=2),
        ]
        data = parse(self._run(items, {"min_age_days": 365}))

        assert data["matchingFiles"] == 1
        assert data["files"][0]["name"] == "old.docx"

    def test_stubs_are_never_in_scope(self):
        items = [_file("a.docx.url", 175), _file("b.docx", 5000)]
        data = parse(self._run(items))

        assert data["matchingFiles"] == 1
        assert data["files"][0]["name"] == "b.docx"

    # --- the cap ---

    def test_max_files_caps_the_selection(self):
        items = [_file(f"f{i}.docx", 1000) for i in range(30)]
        data = parse(self._run(items, {"max_files": 5}))

        assert data["matchingFiles"] == 30
        assert data["selectedFiles"] == 5
        assert len(data["files"]) == 5

    def test_going_over_the_cap_is_warned_about(self):
        """A silently truncated site run is worse than a loud one."""
        items = [_file(f"f{i}.docx", 1000) for i in range(30)]
        data = parse(self._run(items, {"max_files": 5}))

        assert any("max_files" in w for w in data["warnings"])
        assert any("230 seconds" in w for w in data["warnings"])

    # --- execution ---

    def test_each_matching_file_is_archived(self):
        items = [_file("a.docx", 5000), _file("b.docx", 6000)]
        ok = (200, {"status": "ok", "archiveId": "AID", "state": "SourceRecycled"})

        data = parse(
            self._run(items, {"dry_run": False}, archive_results=[ok, ok])
        )

        assert data["dryRun"] is False
        assert data["archived"] == 2
        assert data["failed"] == 0

    def test_one_failure_does_not_stop_the_rest(self):
        """A locked file is normal at site scale - 423 was hit on real
        data - and must not cost the whole run."""
        items = [
            _file("a.docx", 1000),
            _file("locked.docx", 2000),
            _file("c.docx", 3000),
        ]
        results = [
            (200, {"status": "ok", "archiveId": "A1"}),
            (500, {"status": "error", "message": "Recycle failed (423)"}),
            (200, {"status": "ok", "archiveId": "A3"}),
        ]

        data = parse(
            self._run(items, {"dry_run": False}, archive_results=results)
        )

        assert data["archived"] == 2
        assert data["failed"] == 1

        failed = [r for r in data["results"] if r["status"] == "failed"]
        assert failed[0]["name"] == "locked.docx"
        assert "423" in failed[0]["error"]

    def test_failures_are_warned_about_as_untouched(self):
        items = [_file("locked.docx", 1000)]
        results = [(500, {"status": "error", "message": "423"})]

        data = parse(
            self._run(items, {"dry_run": False}, archive_results=results)
        )

        assert any("left untouched" in w for w in data["warnings"])

    def test_an_exception_per_file_is_contained(self):
        items = [_file("a.docx", 1000), _file("b.docx", 2000)]
        results = [
            RuntimeError("graph exploded"),
            (200, {"status": "ok", "archiveId": "A2"}),
        ]

        data = parse(
            self._run(items, {"dry_run": False}, archive_results=results)
        )

        assert data["failed"] == 1
        assert data["archived"] == 1
        assert "graph exploded" in data["results"][0]["error"]

    def test_include_versions_is_passed_through(self):
        items = [_file("a.docx", 1000)]
        captured = {}

        def capture(item, site_path, include_versions):
            captured["include_versions"] = include_versions
            captured["site_path"] = site_path
            return 200, {"status": "ok", "archiveId": "A1"}

        self._run(
            items,
            {
                "dry_run": False,
                "include_versions": False,
                "site_path": "/sites/TestB",
            },
            archive_results=capture,
        )

        assert captured["include_versions"] is False
        assert captured["site_path"] == "/sites/TestB"

    def test_the_site_path_is_echoed_back(self):
        data = parse(
            self._run(
                [_file("a.docx", 1000)], {"site_path": "/sites/TestB"}
            )
        )

        assert data["sitePath"] == "/sites/TestB"

    def test_a_broken_library_is_reported_not_fatal(self):
        drives = [
            {"id": "DRIVE1", "name": "Documents"},
            {"id": "DRIVE2", "name": "Broken"},
        ]
        drives_response = mock.Mock(status_code=200)
        drives_response.json.return_value = {"value": drives}
        drives_response.raise_for_status = mock.Mock()

        with mock.patch.object(
            fa.requests,
            "get",
            side_effect=[
                drives_response,
                _delta_page([_file("a.docx", 1000)]),
                RuntimeError("permission denied"),
            ],
        ):
            response = fa.archivesite(make_request(body={}))

        data = parse(response)
        assert response.status_code == 200
        assert data["matchingFiles"] == 1
        assert "permission denied" in data["scanErrors"][0]["error"]


# ---------------------------------------------------------------
# Graph lists the current version among the "versions"
# ---------------------------------------------------------------
class TestCurrentVersionIsExcluded:
    """Graph's /versions includes the current version but refuses to
    serve its bytes:

        GET /versions/{current}/content
        -> 400 "You cannot get the content of the current version"

    Hit on real data: every archive reported one failed version.
    """

    GRAPH_VERSIONS = [
        {"id": "3.0", "size": 20268},  # the current version
        {"id": "2.0", "size": 20171},
        {"id": "1.0", "size": 19825},
    ]

    @pytest.fixture(autouse=True)
    def _use_the_real_lister(self):
        """The global fixture stubs _list_item_versions; this class is
        testing that function itself, so put the real one back."""
        with mock.patch.object(
            fa, "_list_item_versions", fa._list_item_versions.__wrapped__
            if hasattr(fa._list_item_versions, "__wrapped__")
            else _REAL_LIST_ITEM_VERSIONS
        ):
            yield

    def _listing(self, payload):
        response = mock.Mock(status_code=200)
        response.json.return_value = {"value": payload}
        response.raise_for_status = mock.Mock()
        return response

    def test_the_current_version_is_dropped(self):
        with mock.patch.object(
            fa.requests, "get", return_value=self._listing(self.GRAPH_VERSIONS)
        ):
            versions = fa._list_item_versions("ITEM123", 20268)

        assert [v["id"] for v in versions] == ["2.0", "1.0"]

    def test_a_single_version_file_yields_no_prior_versions(self):
        """One save = current only = nothing prior to archive."""
        with mock.patch.object(
            fa.requests,
            "get",
            return_value=self._listing([{"id": "1.0", "size": 500}]),
        ):
            assert fa._list_item_versions("ITEM123", 500) == []

    def test_mismatched_size_keeps_the_whole_list(self):
        """Rather than guess, keep everything - a wrongly dropped
        version is silent history loss."""
        with mock.patch.object(
            fa.requests, "get", return_value=self._listing(self.GRAPH_VERSIONS)
        ):
            versions = fa._list_item_versions("ITEM123", 999999)

        assert [v["id"] for v in versions] == ["3.0", "2.0", "1.0"]

    def test_no_size_given_still_drops_the_head(self):
        with mock.patch.object(
            fa.requests, "get", return_value=self._listing(self.GRAPH_VERSIONS)
        ):
            versions = fa._list_item_versions("ITEM123")

        assert [v["id"] for v in versions] == ["2.0", "1.0"]

    def test_empty_listing_is_safe(self):
        with mock.patch.object(
            fa.requests, "get", return_value=self._listing([])
        ):
            assert fa._list_item_versions("ITEM123", 100) == []

    def test_the_current_version_is_never_fetched_as_a_version(self):
        """The regression itself: no call to /versions/3.0/content."""
        uploads = []
        fetched = []

        def record(item_id, version_id, site_path=None):
            fetched.append(version_id)
            return b"version-bytes"

        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa,
                 "_upload_file_archive",
                 side_effect=lambda path, data: uploads.append(path),
             ), \
             mock.patch.object(
                 fa,
                 "_download_file_archive",
                 side_effect=lambda path: (
                     FILE_BYTES
                     if "/versions/" not in path
                     else b"version-bytes"
                 ),
             ), \
             mock.patch.object(
                 fa, "_upload_stub", return_value={"id": "STUB1"}
             ), \
             mock.patch.object(
                 fa, "_patch_stub_columns", return_value={"patched": True}
             ), \
             mock.patch.object(fa, "_recycle_item", return_value=True), \
             mock.patch.object(
                 fa.requests,
                 "get",
                 return_value=self._listing(
                     [
                         {"id": "3.0", "size": 2048},
                         {"id": "2.0", "size": 1024},
                     ]
                 ),
             ), \
             mock.patch.object(
                 fa, "_download_version_bytes", side_effect=record
             ):
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        data = parse(response)
        assert "3.0" not in fetched
        assert fetched == ["2.0"]
        assert data["versionsFailed"] == 0
        assert data["versionCount"] == 1


# ---------------------------------------------------------------
# A failed archive must not leave a stub behind
# ---------------------------------------------------------------
class TestStubRollbackOnFailure:
    """Seen on real data: the recycle step hit 423 resourceLocked,
    leaving Document.docx AND Document.docx.url in the library with
    a Failed archive behind the stub.
    """

    def _run(self, recycle_side_effect, stub_recycle_ok=True):
        recycled = []

        def recycle(item_id, site_path=None):
            # The stub rollback reuses _recycle_item, so tell the two
            # calls apart by the id.
            if item_id == "STUB1":
                recycled.append("stub")
                if not stub_recycle_ok:
                    raise RuntimeError("stub recycle failed")
                return True
            recycled.append("original")
            if recycle_side_effect:
                raise recycle_side_effect
            return True

        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa, "_upload_file_archive"), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa, "_upload_stub", return_value={"id": "STUB1"}
             ), \
             mock.patch.object(
                 fa, "_patch_stub_columns", return_value={"patched": True}
             ), \
             mock.patch.object(
                 fa, "_recycle_item", side_effect=recycle
             ):
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        return response, recycled

    def test_locked_original_rolls_the_stub_back(self):
        response, recycled = self._run(
            RuntimeError("Recycle failed (423): resourceLocked")
        )
        data = parse(response)

        assert response.status_code == 500
        assert "423" in data["message"]
        assert data["stubRolledBack"] is True
        assert recycled == ["original", "stub"]

    def test_the_original_is_reported_as_intact(self):
        """It is only ever recycled last, so a throw cannot have
        taken it."""
        response, _ = self._run(RuntimeError("boom"))

        assert parse(response)["originalIntact"] is True

    def test_a_failed_rollback_is_surfaced_not_swallowed(self):
        response, recycled = self._run(
            RuntimeError("Recycle failed (423)"), stub_recycle_ok=False
        )
        data = parse(response)

        assert data["stubRolledBack"] is False
        assert any("by hand" in w for w in data["warnings"])
        # The real failure is still the headline.
        assert "423" in data["message"]

    def test_rollback_does_not_mask_the_original_error(self):
        response, _ = self._run(
            RuntimeError("the real problem"), stub_recycle_ok=False
        )

        assert "the real problem" in parse(response)["message"]

    def test_no_stub_yet_means_nothing_to_roll_back(self):
        """A failure before the stub exists must not try to recycle
        a stub that was never created."""
        recycled = []

        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa, "_upload_file_archive"), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa,
                 "_upload_stub",
                 side_effect=RuntimeError("stub upload failed"),
             ), \
             mock.patch.object(
                 fa,
                 "_recycle_item",
                 side_effect=lambda i, **kw: recycled.append(i),
             ):
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        assert response.status_code == 500
        assert recycled == []
        assert parse(response)["stubRolledBack"] is None

    def test_the_failure_is_recorded_on_the_sidecar(self):
        saved = {}

        def capture(meta):
            saved.update(meta)
            return meta

        def recycle(item_id, site_path=None):
            if item_id == "STUB1":
                return True
            raise RuntimeError("Recycle failed (423)")

        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=capture), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa, "_upload_file_archive"), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa, "_upload_stub", return_value={"id": "STUB1"}
             ), \
             mock.patch.object(
                 fa, "_patch_stub_columns", return_value={"patched": True}
             ), \
             mock.patch.object(
                 fa, "_recycle_item", side_effect=recycle
             ):
            fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        assert saved["state"] == fa.STATE_FAILED
        assert saved["stubRolledBack"] is True
        assert "423" in saved["error"]


# ---------------------------------------------------------------
# Resolving which blob a request wants
# ---------------------------------------------------------------
ARCHIVE_WITH_VERSIONS = {
    "archiveId": "AID1",
    "fileName": "report.docx",
    "blobPath": "blobs/AID1/report.docx",
    "origSize": 2048,
    "parentId": "PARENT456",
    "state": "SourceRecycled",
    "versions": [
        {
            "versionId": "3.0",
            "status": "archived",
            "blobPath": "blobs/AID1/versions/3_0_report.docx",
            "sha256": "hash30",
            "bytesCopied": 1500,
            "lastModified": "2026-02-01T10:00:00Z",
            "modifiedBy": "Ada",
        },
        {
            "versionId": "2.0",
            "status": "failed",
            "error": "version content gone",
        },
    ],
}


class TestResolveArchiveTarget:
    def test_no_version_id_resolves_the_current_blob(self):
        path, label, size, err = fa._resolve_archive_target(
            ARCHIVE_WITH_VERSIONS
        )

        assert path == "blobs/AID1/report.docx"
        assert label == "current"
        assert size == 2048
        assert err is None

    def test_version_id_resolves_that_versions_blob(self):
        path, label, size, err = fa._resolve_archive_target(
            ARCHIVE_WITH_VERSIONS, "3.0"
        )

        assert path == "blobs/AID1/versions/3_0_report.docx"
        assert label == "v3.0"
        assert size == 1500
        assert err is None

    def test_unknown_version_is_an_error_not_a_fallback(self):
        """Serving the current bytes under a version's name would be
        worse than a 404."""
        path, _label, _size, err = fa._resolve_archive_target(
            ARCHIVE_WITH_VERSIONS, "99.0"
        )

        assert path is None
        assert "not in this archive" in err

    def test_a_failed_version_cannot_be_served(self):
        path, _label, _size, err = fa._resolve_archive_target(
            ARCHIVE_WITH_VERSIONS, "2.0"
        )

        assert path is None
        assert "not archived successfully" in err
        assert "version content gone" in err

    def test_version_id_is_compared_as_a_string(self):
        """JSON may hand back 3.0 as a float."""
        path, _label, _size, err = fa._resolve_archive_target(
            ARCHIVE_WITH_VERSIONS, 3.0
        )

        assert err is None
        assert path == "blobs/AID1/versions/3_0_report.docx"

    def test_archive_with_no_versions_rejects_any_version_id(self):
        path, _label, _size, err = fa._resolve_archive_target(
            {"archiveId": "A2", "fileName": "x.txt"}, "1.0"
        )

        assert path is None
        assert err is not None


class TestVersionedFileName:
    def test_version_is_folded_in_before_the_extension(self):
        assert (
            fa._versioned_file_name("report.docx", "3.0")
            == "report_v3.0.docx"
        )

    def test_file_without_an_extension(self):
        assert (
            fa._versioned_file_name("README", "2.0") == "README_v2.0"
        )

    def test_only_the_last_dot_is_treated_as_the_extension(self):
        assert (
            fa._versioned_file_name("archive.tar.gz", "1.0")
            == "archive.tar_v1.0.gz"
        )

    def test_never_collides_with_the_live_file_name(self):
        name = "report.docx"
        assert fa._versioned_file_name(name, "3.0") != name


# ---------------------------------------------------------------
# downloadarchive — per-version SAS
# ---------------------------------------------------------------
class TestDownloadArchiveVersions:
    def _sas_patches(self):
        return mock.patch.multiple(
            fa,
            get_adls_client=mock.DEFAULT,
            generate_file_sas=mock.DEFAULT,
        )

    def _run(self, params):
        with mock.patch.object(
            fa, "_read_meta", return_value=dict(ARCHIVE_WITH_VERSIONS)
        ), mock.patch.object(fa, "get_adls_client") as adls, \
             mock.patch.object(
                 fa, "generate_file_sas", return_value="sig=fake"
             ):
            adls.return_value.account_name = "testacct"
            adls.return_value.credential.account_key = "key"
            return fa.downloadarchive(
                make_request(method="GET", params=params)
            )

    def test_current_version_still_works(self):
        response = self._run({"archive_id": "AID1"})
        data = parse(response)

        assert response.status_code == 200
        assert data["which"] == "current"
        assert data["fileName"] == "report.docx"
        assert "blobs/AID1/report.docx" in data["downloadUrl"]

    def test_a_version_gets_its_own_blob_url(self):
        response = self._run(
            {"archive_id": "AID1", "version_id": "3.0"}
        )
        data = parse(response)

        assert response.status_code == 200
        assert data["which"] == "v3.0"
        assert data["versionId"] == "3.0"
        assert data["size"] == 1500
        assert "versions/3_0_report.docx" in data["downloadUrl"]

    def test_the_download_is_named_for_the_version(self):
        """So a user does not end up with two files called
        report.docx."""
        data = parse(
            self._run({"archive_id": "AID1", "version_id": "3.0"})
        )

        assert data["fileName"] == "report_v3.0.docx"

    def test_unknown_version_404s(self):
        response = self._run(
            {"archive_id": "AID1", "version_id": "99.0"}
        )

        assert response.status_code == 404
        assert "not in this archive" in parse(response)["message"]

    def test_failed_version_404s_rather_than_serving_current(self):
        response = self._run(
            {"archive_id": "AID1", "version_id": "2.0"}
        )

        assert response.status_code == 404


# ---------------------------------------------------------------
# previewarchive — per-version
# ---------------------------------------------------------------
class TestPreviewArchiveVersions:
    def test_unknown_version_404s_before_any_work(self):
        with mock.patch.object(
            fa, "_read_meta", return_value=dict(ARCHIVE_WITH_VERSIONS)
        ), mock.patch.object(
            fa, "_download_file_archive"
        ) as download, mock.patch.object(
            fa, "_upload_file_archive"
        ) as upload:
            response = fa.previewarchive(
                make_request(
                    method="GET",
                    params={"archive_id": "AID1", "version_id": "99.0"},
                )
            )

        assert response.status_code == 404
        download.assert_not_called()
        upload.assert_not_called()

    def test_inline_preview_serves_the_version_blob(self):
        meta = dict(
            ARCHIVE_WITH_VERSIONS,
            fileName="notes.txt",
            blobPath="blobs/AID1/notes.txt",
            versions=[
                {
                    "versionId": "3.0",
                    "status": "archived",
                    "blobPath": "blobs/AID1/versions/3_0_notes.txt",
                    "sha256": "h",
                }
            ],
        )

        with mock.patch.object(fa, "_read_meta", return_value=meta), \
             mock.patch.object(fa, "get_adls_client") as adls, \
             mock.patch.object(
                 fa, "generate_file_sas", return_value="sig=fake"
             ):
            adls.return_value.account_name = "testacct"
            adls.return_value.credential.account_key = "key"
            response = fa.previewarchive(
                make_request(
                    method="GET",
                    params={"archive_id": "AID1", "version_id": "3.0"},
                )
            )

        data = parse(response)
        assert response.status_code == 200
        assert "versions/3_0_notes.txt" in data["embedUrl"]
        assert data["fileName"] == "notes_v3.0.txt"


# ---------------------------------------------------------------
# restorearchiveversion — a version back as its own file
# ---------------------------------------------------------------
class TestRestoreArchiveVersion:
    VERSION_CONTENT = b"older revision bytes"

    def _meta(self):
        meta = dict(ARCHIVE_WITH_VERSIONS)
        meta["versions"] = [
            dict(
                ARCHIVE_WITH_VERSIONS["versions"][0],
                sha256=fa._sha256(self.VERSION_CONTENT),
            ),
            ARCHIVE_WITH_VERSIONS["versions"][1],
        ]
        return meta

    def _run(self, body, probe_status=404, content=None, **over):
        probe = mock.Mock(status_code=probe_status)
        upload = mock.Mock(status_code=200)
        upload.json.return_value = {
            "id": "NEWITEM1",
            "size": 1500,
            "webUrl": "https://sp/report_v3.0.docx",
        }
        upload.raise_for_status = mock.Mock()

        with mock.patch.object(
            fa, "_read_meta", return_value=over.get("meta", self._meta())
        ), mock.patch.object(
            fa,
            "_download_file_archive",
            return_value=content or self.VERSION_CONTENT,
        ), mock.patch.object(
            fa, "_write_meta", side_effect=lambda m: m
        ) as write_meta, mock.patch.object(
            fa.requests, "get", return_value=probe
        ), mock.patch.object(
            fa.requests, "put", return_value=upload
        ) as put:
            response = fa.restorearchiveversion(
                make_request(body=body)
            )

        return response, put, write_meta

    def test_version_comes_back_as_a_new_file(self):
        response, put, _ = self._run(
            {"archive_id": "AID1", "version_id": "3.0"}
        )
        data = parse(response)

        assert response.status_code == 200
        assert data["status"] == "ok"
        assert data["fileName"] == "report_v3.0.docx"
        assert data["originalFileName"] == "report.docx"
        assert data["restoredItemId"] == "NEWITEM1"

    def test_the_live_file_is_never_overwritten(self):
        """The whole point of restoring under a new name."""
        _response, put, _ = self._run(
            {"archive_id": "AID1", "version_id": "3.0"}
        )

        url = put.call_args[0][0]
        assert "report_v3.0.docx" in url
        assert ":/report.docx:" not in url

    def test_hash_is_verified_before_anything_is_written(self):
        _response, put, _ = self._run(
            {"archive_id": "AID1", "version_id": "3.0"},
            content=b"CORRUPTED",
        )

        put.assert_not_called()

    def test_corrupt_version_is_reported_as_a_failure(self):
        response, _put, _ = self._run(
            {"archive_id": "AID1", "version_id": "3.0"},
            content=b"CORRUPTED",
        )

        assert response.status_code == 500
        assert "verification failed" in parse(response)["message"].lower()

    def test_existing_target_is_not_clobbered(self):
        response, put, _ = self._run(
            {"archive_id": "AID1", "version_id": "3.0"},
            probe_status=200,
        )

        assert response.status_code == 409
        assert "already exists" in parse(response)["message"]
        put.assert_not_called()

    def test_unknown_version_404s(self):
        response, put, _ = self._run(
            {"archive_id": "AID1", "version_id": "99.0"}
        )

        assert response.status_code == 404
        put.assert_not_called()

    def test_failed_version_cannot_be_restored(self):
        response, put, _ = self._run(
            {"archive_id": "AID1", "version_id": "2.0"}
        )

        assert response.status_code == 404
        put.assert_not_called()

    def test_missing_version_id_is_rejected(self):
        response = fa.restorearchiveversion(
            make_request(body={"archive_id": "AID1"})
        )

        assert response.status_code == 400
        assert "version_id" in parse(response)["message"]

    def test_missing_archive_id_is_rejected(self):
        response = fa.restorearchiveversion(
            make_request(body={"version_id": "3.0"})
        )

        assert response.status_code == 400
        assert "archive_id" in parse(response)["message"]

    def test_restore_is_recorded_on_the_sidecar(self):
        _response, _put, write_meta = self._run(
            {"archive_id": "AID1", "version_id": "3.0"}
        )

        saved = write_meta.call_args[0][0]
        entry = saved["versionRestores"][-1]

        assert entry["versionId"] == "3.0"
        assert entry["restoredAs"] == "report_v3.0.docx"
        assert entry["restoredItemId"] == "NEWITEM1"

    def test_the_archive_state_machine_is_not_advanced(self):
        """Restoring a version to a new file changes nothing about
        where the archived bytes live."""
        _response, _put, write_meta = self._run(
            {"archive_id": "AID1", "version_id": "3.0"}
        )

        saved = write_meta.call_args[0][0]
        assert saved["state"] == "SourceRecycled"

    def test_a_sidecar_write_failure_does_not_fail_the_restore(self):
        """The file is already back; failing to log it is not fatal."""
        probe = mock.Mock(status_code=404)
        upload = mock.Mock(status_code=200)
        upload.json.return_value = {"id": "NEWITEM1", "size": 1500}
        upload.raise_for_status = mock.Mock()

        with mock.patch.object(
            fa, "_read_meta", return_value=self._meta()
        ), mock.patch.object(
            fa,
            "_download_file_archive",
            return_value=self.VERSION_CONTENT,
        ), mock.patch.object(
            fa, "_write_meta", side_effect=RuntimeError("adls down")
        ), mock.patch.object(
            fa.requests, "get", return_value=probe
        ), mock.patch.object(fa.requests, "put", return_value=upload):
            response = fa.restorearchiveversion(
                make_request(
                    body={"archive_id": "AID1", "version_id": "3.0"}
                )
            )

        assert response.status_code == 200

    def test_archive_without_a_parent_is_rejected_cleanly(self):
        meta = dict(self._meta())
        meta.pop("parentId")

        response, put, _ = self._run(
            {"archive_id": "AID1", "version_id": "3.0"}, meta=meta
        )

        assert response.status_code == 409
        assert "download" in parse(response)["message"].lower()
        put.assert_not_called()


# ---------------------------------------------------------------
# getarchive — viewer field aliases
# ---------------------------------------------------------------
class TestViewerAliases:
    def test_old_sidecar_gets_archivedat_from_recycledat(self):
        """Sidecars written before the rename must still render."""
        meta = {
            "archiveId": "A1",
            "createdOn": "2026-01-01T00:00:00Z",
            "recycledAt": "2026-01-01T00:05:00Z",
            "parentPath": "/drive/root:/Documents",
        }

        out = fa._with_viewer_aliases(meta)

        assert out["archivedAt"] == "2026-01-01T00:05:00Z"
        assert out["sourcePath"] == "/drive/root:/Documents"

    def test_falls_back_to_createdon_when_never_recycled(self):
        meta = {"archiveId": "A1", "createdOn": "2026-01-01T00:00:00Z"}

        assert (
            fa._with_viewer_aliases(meta)["archivedAt"]
            == "2026-01-01T00:00:00Z"
        )

    def test_existing_aliases_are_not_overwritten(self):
        meta = {
            "archiveId": "A1",
            "createdOn": "2026-01-01T00:00:00Z",
            "recycledAt": "2026-01-01T00:05:00Z",
            "archivedAt": "2026-06-06T00:00:00Z",
            "sourcePath": "/explicit",
        }

        out = fa._with_viewer_aliases(meta)

        assert out["archivedAt"] == "2026-06-06T00:00:00Z"
        assert out["sourcePath"] == "/explicit"

    def test_the_stored_sidecar_is_not_mutated(self):
        """A read path must never rewrite the archive record."""
        meta = {"archiveId": "A1", "createdOn": "2026-01-01T00:00:00Z"}

        fa._with_viewer_aliases(meta)

        assert "archivedAt" not in meta

    def test_getarchive_returns_the_aliases(self):
        meta = {
            "archiveId": "A1",
            "state": fa.STATE_SOURCE_RECYCLED,
            "createdOn": "2026-01-01T00:00:00Z",
            "recycledAt": "2026-01-01T00:05:00Z",
            "parentPath": "/drive/root:/Documents",
        }

        with mock.patch.object(fa, "_read_meta", return_value=meta):
            response = fa.getarchive(
                make_request(method="GET", params={"archive_id": "A1"})
            )

        archive = parse(response)["archive"]
        assert archive["archivedAt"] == "2026-01-01T00:05:00Z"
        assert archive["sourcePath"] == "/drive/root:/Documents"

    def test_new_archive_writes_both_names(self):
        """Going forward the sidecar carries the aliases itself."""
        captured = {}
        uploads = []

        def capture(meta):
            captured.update(meta)
            return meta

        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=capture), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa,
                 "_upload_file_archive",
                 side_effect=lambda path, data: uploads.append(path),
             ), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa, "_upload_stub", return_value={"id": "STUB1"}
             ), \
             mock.patch.object(
                 fa, "_patch_stub_columns", return_value={"patched": True}
             ), \
             mock.patch.object(fa, "_recycle_item", return_value=True):
            fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        assert captured["archivedAt"] == captured["createdOn"]
        assert captured["sourcePath"] == captured["parentPath"]


# ---------------------------------------------------------------
# archivefile — reported sizes
# ---------------------------------------------------------------
class TestReportedSizes:
    def test_bytes_copied_is_reported_alongside_orig_size(self):
        """Graph's size and the hashed byte count can disagree.

        The live double-archive produced two runs with the same
        SHA-256 but different reported sizes, because origSize is
        whatever Graph said about the item while the hash covers the
        bytes actually stored. Both are reported so the two can never
        be silently conflated again.
        """
        # Graph claims 2048; the real content is shorter.
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa, "_upload_file_archive"), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa, "_upload_stub", return_value={"id": "STUB1"}
             ), \
             mock.patch.object(
                 fa, "_patch_stub_columns", return_value={"patched": True}
             ), \
             mock.patch.object(fa, "_recycle_item", return_value=True):
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        data = parse(response)
        assert data["origSize"] == 2048
        assert data["bytesCopied"] == len(FILE_BYTES)
        # The hash covers bytesCopied, not origSize.
        assert data["sha256"] == fa._sha256(FILE_BYTES)


# ---------------------------------------------------------------
# archivefile — validation
# ---------------------------------------------------------------
class TestArchiveFileValidation:
    def test_missing_item_id_is_rejected(self):
        response = fa.archivefile(make_request(body={}))
        assert response.status_code == 400
        assert "item_id" in parse(response)["message"]

    def test_folder_is_rejected(self):
        folder = {"id": "F1", "name": "Docs", "folder": {}}

        with mock.patch.object(fa, "_get_item", return_value=folder):
            response = fa.archivefile(
                make_request(body={"item_id": "F1"})
            )

        assert response.status_code == 400
        assert "folder" in parse(response)["message"].lower()

    def test_existing_stub_cannot_be_rearchived(self):
        stub = dict(SAMPLE_ITEM, name="report.docx.url")

        with mock.patch.object(fa, "_get_item", return_value=stub):
            response = fa.archivefile(
                make_request(body={"item_id": "ITEM123"})
            )

        assert response.status_code == 400
        assert "stub" in parse(response)["message"].lower()


# ---------------------------------------------------------------
# archivefile — execution
# ---------------------------------------------------------------
class TestArchiveFileExecute:
    def _patches(self, states, **overrides):
        """Patch the whole IO surface, recording state transitions."""
        cfg = {
            "_get_item": mock.DEFAULT,
            "_download_item_bytes": FILE_BYTES,
            "_download_file_archive": FILE_BYTES,
            "_upload_stub": {"id": "STUB1"},
            "_patch_stub_columns": {"patched": True},
            "_recycle_item": True,
        }
        cfg.update(overrides)

        def record(meta):
            states.append(meta["state"])
            return meta

        return mock.patch.multiple(
            fa,
            _get_item=mock.DEFAULT,
            _write_meta=mock.DEFAULT,
            _upload_file_archive=mock.DEFAULT,
            _download_item_bytes=mock.DEFAULT,
            _download_file_archive=mock.DEFAULT,
            _upload_stub=mock.DEFAULT,
            _patch_stub_columns=mock.DEFAULT,
            _recycle_item=mock.DEFAULT,
        ), record

    def test_happy_path_walks_every_state_in_order(self):
        states = []

        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(
                 fa,
                 "_write_meta",
                 side_effect=lambda m: (states.append(m["state"]), m)[1],
             ), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa, "_upload_file_archive"), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa, "_upload_stub", return_value={"id": "STUB1"}
             ), \
             mock.patch.object(
                 fa, "_patch_stub_columns", return_value={"patched": True}
             ), \
             mock.patch.object(fa, "_recycle_item", return_value=True):
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        data = parse(response)
        assert response.status_code == 200
        assert data["status"] == "ok"
        assert data["state"] == fa.STATE_SOURCE_RECYCLED
        assert states == [
            fa.STATE_PENDING,
            fa.STATE_COPIED,
            fa.STATE_VERSIONS_COPIED,
            fa.STATE_VERIFIED,
            fa.STATE_STUB_WRITTEN,
            fa.STATE_SOURCE_RECYCLED,
        ]

    def test_hash_mismatch_leaves_the_original_in_place(self):
        """The core safety property: no recycle without verification."""
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa, "_upload_file_archive"), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=b"CORRUPTED"
             ), \
             mock.patch.object(fa, "_upload_stub") as upload_stub, \
             mock.patch.object(fa, "_recycle_item") as recycle:
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        data = parse(response)
        assert response.status_code == 500
        assert "verification failed" in data["message"].lower()
        recycle.assert_not_called()
        upload_stub.assert_not_called()

    def test_recycle_happens_after_stub_creation(self):
        order = []

        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa,
                 "_upload_file_archive",
                 side_effect=lambda *a, **kw: order.append("upload_blob"),
             ), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa,
                 "_upload_stub",
                 side_effect=lambda *a, **kw: (
                     order.append("stub"),
                     {"id": "STUB1"},
                 )[1],
             ), \
             mock.patch.object(
                 fa, "_patch_stub_columns", return_value={"patched": True}
             ), \
             mock.patch.object(
                 fa,
                 "_recycle_item",
                 side_effect=lambda *a, **kw: order.append("recycle"),
             ):
            fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        assert order == ["upload_blob", "stub", "recycle"]

    def test_stub_recycles_original_not_a_hard_delete(self):
        """_recycle_item must be called with the original item id."""
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa, "_upload_file_archive"), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa, "_upload_stub", return_value={"id": "STUB1"}
             ), \
             mock.patch.object(
                 fa, "_patch_stub_columns", return_value={"patched": True}
             ), \
             mock.patch.object(fa, "_recycle_item") as recycle:
            fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        # The id is what matters here; site_path defaults to None for
        # a single-site archive.
        assert recycle.call_count == 1
        assert recycle.call_args[0][0] == "ITEM123"

    def test_column_patch_failure_does_not_abort_the_archive(self):
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa, "_download_item_bytes", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa, "_upload_file_archive"), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(
                 fa, "_upload_stub", return_value={"id": "STUB1"}
             ), \
             mock.patch.object(
                 fa,
                 "_patch_stub_columns",
                 return_value={"patched": False, "status_code": 400},
             ), \
             mock.patch.object(fa, "_recycle_item", return_value=True):
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        data = parse(response)
        assert data["status"] == "ok"
        assert data["columnsPatched"] is False

    def test_failure_mid_run_is_persisted_and_sp_untouched(self):
        with mock.patch.object(fa, "_get_item", return_value=SAMPLE_ITEM), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa,
                 "_download_item_bytes",
                 side_effect=RuntimeError("Graph 503"),
             ), \
             mock.patch.object(fa, "_recycle_item") as recycle:
            response = fa.archivefile(
                make_request(
                    body={"item_id": "ITEM123", "dry_run": False}
                )
            )

        data = parse(response)
        assert response.status_code == 500
        assert "Graph 503" in data["message"]
        recycle.assert_not_called()


# ---------------------------------------------------------------
# getarchive
# ---------------------------------------------------------------
class TestGetArchive:
    def test_returns_the_sidecar_metadata(self):
        meta = {
            "archiveId": "AID1",
            "state": fa.STATE_SOURCE_RECYCLED,
            "fileName": "report.docx",
        }

        with mock.patch.object(fa, "_read_meta", return_value=meta):
            response = fa.getarchive(
                make_request("GET", params={"archive_id": "AID1"})
            )

        data = parse(response)
        assert response.status_code == 200
        assert data["archive"]["fileName"] == "report.docx"

    def test_missing_id_is_rejected(self):
        response = fa.getarchive(make_request("GET"))
        assert response.status_code == 400

    def test_unknown_id_is_404(self):
        with mock.patch.object(
            fa, "_read_meta", side_effect=Exception("not found")
        ):
            response = fa.getarchive(
                make_request("GET", params={"archive_id": "NOPE"})
            )

        assert response.status_code == 404


# ---------------------------------------------------------------
# downloadarchive
# ---------------------------------------------------------------
class TestDownloadArchive:
    def test_returns_a_60_minute_read_only_sas(self):
        meta = {
            "archiveId": "AID1",
            "fileName": "report.docx",
            "blobPath": "blobs/AID1/report.docx",
            "origSize": 2048,
        }

        with mock.patch.object(fa, "_read_meta", return_value=meta), \
             mock.patch.object(fa, "generate_file_sas", return_value="sig=x") \
             as gen_sas:
            response = fa.downloadarchive(
                make_request("GET", params={"archive_id": "AID1"})
            )

        data = parse(response)
        assert response.status_code == 200
        assert data["expiresInMinutes"] == 60
        assert "blobs/AID1/report.docx" in data["downloadUrl"]
        assert "sig=x" in data["downloadUrl"]

        kwargs = gen_sas.call_args.kwargs
        assert kwargs["file_system_name"] == "file-archive"
        assert kwargs["permission"].read is True
        assert kwargs["permission"].write is False
        assert kwargs["permission"].delete is False

    def test_missing_id_is_rejected(self):
        response = fa.downloadarchive(make_request("GET"))
        assert response.status_code == 400

    def test_unknown_id_is_404(self):
        with mock.patch.object(
            fa, "_read_meta", side_effect=Exception("not found")
        ):
            response = fa.downloadarchive(
                make_request("GET", params={"archive_id": "NOPE"})
            )

        assert response.status_code == 404


# ---------------------------------------------------------------
# restorefile
# ---------------------------------------------------------------
class TestRestoreFile:
    BASE_META = {
        "archiveId": "AID1",
        "state": "SourceRecycled",
        "fileName": "report.docx",
        "parentId": "PARENT456",
        "blobPath": "blobs/AID1/report.docx",
        "stubId": "STUB1",
    }

    def _meta(self, **overrides):
        meta = dict(self.BASE_META)
        meta["sha256"] = fa._sha256(FILE_BYTES)
        meta.update(overrides)
        return meta

    def test_happy_path_restores_and_removes_stub(self):
        probe = mock.Mock(status_code=404)
        upload = mock.Mock(status_code=200)
        upload.json.return_value = {
            "id": "NEW1",
            "size": len(FILE_BYTES),
            "webUrl": "https://contoso.sharepoint.com/report.docx",
        }

        with mock.patch.object(fa, "_read_meta", return_value=self._meta()), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa.requests, "get", return_value=probe), \
             mock.patch.object(fa.requests, "put", return_value=upload), \
             mock.patch.object(fa, "_recycle_item", return_value=True) \
             as recycle:
            response = fa.restorefile(
                make_request(body={"archive_id": "AID1"})
            )

        data = parse(response)
        assert response.status_code == 200
        assert data["state"] == fa.STATE_RESTORED
        assert data["restoredItemId"] == "NEW1"
        assert data["stubRemoved"] is True
        # The stub id is what matters; site_path rides along for
        # cross-site restores.
        assert recycle.call_count == 1
        assert recycle.call_args[0][0] == "STUB1"

    def test_name_collision_is_409_and_writes_nothing(self):
        probe = mock.Mock(status_code=200)

        # Every downstream IO path is mocked too, so if the collision
        # check is ever removed this fails on the assertions below
        # rather than hanging on a real network call.
        with mock.patch.object(fa, "_read_meta", return_value=self._meta()), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ) as download, \
             mock.patch.object(fa, "_recycle_item") as recycle, \
             mock.patch.object(fa.requests, "get", return_value=probe), \
             mock.patch.object(fa.requests, "put") as put:
            response = fa.restorefile(
                make_request(body={"archive_id": "AID1"})
            )

        data = parse(response)
        assert response.status_code == 409
        assert "already exists" in data["message"]
        # Nothing may be read back, uploaded or recycled on collision.
        put.assert_not_called()
        download.assert_not_called()
        recycle.assert_not_called()

    def test_hash_mismatch_aborts_before_upload(self):
        probe = mock.Mock(status_code=404)

        with mock.patch.object(
            fa, "_read_meta", return_value=self._meta(sha256="deadbeef")
        ), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa, "_write_meta", side_effect=lambda m: m), \
             mock.patch.object(fa, "_recycle_item") as recycle, \
             mock.patch.object(fa.requests, "get", return_value=probe), \
             mock.patch.object(fa.requests, "put") as put:
            response = fa.restorefile(
                make_request(body={"archive_id": "AID1"})
            )

        data = parse(response)
        assert response.status_code == 500
        assert "verification failed" in data["message"].lower()
        # A corrupt blob must not be written back, nor the stub removed.
        put.assert_not_called()
        recycle.assert_not_called()

    def test_already_restored_is_rejected(self):
        with mock.patch.object(
            fa, "_read_meta", return_value=self._meta(state="Restored")
        ):
            response = fa.restorefile(
                make_request(body={"archive_id": "AID1"})
            )

        assert response.status_code == 409
        assert "already restored" in parse(response)["message"]

    def test_incomplete_archive_is_not_restorable(self):
        with mock.patch.object(
            fa, "_read_meta", return_value=self._meta(state="Copied")
        ):
            response = fa.restorefile(
                make_request(body={"archive_id": "AID1"})
            )

        assert response.status_code == 409
        assert "not in a restorable state" in parse(response)["message"]

    def test_missing_id_is_rejected(self):
        response = fa.restorefile(make_request(body={}))
        assert response.status_code == 400

    def test_unknown_id_is_404(self):
        with mock.patch.object(
            fa, "_read_meta", side_effect=Exception("not found")
        ):
            response = fa.restorefile(
                make_request(body={"archive_id": "NOPE"})
            )

        assert response.status_code == 404


# ---------------------------------------------------------------
# setuplibrarycolumns
# ---------------------------------------------------------------
class TestSetupLibraryColumns:
    def _list_response(self):
        r = mock.Mock(status_code=200)
        r.json.return_value = {"id": "LIST1"}
        return r

    def _columns_response(self, existing_names):
        r = mock.Mock(status_code=200)
        r.json.return_value = {
            "value": [{"name": n} for n in existing_names]
        }
        return r

    def test_creates_all_five_on_a_fresh_library(self):
        created = mock.Mock(status_code=201)

        with mock.patch.object(
            fa.requests,
            "get",
            side_effect=[self._list_response(), self._columns_response([])],
        ), mock.patch.object(
            fa.requests, "post", return_value=created
        ) as post:
            response = fa.setuplibrarycolumns(make_request("POST"))

        data = parse(response)
        assert response.status_code == 200
        assert data["status"] == "ok"
        assert len(data["created"]) == 5
        assert data["skipped"] == []
        assert post.call_count == 5

    def test_is_idempotent_when_columns_already_exist(self):
        all_names = [c["name"] for c in fa.ARCHIVE_COLUMNS]

        with mock.patch.object(
            fa.requests,
            "get",
            side_effect=[
                self._list_response(),
                self._columns_response(all_names),
            ],
        ), mock.patch.object(fa.requests, "post") as post:
            response = fa.setuplibrarycolumns(make_request("POST"))

        data = parse(response)
        assert data["created"] == []
        assert len(data["skipped"]) == 5
        post.assert_not_called()

    def test_partial_creation_is_reported(self):
        failed = mock.Mock(status_code=400, text="bad request")

        with mock.patch.object(
            fa.requests,
            "get",
            side_effect=[
                self._list_response(),
                self._columns_response(["ArchiveId"]),
            ],
        ), mock.patch.object(fa.requests, "post", return_value=failed):
            response = fa.setuplibrarycolumns(make_request("POST"))

        data = parse(response)
        assert data["status"] == "partial"
        assert data["skipped"] == ["ArchiveId"]
        assert len(data["failed"]) == 4


# ---------------------------------------------------------------
# CORS preflight
# ---------------------------------------------------------------
class TestCors:
    @pytest.mark.parametrize(
        "handler",
        [
            "archivefile",
            "getarchive",
            "downloadarchive",
            "restorefile",
            "setuplibrarycolumns",
        ],
    )
    def test_options_returns_204_with_cors_headers(self, handler):
        response = getattr(fa, handler)(make_request("OPTIONS"))

        assert response.status_code == 204
        assert response.headers["Access-Control-Allow-Origin"] == "*"
        assert "OPTIONS" in response.headers[
            "Access-Control-Allow-Methods"
        ]


# ---------------------------------------------------------------
# previewarchive
#
# Every test mocks the full IO surface (meta read, blob download,
# Graph upload/preview). A test must fail by assertion in under a
# second, never by hanging on an unmocked network call.
# ---------------------------------------------------------------
class TestPreviewArchive:
    def test_extension_routing(self):
        assert fa._preview_mode_for("report.docx") == "office"
        assert fa._preview_mode_for("Book.xlsx") == "office"
        assert fa._preview_mode_for("deck.pptx") == "office"
        assert fa._preview_mode_for("scan.PDF") == "inline"
        assert fa._preview_mode_for("photo.jpg") == "inline"
        assert fa._preview_mode_for("notes.txt") == "inline"
        assert fa._preview_mode_for("archive.zip") == "none"
        assert fa._preview_mode_for("") == "none"

    def test_missing_id_is_rejected(self):
        response = fa.previewarchive(make_request("GET"))
        assert response.status_code == 400

    def test_unknown_id_is_404(self):
        with mock.patch.object(
            fa, "_read_meta", side_effect=Exception("not found")
        ):
            response = fa.previewarchive(
                make_request("GET", params={"archive_id": "NOPE"})
            )
        assert response.status_code == 404

    def test_unpreviewable_type_is_415(self):
        meta = {"archiveId": "AID1", "fileName": "bundle.zip"}
        with mock.patch.object(fa, "_read_meta", return_value=meta):
            response = fa.previewarchive(
                make_request("GET", params={"archive_id": "AID1"})
            )
        assert response.status_code == 415
        assert parse(response)["previewMode"] == "none"

    def test_pdf_returns_inline_read_only_sas(self):
        meta = {
            "archiveId": "AID1",
            "fileName": "scan.pdf",
            "blobPath": "blobs/AID1/scan.pdf",
        }

        with mock.patch.object(fa, "_read_meta", return_value=meta), \
             mock.patch.object(
                 fa, "generate_file_sas", return_value="sig=x"
             ) as gen_sas:
            response = fa.previewarchive(
                make_request("GET", params={"archive_id": "AID1"})
            )

        data = parse(response)
        assert response.status_code == 200
        assert data["previewMode"] == "inline"
        assert "blobs/AID1/scan.pdf" in data["embedUrl"]

        # An inline preview must never hand out a writable SAS.
        kwargs = gen_sas.call_args.kwargs
        assert kwargs["permission"].read is True
        assert kwargs["permission"].write is False
        assert kwargs["permission"].delete is False

    def test_office_uploads_temp_file_and_returns_embed_url(self):
        meta = {
            "archiveId": "AID1",
            "fileName": "report.docx",
            "blobPath": "blobs/AID1/report.docx",
        }

        upload_resp = mock.Mock(
            status_code=201, json=lambda: {"id": "TMP1"}
        )
        preview_resp = mock.Mock(
            status_code=200,
            json=lambda: {"getUrl": "https://office/embed"},
        )

        with mock.patch.object(fa, "_read_meta", return_value=meta), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa.requests, "put", return_value=upload_resp), \
             mock.patch.object(
                 fa.requests, "post", return_value=preview_resp
             ), \
             mock.patch.object(fa.requests, "delete") as delete_call:
            response = fa.previewarchive(
                make_request(
                    "GET",
                    params={"archive_id": "AID1", "mode": "office"},
                )
            )

        data = parse(response)
        assert response.status_code == 200
        assert data["previewMode"] == "office"
        assert data["embedUrl"] == "https://office/embed"
        assert data["previewItemId"] == "TMP1"
        # Nothing to clean up on the success path.
        assert delete_call.call_count == 0

    def test_office_temp_file_is_cleaned_up_when_embed_fails(self):
        meta = {
            "archiveId": "AID1",
            "fileName": "report.docx",
            "blobPath": "blobs/AID1/report.docx",
        }

        upload_resp = mock.Mock(
            status_code=201, json=lambda: {"id": "TMP1"}
        )
        preview_resp = mock.Mock(status_code=500, json=lambda: {})

        with mock.patch.object(fa, "_read_meta", return_value=meta), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa.requests, "put", return_value=upload_resp), \
             mock.patch.object(
                 fa.requests, "post", return_value=preview_resp
             ), \
             mock.patch.object(fa.requests, "delete") as delete_call:
            response = fa.previewarchive(
                make_request(
                    "GET",
                    params={"archive_id": "AID1", "mode": "office"},
                )
            )

        assert response.status_code == 502
        # The orphaned temp file must be removed.
        assert delete_call.call_count == 1

    def test_office_upload_failure_is_surfaced(self):
        meta = {
            "archiveId": "AID1",
            "fileName": "report.docx",
            "blobPath": "blobs/AID1/report.docx",
        }

        upload_resp = mock.Mock(
            status_code=403, text="denied", json=lambda: {}
        )

        with mock.patch.object(fa, "_read_meta", return_value=meta), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa.requests, "put", return_value=upload_resp):
            response = fa.previewarchive(
                make_request(
                    "GET",
                    params={"archive_id": "AID1", "mode": "office"},
                )
            )

        assert response.status_code == 500
        assert parse(response)["graph_status"] == 403

    def test_preview_never_mutates_archive_state(self):
        """A preview must not be able to advance the state machine."""
        meta = {
            "archiveId": "AID1",
            "fileName": "report.docx",
            "blobPath": "blobs/AID1/report.docx",
            "state": fa.STATE_SOURCE_RECYCLED,
        }

        upload_resp = mock.Mock(
            status_code=201, json=lambda: {"id": "TMP1"}
        )
        preview_resp = mock.Mock(
            status_code=200,
            json=lambda: {"getUrl": "https://office/embed"},
        )

        with mock.patch.object(fa, "_read_meta", return_value=meta), \
             mock.patch.object(
                 fa, "_download_file_archive", return_value=FILE_BYTES
             ), \
             mock.patch.object(fa.requests, "put", return_value=upload_resp), \
             mock.patch.object(
                 fa.requests, "post", return_value=preview_resp
             ), \
             mock.patch.object(fa.requests, "delete"), \
             mock.patch.object(fa, "_set_state") as set_state, \
             mock.patch.object(fa, "_write_meta") as write_meta, \
             mock.patch.object(fa, "_recycle_item") as recycle:
            fa.previewarchive(
                make_request(
                    "GET",
                    params={"archive_id": "AID1", "mode": "office"},
                )
            )

        assert set_state.call_count == 0
        assert write_meta.call_count == 0
        assert recycle.call_count == 0
        assert meta["state"] == fa.STATE_SOURCE_RECYCLED

    def test_options_preflight(self):
        response = fa.previewarchive(make_request("OPTIONS"))
        assert response.status_code == 204
        assert (
            response.headers["Access-Control-Allow-Origin"] == "*"
        )
