"""
ADLS storage layer — the single source of truth for scan results.

Per the user's flow: the dashboard always fetches from ADLS (via the API), and
a scan writes fresh results back to ADLS. This module is the thin read/write
layer over the ADLS Gen2 account's `scan-data` container.

Two containers exist on the account (storageiqadls2747):
    scan-data/       sites.json, allfiles.json   (this module)
    archived-files/  SharePoint versions          (archival step, later)

Config (env):
    ADLS_CONN_STRING   connection string for the ADLS account
    ADLS_SCAN_CONTAINER   container for scan output (default "scan-data")

If ADLS_CONN_STRING is unset, every function degrades to local-file behaviour
(OUT_DIR) so the app still runs in dev without Azure.
"""
import os
import json
import logging

log = logging.getLogger("adls")

CONN = os.environ.get("ADLS_CONN_STRING", "")
CONTAINER = os.environ.get("ADLS_SCAN_CONTAINER", "scan-data")
OUT_DIR = os.environ.get("OUT_DIR", "./out")

_client = None


def _container_client():
    """Lazily build a ContainerClient, or None if ADLS isn't configured."""
    global _client
    if not CONN:
        return None
    if _client is None:
        from azure.storage.blob import BlobServiceClient
        svc = BlobServiceClient.from_connection_string(CONN)
        _client = svc.get_container_client(CONTAINER)
        try:
            _client.create_container()
        except Exception:
            pass  # already exists
    return _client


def enabled():
    return bool(CONN)


def put_json(name, obj):
    """Write a JSON object to ADLS (or local OUT_DIR if ADLS not configured)."""
    data = json.dumps(obj).encode("utf-8")
    cc = _container_client()
    if cc is None:
        path = os.path.join(OUT_DIR, name)
        os.makedirs(OUT_DIR, exist_ok=True)
        with open(path, "wb") as fh:
            fh.write(data)
        log.info("wrote %s locally (%d bytes)", name, len(data))
        return
    cc.upload_blob(name, data, overwrite=True,
                   content_settings=_json_content_type())
    log.info("wrote %s to ADLS %s (%d bytes)", name, CONTAINER, len(data))


def get_json(name, default=None):
    """Read a JSON object from ADLS (or local OUT_DIR). Returns default if absent."""
    cc = _container_client()
    if cc is None:
        path = os.path.join(OUT_DIR, name)
        if not os.path.exists(path):
            return default
        with open(path, "rb") as fh:
            return json.loads(fh.read())
    try:
        blob = cc.download_blob(name).readall()
        return json.loads(blob)
    except Exception:
        return default


def get_raw(name):
    """Return raw bytes of a blob/file, or None if absent (for streaming to client)."""
    cc = _container_client()
    if cc is None:
        path = os.path.join(OUT_DIR, name)
        if not os.path.exists(path):
            return None
        with open(path, "rb") as fh:
            return fh.read()
    try:
        return cc.download_blob(name).readall()
    except Exception:
        return None


def _json_content_type():
    from azure.storage.blob import ContentSettings
    return ContentSettings(content_type="application/json")
