import * as React from 'react';
import {
  Modal,
  PrimaryButton,
  DefaultButton,
  IconButton,
  Spinner,
  SpinnerSize,
  MessageBar,
  MessageBarType,
  Dialog,
  DialogType,
  DialogFooter,
  Dropdown,
  mergeStyles
} from '@fluentui/react';

export interface IArchivedVersionMeta {
  versionId: string;
  status: string;
  sha256?: string;
  blobPath?: string;
  bytesCopied?: number;
  lastModified?: string;
  modifiedBy?: string;
  error?: string;
}

export interface IArchiveMeta {
  archiveId: string;
  fileName: string;
  origSize: number;
  state: string;
  sha256?: string;
  blobPath?: string;
  mimeType?: string;
  archivedAt?: string;
  archivedBy?: string;
  sourcePath?: string;
  stubName?: string;
  history?: { state: string; at: string }[];
  includeVersions?: boolean;
  versionCount?: number;
  versionsArchived?: number;
  versionsFailed?: number;
  versions?: IArchivedVersionMeta[];
}

export interface IArchiveViewerProps {
  archiveId: string;
  azureFuncBase?: string;
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any -- reading an untyped runtime global injected on window
const DEFAULT_AZURE_FUNC_BASE = (window as any).__AZURE_FUNC_BASE__ || 'https://storageiq-client.azurewebsites.net';

const shell = mergeStyles({
  maxWidth: 680,
  margin: '0 auto',
  fontFamily: '"Segoe UI", "Segoe UI Web (West European)", sans-serif'
});

const card = mergeStyles({
  borderRadius: 10,
  overflow: 'hidden',
  border: '1px solid #e1e8ee',
  boxShadow: '0 4px 18px rgba(0,0,0,0.10)',
  background: '#ffffff'
});

const header = mergeStyles({
  background: 'linear-gradient(135deg, #0b5394 0%, #1a73c4 100%)',
  color: '#ffffff',
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'space-between',
  padding: '18px 24px'
});

const headerLeft = mergeStyles({ display: 'flex', flexDirection: 'column' });
const headerTitle = mergeStyles({ fontSize: 18, fontWeight: 600, margin: 0 });
const headerSub = mergeStyles({ fontSize: 12, opacity: 0.85, marginTop: 2 });

const statePill = mergeStyles({
  borderRadius: 12,
  padding: '3px 12px',
  fontSize: 12,
  fontWeight: 600,
  display: 'inline-block',
  background: 'rgba(255,255,255,0.22)',
  color: '#ffffff'
});

const content = mergeStyles({ padding: '18px 24px 20px 24px' });

const infoGrid = mergeStyles({
  display: 'grid',
  gridTemplateColumns: 'auto 1fr',
  gap: '8px 16px',
  padding: '12px 16px',
  background: '#f3f7fb',
  border: '1px solid #e1e8ee',
  borderRadius: 6,
  fontSize: 13,
  color: '#33425a'
});

const infoLabel = mergeStyles({ fontWeight: 600, color: '#0b5394' });

const versionsSection = mergeStyles({
  marginTop: 16,
  border: '1px solid #e1e8ee',
  borderRadius: 6,
  overflow: 'hidden'
});

const versionsHeading = mergeStyles({
  padding: '10px 16px',
  background: '#f3f7fb',
  borderBottom: '1px solid #e1e8ee',
  fontWeight: 600,
  color: '#0b5394',
  fontSize: 13,
  lineHeight: 1.4
});

const versionsBody = mergeStyles({
  padding: '14px 16px 16px 16px'
});

const versionsNote = mergeStyles({
  fontSize: 12,
  color: '#666',
  lineHeight: 1.5,
  marginBottom: 12
});

const versionRestoreHint = mergeStyles({
  marginTop: 10,
  fontSize: 12,
  color: '#33425a',
  lineHeight: 1.5,
  wordBreak: 'break-word'
});

const versionActions = mergeStyles({
  display: 'flex',
  gap: 8,
  alignItems: 'center',
  flexWrap: 'wrap',
  marginTop: 14
});

const infoValue = mergeStyles({
  wordBreak: 'break-all',
  fontFamily: 'Consolas, Monaco, monospace',
  fontSize: 12
});

const footer = mergeStyles({
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'flex-end',
  gap: 10,
  padding: '14px 24px',
  borderTop: '1px solid #edebe9',
  background: '#fafbfc'
});

const restoredBadge = mergeStyles({
  borderRadius: 12,
  padding: '3px 12px',
  fontSize: 12,
  fontWeight: 600,
  display: 'inline-block',
  background: '#dff6dd',
  color: '#0b6a0b'
});

const archivedBadge = mergeStyles({
  borderRadius: 12,
  padding: '3px 12px',
  fontSize: 12,
  fontWeight: 600,
  display: 'inline-block',
  background: '#cfe4fa',
  color: '#004578'
});

const STATE_SOURCE_RECYCLED = 'SourceRecycled';
const STATE_RESTORED = 'Restored';

const formatBytes = (bytes: number): string => {
  if (!bytes || bytes < 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
};

// Mirrors _versioned_file_name in function_app.py. Shown before the call
// so the dialog can name the file the backend is about to create.
const versionedName = (fileName: string, versionId: string): string => {
  const safe = versionId.replace(/\//g, '_');
  const dot = fileName.lastIndexOf('.');
  return dot === -1
    ? `${fileName}_v${safe}`
    : `${fileName.slice(0, dot)}_v${safe}${fileName.slice(dot)}`;
};

const formatDate = (iso?: string): string => {
  if (!iso) return '-';
  const d = new Date(iso);
  if (isNaN(d.getTime())) return iso;
  return d.toLocaleString();
};

interface IGetArchiveResponse {
  status?: string;
  archive?: IArchiveMeta;
  message?: string;
}

interface IDownloadResponse {
  status?: string;
  downloadUrl?: string;
  expiresInMinutes?: number;
  message?: string;
}

interface IPreviewResponse {
  status?: string;
  previewMode?: string;
  embedUrl?: string;
  previewItemId?: string;
  message?: string;
}

interface IRestoreResponse {
  status?: string;
  state?: string;
  fileName?: string;
  webUrl?: string;
  stubRemoved?: boolean;
  message?: string;
  versionsRetainedInArchive?: number;
  versionHistoryRebuilt?: number;
  versionHistoryFailed?: { versionId: string; error: string }[];
  permissionsReapplied?: number;
  permissionsSkipped?: { who: string; reason: string }[];
  permissionsFailed?: { who: string; error: string }[];
  warnings?: string[];
  notes?: string[];
}

interface IRestoreVersionResponse {
  status?: string;
  fileName?: string;
  originalFileName?: string;
  versionId?: string;
  webUrl?: string;
  message?: string;
}

const ArchiveViewer: React.FC<IArchiveViewerProps> = (props) => {
  const azureFuncBase = props.azureFuncBase || DEFAULT_AZURE_FUNC_BASE;

  const [archive, setArchive] = React.useState<IArchiveMeta | undefined>(undefined);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [notFound, setNotFound] = React.useState<boolean>(false);

  const [downloading, setDownloading] = React.useState<boolean>(false);
  const [previewing, setPreviewing] = React.useState<boolean>(false);
  const [previewUrl, setPreviewUrl] = React.useState<string>('');
  const [previewItemId, setPreviewItemId] = React.useState<string>('');
  const [previewMode, setPreviewMode] = React.useState<string>('');
  const [restoring, setRestoring] = React.useState<boolean>(false);
  const [confirmRestore, setConfirmRestore] = React.useState<boolean>(false);
  // Which version row is mid-flight, so only that row shows a spinner.
  const [busyVersion, setBusyVersion] = React.useState<string>('');
  // Which version the open preview is showing ('' = the current version).
  const [previewVersion, setPreviewVersion] = React.useState<string>('');
  // Version awaiting restore confirmation ('' = no dialog open).
  const [confirmRestoreVersion, setConfirmRestoreVersion] = React.useState<string>('');
  // Things the backend could not put back (a sharing link, a version
  // that failed). Shown separately so they are not lost in the
  // success message.
  const [restoreWarnings, setRestoreWarnings] = React.useState<string[]>([]);
  // Which version the dropdown is on. Defaults to the newest once the
  // archive loads, so the buttons are usable without a extra click.
  const [selectedVersion, setSelectedVersion] = React.useState<string>('');
  const [restoredUrl, setRestoredUrl] = React.useState<string>('');

  const [message, setMessage] = React.useState<string>('');
  const [messageType, setMessageType] = React.useState<MessageBarType>(MessageBarType.info);

  const loadArchive = React.useCallback((): void => {
    if (!props.archiveId) {
      setLoading(false);
      return;
    }
    setLoading(true);
    setNotFound(false);

    fetch(`${azureFuncBase}/getarchive?archive_id=${encodeURIComponent(props.archiveId)}`)
      .then(r => r.json().then((data: IGetArchiveResponse) => ({ ok: r.ok, status: r.status, data })))
      .then(({ status, data }) => {
        if (data.status === 'ok' && data.archive) {
          setArchive(data.archive);
          // Preselect the newest archived version so the buttons are
          // usable immediately. Only on first load - a reload after a
          // restore must not move the user's selection.
          setSelectedVersion(prev => {
            if (prev) return prev;
            const first = (data.archive?.versions || []).filter(
              v => v.status === 'archived'
            )[0];
            return first ? first.versionId : '';
          });
        } else if (status === 404) {
          setNotFound(true);
        } else {
          setMessage(`Could not load this archive: ${data.message || 'unexpected response'}`);
          setMessageType(MessageBarType.error);
        }
        setLoading(false);
      })
      .catch(() => {
        setMessage('Failed to connect to the archive service.');
        setMessageType(MessageBarType.error);
        setLoading(false);
      });
  }, [azureFuncBase, props.archiveId]);

  React.useEffect(() => {
    loadArchive();
  }, [loadArchive]);

  // versionId undefined means the current version, matching the backend.
  const handleDownload = (versionId?: string): void => {
    setDownloading(true);
    setBusyVersion(versionId || '');
    setMessage('');

    const vq = versionId ? `&version_id=${encodeURIComponent(versionId)}` : '';

    fetch(`${azureFuncBase}/downloadarchive?archive_id=${encodeURIComponent(props.archiveId)}${vq}`)
      .then(r => r.json())
      .then((data: IDownloadResponse) => {
        if (data.status === 'ok' && data.downloadUrl) {
          window.open(data.downloadUrl, '_blank', 'noopener,noreferrer');
          setMessage(`Download link opened. It stays valid for ${data.expiresInMinutes || 60} minutes.`);
          setMessageType(MessageBarType.success);
        } else {
          setMessage(`Download failed: ${data.message || 'no link returned'}`);
          setMessageType(MessageBarType.error);
        }
        setDownloading(false);
        setBusyVersion('');
      })
      .catch(() => {
        setMessage('Failed to connect to the download service.');
        setMessageType(MessageBarType.error);
        setDownloading(false);
        setBusyVersion('');
      });
  };

  const handlePreview = (versionId?: string): void => {
    setPreviewing(true);
    setPreviewVersion(versionId || '');
    setMessage('');
    setPreviewUrl('');

    const vq = versionId ? `&version_id=${encodeURIComponent(versionId)}` : '';

    fetch(`${azureFuncBase}/previewarchive?archive_id=${encodeURIComponent(props.archiveId)}${vq}`)
      .then(r => r.json().then((data: IPreviewResponse) => ({ status: r.status, data })))
      .then(({ status, data }) => {
        if (data.status === 'ok' && data.embedUrl) {
          setPreviewUrl(data.embedUrl);
          setPreviewMode(data.previewMode || '');
          setPreviewItemId(data.previewItemId || '');
        } else {
          // 415 means the type simply has no viewer - that is not an error.
          setMessage(data.message || 'Preview is not available for this file.');
          setMessageType(status === 415 ? MessageBarType.info : MessageBarType.error);
          setPreviewing(false);
        }
      })
      .catch(() => {
        setMessage('Failed to connect to the preview service.');
        setMessageType(MessageBarType.error);
        setPreviewing(false);
      });
  };

  // Restore one archived version as a NEW file. The live file is never
  // touched, which is why this needs no state-machine check the way
  // restorefile does.
  const handleRestoreVersion = (versionId: string): void => {
    setConfirmRestoreVersion('');
    setBusyVersion(versionId);
    setMessage('');

    fetch(`${azureFuncBase}/restorearchiveversion`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ archive_id: props.archiveId, version_id: versionId })
    })
      .then(r => r.json().then((data: IRestoreVersionResponse) => ({ status: r.status, data })))
      .then(({ status, data }) => {
        if (data.status === 'ok') {
          setMessage(
            `Version ${versionId} was restored as a new file "${data.fileName}". ` +
            `The archive is unchanged.`
          );
          setMessageType(MessageBarType.success);
          if (data.webUrl) setRestoredUrl(data.webUrl);
          loadArchive();
        } else if (status === 409) {
          // A file of that name is already there.
          setMessage(data.message || 'That version could not be placed.');
          setMessageType(MessageBarType.warning);
        } else {
          setMessage(`Version restore failed: ${data.message || 'unexpected response'}`);
          setMessageType(MessageBarType.error);
        }
        setBusyVersion('');
      })
      .catch(() => {
        setMessage('Failed to connect to the restore service.');
        setMessageType(MessageBarType.error);
        setBusyVersion('');
      });
  };

  const closePreview = (): void => {
    const idToClean = previewItemId;
    setPreviewing(false);
    setPreviewUrl('');
    setPreviewItemId('');
    setPreviewMode('');
    setPreviewVersion('');
    // Office previews leave a PREVIEW_ temp file in the library.
    // Fire-and-forget cleanup, mirroring VersionPanel.
    if (idToClean) {
      fetch(`${azureFuncBase}/cleanuppreview?preview_item_id=${encodeURIComponent(idToClean)}`)
        .catch(() => { /* ignore cleanup errors */ });
    }
  };

  const handleRestore = (): void => {
    setConfirmRestore(false);
    setRestoring(true);
    setMessage('');

    fetch(`${azureFuncBase}/restorefile`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ archive_id: props.archiveId })
    })
      .then(r => r.json().then((data: IRestoreResponse) => ({ status: r.status, data })))
      .then(({ status, data }) => {
        if (data.status === 'ok') {
          setRestoredUrl(data.webUrl || '');
          setMessage(
            `"${data.fileName}" has been restored to SharePoint` +
            `${data.stubRemoved ? ' and the stub was removed' : ''}.` +
            // What actually came back with it. Permissions and version
            // history are restored by the backend, and a restore that
            // silently dropped either would be the worse surprise.
            `${data.versionHistoryRebuilt
                ? ` ${data.versionHistoryRebuilt} prior version(s) were put back into its version history.`
                : ''}` +
            `${data.permissionsReapplied
                ? ` ${data.permissionsReapplied} permission(s) were re-applied.`
                : ''}`
          );
          setMessageType(
            (data.warnings || []).length > 0
              ? MessageBarType.warning
              : MessageBarType.success
          );
          setRestoreWarnings(data.warnings || []);
          loadArchive();
        } else if (status === 409) {
          // Already restored, not in a restorable state, or a name collision.
          setMessage(data.message || 'This archive cannot be restored right now.');
          setMessageType(MessageBarType.warning);
          loadArchive();
        } else {
          setMessage(`Restore failed: ${data.message || 'unexpected response'}`);
          setMessageType(MessageBarType.error);
        }
        setRestoring(false);
      })
      .catch(() => {
        setMessage('Failed to connect to the restore service.');
        setMessageType(MessageBarType.error);
        setRestoring(false);
      });
  };

  // No ?aid= on the URL at all - the page was opened directly rather than
  // through a stub.
  if (!props.archiveId) {
    return (
      <div className={shell}>
        <div className={card}>
          <div className={header}>
            <div className={headerLeft}>
              <h2 className={headerTitle}>Archive Viewer</h2>
              <span className={headerSub}>No archive selected</span>
            </div>
          </div>
          <div className={content}>
            <MessageBar messageBarType={MessageBarType.info} styles={{ root: { borderRadius: 6 } }}>
              This page shows an archived file. Open it from an archive stub (a .url file in a
              document library) so it receives an <strong>?aid=</strong> archive id.
            </MessageBar>
          </div>
        </div>
      </div>
    );
  }

  const state = archive ? archive.state : '';
  const isRestored = state === STATE_RESTORED;

  // Split once: only archived versions can be acted on, and failures
  // are reported separately rather than sitting in the dropdown as
  // options that cannot be used.
  const allVersions = archive ? (archive.versions || []) : [];
  const archivedVersions = allVersions.filter(v => v.status === 'archived');
  const failedVersions = allVersions.filter(v => v.status !== 'archived');
  const canRestore = state === STATE_SOURCE_RECYCLED;

  return (
    <div className={shell}>
      <div className={card}>
        <div className={header}>
          <div className={headerLeft}>
            <h2 className={headerTitle}>{archive ? archive.fileName : 'Archived file'}</h2>
            <span className={headerSub}>Archived to Azure Data Lake Storage</span>
          </div>
          {state && <span className={statePill}>{state}</span>}
        </div>

        <div className={content}>
          {message && (
            <MessageBar
              messageBarType={messageType}
              onDismiss={() => setMessage('')}
              styles={{ root: { marginBottom: 12, borderRadius: 6 } }}
            >
              {message}
              {restoredUrl && (
                <span>
                  {' '}
                  <a href={restoredUrl} target="_blank" rel="noopener noreferrer">Open the file</a>
                </span>
              )}
            </MessageBar>
          )}

          {restoreWarnings.map((w, i) => (
            <MessageBar
              key={i}
              messageBarType={MessageBarType.warning}
              styles={{ root: { marginBottom: 12, borderRadius: 6 } }}
            >
              {w}
            </MessageBar>
          ))}

          {loading ? (
            <div style={{ padding: '50px 0' }}>
              <Spinner size={SpinnerSize.large} label="Loading archive details..." />
            </div>
          ) : notFound ? (
            <MessageBar messageBarType={MessageBarType.severeWarning} styles={{ root: { borderRadius: 6 } }}>
              No archive was found for id <strong>{props.archiveId}</strong>. The stub may point at
              an archive that was never completed, or the id may be mistyped.
            </MessageBar>
          ) : archive ? (
            <>
              {restoring && (
                <div style={{ padding: '10px 0 18px 0' }}>
                  <Spinner size={SpinnerSize.medium} label="Restoring - verifying the hash and writing the file back..." />
                </div>
              )}

              <div className={infoGrid}>
                <span className={infoLabel}>File</span>
                <span>{archive.fileName}</span>
                <span className={infoLabel}>Size</span>
                <span>{formatBytes(archive.origSize)}</span>
                <span className={infoLabel}>Archived</span>
                <span>{formatDate(archive.archivedAt)}</span>
                {archive.archivedBy && (
                  <>
                    <span className={infoLabel}>Archived by</span>
                    <span>{archive.archivedBy}</span>
                  </>
                )}
                <span className={infoLabel}>Status</span>
                <span>
                  {isRestored
                    ? <span className={restoredBadge}>Restored to SharePoint</span>
                    : <span className={archivedBadge}>Archived</span>}
                </span>
                {archive.sourcePath && (
                  <>
                    <span className={infoLabel}>Original path</span>
                    <span className={infoValue}>{archive.sourcePath}</span>
                  </>
                )}
                {(archive.versionCount || 0) > 0 && (
                  <>
                    <span className={infoLabel}>Version history</span>
                    <span>
                      {archive.versionsArchived || 0} of {archive.versionCount} archived
                      {(archive.versionsFailed || 0) > 0
                        ? ` (${archive.versionsFailed} could not be copied)`
                        : ''}
                    </span>
                  </>
                )}
                <span className={infoLabel}>Archive ID</span>
                <span className={infoValue}>{archive.archiveId}</span>
                {archive.sha256 && (
                  <>
                    <span className={infoLabel}>SHA-256</span>
                    <span className={infoValue}>{archive.sha256}</span>
                  </>
                )}
              </div>

              {allVersions.length > 0 && (
                <div className={versionsSection}>
                  <div className={versionsHeading}>
                    Archived versions ({archivedVersions.length})
                  </div>

                  <div className={versionsBody}>
                    <div className={versionsNote}>
                      <strong>Restore to SharePoint</strong> above brings the file back with
                      its whole version history. Restoring a single version here puts just
                      that one back as a separate file, leaving the live file untouched.
                    </div>

                    <Dropdown
                      label="Version"
                      selectedKey={selectedVersion || undefined}
                      placeholder="Select a version"
                      options={archivedVersions.map(v => ({
                        key: v.versionId,
                        text: `v${v.versionId}` +
                          `${v.lastModified ? ` - ${formatDate(v.lastModified)}` : ''}` +
                          `${v.modifiedBy ? ` - ${v.modifiedBy}` : ''}` +
                          `${v.bytesCopied ? ` - ${formatBytes(v.bytesCopied)}` : ''}`
                      }))}
                      onChange={(_e, option) =>
                        setSelectedVersion(option ? String(option.key) : '')
                      }
                      disabled={previewing || downloading || restoring || !!busyVersion}
                      styles={{ root: { marginTop: 4 }, dropdown: { borderRadius: 6 } }}
                    />

                    {selectedVersion && (
                      <div className={versionRestoreHint}>
                        Restoring adds{' '}
                        <strong>{versionedName(archive.fileName, selectedVersion)}</strong>{' '}
                        to SharePoint. The live file is not changed.
                      </div>
                    )}

                    <div className={versionActions}>
                      {busyVersion ? (
                        <Spinner size={SpinnerSize.small} label="Working..." labelPosition="right" />
                      ) : (
                        <>
                          <DefaultButton
                            text="View"
                            iconProps={{ iconName: 'View' }}
                            onClick={() => handlePreview(selectedVersion)}
                            disabled={!selectedVersion || previewing || downloading || restoring}
                            styles={{ root: { borderRadius: 6 } }}
                          />
                          <DefaultButton
                            text="Download"
                            iconProps={{ iconName: 'Download' }}
                            onClick={() => handleDownload(selectedVersion)}
                            disabled={!selectedVersion || previewing || downloading || restoring}
                            styles={{ root: { borderRadius: 6 } }}
                          />
                          <PrimaryButton
                            text="Restore as new file"
                            iconProps={{ iconName: 'Refresh' }}
                            onClick={() => setConfirmRestoreVersion(selectedVersion)}
                            disabled={!selectedVersion || previewing || downloading || restoring}
                            styles={{
                              root: { borderRadius: 6, background: '#0b5394' },
                              rootHovered: { background: '#0a4577' }
                            }}
                          />
                        </>
                      )}
                    </div>

                    {failedVersions.length > 0 && (
                      <MessageBar
                        messageBarType={MessageBarType.warning}
                        styles={{ root: { marginTop: 12, borderRadius: 6 } }}
                      >
                        {failedVersions.length === 1
                          ? `Version ${failedVersions[0].versionId} could not be archived`
                          : `${failedVersions.length} versions could not be archived`}
                        {failedVersions[0].error ? `: ${failedVersions[0].error}` : ''}
                      </MessageBar>
                    )}
                  </div>
                </div>
              )}

              {isRestored && (
                <MessageBar messageBarType={MessageBarType.success} styles={{ root: { marginTop: 12, borderRadius: 6 } }}>
                  This file has already been restored to SharePoint. The copy in cloud storage is
                  still available to download.
                </MessageBar>
              )}

              {!isRestored && !canRestore && (
                <MessageBar messageBarType={MessageBarType.warning} styles={{ root: { marginTop: 12, borderRadius: 6 } }}>
                  This archive is in state <strong>{state}</strong>, so it cannot be restored. Only a
                  fully completed archive ({STATE_SOURCE_RECYCLED}) can be restored.
                </MessageBar>
              )}
            </>
          ) : null}
        </div>

        {!loading && !notFound && archive && (
          <div className={footer}>
            <DefaultButton
              text={previewing && !previewUrl ? 'Opening...' : 'View'}
              iconProps={{ iconName: 'View' }}
              disabled={previewing || downloading || restoring}
              title="Open the archived file without restoring it"
              onClick={() => handlePreview()}
              styles={{ root: { borderRadius: 6 } }}
            />
            <DefaultButton
              text={downloading ? 'Preparing...' : 'Download'}
              iconProps={{ iconName: 'Download' }}
              disabled={downloading || restoring}
              onClick={() => handleDownload()}
              styles={{ root: { borderRadius: 6 } }}
            />
            <PrimaryButton
              text={restoring ? 'Restoring...' : 'Restore to SharePoint'}
              iconProps={{ iconName: 'Refresh' }}
              disabled={restoring || downloading || !canRestore}
              title={
                isRestored
                  ? 'This file has already been restored'
                  : canRestore
                    ? 'Write the file back to its original location'
                    : `Only a completed archive can be restored (state is ${state})`
              }
              onClick={() => setConfirmRestore(true)}
              styles={{ root: { borderRadius: 6, background: '#0b5394' }, rootHovered: { background: '#0a4577' } }}
            />
          </div>
        )}
      </div>

      {previewing && (
        <Modal
          isOpen={true}
          onDismiss={closePreview}
          isBlocking={false}
          styles={{
            main: {
              width: '90vw',
              height: '90vh',
              maxWidth: '90vw',
              borderRadius: 10,
              overflow: 'hidden',
              boxShadow: '0 12px 48px rgba(0,0,0,0.32)'
            }
          }}
        >
          <div className={header}>
            <div className={headerLeft}>
              <h2 className={headerTitle}>
                {previewVersion ? `Preview - version ${previewVersion}` : 'Preview'}
              </h2>
              <span className={headerSub}>
                {archive
                  ? (previewVersion
                      ? versionedName(archive.fileName, previewVersion)
                      : archive.fileName)
                  : ''}
                {previewMode === 'office' ? ' - read-only copy' : ''}
              </span>
            </div>
            <IconButton
              iconProps={{ iconName: 'Cancel' }}
              ariaLabel="Close preview"
              onClick={closePreview}
              styles={{ root: { color: '#ffffff' }, rootHovered: { color: '#ffffff', background: 'rgba(255,255,255,0.15)' } }}
            />
          </div>
          <div style={{ width: '100%', height: 'calc(90vh - 60px)', background: '#f3f2f1' }}>
            {previewUrl ? (
              <iframe
                src={previewUrl}
                style={{ width: '100%', height: '100%', border: 'none' }}
                allow="fullscreen"
                title="Archived file preview"
              />
            ) : (
              <div style={{ padding: '50px 0' }}>
                <Spinner size={SpinnerSize.large} label="Preparing preview..." />
              </div>
            )}
          </div>
        </Modal>
      )}

      <Dialog
        hidden={!confirmRestore}
        onDismiss={() => setConfirmRestore(false)}
        dialogContentProps={{
          type: DialogType.normal,
          title: 'Restore this file?',
          subText: archive
            ? `"${archive.fileName}" will be written back to its original location in SharePoint and the .url stub will be removed. Continue?`
            : 'Restore this file to SharePoint?'
        }}
      >
        <DialogFooter>
          <PrimaryButton
            text="Restore"
            onClick={handleRestore}
            styles={{ root: { background: '#0b5394' }, rootHovered: { background: '#0a4577' } }}
          />
          <DefaultButton text="Cancel" onClick={() => setConfirmRestore(false)} />
        </DialogFooter>
      </Dialog>

      <Dialog
        hidden={!confirmRestoreVersion}
        onDismiss={() => setConfirmRestoreVersion('')}
        dialogContentProps={{
          type: DialogType.normal,
          title: `Restore version ${confirmRestoreVersion}?`,
          subText: archive
            ? `Version ${confirmRestoreVersion} will be added to SharePoint as a new file ` +
              `"${versionedName(archive.fileName, confirmRestoreVersion)}". ` +
              `The live file and the archive are both left unchanged. Continue?`
            : 'Restore this version as a new file?'
        }}
      >
        <DialogFooter>
          <PrimaryButton
            text="Restore as new file"
            onClick={() => handleRestoreVersion(confirmRestoreVersion)}
            styles={{ root: { background: '#0b5394' }, rootHovered: { background: '#0a4577' } }}
          />
          <DefaultButton text="Cancel" onClick={() => setConfirmRestoreVersion('')} />
        </DialogFooter>
      </Dialog>
    </div>
  );
};

export default ArchiveViewer;
