import * as React from 'react';
import {
  Modal,
  DetailsList,
  DetailsListLayoutMode,
  SelectionMode,
  Selection,
  IColumn,
  PrimaryButton,
  DefaultButton,
  Spinner,
  SpinnerSize,
  MessageBar,
  MessageBarType,
  IconButton,
  Dialog,
  DialogType,
  DialogFooter,
  mergeStyles
} from '@fluentui/react';

export interface IVersion {
  label: string;
  modifiedBy: string;
  modifiedAt: string;
  sizeMB: number;
  comment: string;
  isArchived: boolean;
}

export interface ISavings {
  archived_mb: number;
  monthly_saving_usd: number;
  yearly_saving_usd: number;
}

export interface IVersionPanelProps {
  fileName: string;
  onDismiss: () => void;
  azureFuncBase?: string;
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any -- reading an untyped runtime global injected on window
const DEFAULT_AZURE_FUNC_BASE = (window as any).__AZURE_FUNC_BASE__ || 'https://storageiq-client.azurewebsites.net';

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

const summaryBar = mergeStyles({
  display: 'flex',
  gap: 24,
  padding: '12px 24px',
  background: '#f3f7fb',
  borderBottom: '1px solid #e1e8ee',
  fontSize: 13,
  color: '#33425a'
});

const statNum = mergeStyles({ fontWeight: 700, color: '#0b5394', fontSize: 16, marginRight: 6 });

const savingsStrip = mergeStyles({
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'space-between',
  gap: 18,
  padding: '10px 24px',
  background: 'linear-gradient(90deg, #e7f7ec 0%, #f3fbf6 100%)',
  borderBottom: '1px solid #d4ecd9',
  fontSize: 13,
  color: '#1e4b2e'
});

const savingsBadge = mergeStyles({
  fontWeight: 700,
  color: '#0b6a0b',
  fontSize: 15,
  marginRight: 6
});

const savingsTiny = mergeStyles({
  fontSize: 11,
  color: '#5a6b62',
  fontStyle: 'italic'
});

const content = mergeStyles({ padding: '8px 24px 20px 24px' });

const footer = mergeStyles({
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'flex-end',
  gap: 10,
  padding: '14px 24px',
  borderTop: '1px solid #edebe9',
  background: '#fafbfc'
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

const liveBadge = mergeStyles({
  borderRadius: 12,
  padding: '3px 12px',
  fontSize: 12,
  fontWeight: 600,
  display: 'inline-block',
  background: '#dff6dd',
  color: '#0b6a0b'
});

const VersionPanel: React.FC<IVersionPanelProps> = (props) => {
  const azureFuncBase = props.azureFuncBase || DEFAULT_AZURE_FUNC_BASE;
  const [versions, setVersions] = React.useState<IVersion[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [selected, setSelected] = React.useState<IVersion | undefined>(undefined);
  const [restoring, setRestoring] = React.useState<boolean>(false);
  const [message, setMessage] = React.useState<string>('');
  const [messageType, setMessageType] = React.useState<MessageBarType>(MessageBarType.success);
  const [previewing, setPreviewing] = React.useState<boolean>(false);
  const [previewUrl, setPreviewUrl] = React.useState<string>('');
  const [previewItemId, setPreviewItemId] = React.useState<string>('');
  const [previewVersionLabel, setPreviewVersionLabel] = React.useState<string>('');
  const [archiving, setArchiving] = React.useState<boolean>(false);
  const [confirmArchive, setConfirmArchive] = React.useState<boolean>(false);
  const [savings, setSavings] = React.useState<ISavings | undefined>(undefined);

  const loadVersions = React.useCallback((): void => {
    setLoading(true);
    fetch(`${azureFuncBase}/listversions?file_name=${encodeURIComponent(props.fileName)}`)
      .then(r => r.json())
      .then(data => {
        if (data.status === 'success') {
          setVersions(data.versions);
          setSavings(data.savings);
        } else {
          setMessage(`Error loading versions: ${data.message}`);
          setMessageType(MessageBarType.error);
        }
        setLoading(false);
      })
      .catch(() => {
        setMessage('Failed to connect to version service.');
        setMessageType(MessageBarType.error);
        setLoading(false);
      });
  }, [azureFuncBase, props.fileName]);

  React.useEffect(() => {
    loadVersions();
  }, [loadVersions]);

  const selection = React.useMemo(
    () =>
      new Selection({
        onSelectionChanged: () => {
          const sel = selection.getSelection()[0] as IVersion;
          setSelected(sel);
        }
      }),
    []
  );

  const columns: IColumn[] = [
    { key: 'label', name: 'Version', fieldName: 'label', minWidth: 50, maxWidth: 60 },
    { key: 'modifiedBy', name: 'Modified by', fieldName: 'modifiedBy', minWidth: 110 },
    { key: 'modifiedAt', name: 'Date', fieldName: 'modifiedAt', minWidth: 90 },
    { key: 'sizeMB', name: 'Size (MB)', fieldName: 'sizeMB', minWidth: 70 },
    { key: 'comment', name: 'Comment', fieldName: 'comment', minWidth: 130 },
    {
      key: 'status',
      name: 'Status',
      minWidth: 90,
      onRender: (item: IVersion) =>
        item.isArchived
          ? <span className={archivedBadge}>Archived</span>
          : <span className={liveBadge}>Live</span>
    }
  ];

  const handleRestore = (): void => {
    if (!selected || !selected.isArchived) return;
    setRestoring(true);
    setMessage('');
    fetch(`${azureFuncBase}/restoreversion?file_name=${encodeURIComponent(props.fileName)}&version_id=${encodeURIComponent(selected.label)}`)
      .then(r => r.json())
      .then(data => {
        if (data.status === 'success') {
          setMessage(`Version ${selected.label} restored successfully.`);
          setMessageType(MessageBarType.success);
        } else {
          setMessage(`Restore failed: ${data.message}`);
          setMessageType(MessageBarType.error);
        }
        setRestoring(false);
      })
      .catch(() => {
        setMessage('Failed to connect to restore service.');
        setMessageType(MessageBarType.error);
        setRestoring(false);
      });
  };

  const handleArchive = (): void => {
    setConfirmArchive(false);
    setArchiving(true);
    setMessage('');
    fetch(`${azureFuncBase}/sharepointfunction?file_name=${encodeURIComponent(props.fileName)}&keep_latest=2`)
      .then(r => r.json())
      .then(data => {
        if (data.status === 'success') {
          const result = (data.results && data.results[0]) || {};
          const archivedCount = (result.archived_versions || []).length;
          if (archivedCount > 0) {
            setMessage(`Archived ${archivedCount} older version(s) to cloud storage and freed space in SharePoint.`);
          } else {
            setMessage('Nothing to archive — this file has 2 or fewer versions.');
          }
          setMessageType(MessageBarType.success);
          loadVersions(); // refresh the table to show new Archived badges
        } else {
          setMessage(`Archive failed: ${data.message}`);
          setMessageType(MessageBarType.error);
        }
        setArchiving(false);
      })
      .catch(() => {
        setMessage('Failed to connect to archive service.');
        setMessageType(MessageBarType.error);
        setArchiving(false);
      });
  };

  const isOfficeFile = (name: string): boolean => {
    const lower = name.toLowerCase();
    return /\.(xlsx?|xlsm|docx?|pptx?)$/.test(lower);
  };

  const handleView = (): void => {
    if (!selected || !selected.isArchived) return;
    setMessage('');

    // For Office files we ask the backend for an embed URL.
    // For everything else, we just trigger a download.
    if (isOfficeFile(props.fileName)) {
      setPreviewing(true);
      setPreviewVersionLabel(selected.label);
      fetch(`${azureFuncBase}/previewversion?file_name=${encodeURIComponent(props.fileName)}&version_id=${encodeURIComponent(selected.label)}&mode=office`)
        .then(r => r.json())
        .then(data => {
          if (data.status === 'success' && data.embed_url) {
            setPreviewUrl(data.embed_url);
            setPreviewItemId(data.preview_item_id || '');
          } else {
            setMessage(`Preview failed: ${data.message || 'no embed URL returned'}`);
            setMessageType(MessageBarType.error);
            setPreviewing(false);
          }
        })
        .catch(() => {
          setMessage('Failed to connect to preview service.');
          setMessageType(MessageBarType.error);
          setPreviewing(false);
        });
    } else {
      // Non-Office: stream as download
      const url = `${azureFuncBase}/previewversion?file_name=${encodeURIComponent(props.fileName)}&version_id=${encodeURIComponent(selected.label)}&mode=download`;
      window.open(url, '_blank');
    }
  };

  const closePreview = (): void => {
    const idToClean = previewItemId;
    setPreviewing(false);
    setPreviewUrl('');
    setPreviewItemId('');
    setPreviewVersionLabel('');
    // Fire-and-forget cleanup of the temp file in SharePoint
    if (idToClean) {
      fetch(`${azureFuncBase}/cleanuppreview?preview_item_id=${encodeURIComponent(idToClean)}`)
        .catch(() => { /* ignore cleanup errors */ });
    }
  };

  const archivedCount = versions.filter(v => v.isArchived).length;
  const liveCount = versions.length - archivedCount;

  return (
    <Modal
      isOpen={true}
      onDismiss={props.onDismiss}
      isBlocking={false}
      styles={{
        main: {
          width: 780,
          maxWidth: '92vw',
          borderRadius: 10,
          overflow: 'hidden',
          boxShadow: '0 12px 48px rgba(0,0,0,0.28)'
        }
      }}
    >
      <div className={header}>
        <div className={headerLeft}>
          <h2 className={headerTitle}>Version History</h2>
          <span className={headerSub}>{props.fileName}</span>
        </div>
        <IconButton
          iconProps={{ iconName: 'Cancel' }}
          ariaLabel="Close"
          onClick={props.onDismiss}
          styles={{ root: { color: '#ffffff' }, rootHovered: { color: '#ffffff', background: 'rgba(255,255,255,0.15)' } }}
        />
      </div>

      {!loading && (
        <div className={summaryBar}>
          <span><span className={statNum}>{versions.length}</span>Total versions</span>
          <span><span className={statNum}>{liveCount}</span>Live in SharePoint</span>
          <span><span className={statNum}>{archivedCount}</span>Archived in cloud</span>
        </div>
      )}

      {!loading && savings && savings.archived_mb > 0 && (
        <div className={savingsStrip}>
          <span>
            <span className={savingsBadge}>{savings.archived_mb.toFixed(2)} MB</span>
            freed in SharePoint
            <span>  ·  </span>
            <span className={savingsBadge}>${savings.monthly_saving_usd.toFixed(4)}/mo</span>
            <span>(${savings.yearly_saving_usd.toFixed(2)}/year)</span>
          </span>
          <span className={savingsTiny}>
            SP $0.20/GB vs ADLS Cool $0.01/GB (May 2026 rates)
          </span>
        </div>
      )}

      <div className={content}>
        {message && (
          <MessageBar
            messageBarType={messageType}
            onDismiss={() => setMessage('')}
            styles={{ root: { marginBottom: 12, borderRadius: 6 } }}
          >
            {message}
          </MessageBar>
        )}

        {loading ? (
          <div style={{ padding: '50px 0' }}>
            <Spinner size={SpinnerSize.large} label="Loading versions..." />
          </div>
        ) : (
          <>
            <DetailsList
              items={versions}
              columns={columns}
              setKey="set"
              layoutMode={DetailsListLayoutMode.justified}
              selection={selection}
              selectionMode={SelectionMode.single}
              selectionPreservedOnEmptyClick={true}
              styles={{ root: { selectors: { '.ms-DetailsRow:hover': { background: '#f3f7fb' } } } }}
            />
            {selected && !selected.isArchived && (
              <p style={{ marginTop: 12, color: '#666', fontSize: 13 }}>
                This version is live in SharePoint (not archived).
              </p>
            )}
          </>
        )}
      </div>

      <div className={footer} style={{ justifyContent: 'space-between' }}>
        {/* Left: archive action (always available) */}
        <div style={{ display: 'flex', gap: 10 }}>
          <DefaultButton
            text={archiving ? 'Archiving...' : 'Archive old versions'}
            iconProps={{ iconName: 'Archive' }}
            disabled={archiving || loading || liveCount <= 2}
            title={liveCount <= 2 ? 'Need more than 2 live versions to archive' : 'Move older versions to cloud storage'}
            onClick={() => setConfirmArchive(true)}
            styles={{ root: { borderRadius: 6 } }}
          />
        </div>

        {/* Right: per-version actions */}
        <div style={{ display: 'flex', gap: 10 }}>
          {selected?.isArchived && (
            <DefaultButton
              text={`View version ${selected.label}`}
              iconProps={{ iconName: 'View' }}
              onClick={handleView}
              styles={{ root: { borderRadius: 6 } }}
            />
          )}
          {selected?.isArchived && (
            <PrimaryButton
              text={restoring ? 'Restoring...' : `Restore version ${selected.label}`}
              disabled={restoring}
              onClick={handleRestore}
              styles={{ root: { borderRadius: 6, background: '#0b5394' }, rootHovered: { background: '#0a4577' } }}
            />
          )}
          <DefaultButton text="Close" onClick={props.onDismiss} styles={{ root: { borderRadius: 6 } }} />
        </div>
      </div>

      {/* Confirmation dialog before archiving */}
      <Dialog
        hidden={!confirmArchive}
        onDismiss={() => setConfirmArchive(false)}
        dialogContentProps={{
          type: DialogType.normal,
          title: 'Archive older versions?',
          subText: `This keeps the latest 2 versions in SharePoint and moves older versions of "${props.fileName}" to cloud storage. Archived versions remain viewable and restorable. Continue?`
        }}
      >
        <DialogFooter>
          <PrimaryButton
            text="Archive"
            onClick={handleArchive}
            styles={{ root: { background: '#0b5394' }, rootHovered: { background: '#0a4577' } }}
          />
          <DefaultButton text="Cancel" onClick={() => setConfirmArchive(false)} />
        </DialogFooter>
      </Dialog>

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
              <h2 className={headerTitle}>Preview — Version {previewVersionLabel}</h2>
              <span className={headerSub}>{props.fileName}</span>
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
              />
            ) : (
              <div style={{ padding: '50px 0' }}>
                <Spinner size={SpinnerSize.large} label="Preparing preview..." />
              </div>
            )}
          </div>
        </Modal>
      )}
    </Modal>
  );
};

export default VersionPanel;