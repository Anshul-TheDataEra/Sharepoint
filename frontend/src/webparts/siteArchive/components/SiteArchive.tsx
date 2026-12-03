import * as React from 'react';
import {
  PrimaryButton,
  DefaultButton,
  Spinner,
  SpinnerSize,
  MessageBar,
  MessageBarType,
  Dropdown,
  type IDropdownOption,
  TextField,
  Checkbox,
  Dialog,
  DialogType,
  DialogFooter,
  DetailsList,
  DetailsListLayoutMode,
  SelectionMode,
  Selection,
  type IColumn,
  mergeStyles
} from '@fluentui/react';

export interface IScanFile {
  itemId: string;
  name: string;
  library: string;
  size: number;
  lastModified?: string;
  ageDays?: number;
}

export interface IScanTotals {
  files: number;
  folders: number;
  stubs: number;
  totalBytes: number;
  matchingFiles: number;
  matchingBytes: number;
}

export interface IExtensionRow {
  extension: string;
  files: number;
  bytes: number;
}

export interface IScanResponse {
  status?: string;
  message?: string;
  sitePath?: string;
  totals?: IScanTotals;
  files?: IScanFile[];
  skippedReasons?: { [reason: string]: number };
  extensionsOnSite?: IExtensionRow[];
  estimatedSaving?: { matchingGb: number; monthlyUsd: number; yearlyUsd: number };
  graphCalls?: number;
  warnings?: string[];
  libraries?: { name: string; files: number; error?: string }[];
}

export interface IArchiveSiteResult {
  name: string;
  library: string;
  itemId: string;
  size: number;
  status: string;
  archiveId?: string;
  versionsArchived?: number;
  versionCount?: number;
  viewerUrl?: string;
  error?: string;
}

export interface IArchiveSiteResponse {
  status?: string;
  message?: string;
  sitePath?: string;
  dryRun?: boolean;
  matchingFiles?: number;
  selectedFiles?: number;
  totalBytes?: number;
  archived?: number;
  failed?: number;
  elapsedSeconds?: number;
  results?: IArchiveSiteResult[];
  warnings?: string[];
  scanErrors?: { library: string; error: string }[];
}

export interface ISiteArchiveProps {
  sitePaths: string[];
  azureFuncBase?: string;
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any -- reading an untyped runtime global injected on window
const DEFAULT_AZURE_FUNC_BASE = (window as any).__AZURE_FUNC_BASE__ || 'https://storageiq-client.azurewebsites.net';

const shell = mergeStyles({
  maxWidth: 860,
  margin: '0 auto',
  fontFamily: '"Segoe UI", "Segoe UI Web (West European)", sans-serif'
});

const header = mergeStyles({
  background: '#0b5394',
  color: '#ffffff',
  padding: '16px 20px',
  borderRadius: '10px 10px 0 0'
});

const headerTitle = mergeStyles({
  margin: 0,
  fontSize: 18,
  fontWeight: 600
});

const headerSub = mergeStyles({
  fontSize: 12,
  opacity: 0.9,
  marginTop: 2,
  display: 'block'
});

const body = mergeStyles({
  border: '1px solid #e1e8ee',
  borderTop: 'none',
  borderRadius: '0 0 10px 10px',
  padding: 20,
  background: '#ffffff'
});

const sectionTitle = mergeStyles({
  fontWeight: 600,
  color: '#0b5394',
  fontSize: 13,
  margin: '18px 0 8px 0'
});

const filterRow = mergeStyles({
  display: 'flex',
  gap: 14,
  flexWrap: 'wrap',
  alignItems: 'flex-end'
});

const summaryGrid = mergeStyles({
  display: 'grid',
  gridTemplateColumns: 'auto 1fr',
  gap: '8px 16px',
  padding: '12px 16px',
  background: '#f3f7fb',
  border: '1px solid #e1e8ee',
  borderRadius: 6,
  fontSize: 13,
  color: '#33425a',
  marginTop: 12
});

const summaryLabel = mergeStyles({ fontWeight: 600, color: '#0b5394' });

const extensionGrid = mergeStyles({
  display: 'grid',
  gridTemplateColumns: 'repeat(auto-fill, minmax(190px, 1fr))',
  gap: '6px 16px',
  padding: '12px 16px',
  background: '#f3f7fb',
  border: '1px solid #e1e8ee',
  borderRadius: 6
});

const extensionHint = mergeStyles({
  fontSize: 12,
  color: '#666',
  marginTop: 8,
  lineHeight: 1.5
});

const clearLink = mergeStyles({
  color: '#0b5394',
  cursor: 'pointer',
  textDecoration: 'underline'
});

const actions = mergeStyles({
  display: 'flex',
  gap: 10,
  marginTop: 18,
  flexWrap: 'wrap',
  alignItems: 'center'
});

const resultOk = mergeStyles({ color: '#107c10', fontWeight: 600 });
const resultFail = mergeStyles({ color: '#a4262c', fontWeight: 600 });

function formatBytes(bytes?: number): string {
  if (!bytes) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
}

function formatDate(iso?: string): string {
  if (!iso) return '-';
  const d = new Date(iso);
  return isNaN(d.getTime()) ? '-' : d.toLocaleString();
}

const SiteArchive: React.FC<ISiteArchiveProps> = (props) => {
  const azureFuncBase = props.azureFuncBase || DEFAULT_AZURE_FUNC_BASE;

  const [sitePath, setSitePath] = React.useState<string>(props.sitePaths[0] || '');
  const [minAgeDays, setMinAgeDays] = React.useState<string>('0');
  const [minSizeKb, setMinSizeKb] = React.useState<string>('0');
  // Empty means every type. The picker is only offered once a scan has
  // reported what types the site actually holds - asking the user to
  // guess extensions before that would be guesswork.
  const [extensions, setExtensions] = React.useState<string[]>([]);
  const [includeVersions, setIncludeVersions] = React.useState<boolean>(true);
  const [maxFiles, setMaxFiles] = React.useState<string>('20');

  const [scanning, setScanning] = React.useState<boolean>(false);
  const [scan, setScan] = React.useState<IScanResponse | undefined>(undefined);
  // The site the scan on screen belongs to. Changing any input clears the
  // scan, so Archive can never run against stale numbers.
  const [scannedFor, setScannedFor] = React.useState<string>('');

  const [selected, setSelected] = React.useState<IScanFile[]>([]);
  const [confirming, setConfirming] = React.useState<boolean>(false);
  const [archiving, setArchiving] = React.useState<boolean>(false);
  const [result, setResult] = React.useState<IArchiveSiteResponse | undefined>(undefined);

  const [message, setMessage] = React.useState<string>('');
  const [messageType, setMessageType] = React.useState<MessageBarType>(MessageBarType.info);

  const selection = React.useMemo(
    () =>
      new Selection({
        onSelectionChanged: () => {
          setSelected(selection.getSelection() as IScanFile[]);
        }
      }),
    // Empty deps on purpose: the Selection instance must outlive renders.
    []
  );

  // Any change to the inputs invalidates the scan on screen. Without this
  // a user could scan one site, switch to another, and archive against
  // the first site's file list.
  const invalidateScan = (): void => {
    setScan(undefined);
    setScannedFor('');
    setSelected([]);
    setResult(undefined);
  };

  // withExtensions is passed in rather than read from state because
  // the type checkboxes call this from inside their own onChange,
  // where the state update has not been applied yet.
  const runScan = (withExtensions: string[], keepOnScreen: boolean): void => {
    if (!sitePath) return;

    setScanning(true);
    setMessage('');
    setSelected([]);
    setResult(undefined);

    if (!keepOnScreen) {
      setScan(undefined);
      setScannedFor('');
    }

    const params = new URLSearchParams({
      site_path: sitePath,
      min_age_days: minAgeDays || '0',
      min_size_bytes: String((parseInt(minSizeKb, 10) || 0) * 1024),
      extensions: withExtensions.join(','),
      include_files: 'true'
    });

    fetch(`${azureFuncBase}/scansite?${params.toString()}`)
      .then(r => r.json())
      .then((data: IScanResponse) => {
        if (data.status === 'ok') {
          setScan(data);
          setScannedFor(sitePath);
          if ((data.totals?.matchingFiles || 0) === 0) {
            setMessage('No files on this site match the current filters.');
            setMessageType(MessageBarType.info);
          }
        } else {
          setMessage(`Scan failed: ${data.message || 'unexpected response'}`);
          setMessageType(MessageBarType.error);
        }
        setScanning(false);
      })
      .catch(() => {
        setMessage('Failed to connect to the archive service.');
        setMessageType(MessageBarType.error);
        setScanning(false);
      });
  };

  const handleScan = (): void => runScan(extensions, false);

  // Ticking a type re-runs the scan so the file list always matches
  // the boxes. The current result stays on screen while it refreshes
  // rather than flashing back to the empty state.
  const rescanWithExtensions = (next: string[]): void =>
    runScan(next, true);

  const handleArchive = (): void => {
    setConfirming(false);
    setArchiving(true);
    setMessage('');
    setResult(undefined);

    fetch(`${azureFuncBase}/archivesite`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        site_path: sitePath,
        // dry_run MUST be false explicitly; the backend defaults to the
        // safe path.
        dry_run: false,
        min_age_days: parseInt(minAgeDays, 10) || 0,
        min_size_bytes: (parseInt(minSizeKb, 10) || 0) * 1024,
        extensions: extensions.join(','),
        include_versions: includeVersions,
        max_files: parseInt(maxFiles, 10) || 20
      })
    })
      .then(r => r.json())
      .then((data: IArchiveSiteResponse) => {
        if (data.status === 'ok') {
          setResult(data);
          setMessage(
            `Archived ${data.archived} of ${data.selectedFiles} file(s) in ${data.elapsedSeconds}s.` +
              (data.failed ? ` ${data.failed} failed - see below.` : '')
          );
          setMessageType(data.failed ? MessageBarType.warning : MessageBarType.success);
          // The site has changed under us, so the scan is stale.
          setScan(undefined);
          setScannedFor('');
          setSelected([]);
        } else {
          setMessage(`Archive failed: ${data.message || 'unexpected response'}`);
          setMessageType(MessageBarType.error);
        }
        setArchiving(false);
      })
      .catch(() => {
        setMessage(
          'Lost contact with the archive service. Some files may already have been archived - ' +
            'scan again before retrying.'
        );
        setMessageType(MessageBarType.error);
        setArchiving(false);
      });
  };

  const columns: IColumn[] = [
    {
      key: 'name',
      name: 'File',
      fieldName: 'name',
      minWidth: 180,
      maxWidth: 320,
      isResizable: true
    },
    {
      key: 'library',
      name: 'Library',
      fieldName: 'library',
      minWidth: 90,
      maxWidth: 140
    },
    {
      key: 'size',
      name: 'Size',
      minWidth: 70,
      maxWidth: 90,
      onRender: (item: IScanFile) => <span>{formatBytes(item.size)}</span>
    },
    {
      key: 'modified',
      name: 'Last modified',
      minWidth: 140,
      maxWidth: 180,
      onRender: (item: IScanFile) => <span>{formatDate(item.lastModified)}</span>
    }
  ];

  const matching = scan?.totals?.matchingFiles || 0;
  const scanIsCurrent = !!scan && scannedFor === sitePath;
  const cap = parseInt(maxFiles, 10) || 20;
  const willArchive = Math.min(matching, cap);

  return (
    <div className={shell}>
      <div className={header}>
        <h2 className={headerTitle}>Site Archive</h2>
        <span className={headerSub}>
          Scan a whole site, then archive the matching files to Azure Data Lake Storage
        </span>
      </div>

      <div className={body}>
        {message && (
          <MessageBar
            messageBarType={messageType}
            onDismiss={() => setMessage('')}
            styles={{ root: { marginBottom: 14, borderRadius: 6 } }}
          >
            {message}
          </MessageBar>
        )}

        <Dropdown
          label="Site"
          selectedKey={sitePath || undefined}
          options={props.sitePaths.map(p => ({ key: p, text: p } as IDropdownOption))}
          onChange={(_e, option) => {
            setSitePath(option ? String(option.key) : '');
            invalidateScan();
          }}
          disabled={scanning || archiving}
          styles={{ dropdown: { borderRadius: 6 } }}
        />

        <div className={sectionTitle}>Filters</div>
        <div className={filterRow}>
          <TextField
            label="Min age (days)"
            value={minAgeDays}
            onChange={(_e, v) => {
              setMinAgeDays(v || '0');
              invalidateScan();
            }}
            disabled={scanning || archiving}
            styles={{ root: { width: 130 }, fieldGroup: { borderRadius: 6 } }}
          />
          <TextField
            label="Min size (KB)"
            value={minSizeKb}
            onChange={(_e, v) => {
              setMinSizeKb(v || '0');
              invalidateScan();
            }}
            disabled={scanning || archiving}
            styles={{ root: { width: 130 }, fieldGroup: { borderRadius: 6 } }}
          />
          <TextField
            label="Max files"
            value={maxFiles}
            onChange={(_e, v) => setMaxFiles(v || '20')}
            disabled={scanning || archiving}
            styles={{ root: { width: 110 }, fieldGroup: { borderRadius: 6 } }}
          />
          <Checkbox
            label="Archive prior versions too"
            checked={includeVersions}
            onChange={(_e, checked) => setIncludeVersions(!!checked)}
            disabled={scanning || archiving}
            styles={{ root: { marginBottom: 6 } }}
          />
        </div>

        <div className={actions}>
          <PrimaryButton
            text={scanning ? 'Scanning...' : 'Scan site'}
            iconProps={{ iconName: 'Search' }}
            onClick={handleScan}
            disabled={!sitePath || scanning || archiving}
            styles={{
              root: { background: '#0b5394', borderRadius: 6 },
              rootHovered: { background: '#0a4577' }
            }}
          />
          {scanning && <Spinner size={SpinnerSize.small} />}
        </div>

        {scanIsCurrent && scan.totals && (
          <>
            <div className={summaryGrid}>
              <span className={summaryLabel}>Site</span>
              <span>{scan.sitePath}</span>
              <span className={summaryLabel}>Files on site</span>
              <span>
                {scan.totals.files} in {scan.totals.folders} folder(s) - {formatBytes(scan.totals.totalBytes)}
              </span>
              {extensions.length > 0 && (
                <>
                  <span className={summaryLabel}>File types</span>
                  <span>{extensions.join(', ')}</span>
                </>
              )}
              <span className={summaryLabel}>Match filters</span>
              <span>
                {scan.totals.matchingFiles} file(s) - {formatBytes(scan.totals.matchingBytes)}
              </span>
              {scan.estimatedSaving && scan.estimatedSaving.yearlyUsd > 0 && (
                <>
                  <span className={summaryLabel}>Estimated saving</span>
                  <span>
                    ${scan.estimatedSaving.monthlyUsd.toFixed(4)}/mo (${scan.estimatedSaving.yearlyUsd.toFixed(2)}/year)
                  </span>
                </>
              )}
              {scan.skippedReasons && Object.keys(scan.skippedReasons).length > 0 && (
                <>
                  <span className={summaryLabel}>Skipped</span>
                  <span>
                    {Object.keys(scan.skippedReasons)
                      .map(r => `${scan.skippedReasons?.[r]} ${r}`)
                      .join(', ')}
                  </span>
                </>
              )}
            </div>

            {(scan.libraries || [])
              .filter(l => l.error)
              .map((l, i) => (
                <MessageBar
                  key={i}
                  messageBarType={MessageBarType.warning}
                  styles={{ root: { marginTop: 10, borderRadius: 6 } }}
                >
                  Library &quot;{l.name}&quot; could not be read: {l.error}
                </MessageBar>
              ))}

            {(scan.extensionsOnSite || []).length > 0 && (
              <>
                <div className={sectionTitle}>File types on this site</div>
                <div className={extensionGrid}>
                  {(scan.extensionsOnSite || []).map(row => (
                    <Checkbox
                      key={row.extension}
                      label={`${row.extension}  (${row.files}, ${formatBytes(row.bytes)})`}
                      checked={extensions.indexOf(row.extension) !== -1}
                      disabled={scanning || archiving}
                      onChange={(_e, checked) => {
                        const next = checked
                          ? [...extensions, row.extension]
                          : extensions.filter(e => e !== row.extension);
                        setExtensions(next);
                        // The list on screen was built for the old
                        // selection, so rescan rather than leave the
                        // files and the checkboxes disagreeing.
                        rescanWithExtensions(next);
                      }}
                    />
                  ))}
                </div>
                <div className={extensionHint}>
                  {extensions.length === 0
                    ? 'Nothing ticked means every file type is included.'
                    : `Only ${extensions.join(', ')} will be archived.`}
                  {extensions.length > 0 && (
                    <>
                      {' '}
                      <span
                        className={clearLink}
                        onClick={() => {
                          setExtensions([]);
                          rescanWithExtensions([]);
                        }}
                      >
                        Clear
                      </span>
                    </>
                  )}
                </div>
              </>
            )}

            {matching > 0 && (
              <>
                <div className={sectionTitle}>
                  Files that would be archived ({matching})
                </div>

                {matching > cap && (
                  <MessageBar
                    messageBarType={MessageBarType.warning}
                    styles={{ root: { marginBottom: 10, borderRadius: 6 } }}
                  >
                    {matching} files match but Max files is {cap}, so only the first {cap} will be
                    archived. This endpoint is synchronous and the gateway cuts it off at about
                    230 seconds - run it again to continue rather than raising the cap.
                  </MessageBar>
                )}

                <DetailsList
                  items={scan.files || []}
                  columns={columns}
                  selection={selection}
                  selectionMode={SelectionMode.multiple}
                  layoutMode={DetailsListLayoutMode.justified}
                  compact
                  styles={{ root: { border: '1px solid #e1e8ee', borderRadius: 6 } }}
                />

                <MessageBar
                  messageBarType={MessageBarType.severeWarning}
                  styles={{ root: { marginTop: 12, borderRadius: 6 } }}
                >
                  Archiving copies each file to cloud storage, replaces it with a .url stub and
                  sends the original to the site recycle bin.
                  {includeVersions
                    ? ' Prior versions are archived alongside each file.'
                    : ' Prior versions will NOT be archived - they go to the recycle bin with the originals.'}
                </MessageBar>

                <div className={actions}>
                  <PrimaryButton
                    text={archiving ? 'Archiving...' : `Archive ${willArchive} file(s)`}
                    iconProps={{ iconName: 'Archive' }}
                    onClick={() => setConfirming(true)}
                    disabled={archiving || willArchive === 0}
                    styles={{
                      root: { background: '#0b5394', borderRadius: 6 },
                      rootHovered: { background: '#0a4577' }
                    }}
                  />
                  <DefaultButton
                    text="Rescan"
                    iconProps={{ iconName: 'Refresh' }}
                    onClick={handleScan}
                    disabled={scanning || archiving}
                    styles={{ root: { borderRadius: 6 } }}
                  />
                  {selected.length > 0 && (
                    <span style={{ fontSize: 12, color: '#666' }}>
                      Selection highlights rows only - the whole filtered set is archived.
                    </span>
                  )}
                </div>
              </>
            )}
          </>
        )}

        {archiving && (
          <div style={{ padding: '24px 0' }}>
            <Spinner
              size={SpinnerSize.large}
              label="Archiving - each file is copied, verified, stubbed and recycled in turn..."
            />
            <p style={{ textAlign: 'center', color: '#666', fontSize: 12, marginTop: 12 }}>
              Please leave this page open. Each original is only recycled after its copy is
              verified and its stub is in place.
            </p>
          </div>
        )}

        {result && (
          <>
            <div className={sectionTitle}>Result</div>
            <div className={summaryGrid}>
              <span className={summaryLabel}>Site</span>
              <span>{result.sitePath}</span>
              <span className={summaryLabel}>Archived</span>
              <span>
                {result.archived} of {result.selectedFiles}
                {result.failed ? ` (${result.failed} failed)` : ''}
              </span>
              <span className={summaryLabel}>Took</span>
              <span>{result.elapsedSeconds}s</span>
            </div>

            {(result.warnings || []).map((w, i) => (
              <MessageBar
                key={i}
                messageBarType={MessageBarType.warning}
                styles={{ root: { marginTop: 10, borderRadius: 6 } }}
              >
                {w}
              </MessageBar>
            ))}

            <div style={{ marginTop: 12 }}>
              {(result.results || []).map((r, i) => (
                <div
                  key={i}
                  style={{
                    display: 'flex',
                    justifyContent: 'space-between',
                    gap: 12,
                    padding: '8px 12px',
                    borderBottom: '1px solid #f0f0f0',
                    fontSize: 13,
                    flexWrap: 'wrap'
                  }}
                >
                  <span>{r.name}</span>
                  {r.status === 'archived' ? (
                    <span className={resultOk}>
                      Archived
                      {typeof r.versionCount === 'number' && r.versionCount > 0
                        ? ` - ${r.versionsArchived}/${r.versionCount} versions`
                        : ''}
                      {r.viewerUrl ? (
                        <>
                          {' - '}
                          <a href={r.viewerUrl} target="_blank" rel="noopener noreferrer">
                            view
                          </a>
                        </>
                      ) : null}
                    </span>
                  ) : (
                    <span className={resultFail}>Failed - {r.error}</span>
                  )}
                </div>
              ))}
            </div>
          </>
        )}
      </div>

      <Dialog
        hidden={!confirming}
        onDismiss={() => setConfirming(false)}
        dialogContentProps={{
          type: DialogType.normal,
          title: `Archive ${willArchive} file(s)?`,
          subText:
            `${willArchive} file(s) on ${sitePath} will be copied to cloud storage and replaced ` +
            `with .url stubs. ` +
            (extensions.length > 0
              ? `Only ${extensions.join(', ')} files are included. `
              : '') +
            (includeVersions
              ? 'Prior versions will be archived alongside them. '
              : 'Prior versions will NOT be archived and will be recycled with the originals. ') +
            `The originals go to the site recycle bin and can be restored from the archive viewer. Continue?`
        }}
      >
        <DialogFooter>
          <PrimaryButton
            text="Archive"
            onClick={handleArchive}
            styles={{ root: { background: '#0b5394' }, rootHovered: { background: '#0a4577' } }}
          />
          <DefaultButton text="Cancel" onClick={() => setConfirming(false)} />
        </DialogFooter>
      </Dialog>
    </div>
  );
};

export default SiteArchive;
