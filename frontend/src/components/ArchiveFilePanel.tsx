import * as React from 'react';
import {
  Modal,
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
  Checkbox,
  mergeStyles
} from '@fluentui/react';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface IArchivePlan {
  archiveId: string;
  fileName: string;
  origSize: number;
  container: string;
  blobPath: string;
  metaPath: string;
  stubName: string;
  viewerUrl: string;
  includeVersions?: boolean;
  versionCount?: number;
  versionBytes?: number;
}

export interface IArchivedVersion {
  versionId: string;
  status: string;
  sha256?: string;
  blobPath?: string;
  bytesCopied?: number;
  lastModified?: string;
  modifiedBy?: string;
  error?: string;
}

export interface IArchiveResult {
  archiveId: string;
  state: string;
  fileName: string;
  origSize: number;
  /** Bytes actually hashed and stored; can differ from origSize. */
  bytesCopied?: number;
  sha256: string;
  blobPath: string;
  stubId: string;
  stubName: string;
  columnsPatched: boolean;
  viewerUrl: string;
  includeVersions?: boolean;
  versionCount?: number;
  versionsArchived?: number;
  versionsFailed?: number;
  versions?: IArchivedVersion[];
  warnings?: string[];
}

export interface IArchiveFilePanelProps {
  /** File name from the list row (FileLeafRef). */
  fileName: string;
  /** SharePoint *list item* ID of the selected row. */
  listItemId: number;
  /** Title of the list/library the row lives in (e.g. "Documents"). */
  listTitle: string;
  /** Absolute site URL, used for the REST driveItem lookup. */
  webAbsoluteUrl: string;
  /** SPFx HTTP client, carries ambient site auth. */
  spHttpClient: SPHttpClient;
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

const content = mergeStyles({ padding: '16px 24px 20px 24px' });

const footer = mergeStyles({
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'space-between',
  gap: 10,
  padding: '14px 24px',
  borderTop: '1px solid #edebe9',
  background: '#fafbfc'
});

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

const infoValue = mergeStyles({
  wordBreak: 'break-all',
  fontFamily: 'Consolas, Monaco, monospace',
  fontSize: 12
});

const planList = mergeStyles({
  margin: '10px 0 0 0',
  padding: 0,
  fontSize: 13,
  color: '#33425a'
});

const planStep = mergeStyles({
  display: 'flex',
  alignItems: 'flex-start',
  gap: 8,
  lineHeight: '20px',
  minHeight: 20,
  marginBottom: 6
});

const planStepNum = mergeStyles({
  flex: '0 0 auto',
  fontWeight: 600,
  color: '#0b5394',
  lineHeight: '20px'
});

const planStepText = mergeStyles({
  flex: '1 1 auto',
  lineHeight: '20px',
  wordBreak: 'break-word'
});

const savingsStrip = mergeStyles({
  display: 'flex',
  alignItems: 'center',
  gap: 10,
  padding: '10px 16px',
  marginTop: 12,
  background: 'linear-gradient(90deg, #e7f7ec 0%, #f3fbf6 100%)',
  border: '1px solid #d4ecd9',
  borderRadius: 6,
  fontSize: 13,
  color: '#1e4b2e'
});

const savingsBadge = mergeStyles({ fontWeight: 700, color: '#0b6a0b', fontSize: 15 });

const sectionTitle = mergeStyles({
  fontSize: 13,
  fontWeight: 600,
  color: '#0b5394',
  margin: '18px 0 6px 0'
});

const stepLine = mergeStyles({
  display: 'flex',
  alignItems: 'center',
  gap: 8,
  fontSize: 13,
  color: '#33425a',
  padding: '3px 0',
  lineHeight: '20px',
  minHeight: 20
});

// SharePoint $0.20/GB vs ADLS Cool $0.01/GB (May 2026 rates), matching
// the rates quoted in VersionPanel's savings strip.
const SP_RATE_PER_GB = 0.20;
const ADLS_RATE_PER_GB = 0.01;

const formatBytes = (bytes: number): string => {
  if (!bytes || bytes < 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
};

const monthlySaving = (bytes: number): number => {
  const gb = bytes / (1024 * 1024 * 1024);
  return gb * (SP_RATE_PER_GB - ADLS_RATE_PER_GB);
};

interface IDriveItemLookup {
  File?: { VroomItemID?: string };
  'odata.error'?: { message?: { value?: string } };
}

interface IArchiveResponse extends IArchiveResult {
  status?: string;
  dryRun?: boolean;
  message?: string;
  lastState?: string;
  originalIntact?: boolean;
  // Absent when there was no stub to roll back.
  stubRolledBack?: boolean;
  plan?: IArchivePlan;
  wouldPerform?: string[];
}

/**
 * "https://x.sharepoint.com/sites/GRC" -> "/sites/GRC"
 *
 * The backend resolves the site per request. Without this the command
 * set would always archive against the DEFAULT site, so running it
 * from any other site 404s on the item lookup - seen on real data.
 */
function sitePathFromUrl(absoluteUrl: string): string {
  if (!absoluteUrl) return '';
  const marker = '.sharepoint.com';
  const at = absoluteUrl.indexOf(marker);
  if (at === -1) return '';
  return absoluteUrl.slice(at + marker.length) || '/';
}

function pluralVersions(n: number): string {
  return n === 1 ? '1 prior version' : `${n} prior versions`;
}

const ArchiveFilePanel: React.FC<IArchiveFilePanelProps> = (props) => {
  const azureFuncBase = props.azureFuncBase || DEFAULT_AZURE_FUNC_BASE;

  // Graph driveItem ID, resolved from the SharePoint list item ID. The
  // archivefile endpoint keys off the driveItem ID, but SPFx list rows only
  // expose the list item ID, so we resolve it here via SharePoint REST.
  const [itemId, setItemId] = React.useState<string>('');
  const [resolving, setResolving] = React.useState<boolean>(true);

  const [plan, setPlan] = React.useState<IArchivePlan | undefined>(undefined);
  const [wouldPerform, setWouldPerform] = React.useState<string[]>([]);
  // Defaults ON, matching the backend. Recycling an item takes its
  // version history with it, so dropping versions must be a deliberate
  // choice rather than something that happens by not noticing a box.
  const [includeVersions, setIncludeVersions] = React.useState<boolean>(true);
  const [previewing, setPreviewing] = React.useState<boolean>(false);

  const [confirming, setConfirming] = React.useState<boolean>(false);
  const [archiving, setArchiving] = React.useState<boolean>(false);
  const [result, setResult] = React.useState<IArchiveResult | undefined>(undefined);

  const [message, setMessage] = React.useState<string>('');
  const [messageType, setMessageType] = React.useState<MessageBarType>(MessageBarType.info);

  // Resolve the driveItem ID once on mount. $expand=File gives us
  // File.VroomItemID (the driveItem ID) plus the size, in a single call.
  React.useEffect(() => {
    const url =
      `${props.webAbsoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(props.listTitle)}')` +
      `/items(${props.listItemId})?$select=Id,FileLeafRef,File/VroomItemID,File/Length,File/ServerRelativeUrl&$expand=File`;

    props.spHttpClient
      .get(url, SPHttpClient.configurations.v1)
      .then((r: SPHttpClientResponse) => r.json())
      .then((data: IDriveItemLookup) => {
        const vroomId = data && data.File ? data.File.VroomItemID : undefined;
        if (vroomId) {
          setItemId(vroomId);
        } else {
          const odataError = data ? data['odata.error'] : undefined;
          const detail = odataError && odataError.message ? odataError.message.value : undefined;
          setMessage(
            `Could not resolve the file's drive item ID${detail ? `: ${detail}` : '. The selected row may be a folder or an item without a file.'}`
          );
          setMessageType(MessageBarType.error);
        }
        setResolving(false);
      })
      .catch(() => {
        setMessage('Failed to look up the file in SharePoint. Check that the library name is correct and try again.');
        setMessageType(MessageBarType.error);
        setResolving(false);
      });
  }, [props.spHttpClient, props.webAbsoluteUrl, props.listTitle, props.listItemId]);

  // Step 1 - dry run. The backend defaults dry_run to true, but we pass it
  // explicitly so the intent is visible at the call site either way.
  //
  // withVersions is passed in rather than read from state because the
  // checkbox calls this from inside its own onChange, where the state
  // update has not been applied yet.
  const runDryRun = (withVersions: boolean, keepPlanOnScreen: boolean): void => {
    if (!itemId) return;
    setPreviewing(true);
    setMessage('');

    if (!keepPlanOnScreen) {
      setPlan(undefined);
      setWouldPerform([]);
    }

    fetch(`${azureFuncBase}/archivefile`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        item_id: itemId,
        dry_run: true,
        include_versions: withVersions,
        site_path: sitePathFromUrl(props.webAbsoluteUrl)
      })
    })
      .then(r => r.json())
      .then((data: IArchiveResponse) => {
        if (data.status && data.status !== 'error' && data.plan) {
          setPlan(data.plan);
          setWouldPerform(data.wouldPerform || []);
        } else {
          setMessage(`Preview failed: ${data.message || 'unexpected response from the archive service'}`);
          setMessageType(MessageBarType.error);
        }
        setPreviewing(false);
      })
      .catch(() => {
        setMessage('Failed to connect to the archive service.');
        setMessageType(MessageBarType.error);
        setPreviewing(false);
      });
  };

  const handlePreview = (): void => runDryRun(includeVersions, false);

  // Toggling the checkbox re-runs the plan so the steps on screen always
  // match the box. The existing plan stays visible while it refreshes,
  // so the panel does not flash back to the initial state.
  const refreshPlan = (withVersions: boolean): void => runDryRun(withVersions, true);

  // Step 2 - the real run. dry_run MUST be false explicitly; the backend
  // treats a missing value as a dry run.
  const handleArchive = (): void => {
    if (!itemId) return;
    setConfirming(false);
    setArchiving(true);
    setMessage('');

    fetch(`${azureFuncBase}/archivefile`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        item_id: itemId,
        dry_run: false,
        include_versions: includeVersions,
        site_path: sitePathFromUrl(props.webAbsoluteUrl)
      })
    })
      .then(r => r.json())
      .then((data: IArchiveResponse) => {
        if (data.status === 'ok' && data.dryRun === false) {
          setResult(data);
          setMessage(`"${data.fileName}" archived to cloud storage. The original is in the site recycle bin.`);
          setMessageType(MessageBarType.success);
        } else {
          const lastState = data.lastState ? ` (last state: ${data.lastState})` : '';
          // The original is only recycled as the very last step, so a
          // failure always leaves the real file in place. Say so - the
          // raw Graph error on its own reads like data loss.
          const intact = data.originalIntact
            ? ' Your original file is still in the library and was not touched.'
            : '';
          const stubNote =
            data.stubRolledBack === false
              ? ' The .url stub could not be removed automatically - please delete it by hand.'
              : data.stubRolledBack === true
                ? ' The partial stub was removed.'
                : '';
          setMessage(
            `Archive failed: ${data.message || 'unexpected response from the archive service'}${lastState}.${intact}${stubNote}`
          );
          setMessageType(MessageBarType.error);
        }
        setArchiving(false);
      })
      .catch(() => {
        setMessage('Failed to connect to the archive service. The file may or may not have been archived - check the archive viewer before retrying.');
        setMessageType(MessageBarType.error);
        setArchiving(false);
      });
  };

  const lower = props.fileName.toLowerCase();
  const isStub = lower.substring(lower.length - 4) === '.url';
  const busy = resolving || previewing || archiving;
  const size = result ? result.origSize : (plan ? plan.origSize : 0);

  return (
    <Modal
      isOpen={true}
      onDismiss={props.onDismiss}
      isBlocking={archiving}
      styles={{
        main: {
          width: 680,
          maxWidth: '92vw',
          borderRadius: 10,
          overflow: 'hidden',
          boxShadow: '0 12px 48px rgba(0,0,0,0.28)'
        }
      }}
    >
      <div className={header}>
        <div className={headerLeft}>
          <h2 className={headerTitle}>Archive File</h2>
          <span className={headerSub}>{props.fileName}</span>
        </div>
        <IconButton
          iconProps={{ iconName: 'Cancel' }}
          ariaLabel="Close"
          onClick={props.onDismiss}
          disabled={archiving}
          styles={{ root: { color: '#ffffff' }, rootHovered: { color: '#ffffff', background: 'rgba(255,255,255,0.15)' } }}
        />
      </div>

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

        {isStub && (
          <MessageBar messageBarType={MessageBarType.warning} styles={{ root: { marginBottom: 12, borderRadius: 6 } }}>
            This is already an archive stub. Open it to view, download or restore the archived file.
          </MessageBar>
        )}

        {resolving ? (
          <div style={{ padding: '40px 0' }}>
            <Spinner size={SpinnerSize.large} label="Looking up the file..." />
          </div>
        ) : archiving ? (
          <div style={{ padding: '30px 0' }}>
            <Spinner size={SpinnerSize.large} label="Archiving - copying bytes, verifying hash, writing the stub..." />
            <p style={{ textAlign: 'center', color: '#666', fontSize: 12, marginTop: 14 }}>
              Please leave this window open. The original file is only recycled after the
              copy is verified and the stub is in place.
            </p>
          </div>
        ) : result ? (
          /* ---------- Confirmation ---------- */
          <>
            <div className={infoGrid}>
              <span className={infoLabel}>File</span>
              <span>{result.fileName}</span>
              <span className={infoLabel}>Size</span>
              <span>{formatBytes(result.origSize)}</span>
              <span className={infoLabel}>Archive ID</span>
              <span className={infoValue}>{result.archiveId}</span>
              <span className={infoLabel}>SHA-256</span>
              <span className={infoValue}>{result.sha256}</span>
              <span className={infoLabel}>Blob path</span>
              <span className={infoValue}>{result.blobPath}</span>
              <span className={infoLabel}>State</span>
              <span>{result.state}</span>
              <span className={infoLabel}>Stub</span>
              <span>{result.stubName}</span>
              {(result.versionCount || 0) > 0 && (
                <>
                  <span className={infoLabel}>Versions archived</span>
                  <span>
                    {result.versionsArchived || 0} of {result.versionCount}
                    {(result.versionsFailed || 0) > 0 ? ` (${result.versionsFailed} failed)` : ''}
                  </span>
                </>
              )}
            </div>

            {(result.warnings || []).map((w, i) => (
              <MessageBar
                key={i}
                messageBarType={MessageBarType.warning}
                styles={{ root: { marginTop: 12, borderRadius: 6 } }}
              >
                {w}
              </MessageBar>
            ))}

            {!result.columnsPatched && (
              <MessageBar messageBarType={MessageBarType.warning} styles={{ root: { marginTop: 12, borderRadius: 6 } }}>
                The file is safely archived, but the stub&apos;s archive columns could not be set.
                Run <strong>setuplibrarycolumns</strong> on this library, and the next archive will
                populate them.
              </MessageBar>
            )}

            {size > 0 && (
              <div className={savingsStrip}>
                <span className={savingsBadge}>{formatBytes(size)}</span>
                <span>freed in SharePoint</span>
                <span>&middot;</span>
                <span className={savingsBadge}>${monthlySaving(size).toFixed(4)}/mo</span>
                <span>(${(monthlySaving(size) * 12).toFixed(2)}/year)</span>
              </div>
            )}
          </>
        ) : plan ? (
          /* ---------- Dry-run preview ---------- */
          <>
            <div className={infoGrid}>
              <span className={infoLabel}>File</span>
              <span>{plan.fileName}</span>
              <span className={infoLabel}>Size</span>
              <span>{formatBytes(plan.origSize)}</span>
              <span className={infoLabel}>Destination</span>
              <span className={infoValue}>{plan.container}/{plan.blobPath}</span>
              <span className={infoLabel}>Stub</span>
              <span>{plan.stubName}</span>
              {(plan.versionCount || 0) > 0 && (
                <>
                  <span className={infoLabel}>Version history</span>
                  <span>
                    {pluralVersions(plan.versionCount || 0)}
                    {plan.versionBytes ? ` (${formatBytes(plan.versionBytes)})` : ''}
                  </span>
                </>
              )}
            </div>

            {(plan.versionCount || 0) > 0 && (
              <div style={{ marginTop: 14 }}>
                <Checkbox
                  label={`Archive ${pluralVersions(plan.versionCount || 0)} too${
                    plan.versionBytes ? ` (${formatBytes(plan.versionBytes)})` : ''
                  }`}
                  checked={includeVersions}
                  disabled={previewing || archiving}
                  onChange={(_e, checked) => {
                    const next = !!checked;
                    setIncludeVersions(next);
                    // The plan on screen was computed for the old value, so
                    // re-run the dry run rather than leaving the steps and
                    // the checkbox disagreeing.
                    refreshPlan(next);
                  }}
                />
                {!includeVersions && (
                  <MessageBar
                    messageBarType={MessageBarType.severeWarning}
                    styles={{ root: { marginTop: 10, borderRadius: 6 } }}
                  >
                    {pluralVersions(plan.versionCount || 0)} will be recycled with the original
                    and recoverable only from the SharePoint recycle bin for 93 days.
                  </MessageBar>
                )}
              </div>
            )}

            {wouldPerform.length > 0 && (
              <>
                <div className={sectionTitle}>Archiving will:</div>
                <div className={planList}>
                  {wouldPerform.map((step, i) => (
                    <div className={planStep} key={i}>
                      <span className={planStepNum}>{i + 1}.</span>
                      <span className={planStepText}>{step}</span>
                    </div>
                  ))}
                </div>
              </>
            )}

            {plan.origSize > 0 && (
              <div className={savingsStrip}>
                <span className={savingsBadge}>{formatBytes(plan.origSize)}</span>
                <span>would be freed in SharePoint</span>
                <span>&middot;</span>
                <span className={savingsBadge}>${monthlySaving(plan.origSize).toFixed(4)}/mo</span>
                <span>(${(monthlySaving(plan.origSize) * 12).toFixed(2)}/year)</span>
              </div>
            )}
          </>
        ) : (
          /* ---------- Initial state ---------- */
          <>
            <div className={infoGrid}>
              <span className={infoLabel}>File</span>
              <span>{props.fileName}</span>
              <span className={infoLabel}>Library</span>
              <span>{props.listTitle}</span>
              <span className={infoLabel}>Drive item ID</span>
              <span className={infoValue}>{itemId || '-'}</span>
            </div>

            {/* Also offered here, not just after a preview: archiving
                straight from this screen would otherwise take the
                version history with no choice shown. The exact count
                is unknown until the dry run, so the label stays
                general. */}
            <div style={{ marginTop: 14 }}>
              <Checkbox
                label="Archive prior versions too"
                checked={includeVersions}
                disabled={previewing || archiving}
                onChange={(_e, checked) => setIncludeVersions(!!checked)}
              />
              {!includeVersions && (
                <MessageBar
                  messageBarType={MessageBarType.severeWarning}
                  styles={{ root: { marginTop: 10, borderRadius: 6 } }}
                >
                  Any prior versions will be recycled with the original and recoverable
                  only from the SharePoint recycle bin for 93 days. Preview to see how
                  many there are.
                </MessageBar>
              )}
            </div>

            <div className={sectionTitle}>What archiving does</div>
            <div>
              <div className={stepLine}>1. Copies the file to Azure Data Lake Storage</div>
              <div className={stepLine}>2. Verifies the copy with a SHA-256 hash</div>
              <div className={stepLine}>3. Leaves a .url stub in SharePoint that opens the archive viewer</div>
            </div>
            <p style={{ fontSize: 12, color: '#666', marginTop: 12 }}>
              The original is never removed until the copy is verified and the stub is in place,
              and it goes to the recycle bin rather than being deleted outright. Preview first to
              see exactly what will happen.
            </p>
          </>
        )}
      </div>

      <div className={footer}>
        <div style={{ display: 'flex', gap: 10 }}>
          {!result && (
            <DefaultButton
              text={previewing ? 'Checking...' : 'Preview'}
              iconProps={{ iconName: 'View' }}
              disabled={busy || !itemId || isStub}
              title={isStub ? 'This is already an archive stub' : 'Dry run - nothing is written or deleted'}
              onClick={handlePreview}
              styles={{ root: { borderRadius: 6 } }}
            />
          )}
        </div>

        <div style={{ display: 'flex', gap: 10 }}>
          {result ? (
            <>
              <DefaultButton
                text="Open archive viewer"
                iconProps={{ iconName: 'OpenInNewWindow' }}
                onClick={() => window.open(result.viewerUrl, '_blank', 'noopener,noreferrer')}
                styles={{ root: { borderRadius: 6 } }}
              />
              <PrimaryButton
                text="Done"
                onClick={props.onDismiss}
                styles={{ root: { borderRadius: 6, background: '#0b5394' }, rootHovered: { background: '#0a4577' } }}
              />
            </>
          ) : (
            <>
              <PrimaryButton
                text="Archive to ADLS"
                iconProps={{ iconName: 'Archive' }}
                disabled={busy || !itemId || isStub}
                title={isStub ? 'This is already an archive stub' : 'Copy to cloud storage and recycle the original'}
                onClick={() => setConfirming(true)}
                styles={{ root: { borderRadius: 6, background: '#0b5394' }, rootHovered: { background: '#0a4577' } }}
              />
              <DefaultButton text="Cancel" onClick={props.onDismiss} disabled={archiving} styles={{ root: { borderRadius: 6 } }} />
            </>
          )}
        </div>
      </div>

      <Dialog
        hidden={!confirming}
        onDismiss={() => setConfirming(false)}
        dialogContentProps={{
          type: DialogType.normal,
          title: 'Archive this file?',
          subText:
            `"${props.fileName}" will be copied to cloud storage and replaced with a .url stub. ` +
            ((plan?.versionCount || 0) > 0
              ? plan?.includeVersions === false
                ? `${pluralVersions(plan?.versionCount || 0)} will NOT be archived and will be recycled with the original. `
                : `${pluralVersions(plan?.versionCount || 0)} will be archived alongside it. `
              : '') +
            `The original goes to the site recycle bin and can be restored from the archive viewer at any time. Continue?`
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
    </Modal>
  );
};

export default ArchiveFilePanel;
