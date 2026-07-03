import * as React from 'react';
import {
  Modal,
  DetailsList,
  DetailsListLayoutMode,
  SelectionMode,
  IColumn,
  DefaultButton,
  PrimaryButton,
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

interface IFileRow {
  file_name: string;
  live_versions: number;
  archived_versions: number;
  live_mb: number;
  archived_mb: number;
  could_archive_mb: number;
  monthly_saved_usd: number;
  monthly_potential_usd: number;
}

interface ISummary {
  files_scanned: number;
  total_versions: number;
  archived_versions: number;
  live_mb: number;
  archived_mb: number;
  could_archive_mb: number;
  monthly_saved_usd: number;
  yearly_saved_usd: number;
  monthly_potential_usd: number;
  yearly_potential_usd: number;
  sp_rate_per_gb_month: number;
  adls_rate_per_gb_month: number;
  keep_latest_policy: number;
}

export interface ISiteSavingsPanelProps {
  siteName: string;
  onDismiss: () => void;
  azureFuncBase?: string;
}

const DEFAULT_AZURE_FUNC_BASE =
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  (window as any).__AZURE_FUNC_BASE__ ||
  'https://spversionarchival-e3fdgyhmaqafetb2.canadacentral-01.azurewebsites.net/api';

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

const tilesRow = mergeStyles({
  display: 'grid',
  gridTemplateColumns: 'repeat(4, 1fr)',
  gap: 12,
  padding: '16px 24px',
  background: '#f3f7fb',
  borderBottom: '1px solid #e1e8ee'
});

const tile = mergeStyles({
  background: '#ffffff',
  borderRadius: 8,
  padding: '12px 14px',
  borderLeft: '4px solid #0b5394',
  boxShadow: '0 1px 3px rgba(0,0,0,0.04)'
});

const tileLabel = mergeStyles({
  fontSize: 11,
  textTransform: 'uppercase',
  letterSpacing: '0.05em',
  color: '#6b7785',
  fontWeight: 600
});

const tileVal = mergeStyles({
  fontSize: 22,
  fontWeight: 700,
  color: '#0b5394',
  marginTop: 4
});

const tileSub = mergeStyles({
  fontSize: 11,
  color: '#8895a5',
  marginTop: 2
});

const content = mergeStyles({ padding: '8px 24px 20px 24px' });

const footer = mergeStyles({
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'space-between',
  gap: 10,
  padding: '14px 24px',
  borderTop: '1px solid #edebe9',
  background: '#fafbfc'
});

const ratesNote = mergeStyles({
  fontSize: 11,
  color: '#6b7785',
  fontStyle: 'italic'
});

const SiteSavingsPanel: React.FC<ISiteSavingsPanelProps> = (props) => {
  const azureFuncBase = props.azureFuncBase || DEFAULT_AZURE_FUNC_BASE;
  const [loading, setLoading] = React.useState<boolean>(true);
  const [summary, setSummary] = React.useState<ISummary | undefined>(undefined);
  const [files, setFiles] = React.useState<IFileRow[]>([]);
  const [error, setError] = React.useState<string>('');
  const [confirmBulk, setConfirmBulk] = React.useState<boolean>(false);
  const [bulkRunning, setBulkRunning] = React.useState<boolean>(false);
  const [bulkResult, setBulkResult] = React.useState<string>('');

  // Schedule state
  const [schedEnabled, setSchedEnabled] = React.useState<boolean>(false);
  const [schedFreq, setSchedFreq] = React.useState<string>('weekly');
  const [schedDow, setSchedDow] = React.useState<number>(0);
  const [schedDom, setSchedDom] = React.useState<number>(1);
  const [schedHour, setSchedHour] = React.useState<number>(2);
  const [schedLastRun, setSchedLastRun] = React.useState<string | null>(null);
  const [schedLastResult, setSchedLastResult] = React.useState<{files_processed:number;versions_archived:number} | null>(null);
  const [schedSaving, setSchedSaving] = React.useState<boolean>(false);
  const [schedMsg, setSchedMsg] = React.useState<string>('');

  const loadData = React.useCallback((): void => {
    setLoading(true);
    setError('');
    fetch(`${azureFuncBase}/sitesavings?keep_latest=2`)
      .then(r => r.json())
      .then(data => {
        if (data.status === 'success') {
          setSummary(data.summary);
          setFiles(data.files || []);
        } else {
          setError(data.message || 'Failed to load site savings.');
        }
        setLoading(false);
      })
      .catch(() => {
        setError('Failed to connect to savings service.');
        setLoading(false);
      });
  }, [azureFuncBase]);

  React.useEffect(() => { loadData(); }, [loadData]);

  // Load schedule config once on mount
  React.useEffect(() => {
    fetch(`${azureFuncBase}/schedule`)
      .then(r => r.json())
      .then(data => {
        if (data.status === 'ok') {
          const s = data.schedule;
          setSchedEnabled(!!s.enabled);
          setSchedFreq(s.frequency || 'weekly');
          setSchedDow(s.day_of_week ?? 0);
          setSchedDom(s.day_of_month ?? 1);
          setSchedHour(s.hour ?? 2);
          setSchedLastRun(s.last_run || null);
          setSchedLastResult(s.last_run_result || null);
        }
      })
      .catch(() => { /* schedule config unavailable — use defaults */ });
  }, [azureFuncBase]);

  const computeNextRun = (): string => {
    const now = new Date();
    const candidate = new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate(), schedHour, 0, 0));
    if (schedFreq === 'daily') {
      if (candidate <= now) candidate.setUTCDate(candidate.getUTCDate() + 1);
    } else if (schedFreq === 'weekly') {
      let daysAhead = (schedDow - candidate.getUTCDay() + 7) % 7;
      if (daysAhead === 0 && candidate <= now) daysAhead = 7;
      candidate.setUTCDate(candidate.getUTCDate() + daysAhead);
    } else {
      candidate.setUTCDate(schedDom);
      if (candidate <= now) candidate.setUTCMonth(candidate.getUTCMonth() + 1);
    }
    return candidate.toUTCString().replace(' GMT', ' UTC');
  };

  const handleSaveSchedule = (): void => {
    setSchedSaving(true);
    setSchedMsg('');
    fetch(`${azureFuncBase}/schedule`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        enabled: schedEnabled,
        frequency: schedFreq,
        day_of_week: schedDow,
        day_of_month: schedDom,
        hour: schedHour,
        keep_latest: 2,
      }),
    })
      .then(r => r.json())
      .then(data => {
        setSchedMsg(data.status === 'ok' ? 'Schedule saved.' : `Save failed: ${data.message}`);
        setSchedSaving(false);
      })
      .catch(() => {
        setSchedMsg('Failed to save schedule.');
        setSchedSaving(false);
      });
  };

  const DOW_LABELS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
  const HOUR_LABELS = Array.from({ length: 24 }, (_, i) => `${i.toString().padStart(2, '0')}:00 UTC`);

  const handleBulkArchive = (): void => {
    setConfirmBulk(false);
    setBulkRunning(true);
    setBulkResult('');
    fetch(`${azureFuncBase}/sharepointfunction?keep_latest=2`)
      .then(r => r.json())
      .then(data => {
        if (data.status === 'success') {
          const results: Array<{ archived_versions: Array<unknown> }> = data.results || [];
          const filesProcessed = results.length;
          const versionsArchived = results.reduce(
            (sum, f) => sum + (f.archived_versions || []).length, 0
          );
          setBulkResult(
            versionsArchived > 0
              ? `Done — ${filesProcessed} file(s) processed, ${versionsArchived} version(s) archived to cloud storage.`
              : 'Done — all files already have 2 or fewer versions. Nothing to archive.'
          );
          loadData(); // refresh savings table
        } else {
          setBulkResult(`Archive failed: ${data.message}`);
        }
        setBulkRunning(false);
      })
      .catch(() => {
        setBulkResult('Failed to connect to archive service.');
        setBulkRunning(false);
      });
  };

  const usd = (n: number): string => `$${n.toFixed(4)}`;
  const usdYear = (n: number): string =>
    n >= 1 ? `$${n.toFixed(2)}` : `$${n.toFixed(4)}`;

  const columns: IColumn[] = [
    { key: 'file_name', name: 'File', fieldName: 'file_name', minWidth: 180, isResizable: true },
    { key: 'live_versions', name: 'Live versions', fieldName: 'live_versions', minWidth: 80 },
    { key: 'archived_versions', name: 'Archived', fieldName: 'archived_versions', minWidth: 70 },
    { key: 'archived_mb', name: 'Archived (MB)', fieldName: 'archived_mb', minWidth: 90 },
    { key: 'could_archive_mb', name: 'Could archive (MB)', fieldName: 'could_archive_mb', minWidth: 110 },
    {
      key: 'monthly_saved_usd',
      name: 'Saving now/mo',
      minWidth: 100,
      onRender: (item: IFileRow) => <span style={{ color: '#0b6a0b', fontWeight: 600 }}>{usd(item.monthly_saved_usd)}</span>
    },
    {
      key: 'monthly_potential_usd',
      name: 'Could save/mo',
      minWidth: 100,
      onRender: (item: IFileRow) => <span style={{ color: '#a16207', fontWeight: 600 }}>{usd(item.monthly_potential_usd)}</span>
    }
  ];

  return (
    <Modal
      isOpen={true}
      onDismiss={props.onDismiss}
      isBlocking={false}
      styles={{
        main: {
          width: 980,
          maxWidth: '95vw',
          borderRadius: 10,
          overflow: 'hidden',
          boxShadow: '0 12px 48px rgba(0,0,0,0.28)'
        }
      }}
    >
      <div className={header}>
        <div className={headerLeft}>
          <h2 className={headerTitle}>Site Savings</h2>
          <span className={headerSub}>{props.siteName} — Documents library</span>
        </div>
        <IconButton
          iconProps={{ iconName: 'Cancel' }}
          ariaLabel="Close"
          onClick={props.onDismiss}
          styles={{
            root: { color: '#ffffff' },
            rootHovered: { color: '#ffffff', background: 'rgba(255,255,255,0.15)' }
          }}
        />
      </div>

      {!loading && summary && (
        <div className={tilesRow}>
          <div className={tile} style={{ borderLeftColor: '#0b5394' }}>
            <div className={tileLabel}>Files scanned</div>
            <div className={tileVal}>{summary.files_scanned}</div>
            <div className={tileSub}>{summary.total_versions} live versions in SP</div>
          </div>
          <div className={tile} style={{ borderLeftColor: '#0b6a0b' }}>
            <div className={tileLabel}>Already archived</div>
            <div className={tileVal} style={{ color: '#0b6a0b' }}>{summary.archived_mb.toFixed(2)} MB</div>
            <div className={tileSub}>{summary.archived_versions} versions in cloud</div>
          </div>
          <div className={tile} style={{ borderLeftColor: '#0b6a0b' }}>
            <div className={tileLabel}>Saving now</div>
            <div className={tileVal} style={{ color: '#0b6a0b' }}>{usd(summary.monthly_saved_usd)}/mo</div>
            <div className={tileSub}>{usdYear(summary.yearly_saved_usd)}/year</div>
          </div>
          <div className={tile} style={{ borderLeftColor: '#a16207' }}>
            <div className={tileLabel}>Could save (forecast)</div>
            <div className={tileVal} style={{ color: '#a16207' }}>{usd(summary.monthly_potential_usd)}/mo</div>
            <div className={tileSub}>{usdYear(summary.yearly_potential_usd)}/year if keep {summary.keep_latest_policy}</div>
          </div>
        </div>
      )}

      <div className={content}>
        {bulkRunning && (
          <MessageBar messageBarType={MessageBarType.info} styles={{ root: { marginBottom: 12 } }}>
            <Spinner size={SpinnerSize.xSmall} styles={{ root: { display: 'inline-block', marginRight: 8 } }} />
            Archiving all files — keeping 2 latest versions per file. This may take a few minutes...
          </MessageBar>
        )}
        {bulkResult && !bulkRunning && (
          <MessageBar
            messageBarType={bulkResult.startsWith('Archive failed') || bulkResult.startsWith('Failed') ? MessageBarType.error : MessageBarType.success}
            onDismiss={() => setBulkResult('')}
            styles={{ root: { marginBottom: 12 } }}
          >
            {bulkResult}
          </MessageBar>
        )}
        {error && (
          <MessageBar messageBarType={MessageBarType.error} styles={{ root: { marginBottom: 12 } }}>
            {error}
          </MessageBar>
        )}
        {loading ? (
          <div style={{ padding: '50px 0' }}>
            <Spinner size={SpinnerSize.large} label="Scanning library and aggregating savings..." />
          </div>
        ) : (
          <>
            <p style={{ fontSize: 13, color: '#33425a', margin: '10px 0 6px 0' }}>
              Per-file breakdown (sorted by total savings opportunity):
            </p>
            <DetailsList
              items={files}
              columns={columns}
              setKey="set"
              layoutMode={DetailsListLayoutMode.justified}
              selectionMode={SelectionMode.none}
            />
            {files.length === 0 && (
              <p style={{ color: '#666', fontSize: 13, marginTop: 10 }}>
                No files found in the library.
              </p>
            )}
          </>
        )}

        {/* ── Auto-Archive Schedule ───────────────────────────────── */}
        <div style={{
          marginTop: 24, borderTop: '1px solid #e1e8ee', paddingTop: 16
        }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 12, marginBottom: 14 }}>
            <span style={{ fontWeight: 700, fontSize: 13, color: '#0b5394', textTransform: 'uppercase', letterSpacing: '0.05em' }}>
              Auto-Archive Schedule
            </span>
            <label style={{ display: 'flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontSize: 13 }}>
              <input
                type="checkbox"
                checked={schedEnabled}
                onChange={e => setSchedEnabled(e.target.checked)}
                style={{ width: 16, height: 16, accentColor: '#0b5394', cursor: 'pointer' }}
              />
              {schedEnabled ? 'Enabled' : 'Disabled'}
            </label>
          </div>

          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 12, alignItems: 'center', opacity: schedEnabled ? 1 : 0.4, pointerEvents: schedEnabled ? 'auto' : 'none' }}>
            <label style={{ fontSize: 12, color: '#6b7785', display: 'flex', flexDirection: 'column', gap: 4 }}>
              FREQUENCY
              <select value={schedFreq} onChange={e => setSchedFreq(e.target.value)}
                style={{ padding: '5px 8px', borderRadius: 4, border: '1px solid #c8d6e5', fontSize: 13, color: '#1b2a3b' }}>
                <option value="daily">Daily</option>
                <option value="weekly">Weekly</option>
                <option value="monthly">Monthly</option>
              </select>
            </label>

            {schedFreq === 'weekly' && (
              <label style={{ fontSize: 12, color: '#6b7785', display: 'flex', flexDirection: 'column', gap: 4 }}>
                RUN ON
                <select value={schedDow} onChange={e => setSchedDow(Number(e.target.value))}
                  style={{ padding: '5px 8px', borderRadius: 4, border: '1px solid #c8d6e5', fontSize: 13, color: '#1b2a3b' }}>
                  {DOW_LABELS.map((d, i) => <option key={i} value={i}>{d}</option>)}
                </select>
              </label>
            )}

            {schedFreq === 'monthly' && (
              <label style={{ fontSize: 12, color: '#6b7785', display: 'flex', flexDirection: 'column', gap: 4 }}>
                DAY OF MONTH
                <select value={schedDom} onChange={e => setSchedDom(Number(e.target.value))}
                  style={{ padding: '5px 8px', borderRadius: 4, border: '1px solid #c8d6e5', fontSize: 13, color: '#1b2a3b' }}>
                  {Array.from({ length: 28 }, (_, i) => i + 1).map(d => <option key={d} value={d}>{d}</option>)}
                </select>
              </label>
            )}

            <label style={{ fontSize: 12, color: '#6b7785', display: 'flex', flexDirection: 'column', gap: 4 }}>
              AT (UTC)
              <select value={schedHour} onChange={e => setSchedHour(Number(e.target.value))}
                style={{ padding: '5px 8px', borderRadius: 4, border: '1px solid #c8d6e5', fontSize: 13, color: '#1b2a3b' }}>
                {HOUR_LABELS.map((h, i) => <option key={i} value={i}>{h}</option>)}
              </select>
            </label>

            <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
              <span style={{ fontSize: 12, color: '#6b7785', textTransform: 'uppercase', letterSpacing: '0.05em' }}>NEXT RUN</span>
              <span style={{ fontSize: 13, color: '#1b2a3b', fontWeight: 500 }}>{computeNextRun()}</span>
            </div>
          </div>

          {schedLastRun && (
            <p style={{ marginTop: 10, fontSize: 12, color: '#6b7785' }}>
              Last run: <strong>{new Date(schedLastRun).toUTCString().replace(' GMT', ' UTC')}</strong>
              {schedLastResult && ` — ${schedLastResult.files_processed} file(s), ${schedLastResult.versions_archived} version(s) archived`}
            </p>
          )}

          <div style={{ marginTop: 12, display: 'flex', alignItems: 'center', gap: 10 }}>
            <PrimaryButton
              text={schedSaving ? 'Saving...' : 'Save Schedule'}
              iconProps={{ iconName: 'Save' }}
              disabled={schedSaving}
              onClick={handleSaveSchedule}
              styles={{ root: { borderRadius: 6, background: '#0b5394' }, rootHovered: { background: '#0a4577' } }}
            />
            {schedMsg && (
              <span style={{ fontSize: 12, color: schedMsg.startsWith('Schedule saved') ? '#0b6a0b' : '#a4262c', fontWeight: 500 }}>
                {schedMsg}
              </span>
            )}
          </div>
        </div>
      </div>

      <div className={footer}>
        <span className={ratesNote}>
          {summary && `Rates: SP $${summary.sp_rate_per_gb_month}/GB/mo · ADLS Cool $${summary.adls_rate_per_gb_month}/GB/mo (May 2026)`}
        </span>
        <div style={{ display: 'flex', gap: 10 }}>
          <PrimaryButton
            text={bulkRunning ? 'Archiving...' : 'Archive All Files (keep 2)'}
            iconProps={{ iconName: 'Archive' }}
            disabled={bulkRunning || loading}
            title="Archive older versions across all files in this library, keeping the 2 latest per file"
            onClick={() => setConfirmBulk(true)}
            styles={{
              root: { borderRadius: 6, background: '#a16207', border: 'none' },
              rootHovered: { background: '#854d0e', border: 'none' }
            }}
          />
          <DefaultButton text="Close" onClick={props.onDismiss} styles={{ root: { borderRadius: 6 } }} />
        </div>
      </div>

      <Dialog
        hidden={!confirmBulk}
        onDismiss={() => setConfirmBulk(false)}
        dialogContentProps={{
          type: DialogType.normal,
          title: 'Archive all files — keep 2 versions?',
          subText: `This will scan every file in the "${props.siteName}" Documents library, keep the 2 latest versions in SharePoint, and move all older versions to cloud storage (ADLS). Archived versions remain viewable and restorable. This cannot be undone in bulk — continue?`
        }}
      >
        <DialogFooter>
          <PrimaryButton
            text="Yes, Archive All"
            onClick={handleBulkArchive}
            styles={{ root: { background: '#a16207' }, rootHovered: { background: '#854d0e' } }}
          />
          <DefaultButton text="Cancel" onClick={() => setConfirmBulk(false)} />
        </DialogFooter>
      </Dialog>
    </Modal>
  );
};

export default SiteSavingsPanel;
