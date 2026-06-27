import * as React from 'react';
import {
  Modal,
  DetailsList,
  DetailsListLayoutMode,
  SelectionMode,
  IColumn,
  DefaultButton,
  Spinner,
  SpinnerSize,
  MessageBar,
  MessageBarType,
  IconButton,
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

  React.useEffect(() => {
    setLoading(true);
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
      </div>

      <div className={footer}>
        <span className={ratesNote}>
          {summary && `Rates: SP $${summary.sp_rate_per_gb_month}/GB/mo · ADLS Cool $${summary.adls_rate_per_gb_month}/GB/mo (May 2026)`}
        </span>
        <DefaultButton text="Close" onClick={props.onDismiss} styles={{ root: { borderRadius: 6 } }} />
      </div>
    </Modal>
  );
};

export default SiteSavingsPanel;
