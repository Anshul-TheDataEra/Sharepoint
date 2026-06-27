import * as React from 'react';
import {
  Modal,
  IconButton,
  DefaultButton,
  mergeStyles
} from '@fluentui/react';
import { COST_INTELLIGENCE_HTML } from './costIntelligenceHtml';

export interface ICostIntelligencePanelProps {
  /**
   * Optional external URL. If omitted, the dashboard is rendered
   * inline from the embedded HTML (default — works even if SharePoint
   * blocks .html rendering from document libraries).
   */
  url?: string;
  onDismiss: () => void;
}

const header = mergeStyles({
  background: 'linear-gradient(135deg, #0b5394 0%, #1a73c4 100%)',
  color: '#ffffff',
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'space-between',
  padding: '12px 20px',
  flex: '0 0 auto'
});

const headerLeft = mergeStyles({ display: 'flex', flexDirection: 'column' });
const headerTitle = mergeStyles({ fontSize: 16, fontWeight: 600, margin: 0 });
const headerSub = mergeStyles({ fontSize: 11, opacity: 0.85, marginTop: 2 });

const iframeWrap = mergeStyles({
  flex: '1 1 auto',
  width: '100%',
  height: '100%',
  background: '#0a0a0a'
});

const CostIntelligencePanel: React.FC<ICostIntelligencePanelProps> = (props) => {
  const [errorLoading, setErrorLoading] = React.useState<boolean>(false);

  // If an external URL was passed, use src; otherwise render the
  // bundled HTML via a Blob URL. Blob URLs give the iframe its
  // own opaque origin, so SharePoint's strict Content Security
  // Policy does NOT apply inside the iframe (which is what was
  // blocking the dashboard's inline scripts + CDN-loaded Chart.js
  // when we tried srcDoc).
  const useInline = !props.url;

  const blobUrl = React.useMemo(() => {
    if (!useInline) return undefined;
    const blob = new Blob([COST_INTELLIGENCE_HTML], { type: 'text/html' });
    return URL.createObjectURL(blob);
  }, [useInline]);

  React.useEffect(() => {
    // Revoke the blob URL when the panel unmounts to free memory.
    return () => {
      if (blobUrl) URL.revokeObjectURL(blobUrl);
    };
  }, [blobUrl]);

  return (
    <Modal
      isOpen={true}
      onDismiss={props.onDismiss}
      isBlocking={false}
      styles={{
        main: {
          width: '96vw',
          height: '96vh',
          maxWidth: '96vw',
          borderRadius: 8,
          overflow: 'hidden',
          boxShadow: '0 12px 48px rgba(0,0,0,0.32)',
          display: 'flex',
          flexDirection: 'column'
        }
      }}
    >
      <div className={header}>
        <div className={headerLeft}>
          <h2 className={headerTitle}>Cost Intelligence Dashboard</h2>
          <span className={headerSub}>StorageIQ — SharePoint cost analysis (demo data)</span>
        </div>
        <div style={{ display: 'flex', gap: 6 }}>
          {!useInline && (
            <DefaultButton
              text="Open in new tab"
              iconProps={{ iconName: 'OpenInNewWindow' }}
              onClick={() => window.open(props.url, '_blank')}
              styles={{
                root: { background: 'rgba(255,255,255,0.12)', color: '#fff', border: 'none', borderRadius: 4 },
                rootHovered: { background: 'rgba(255,255,255,0.22)', color: '#fff' }
              }}
            />
          )}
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
      </div>

      <div className={iframeWrap}>
        {errorLoading ? (
          <div style={{ padding: 40, color: '#fff', fontFamily: 'Segoe UI, sans-serif' }}>
            <h3>Could not load Cost Intelligence dashboard</h3>
            <p style={{ color: '#bbb', marginTop: 16 }}>
              Please contact your administrator.
            </p>
          </div>
        ) : useInline ? (
          <iframe
            src={blobUrl}
            title="Cost Intelligence Dashboard"
            style={{ width: '100%', height: '100%', border: 'none', background: '#0a0a0a' }}
            allow="fullscreen"
            onError={() => setErrorLoading(true)}
          />
        ) : (
          <iframe
            src={props.url}
            title="Cost Intelligence Dashboard"
            style={{ width: '100%', height: '100%', border: 'none', background: '#0a0a0a' }}
            allow="fullscreen"
            onError={() => setErrorLoading(true)}
          />
        )}
      </div>
    </Modal>
  );
};

export default CostIntelligencePanel;
