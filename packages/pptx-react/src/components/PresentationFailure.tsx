import type { CSSProperties, ReactNode } from 'react';
import { browserTooOld } from '../../../../shared/office-session/engineSupport';
import { useTranslation } from '../i18n';

/** `open`: the file never opened; `stopped`: the editor failed after opening; `load`: the editor code did not load. */
export type PresentationFailureKind = 'open' | 'stopped' | 'load';

const COPY = {
  open: ['editor.openError', 'editor.openErrorDescription'],
  stopped: ['editor.stoppedError', 'editor.stoppedErrorDescription'],
  load: ['editor.loadError', 'editor.loadErrorDescription'],
} as const;

const overlay: CSSProperties = {
  position: 'absolute',
  inset: 0,
  zIndex: 3,
  justifyContent: 'center',
  padding: 24,
  background: '#ffffff',
};

const banner: CSSProperties = {
  position: 'absolute',
  left: 0,
  right: 0,
  bottom: 0,
  zIndex: 3,
  padding: '10px 16px',
  borderTop: '1px solid #e0e0e0',
  background: '#fafafa',
};

const action: CSSProperties = {
  marginTop: 4,
  padding: '6px 16px',
  border: '1px solid #dadce0',
  borderRadius: 6,
  background: '#ffffff',
  color: '#202124',
  font: 'inherit',
  cursor: 'pointer',
};

/**
 * A failure in place of the presentation: a title, a short explanation, an
 * optional Reload page or other action, and the technical message behind a details disclosure.
 */
export function PresentationFailure({ kind, details, onReload, children, className, style }: {
  kind: PresentationFailureKind;
  details?: string;
  onReload?: () => void;
  children?: ReactNode;
  className?: string;
  style?: CSSProperties;
}) {
  const { t } = useTranslation();
  const tooOld = kind !== 'stopped' && browserTooOld();
  const [title, description] = COPY[tooOld ? 'load' : kind];
  return (
    <div
      data-testid="pptx-error"
      data-failure={kind}
      role="alert"
      className={className}
      style={{
        display: 'flex',
        flexDirection: 'column',
        alignItems: 'center',
        gap: 8,
        boxSizing: 'border-box',
        textAlign: 'center',
        color: '#202124',
        font: '14px ui-sans-serif, system-ui, sans-serif',
        ...(kind === 'stopped' ? banner : overlay),
        ...style,
      }}
    >
      <strong style={{ fontSize: kind === 'stopped' ? 14 : 16, fontWeight: 600 }}>{t(title)}</strong>
      <span style={{ maxWidth: 420, color: '#5f6368' }}>{t(tooOld ? 'editor.browserTooOld' : description)}</span>
      {onReload && !tooOld && <button type="button" onClick={onReload} style={action}>{t('editor.reloadPage')}</button>}
      {children}
      {details && (
        <details style={{ maxWidth: 480, color: '#5f6368', fontSize: 12 }}>
          <summary style={{ cursor: 'pointer' }}>{t('editor.showDetails')}</summary>
          <pre style={{ margin: '8px 0 0', whiteSpace: 'pre-wrap', wordBreak: 'break-word', textAlign: 'start' }}>
            {details}
          </pre>
        </details>
      )}
    </div>
  );
}

export const presentationFailureAction = action;
