import type { CSSProperties } from 'react';
import { browserTooOld } from '../../../../shared/office-session/engineSupport';
import { useTranslation } from '../i18n';

/** `open`: the file never opened; `join`: it opened, but not with what the others changed; `stopped`: the editor failed after opening; `load`: the editor code did not load. */
export type WorkbookFailureKind = 'open' | 'join' | 'stopped' | 'load';

const COPY = {
  open: ['editor.openError', 'editor.openErrorDescription'],
  join: ['editor.joinError', 'editor.joinErrorDescription'],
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

/**
 * A failure in place of the workbook: a title, a short explanation, an
 * optional Reload page, and the technical message behind a details disclosure.
 */
export function WorkbookFailure({ kind, details, onReload, action, className, style }: {
  kind: WorkbookFailureKind;
  details?: string;
  onReload?: () => void;
  action?: { description: string; label: string; disabled: boolean; onClick: () => void };
  className?: string;
  style?: CSSProperties;
}) {
  const { t } = useTranslation();
  const tooOld = kind !== 'stopped' && browserTooOld();
  const [title, description] = COPY[tooOld ? 'load' : kind];
  return (
    <div
      dir={action ? 'auto' : 'ltr'}
      data-testid="xlsx-error"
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
        ...(kind !== 'stopped' && overlay),
        ...style,
      }}
    >
      <strong style={{ fontSize: kind === 'stopped' ? 14 : 16, fontWeight: 600 }}>{t(title)}</strong>
      <span style={{ maxWidth: 420, color: '#5f6368' }}>{action?.description ?? t(tooOld ? 'editor.browserTooOld' : description)}</span>
      {(action || (onReload && !tooOld)) && (
        <button
          type="button"
          disabled={action?.disabled}
          onClick={action?.onClick ?? onReload}
          style={{
            marginTop: 4,
            padding: '6px 16px',
            border: '1px solid #dadce0',
            borderRadius: 6,
            background: '#ffffff',
            color: '#202124',
            font: 'inherit',
            cursor: 'pointer',
          }}
        >
          {action?.label ?? t('editor.reloadPage')}
        </button>
      )}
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
