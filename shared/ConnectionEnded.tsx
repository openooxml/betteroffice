import { memo, useLayoutEffect, useState, type CSSProperties } from 'react';
import { toolbarPrimaryButtonStyle, toolbarRailStyle, toolbarTheme, useFocusRing } from './react-toolbar/theme';

type Ended = 'retry' | 'reload' | undefined;
type StatusSource = {
  readonly ended?: Ended;
  onStatus(listener: (change: { ended?: Ended }) => void): () => void;
  connect?(): void;
};

function supportsStatus(source: object): source is StatusSource {
  return 'onStatus' in source && typeof source.onStatus === 'function';
}

const accent = `var(--doc-toolbar-accent, ${toolbarTheme.accent})`;
const lineStyle: CSSProperties = {
  ...toolbarRailStyle, flex: '0 0 auto', flexWrap: 'wrap', justifyContent: 'center', gap: '6px 12px',
  borderRadius: 0, padding: '6px 12px', textAlign: 'start', overflowWrap: 'anywhere',
  color: `var(--doc-toolbar-ink, ${toolbarTheme.ink})`, background: `var(--doc-toolbar-rail, ${toolbarTheme.rail})`,
};

export const ConnectionEnded = memo(function ConnectionEnded({ provider, readOnly, t, reloadPage }: {
  provider: object;
  readOnly?: boolean;
  t(key: 'connection.ended' | 'connection.notShared' | 'connection.saveCopy' | 'connection.connectAgain'): string;
  reloadPage: string;
}) {
  const source = supportsStatus(provider) ? provider : undefined;
  const [ended, setEnded] = useState<Ended>();
  const { focusRing, focusProps } = useFocusRing<HTMLButtonElement>();
  useLayoutEffect(() => {
    setEnded(source?.ended);
    return source?.onStatus(change => setEnded(change.ended));
  }, [source]);

  if (!source) return null;
  // Keep the live region mounted so a new message is announced.
  if (ended !== 'retry' && ended !== 'reload') return <div role="status" />;
  const retry = ended === 'retry' && typeof source.connect === 'function';
  return (
    <div role="status" dir="auto" data-testid="connection-ended" style={lineStyle}
      onMouseDown={event => event.preventDefault()}>
      <span>
        <strong>{t('connection.ended')}</strong>
        {!readOnly && ` ${t('connection.notShared')}`}
        {!readOnly && !retry && ` ${t('connection.saveCopy')}`}
      </span>
      <button type="button" {...focusProps} onClick={() => retry ? source.connect?.() : window.location.reload()}
        style={{ ...toolbarPrimaryButtonStyle({ focusRing }), padding: '6px 12px', height: 'auto', whiteSpace: 'normal',
          background: accent, color: `var(--doc-surface, ${toolbarTheme.accentInk})`,
          outline: focusRing ? `2px solid ${accent}` : 'none' }}>
        {retry ? t('connection.connectAgain') : reloadPage}
      </button>
    </div>
  );
});
