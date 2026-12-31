import { memo, useLayoutEffect, useState, type CSSProperties } from 'react';
import { toolbarPrimaryButtonStyle, toolbarRailStyle, toolbarTheme, useFocusRing } from './react-toolbar/theme';

type Ended = 'retry' | 'reload' | undefined;
type StatusSource = {
  readonly ended?: unknown;
  onStatus(listener: (change?: { ended?: unknown }) => void): unknown;
  connect?(): void;
};

function supportsStatus(source: object): source is StatusSource {
  return 'onStatus' in source && typeof source.onStatus === 'function';
}

/** An app's own provider may use the name `ended` for something else. */
function endedOf(value: unknown): Ended {
  return value === 'retry' || value === 'reload' ? value : undefined;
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
  // Whoever could type during this connection may have edits that only this page holds.
  const [writer, setWriter] = useState<object>();
  if (!readOnly && writer !== provider) setWriter(() => provider);
  const { focusRing, focusProps } = useFocusRing<HTMLButtonElement>();
  useLayoutEffect(() => {
    if (!source) return;
    setEnded(endedOf(source.ended));
    const stop = source.onStatus(change => setEnded(endedOf(change?.ended)));
    return () => { if (typeof stop === 'function') stop(); };
  }, [source]);

  if (!source) return null;
  // Keep the live region mounted so a new message is announced.
  if (ended !== 'retry' && ended !== 'reload') return <div role="status" />;
  const retry = ended === 'retry' && typeof source.connect === 'function';
  const mayLoseEdits = writer === provider;
  const offersAction = retry || !readOnly || !mayLoseEdits;
  return (
    <div role="status" dir="auto" data-testid="connection-ended" style={lineStyle}
      onMouseDown={event => event.preventDefault()}>
      <span>
        <strong>{t('connection.ended')}</strong>
        {!readOnly && ` ${t('connection.notShared')}`}
        {mayLoseEdits && !retry && ` ${t('connection.saveCopy')}`}
      </span>
      {offersAction && <button type="button" {...focusProps}
        onClick={() => retry ? source.connect?.() : window.location.reload()}
        style={{ ...toolbarPrimaryButtonStyle({ focusRing }), padding: '6px 12px', height: 'auto', whiteSpace: 'normal',
          background: accent, color: `var(--doc-surface, ${toolbarTheme.accentInk})`,
          outline: focusRing ? `2px solid ${accent}` : 'none' }}>
        {retry ? t('connection.connectAgain') : reloadPage}
      </button>}
      <style>{'@media print{[data-testid="connection-ended"]{display:none!important}}'}</style>
    </div>
  );
});
