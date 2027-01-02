import { useEffect, useId, useRef, useState, type CSSProperties, type ReactNode } from 'react';
import { conversionRefusal, TABLE_TO_TEXT_REASONS, TEXT_TO_TABLE_REASONS } from '../../commands/tableConversion';
import type { DocxCommandResult } from '../../commands/types';
import { useTranslation } from '../../i18n';

const overlayStyle: CSSProperties = {
  position: 'fixed', inset: 0, backgroundColor: 'var(--doc-overlay)', display: 'flex',
  alignItems: 'center', justifyContent: 'center', zIndex: 10000,
};
const dialogStyle: CSSProperties = {
  backgroundColor: 'var(--doc-surface)', color: 'var(--doc-text)', borderRadius: 8,
  boxShadow: '0 4px 20px var(--doc-shadow)', width: 420, maxWidth: 'calc(100% - 40px)',
};
const rowStyle: CSSProperties = { display: 'flex', alignItems: 'center', gap: 12 };
const labelStyle: CSSProperties = { width: 130, flexShrink: 0, fontSize: 13, color: 'var(--doc-text-muted)' };
const inputStyle: CSSProperties = {
  flex: 1, minWidth: 0, padding: '6px 8px', border: '1px solid var(--doc-border)', borderRadius: 4, fontSize: 13,
  backgroundColor: 'var(--doc-surface)', color: 'var(--doc-text)',
};
const invalidStyle: CSSProperties = { ...inputStyle, border: '1px solid var(--doc-error)' };
const buttonStyle: CSSProperties = {
  padding: '6px 16px', border: '1px solid var(--doc-border)', borderRadius: 4,
  backgroundColor: 'var(--doc-surface)', color: 'var(--doc-text)', cursor: 'pointer', fontSize: 13,
};

const errorStyle: CSSProperties = { fontSize: 12, lineHeight: 1.5, color: 'var(--doc-error)' };

/** Asks how to convert. It stays open with the reason when the document refuses. */
function ConversionDialog({ title, reasons, valid, run, onClose, children }: {
  title: string;
  reasons: typeof TABLE_TO_TEXT_REASONS;
  valid: boolean;
  run(): Promise<DocxCommandResult>;
  onClose(): void;
  children: ReactNode;
}) {
  const { t } = useTranslation();
  const id = useId();
  const [running, setRunning] = useState(false);
  const [refusal, setRefusal] = useState<string | null>(null);
  const shownRef = useRef(true);
  useEffect(() => {
    shownRef.current = true;
    return () => { shownRef.current = false; };
  }, []);
  const apply = async () => {
    if (running || !valid) return;
    setRunning(true);
    setRefusal(null);
    const result = await run();
    // Closed meanwhile, so `onClose` would close the dialog opened after this one.
    if (!shownRef.current) return;
    if (result.ok) return onClose();
    setRunning(false);
    setRefusal(conversionRefusal(result.failure, reasons, t));
  };
  const disabled = running || !valid;

  return (
    <div style={overlayStyle} onClick={onClose} onMouseDown={(event) => event.stopPropagation()}
      onKeyDown={(event) => {
        if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); onClose(); }
      }}>
      <form noValidate role="dialog" aria-modal="true" aria-labelledby={`${id}-title`} style={dialogStyle}
        onClick={(event) => event.stopPropagation()} onSubmit={(event) => { event.preventDefault(); void apply(); }}>
        <div id={`${id}-title`} style={{ padding: '16px 20px 12px', borderBottom: '1px solid var(--doc-border)', fontSize: 16, fontWeight: 600 }}>
          {title}
        </div>
        <div style={{ padding: '16px 20px', display: 'flex', flexDirection: 'column', gap: 12 }}>
          {children}
          {refusal && <div role="alert" style={errorStyle}>{refusal}</div>}
        </div>
        <div style={{ padding: '12px 20px 16px', borderTop: '1px solid var(--doc-border)', display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
          <button type="button" style={buttonStyle} onClick={onClose}>{t('common.cancel')}</button>
          <button type="submit" aria-disabled={disabled || undefined} style={{ ...buttonStyle, backgroundColor: 'var(--doc-primary)', color: 'var(--doc-on-primary)',
            border: '1px solid var(--doc-primary)', opacity: disabled ? 0.5 : 1 }}>{t('common.apply')}</button>
        </div>
      </form>
    </div>
  );
}

const SEPARATORS = [
  { value: 'paragraph', labelKey: 'dialogs.tableConversion.paragraph' },
  { value: 'tab', labelKey: 'dialogs.tableConversion.tab' },
  { value: ';', labelKey: 'dialogs.tableConversion.semicolon' },
  { value: 'other', labelKey: 'dialogs.tableConversion.other' },
] as const;
const MAX_COLUMNS = 63;
const ONE_CHARACTER = /^[^\p{Cc}\p{Cs}\uFFFE\uFFFF]$/u;

/** What stands between two cells in text; `null` until the other character is typed. */
function useSeparator() {
  const { t } = useTranslation();
  const id = useId();
  const [choice, setChoice] = useState('tab');
  const [character, setCharacter] = useState(',');
  const separator = choice !== 'other' ? choice : ONE_CHARACTER.test(character) ? character : null;
  const rows = (
    <>
      <div style={rowStyle}>
        <label htmlFor={`${id}-separator`} style={labelStyle}>{t('dialogs.tableConversion.separator')}</label>
        <select id={`${id}-separator`} autoFocus style={inputStyle} value={choice} onChange={(event) => setChoice(event.target.value)}>
          {SEPARATORS.map(({ value, labelKey }) => <option key={value} value={value}>{t(labelKey)}</option>)}
        </select>
      </div>
      {choice === 'other' && (
        <div style={rowStyle}>
          <label htmlFor={`${id}-character`} style={labelStyle}>{t('dialogs.tableConversion.character')}</label>
          <input id={`${id}-character`} type="text" value={character} aria-invalid={separator === null || undefined}
            aria-describedby={separator === null ? `${id}-hint` : undefined}
            style={separator === null ? invalidStyle : inputStyle}
            onFocus={(event) => event.target.select()} onChange={(event) => setCharacter(event.target.value)} />
        </div>
      )}
      {separator === null && <div id={`${id}-hint`} style={errorStyle}>{t('dialogs.tableConversion.characterHint')}</div>}
    </>
  );
  return { separator, rows };
}

export function TableToTextDialog({ onApply, onClose }: {
  onApply(conversion: { separator: string; nestedTables?: boolean }): Promise<DocxCommandResult>;
  onClose(): void;
}) {
  const { t } = useTranslation();
  const { separator, rows } = useSeparator();
  const [nestedTables, setNestedTables] = useState(true);
  // Only a paragraph can hold a nested table, so any other separator unrolls them.
  const nested = separator === 'paragraph' ? { nestedTables } : {};
  return (
    <ConversionDialog title={t('dialogs.tableConversion.toText')} reasons={TABLE_TO_TEXT_REASONS} valid={separator !== null} onClose={onClose}
      run={() => onApply({ separator: separator!, ...nested })}>
      {rows}
      {separator === 'paragraph' && (
        <label style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 13 }}>
          <input type="checkbox" checked={nestedTables} onChange={(event) => setNestedTables(event.target.checked)} />
          {t('dialogs.tableConversion.nestedTables')}
        </label>
      )}
    </ConversionDialog>
  );
}

export function TextToTableDialog({ onApply, onClose }: {
  /** `columns` is left out when they are counted from the text. */
  onApply(conversion: { separator: string; columns?: number }): Promise<DocxCommandResult>;
  onClose(): void;
}) {
  const { t } = useTranslation();
  const id = useId();
  const { separator, rows } = useSeparator();
  const [typed, setTyped] = useState('');
  const columns = Number(typed);
  const invalid = typed !== '' && !(Number.isInteger(columns) && columns >= 1 && columns <= MAX_COLUMNS);
  return (
    <ConversionDialog title={t('dialogs.tableConversion.toTable')} reasons={TEXT_TO_TABLE_REASONS} valid={separator !== null && !invalid} onClose={onClose}
      run={() => onApply({ separator: separator!, ...(typed === '' ? {} : { columns }) })}>
      {rows}
      <div style={rowStyle}>
        <label htmlFor={`${id}-columns`} style={labelStyle}>{t('dialogs.tableConversion.columns')}</label>
        <input id={`${id}-columns`} type="number" min={1} max={MAX_COLUMNS} step={1} value={typed} placeholder={t('dialogs.tableConversion.automatic')}
          aria-invalid={invalid || undefined} aria-describedby={invalid ? `${id}-hint` : undefined} style={invalid ? invalidStyle : inputStyle} onChange={(event) => setTyped(event.target.value)} />
      </div>
      {invalid && <div id={`${id}-hint`} style={errorStyle}>{t('dialogs.tableConversion.columnsHint', { max: MAX_COLUMNS })}</div>}
    </ConversionDialog>
  );
}
