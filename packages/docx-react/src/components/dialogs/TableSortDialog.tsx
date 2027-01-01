import { useEffect, useId, useRef, useState, type CSSProperties } from 'react';
import { sortAtCursor, sortRefusal, type TableSort, type TableSortTarget } from '../../commands/tableSort';
import type { DocxCommandResult } from '../../commands/types';
import { useTranslation } from '../../i18n';

const overlayStyle: CSSProperties = {
  position: 'fixed', inset: 0, backgroundColor: 'var(--doc-overlay)',
  display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 10000,
};
const dialogStyle: CSSProperties = {
  backgroundColor: 'var(--doc-surface)', color: 'var(--doc-text)', borderRadius: 8,
  boxShadow: '0 4px 20px var(--doc-shadow)', width: 640, maxWidth: 'calc(100% - 40px)',
};
const rowStyle: CSSProperties = { display: 'flex', alignItems: 'center', gap: 12 };
const labelStyle: CSSProperties = { width: 110, flexShrink: 0, fontSize: 13, color: 'var(--doc-text-muted)' };
const inputStyle: CSSProperties = {
  flex: 1, minWidth: 0, padding: '6px 8px', border: '1px solid var(--doc-border)', borderRadius: 4, fontSize: 13,
  backgroundColor: 'var(--doc-surface)', color: 'var(--doc-text)',
};
const checkStyle: CSSProperties = { display: 'flex', alignItems: 'center', gap: 8, fontSize: 13 };
const buttonStyle: CSSProperties = {
  padding: '6px 16px', border: '1px solid var(--doc-border)', borderRadius: 4,
  backgroundColor: 'var(--doc-surface)', color: 'var(--doc-text)', cursor: 'pointer', fontSize: 13,
};

type ValueType = NonNullable<TableSort['keys'][number]['type']>;

/** `column` is empty for a key that is not used, and `type` for one read from the values. */
interface SortKey {
  column: string;
  type: ValueType | '';
  direction: TableSort['keys'][number]['direction'];
}

const TYPES: readonly ValueType[] = ['text', 'number', 'date'];
const DIRECTIONS = ['ascending', 'descending'] as const;
const UNUSED: SortKey = { column: '', type: '', direction: 'ascending' };

/** Sorts the rows of a table by up to three columns. It stays open with the reason when the document refuses. */
export function TableSortDialog({ table, onApply, onClose }: {
  table: TableSortTarget;
  onApply(sort: Omit<TableSort, 'type'>): Promise<DocxCommandResult>;
  onClose(): void;
}) {
  const { t } = useTranslation();
  const id = useId();
  const initial = sortAtCursor(table, 'ascending');
  const rowsSelected = initial.rows === 'selected';
  const [keys, setKeys] = useState<readonly SortKey[]>([{ ...UNUSED, column: String(initial.keys[0]!.column) }, UNUSED, UNUSED]);
  const [header, setHeader] = useState(initial.header);
  const [selectedOnly, setSelectedOnly] = useState(rowsSelected);
  const [running, setRunning] = useState(false);
  const [refusal, setRefusal] = useState<string | null>(null);
  const shownRef = useRef(true);
  useEffect(() => {
    shownRef.current = true;
    return () => { shownRef.current = false; };
  }, []);
  const change = (index: number, part: Partial<SortKey>) =>
    setKeys((current) => current.map((key, at) => at === index ? { ...key, ...part } : key));
  const apply = async () => {
    if (running) return;
    setRunning(true);
    setRefusal(null);
    const result = await onApply({
      keys: keys.filter(({ column }) => column !== '')
        .map(({ column, type, direction }) => ({ column: Number(column), direction, ...(type ? { type } : {}) })),
      header,
      rows: selectedOnly ? 'selected' : 'all',
    });
    // Closed meanwhile, so `onClose` would close the dialog opened after this one.
    if (!shownRef.current) return;
    if (result.ok) return onClose();
    setRunning(false);
    setRefusal(sortRefusal(result.failure, t));
  };

  return (
    <div style={overlayStyle} onClick={onClose} onMouseDown={(event) => event.stopPropagation()}
      onKeyDown={(event) => {
        if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); onClose(); }
      }}>
      <form noValidate role="dialog" aria-modal="true" aria-labelledby={`${id}-title`} style={dialogStyle}
        onClick={(event) => event.stopPropagation()} onSubmit={(event) => { event.preventDefault(); void apply(); }}>
        <div id={`${id}-title`} style={{ padding: '16px 20px 12px', borderBottom: '1px solid var(--doc-border)', fontSize: 16, fontWeight: 600 }}>
          {t('dialogs.tableSort.title')}
        </div>
        <div style={{ padding: '16px 20px', display: 'flex', flexDirection: 'column', gap: 12 }}>
          {keys.map(({ column, type, direction }, index) => {
            const label = t(index === 0 ? 'dialogs.tableSort.sortBy' : 'dialogs.tableSort.thenBy');
            const unused = column === '';
            const partStyle = { ...inputStyle, opacity: unused ? 0.5 : 1 };
            return (
              <div key={index} role="group" aria-label={label} style={rowStyle}>
                <label htmlFor={`${id}-column-${index}`} style={labelStyle}>{label}</label>
                <select id={`${id}-column-${index}`} autoFocus={index === 0} style={inputStyle} value={column}
                  onChange={(event) => change(index, { column: event.target.value })}>
                  {index > 0 && <option value="">{t('dialogs.tableSort.none')}</option>}
                  {Array.from({ length: table.columnCount ?? 1 }, (_, at) => (
                    <option key={at} value={at}>{t('dialogs.tableSort.column', { number: at + 1 })}</option>
                  ))}
                </select>
                <select aria-label={t('dialogs.tableSort.type')} style={partStyle} disabled={unused} value={type}
                  onChange={(event) => change(index, { type: event.target.value as SortKey['type'] })}>
                  <option value="">{t('dialogs.tableSort.types.automatic')}</option>
                  {TYPES.map((value) => <option key={value} value={value}>{t(`dialogs.tableSort.types.${value}`)}</option>)}
                </select>
                <select aria-label={t('dialogs.tableSort.order')} style={partStyle} disabled={unused} value={direction}
                  onChange={(event) => change(index, { direction: event.target.value as SortKey['direction'] })}>
                  {DIRECTIONS.map((value) => <option key={value} value={value}>{t(`dialogs.tableSort.${value}`)}</option>)}
                </select>
              </div>
            );
          })}
          <label style={checkStyle}>
            <input type="checkbox" checked={header} onChange={(event) => setHeader(event.target.checked)} />
            {t('dialogs.tableSort.headerRow')}
          </label>
          {rowsSelected && <label style={checkStyle}>
            <input type="checkbox" checked={selectedOnly} onChange={(event) => setSelectedOnly(event.target.checked)} />
            {t('dialogs.tableSort.selectedRows')}
          </label>}
          {refusal && <div role="alert" style={{ fontSize: 12, lineHeight: 1.5, color: 'var(--doc-error)' }}>{refusal}</div>}
        </div>
        <div style={{ padding: '12px 20px 16px', borderTop: '1px solid var(--doc-border)', display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
          <button type="button" style={buttonStyle} onClick={onClose}>{t('common.cancel')}</button>
          <button type="submit" aria-disabled={running || undefined} style={{ ...buttonStyle, backgroundColor: 'var(--doc-primary)', color: 'var(--doc-on-primary)',
            border: '1px solid var(--doc-primary)', opacity: running ? 0.5 : 1 }}>{t('common.apply')}</button>
        </div>
      </form>
    </div>
  );
}
