import { useEffect, useId, useRef, useState, type CSSProperties } from 'react';
import { flushSync } from 'react-dom';
import { numberMarks } from '@betteroffice/docx/utils';
import { formulaRefusal } from '../../commands/tableFormula';
import type { DocxCommandResult, DocxTableAction, DocxTableValue } from '../../commands/types';
import { useTranslation } from '../../i18n';

const overlayStyle: CSSProperties = {
  position: 'fixed', inset: 0, backgroundColor: 'var(--doc-overlay)',
  display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 10000,
};
const dialogStyle: CSSProperties = {
  backgroundColor: 'var(--doc-surface)', color: 'var(--doc-text)', borderRadius: 8,
  boxShadow: '0 4px 20px var(--doc-shadow)', width: 480, maxWidth: 'calc(100% - 40px)',
};
const rowStyle: CSSProperties = { display: 'flex', alignItems: 'center', gap: 12 };
const labelStyle: CSSProperties = { width: 110, flexShrink: 0, fontSize: 13, color: 'var(--doc-text-muted)' };
const inputStyle: CSSProperties = {
  flex: 1, minWidth: 0, padding: '6px 8px', border: '1px solid var(--doc-border)', borderRadius: 4, fontSize: 13,
  backgroundColor: 'var(--doc-surface)', color: 'var(--doc-text)',
};
const noteStyle: CSSProperties = { fontSize: 12, lineHeight: 1.5 };
const buttonStyle: CSSProperties = {
  padding: '6px 16px', border: '1px solid var(--doc-border)', borderRadius: 4,
  backgroundColor: 'var(--doc-surface)', color: 'var(--doc-text)', cursor: 'pointer', fontSize: 13,
};

const FUNCTIONS = ['ABS', 'AND', 'AVERAGE', 'COUNT', 'DEFINED', 'IF', 'INT', 'MAX', 'MIN', 'MOD', 'NOT', 'OR', 'PRODUCT', 'ROUND', 'SIGN', 'SUM'];

/** A new formula for the cell at the cursor, or the one it holds. It stays open with the reason when the document refuses. */
export function TableFormulaDialog({ cellFormula, onApply, onClose }: {
  cellFormula: DocxTableValue['cellFormula'];
  onApply(formula: Omit<Extract<DocxTableAction, { type: 'tableFormula' }>, 'type'>): Promise<DocxCommandResult>;
  onClose(): void;
}) {
  const { t, lang } = useTranslation();
  const id = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const [formula, setFormula] = useState(cellFormula?.formula ?? '=SUM(ABOVE)');
  const [format, setFormat] = useState(cellFormula?.format ?? '');
  const [name, setName] = useState('SUM');
  const [running, setRunning] = useState(false);
  const [refusal, setRefusal] = useState<string | null>(null);
  const shownRef = useRef(true);
  useEffect(() => {
    shownRef.current = true;
    return () => { shownRef.current = false; };
  }, []);
  const { decimal, group } = numberMarks(lang);
  const formats = ['0', `0${decimal}00`, `#${group}##0`, `#${group}##0${decimal}00`, '0%', `0${decimal}00%`];

  const insertFunction = () => {
    const input = inputRef.current!;
    const before = formula.slice(0, input.selectionStart!) || '=';
    const caret = before.length + name.length + 1;
    flushSync(() => setFormula(`${before}${name}()${formula.slice(input.selectionEnd!)}`));
    input.focus();
    input.setSelectionRange(caret, caret);
  };

  const apply = async () => {
    if (running) return;
    const typed = formula.trim();
    const source = typed.startsWith('=') ? typed : `=${typed}`;
    const picture = format.trim();
    if (!/^=[^\\\p{Cc}\p{Cs}\ufffe\uffff]+$/u.test(source)) return setRefusal(t('table.formula.reasons.syntax'));
    if (!/^[^"\\\p{Cc}\p{Cs}\ufffe\uffff]*$/u.test(picture)) return setRefusal(t('table.formula.reasons.picture'));
    setRunning(true);
    setRefusal(null);
    const result = await onApply({ formula: source, ...(picture ? { format: picture } : {}) });
    // Closed meanwhile, so `onClose` would close the dialog opened after this one.
    if (!shownRef.current) return;
    if (result.ok) return onClose();
    setRunning(false);
    setRefusal(formulaRefusal(result.failure, t));
  };

  return (
    <div style={overlayStyle} onClick={onClose} onMouseDown={(event) => event.stopPropagation()}
      onKeyDown={(event) => {
        if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); onClose(); }
      }}>
      <form noValidate role="dialog" aria-modal="true" aria-labelledby={`${id}-title`} style={dialogStyle}
        onClick={(event) => event.stopPropagation()} onSubmit={(event) => { event.preventDefault(); void apply(); }}>
        <div id={`${id}-title`} style={{ padding: '16px 20px 12px', borderBottom: '1px solid var(--doc-border)', fontSize: 16, fontWeight: 600 }}>
          {t(cellFormula ? 'dialogs.tableFormula.change' : 'dialogs.tableFormula.insert')}
        </div>
        <div style={{ padding: '16px 20px', display: 'flex', flexDirection: 'column', gap: 12 }}>
          <div style={rowStyle}>
            <label htmlFor={`${id}-formula`} style={labelStyle}>{t('dialogs.tableFormula.formula')}</label>
            <input ref={inputRef} id={`${id}-formula`} type="text" dir="ltr" autoFocus spellCheck={false} autoComplete="off"
              aria-describedby={`${id}-hint`} style={inputStyle} value={formula} onChange={(event) => setFormula(event.target.value)} />
          </div>
          <div style={rowStyle}>
            <label htmlFor={`${id}-function`} style={labelStyle}>{t('dialogs.tableFormula.function')}</label>
            <select id={`${id}-function`} style={inputStyle} value={name} onChange={(event) => setName(event.target.value)}>
              {FUNCTIONS.map((value) => <option key={value} value={value}>{value}</option>)}
            </select>
            <button type="button" style={buttonStyle} onClick={insertFunction}>{t('common.insert')}</button>
          </div>
          <div style={rowStyle}>
            <label htmlFor={`${id}-format`} style={labelStyle}>{t('dialogs.tableFormula.numberFormat')}</label>
            <input id={`${id}-format`} type="text" dir="ltr" list={`${id}-formats`} autoComplete="off" style={inputStyle} value={format}
              onChange={(event) => setFormat(event.target.value)} />
            <datalist id={`${id}-formats`}>{formats.map((value) => <option key={value} value={value} />)}</datalist>
          </div>
          <div id={`${id}-hint`} style={{ ...noteStyle, color: 'var(--doc-text-muted)' }}>
            {t('dialogs.tableFormula.hint', { examples: `=SUM(B2:B4), =ROUND(D2*0${decimal}23${decimal === ',' ? ';' : ','}2)` })}
          </div>
          {refusal && <div role="alert" style={{ ...noteStyle, color: 'var(--doc-error)' }}>{refusal}</div>}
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
