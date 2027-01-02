/**
 * Table Properties Dialog
 *
 * Modal for editing table-level settings:
 * - Preferred width (twips or percentage)
 * - Alignment (left, center, right)
 * - Indent from the left margin (twips)
 * - Spacing between the cells (twips)
 * - Height and page splitting of the selected rows, width of the selected columns
 * - Margins of the selected cells
 * - Title and description for screen readers
 */

import React, { useState, useEffect, useId } from 'react';
import type { CSSProperties } from 'react';
import type { DocxTableValue } from '../../commands/types';
import { useTranslation } from '../../i18n';

// ============================================================================
// TYPES
// ============================================================================

export interface TableProperties {
  width?: number | null;
  widthType?: string | null;
  justification?: 'left' | 'center' | 'right' | null;
  /** Twips from the left margin. */
  indent?: number | null;
  /** Twips kept free on each side of a cell. The dialog shows the distance between two cells, twice that. */
  cellSpacing?: number | null;
  /** Title and description for screen readers. */
  caption?: string | null;
  description?: string | null;
}

/** Sizes at the selection, in twips. One that is left out differs among the selected rows or columns. */
export interface TableSizes extends Pick<DocxTableValue, 'rowHeight' | 'rowCantSplit' | 'columnWidth'> {
  /** Height an automatic row is shown at. */
  shownRowHeight?: number;
  /** The minimum height that keeps an automatic row as high as it is shown. */
  keptRowHeight?: number;
  /** Margins of the current cell; a side left out follows the table style. Shows the margin fields. */
  cellMargins?: DocxTableValue['cellMargins'];
}

/** The sizes changed in the dialog. */
export interface TableSizeChange {
  rows?: { height?: NonNullable<DocxTableValue['rowHeight']>; cantSplit?: boolean };
  columns?: { width: number };
  /** Only the sides that were entered. */
  cells?: { margins: NonNullable<DocxTableValue['cellMargins']> };
}

const MAX_TWIPS = 31680;
const MIN_ROW_TWIPS = 15;
const MIN_COLUMN_TWIPS = 300;
const MARGIN_SIDES = ['top', 'bottom', 'left', 'right'] as const;

function sizeFields(sizes: TableSizes | undefined) {
  const height = sizes?.rowHeight;
  return {
    heightRule:
      height === undefined ? '' : height === 'auto' ? 'auto' : 'exact' in height ? 'exact' : 'atLeast',
    height: null as number | null,
    cantSplit: sizes?.rowCantSplit ?? null,
    columnWidth: Math.round(sizes?.columnWidth ?? 0),
  };
}

/** The height a row starts from under `rule`, until one is typed. */
function startHeight(sizes: TableSizes | undefined, rule: string) {
  const height = sizes?.rowHeight;
  const own = typeof height !== 'object' ? null : 'exact' in height ? height.exact : height.atLeast;
  const kept = rule === 'atLeast' ? sizes?.keptRowHeight : undefined;
  return Math.round(own ?? kept ?? sizes?.shownRowHeight ?? 0);
}

export interface TablePropertiesDialogProps {
  isOpen: boolean;
  onClose: () => void;
  /** Called with the changed properties and sizes only, and not at all when nothing changed. */
  onApply: (props: TableProperties, change?: TableSizeChange) => void;
  currentProps?: Record<string, unknown>;
  /** Shows the row and column fields. */
  currentSizes?: TableSizes;
}

// ============================================================================
// STYLES
// ============================================================================

const overlayStyle: CSSProperties = {
  position: 'fixed',
  top: 0,
  left: 0,
  right: 0,
  bottom: 0,
  backgroundColor: 'var(--doc-overlay)',
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'center',
  zIndex: 10000,
};

const dialogStyle: CSSProperties = {
  backgroundColor: 'var(--doc-surface)',
  borderRadius: 8,
  boxShadow: '0 4px 20px var(--doc-shadow)',
  minWidth: 360,
  maxWidth: 440,
  width: '100%',
  maxHeight: 'calc(100% - 40px)',
  margin: 20,
  display: 'flex',
  flexDirection: 'column',
};

const headerStyle: CSSProperties = {
  flexShrink: 0,
  padding: '16px 20px 12px',
  borderBottom: '1px solid var(--doc-border)',
  fontSize: 16,
  fontWeight: 600,
};

const fieldsStyle: CSSProperties = {
  display: 'flex',
  flexDirection: 'column',
  gap: 12,
};

/** Scrolls in a low window, so that the title and the buttons stay in sight. */
const bodyStyle: CSSProperties = {
  ...fieldsStyle,
  padding: '16px 20px',
  overflowY: 'auto',
};

const rowStyle: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  gap: 12,
};

const labelStyle: CSSProperties = {
  width: 80,
  fontSize: 13,
  color: 'var(--doc-text-muted)',
};

const inputStyle: CSSProperties = {
  flex: 1,
  padding: '6px 8px',
  border: '1px solid var(--doc-border)',
  borderRadius: 4,
  fontSize: 13,
};

const selectStyle: CSSProperties = {
  ...inputStyle,
};

const textareaStyle: CSSProperties = {
  ...inputStyle,
  minHeight: 60,
  resize: 'vertical',
  fontFamily: 'inherit',
};

const footerStyle: CSSProperties = {
  flexShrink: 0,
  padding: '12px 20px 16px',
  borderTop: '1px solid var(--doc-border)',
  display: 'flex',
  justifyContent: 'flex-end',
  gap: 8,
};

const btnStyle: CSSProperties = {
  padding: '6px 16px',
  fontSize: 13,
  border: '1px solid var(--doc-border)',
  borderRadius: 4,
  cursor: 'pointer',
};

const errorStyle: CSSProperties = {
  fontSize: 12,
  color: 'var(--doc-error)',
  lineHeight: 1.5,
};

const ALT_TEXT_FIELDS = [
  ['caption', 'dialogs.tableProperties.altText.title', 'input'],
  ['description', 'dialogs.tableProperties.altText.description', 'textarea'],
] as const;

/** The text as its field shows it: one line in an input, plain line feeds in a textarea. */
const fieldText = (field: 'input' | 'textarea', text: string | null | undefined): string =>
  (text ?? '').replace(/\r\n?|\n/g, field === 'input' ? '' : '\n');

// ============================================================================
// COMPONENT
// ============================================================================

export function TablePropertiesDialog({
  isOpen,
  onClose,
  onApply,
  currentProps,
  currentSizes,
}: TablePropertiesDialogProps): React.ReactElement | null {
  const { t } = useTranslation();
  const id = useId();
  const [width, setWidth] = useState<number>(Number(currentProps?.width) || 0);
  const [widthType, setWidthType] = useState<string>(String(currentProps?.widthType || 'auto'));
  const [justification, setJustification] = useState<string>(
    String(currentProps?.justification || 'left')
  );
  const shown = typeof currentProps?.indent === 'number' ? (currentProps as TableProperties) : null;
  const [edits, setEdits] = useState<{ indent?: string; cellSpacing?: string; caption?: string; description?: string }>({});

  const indentText = justification === 'left' ? edits.indent?.trim() : undefined;
  const indentChanged = !!indentText && Number(indentText) !== shown?.indent;
  const indentError = indentChanged && !(Math.abs(Number(indentText)) <= MAX_TWIPS);
  const spacingText = edits.cellSpacing?.trim();
  const spacing = Number(spacingText);
  const spacingChanged = !!spacingText && spacing !== 2 * (shown?.cellSpacing ?? 0);
  const spacingError = spacingChanged && !(spacing >= 0 && spacing <= MAX_TWIPS);
  const [chosen, setChosen] = useState({ width: false, justification: false });
  const [sizes, setSizes] = useState(() => sizeFields(currentSizes));
  const opened = sizeFields(currentSizes);
  const start = startHeight(currentSizes, sizes.heightRule);
  const height = sizes.height ?? start;
  const hasHeight = sizes.heightRule === 'atLeast' || sizes.heightRule === 'exact';
  const heightChanged =
    sizes.heightRule !== opened.heightRule || (hasHeight && height !== start);
  const columnChanged = sizes.columnWidth !== opened.columnWidth;
  const within = (value: number, min: number) =>
    Number.isInteger(value) && value >= min && value <= MAX_TWIPS;
  const invalidHeight = heightChanged && hasHeight && !within(height, MIN_ROW_TWIPS);
  const invalidColumn = columnChanged && !within(sizes.columnWidth, MIN_COLUMN_TWIPS);
  const shownMargins = currentSizes?.cellMargins;
  const [margins, setMargins] = useState<Partial<Record<(typeof MARGIN_SIDES)[number], string>>>({});
  const invalidMargin = (side: (typeof MARGIN_SIDES)[number]) => {
    const text = margins[side]?.trim();
    // An emptied field is valid only where no margin was shown.
    if (!text) return text === '' && shownMargins?.[side] !== undefined;
    return !(Number(text) >= 0 && Number(text) <= MAX_TWIPS);
  };
  const marginError = MARGIN_SIDES.some(invalidMargin);
  const invalid = indentError || spacingError || invalidHeight || invalidColumn || marginError;

  useEffect(() => {
    if (isOpen) {
      setWidth(Number(currentProps?.width) || 0);
      setWidthType(String(currentProps?.widthType || 'auto'));
      setJustification(String(currentProps?.justification || 'left'));
      setEdits({});
      setChosen({ width: false, justification: false });
      setSizes(sizeFields(currentSizes));
      setMargins({});
    }
  }, [isOpen, currentProps, currentSizes]);

  const handleApply = () => {
    if (invalid) return;
    const widthKept =
      widthType === String(currentProps?.widthType || 'auto') &&
      (widthType === 'auto' || width === (Number(currentProps?.width) || 0));
    // A setting nobody chose may come from the table style and stays there. With a new column
    // width and no other table width, the table takes the width its columns add up to.
    const props: TableProperties = {
      ...(chosen.width && !(columnChanged && widthKept)
        ? { width: widthType === 'auto' ? null : Math.round(width), widthType }
        : {}),
      ...(chosen.justification
        ? { justification: justification as 'left' | 'center' | 'right' }
        : {}),
    };
    const indent = Math.round(Number(indentText));
    if (indentChanged && indent !== shown?.indent) props.indent = indent;
    if (spacingChanged) props.cellSpacing = Math.round(spacing / 2);
    for (const [key, , field] of ALT_TEXT_FIELDS) {
      const text = edits[key];
      if (text !== undefined && text !== fieldText(field, shown?.[key])) props[key] = text || null;
    }
    const rows: NonNullable<TableSizeChange['rows']> = {};
    if (heightChanged) {
      rows.height =
        sizes.heightRule === 'auto'
          ? 'auto'
          : sizes.heightRule === 'exact'
            ? { exact: height }
            : { atLeast: height };
    }
    if (sizes.cantSplit !== null && sizes.cantSplit !== opened.cantSplit) {
      rows.cantSplit = sizes.cantSplit;
    }
    const cellMargins = Object.fromEntries(
      MARGIN_SIDES.flatMap((side) => {
        const text = margins[side]?.trim();
        return text ? [[side, Math.round(Number(text))]] : [];
      })
    );
    const change: TableSizeChange = {
      ...(Object.keys(rows).length > 0 ? { rows } : {}),
      ...(columnChanged ? { columns: { width: sizes.columnWidth } } : {}),
      ...(Object.keys(cellMargins).length > 0 ? { cells: { margins: cellMargins } } : {}),
    };
    const resized = Object.keys(change).length > 0;
    if (resized || Object.keys(props).length > 0) onApply(props, resized ? change : undefined);
    onClose();
  };

  const handleKeyDown = (e: React.KeyboardEvent) => {
    // Enter and Escape here belong to the input method.
    if (e.nativeEvent.isComposing) return;
    if (e.key === 'Escape') onClose();
    // A button does its own work on Enter, and the description starts a new line.
    if (e.key === 'Enter' && !['BUTTON', 'TEXTAREA'].includes((e.target as Element).tagName)) {
      e.preventDefault();
      handleApply();
    }
  };

  if (!isOpen) return null;

  const twipsInput = (
    label: string,
    value: number,
    min: number,
    invalid: boolean,
    onChange: (value: number) => void
  ) => (
    <>
      <input
        type="number"
        aria-label={label}
        aria-invalid={invalid || undefined}
        style={{ ...inputStyle, minWidth: 0 }}
        min={min}
        max={MAX_TWIPS}
        value={value || ''}
        onChange={(e) => onChange(Number(e.target.value))}
      />
      <span style={{ fontSize: 11, color: 'var(--doc-text-muted)' }}>
        {t('dialogs.tableProperties.units.twips')}
      </span>
    </>
  );

  return (
    <div style={overlayStyle} onClick={onClose} onKeyDown={handleKeyDown}>
      <div
        style={dialogStyle}
        onClick={(e) => e.stopPropagation()}
        role="dialog"
        aria-label={t('dialogs.tableProperties.title')}
      >
        <div style={headerStyle}>{t('dialogs.tableProperties.title')}</div>

        <div style={bodyStyle}>
          {/* Width type */}
          <div style={rowStyle}>
            <label style={labelStyle}>{t('dialogs.tableProperties.widthType')}</label>
            <select
              style={selectStyle}
              value={widthType}
              onChange={(e) => {
                setWidthType(e.target.value);
                setChosen({ ...chosen, width: true });
              }}
            >
              <option value="auto">{t('dialogs.tableProperties.widthTypes.auto')}</option>
              <option value="dxa">{t('dialogs.tableProperties.widthTypes.fixed')}</option>
              <option value="pct">{t('dialogs.tableProperties.widthTypes.percentage')}</option>
            </select>
          </div>

          {/* Width value */}
          {widthType !== 'auto' && (
            <div style={rowStyle}>
              <label style={labelStyle}>{t('dialogs.tableProperties.widthLabel')}</label>
              <input
                type="number"
                style={inputStyle}
                min={0}
                step={widthType === 'pct' ? 5 : 100}
                value={width}
                onChange={(e) => {
                  setWidth(Number(e.target.value) || 0);
                  setChosen({ ...chosen, width: true });
                }}
              />
              <span style={{ fontSize: 11, color: 'var(--doc-text-muted)' }}>
                {widthType === 'pct'
                  ? t('dialogs.tableProperties.units.fiftiethsPercent')
                  : t('dialogs.tableProperties.units.twips')}
              </span>
            </div>
          )}

          {/* Alignment */}
          <div style={rowStyle}>
            <label style={labelStyle}>{t('dialogs.tableProperties.alignmentLabel')}</label>
            <select
              style={selectStyle}
              value={justification}
              onChange={(e) => {
                setJustification(e.target.value);
                setChosen({ ...chosen, justification: true });
              }}
            >
              <option value="left">{t('dialogs.tableProperties.alignOptions.left')}</option>
              <option value="center">{t('dialogs.tableProperties.alignOptions.center')}</option>
              <option value="right">{t('dialogs.tableProperties.alignOptions.right')}</option>
            </select>
          </div>

          {shown && (
            <>
              <div style={rowStyle}>
                <label htmlFor={`${id}-indent`} style={labelStyle}>{t('dialogs.tableProperties.indentFromLeft')}</label>
                <input
                  id={`${id}-indent`}
                  type="number"
                  style={inputStyle}
                  min={-MAX_TWIPS}
                  max={MAX_TWIPS}
                  aria-invalid={indentError}
                  aria-describedby={indentError ? `${id}-indent-error` : undefined}
                  disabled={justification !== 'left'}
                  value={edits.indent ?? shown.indent ?? ''}
                  onChange={(e) => {
                    const { value } = e.target;
                    setEdits((current) => ({ ...current, indent: value }));
                  }}
                />
                <span style={{ fontSize: 11, color: 'var(--doc-text-muted)' }}>
                  {t('dialogs.tableProperties.units.twips')}
                </span>
              </div>
              {indentError && (
                <div id={`${id}-indent-error`} role="alert" style={errorStyle}>
                  {t('dialogs.tableProperties.indentRange', { min: -MAX_TWIPS, max: MAX_TWIPS })}
                </div>
              )}
            </>
          )}

          {typeof shown?.cellSpacing === 'number' && (
            <>
              <div style={rowStyle}>
                <label htmlFor={`${id}-spacing`} style={labelStyle}>{t('dialogs.tableProperties.cellSpacing')}</label>
                <input
                  id={`${id}-spacing`}
                  type="number"
                  style={inputStyle}
                  min={0}
                  max={MAX_TWIPS}
                  aria-invalid={spacingError}
                  aria-describedby={spacingError ? `${id}-spacing-error` : undefined}
                  value={edits.cellSpacing ?? 2 * shown.cellSpacing}
                  onChange={(e) => {
                    const { value } = e.target;
                    setEdits((current) => ({ ...current, cellSpacing: value }));
                  }}
                />
                <span style={{ fontSize: 11, color: 'var(--doc-text-muted)' }}>
                  {t('dialogs.tableProperties.units.twips')}
                </span>
              </div>
              {spacingError && (
                <div id={`${id}-spacing-error`} role="alert" style={errorStyle}>
                  {t('dialogs.tableProperties.cellSpacingRange', { max: MAX_TWIPS })}
                </div>
              )}
            </>
          )}

          {currentSizes && (
            <>
              <div style={rowStyle}>
                <label style={labelStyle} htmlFor={`${id}-height-rule`}>
                  {t('dialogs.tableProperties.rowHeight')}
                </label>
                <select
                  id={`${id}-height-rule`}
                  style={selectStyle}
                  value={sizes.heightRule}
                  onChange={(e) => setSizes({ ...sizes, heightRule: e.target.value })}
                >
                  {sizes.heightRule === '' && <option value="" />}
                  <option value="auto">{t('dialogs.tableProperties.widthTypes.auto')}</option>
                  <option value="atLeast">{t('dialogs.tableProperties.heightRules.atLeast')}</option>
                  <option value="exact">{t('dialogs.tableProperties.heightRules.exact')}</option>
                </select>
                {hasHeight &&
                  twipsInput(t('tableAdvanced.height'), height, MIN_ROW_TWIPS, invalidHeight, (height) =>
                    setSizes({ ...sizes, height })
                  )}
              </div>
              <label style={{ fontSize: 13 }}>
                <input
                  type="checkbox"
                  ref={(input) => {
                    if (input) input.indeterminate = sizes.cantSplit === null;
                  }}
                  checked={sizes.cantSplit === false}
                  onChange={(e) => setSizes({ ...sizes, cantSplit: !e.target.checked })}
                />{' '}
                {t('dialogs.tableProperties.allowRowBreak')}
              </label>
              <div style={rowStyle}>
                <span style={labelStyle}>{t('dialogs.tableProperties.columnWidth')}</span>
                {twipsInput(
                  t('dialogs.tableProperties.columnWidth'),
                  sizes.columnWidth,
                  MIN_COLUMN_TWIPS,
                  invalidColumn,
                  (columnWidth) => setSizes({ ...sizes, columnWidth })
                )}
              </div>
            </>
          )}

          {shownMargins && (
            <fieldset style={{ ...fieldsStyle, border: 0, margin: 0, padding: 0 }}>
              <legend style={{ padding: '0 0 8px', fontSize: 13, fontWeight: 600 }}>
                {t('dialogs.tableProperties.cellMargins')}
              </legend>
              {MARGIN_SIDES.map((side) => (
                <div key={side} style={rowStyle}>
                  <label htmlFor={`${id}-${side}`} style={labelStyle}>
                    {t(`dialogs.pageSetup.${side}`)}
                  </label>
                  <input
                    id={`${id}-${side}`}
                    type="number"
                    style={inputStyle}
                    min={0}
                    max={MAX_TWIPS}
                    aria-invalid={invalidMargin(side)}
                    aria-describedby={invalidMargin(side) ? `${id}-margin-error` : undefined}
                    value={margins[side] ?? shownMargins[side] ?? ''}
                    onChange={(e) => {
                      const { value } = e.target;
                      setMargins((current) => ({ ...current, [side]: value }));
                    }}
                  />
                  <span style={{ fontSize: 11, color: 'var(--doc-text-muted)' }}>
                    {t('dialogs.tableProperties.units.twips')}
                  </span>
                </div>
              ))}
              {marginError && (
                <div id={`${id}-margin-error`} role="alert" style={errorStyle}>
                  {t('dialogs.tableProperties.cellMarginRange', { max: MAX_TWIPS })}
                </div>
              )}
            </fieldset>
          )}

          {shown && (
            <fieldset style={{ ...fieldsStyle, border: 0, margin: 0, padding: 0 }}>
              <legend style={{ padding: '0 0 8px', fontSize: 13, fontWeight: 600 }}>
                {t('dialogs.imageProperties.altText')}
              </legend>
              {ALT_TEXT_FIELDS.map(([key, label, Field]) => (
                <div key={key} style={rowStyle}>
                  <label htmlFor={`${id}-${key}`} style={labelStyle}>{t(label)}</label>
                  <Field
                    id={`${id}-${key}`}
                    style={Field === 'textarea' ? textareaStyle : inputStyle}
                    value={edits[key] ?? fieldText(Field, shown[key])}
                    onChange={(e: React.ChangeEvent<HTMLInputElement | HTMLTextAreaElement>) => {
                      const { value } = e.target;
                      setEdits((current) => ({ ...current, [key]: value }));
                    }}
                  />
                </div>
              ))}
            </fieldset>
          )}
        </div>

        <div style={footerStyle}>
          <button type="button" style={btnStyle} onClick={onClose}>
            {t('common.cancel')}
          </button>
          <button
            type="button"
            style={{
              ...btnStyle,
              backgroundColor: 'var(--doc-primary)',
              color: 'var(--doc-on-primary)',
              borderColor: 'var(--doc-primary)',
              opacity: invalid ? 0.5 : 1,
              cursor: invalid ? 'not-allowed' : 'pointer',
            }}
            disabled={invalid}
            onClick={handleApply}
          >
            {t('common.apply')}
          </button>
        </div>
      </div>
    </div>
  );
}
