/**
 * Table Properties Dialog
 *
 * Modal for editing table-level settings:
 * - Preferred width (twips or percentage)
 * - Alignment (left, center, right)
 * - Height and page splitting of the selected rows, width of the selected columns
 * - Margins of the selected cells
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
  const [width, setWidth] = useState<number>(Number(currentProps?.width) || 0);
  const [widthType, setWidthType] = useState<string>(String(currentProps?.widthType || 'auto'));
  const [justification, setJustification] = useState<string>(
    String(currentProps?.justification || 'left')
  );
  const [chosen, setChosen] = useState({ width: false, justification: false });
  const id = useId();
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
  const invalid = invalidHeight || invalidColumn || marginError;

  useEffect(() => {
    if (isOpen) {
      setWidth(Number(currentProps?.width) || 0);
      setWidthType(String(currentProps?.widthType || 'auto'));
      setJustification(String(currentProps?.justification || 'left'));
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
        ? { width: widthType === 'auto' ? null : width, widthType }
        : {}),
      ...(chosen.justification
        ? { justification: justification as 'left' | 'center' | 'right' }
        : {}),
    };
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
    onApply(props, Object.keys(change).length > 0 ? change : undefined);
    onClose();
  };

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === 'Escape') onClose();
    // A button does its own work on Enter.
    if (e.key === 'Enter' && (e.target as Element).tagName !== 'BUTTON') {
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
