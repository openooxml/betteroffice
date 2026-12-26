/**
 * Table Properties Dialog
 *
 * Modal for editing table-level settings:
 * - Preferred width (twips or percentage)
 * - Alignment (left, center, right)
 * - Margins of the selected cells (twips)
 */

import React, { useState, useCallback, useEffect, useId } from 'react';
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
  /** Margins of the selected cells in twips. Applied with the changed sides only. */
  cellMargins?: DocxTableValue['cellMargins'];
}

export interface TablePropertiesDialogProps {
  isOpen: boolean;
  onClose: () => void;
  onApply: (props: TableProperties) => void;
  currentProps?: Record<string, unknown>;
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
  margin: 20,
};

const headerStyle: CSSProperties = {
  padding: '16px 20px 12px',
  borderBottom: '1px solid var(--doc-border)',
  fontSize: 16,
  fontWeight: 600,
};

const bodyStyle: CSSProperties = {
  padding: '16px 20px',
  display: 'flex',
  flexDirection: 'column',
  gap: 12,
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

const MARGIN_SIDES = ['top', 'bottom', 'left', 'right'] as const;
const MAX_CELL_MARGIN_TWIPS = 31680;

// ============================================================================
// COMPONENT
// ============================================================================

export function TablePropertiesDialog({
  isOpen,
  onClose,
  onApply,
  currentProps,
}: TablePropertiesDialogProps): React.ReactElement | null {
  const { t } = useTranslation();
  const id = useId();
  const [width, setWidth] = useState<number>(Number(currentProps?.width) || 0);
  const [widthType, setWidthType] = useState<string>(String(currentProps?.widthType || 'auto'));
  const [justification, setJustification] = useState<string>(
    String(currentProps?.justification || 'left')
  );
  const shownMargins = currentProps?.cellMargins as TableProperties['cellMargins'];
  const [margins, setMargins] = useState<Partial<Record<(typeof MARGIN_SIDES)[number], string>>>({});

  const invalidMargin = (side: (typeof MARGIN_SIDES)[number]) => {
    const text = margins[side]?.trim();
    // An emptied field is valid only where no margin was shown.
    if (!text) return text === '' && shownMargins?.[side] !== undefined;
    return !(Number(text) >= 0 && Number(text) <= MAX_CELL_MARGIN_TWIPS);
  };
  const marginError = MARGIN_SIDES.some(invalidMargin);

  useEffect(() => {
    if (isOpen) {
      setWidth(Number(currentProps?.width) || 0);
      setWidthType(String(currentProps?.widthType || 'auto'));
      setJustification(String(currentProps?.justification || 'left'));
      setMargins({});
    }
  }, [isOpen, currentProps]);

  const handleApply = useCallback(() => {
    if (marginError) return;
    const props: TableProperties = {};
    if (widthType === 'auto') {
      props.width = null;
      props.widthType = 'auto';
    } else {
      props.width = width;
      props.widthType = widthType;
    }
    props.justification = justification as 'left' | 'center' | 'right';
    const cellMargins = Object.fromEntries(MARGIN_SIDES.flatMap((side) => {
      const text = margins[side]?.trim();
      return text ? [[side, Math.round(Number(text))]] : [];
    }));
    const tableChanged =
      widthType !== String(currentProps?.widthType || 'auto') ||
      (widthType !== 'auto' && width !== (Number(currentProps?.width) || 0)) ||
      justification !== String(currentProps?.justification || 'left');
    if (Object.keys(cellMargins).length === 0) onApply(props);
    else onApply(tableChanged ? { ...props, cellMargins } : { cellMargins });
    onClose();
  }, [width, widthType, justification, margins, marginError, currentProps, onApply, onClose]);

  const handleKeyDown = useCallback(
    (e: React.KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
      if (e.key === 'Enter') handleApply();
    },
    [onClose, handleApply]
  );

  if (!isOpen) return null;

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
              onChange={(e) => setWidthType(e.target.value)}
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
                onChange={(e) => setWidth(Number(e.target.value) || 0)}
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
              onChange={(e) => setJustification(e.target.value)}
            >
              <option value="left">{t('dialogs.tableProperties.alignOptions.left')}</option>
              <option value="center">{t('dialogs.tableProperties.alignOptions.center')}</option>
              <option value="right">{t('dialogs.tableProperties.alignOptions.right')}</option>
            </select>
          </div>

          {shownMargins && (
            <fieldset style={{ ...bodyStyle, border: 0, margin: 0, padding: 0 }}>
              <legend style={{ padding: '0 0 8px', fontSize: 13, fontWeight: 600 }}>
                {t('dialogs.tableProperties.cellMargins')}
              </legend>
              {MARGIN_SIDES.map((side) => (
                <div key={side} style={rowStyle}>
                  <label htmlFor={`${id}-${side}`} style={labelStyle}>{t(`dialogs.pageSetup.${side}`)}</label>
                  <input
                    id={`${id}-${side}`}
                    type="number"
                    style={inputStyle}
                    min={0}
                    max={MAX_CELL_MARGIN_TWIPS}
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
                  {t('dialogs.tableProperties.cellMarginRange', { max: MAX_CELL_MARGIN_TWIPS })}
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
              opacity: marginError ? 0.6 : 1,
              cursor: marginError ? 'not-allowed' : 'pointer',
            }}
            disabled={marginError}
            onClick={handleApply}
          >
            {t('common.apply')}
          </button>
        </div>
      </div>
    </div>
  );
}
