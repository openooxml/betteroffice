/**
 * Table Properties Dialog
 *
 * Modal for editing table-level settings:
 * - Preferred width (twips or percentage)
 * - Alignment (left, center, right)
 * - Indent from the left margin (twips)
 * - Title and description for screen readers
 */

import React, { useState, useCallback, useEffect, useId } from 'react';
import type { CSSProperties } from 'react';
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
  /** Title and description for screen readers. */
  caption?: string | null;
  description?: string | null;
}

export interface TablePropertiesDialogProps {
  isOpen: boolean;
  onClose: () => void;
  /** Called with the changed properties only, and not at all when nothing changed. */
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

const textareaStyle: CSSProperties = {
  ...inputStyle,
  minHeight: 60,
  resize: 'vertical',
  fontFamily: 'inherit',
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

const MAX_INDENT_TWIPS = 31680;
const ALT_TEXT_FIELDS = [
  ['caption', 'dialogs.tableProperties.altText.title', 'input'],
  ['description', 'dialogs.tableProperties.altText.description', 'textarea'],
] as const;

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
  const shown = typeof currentProps?.indent === 'number' ? (currentProps as TableProperties) : null;
  const [edits, setEdits] = useState<{ indent?: string; caption?: string; description?: string }>({});

  const indentText = justification === 'left' ? edits.indent?.trim() : undefined;
  const indentChanged = !!indentText && Number(indentText) !== shown?.indent;
  const indentError = indentChanged && !(Math.abs(Number(indentText)) <= MAX_INDENT_TWIPS);

  useEffect(() => {
    if (isOpen) {
      setWidth(Number(currentProps?.width) || 0);
      setWidthType(String(currentProps?.widthType || 'auto'));
      setJustification(String(currentProps?.justification || 'left'));
      setEdits({});
    }
  }, [isOpen, currentProps]);

  const handleApply = useCallback(() => {
    if (indentError) return;
    const props: TableProperties = {};
    if (
      widthType !== String(currentProps?.widthType || 'auto') ||
      (widthType !== 'auto' && width !== (Number(currentProps?.width) || 0))
    ) {
      props.width = widthType === 'auto' ? null : width;
      props.widthType = widthType;
    }
    if (justification !== String(currentProps?.justification || 'left')) {
      props.justification = justification as 'left' | 'center' | 'right';
    }
    const indent = Math.round(Number(indentText));
    if (indentChanged && indent !== shown?.indent) props.indent = indent;
    for (const [key] of ALT_TEXT_FIELDS) {
      const text = edits[key];
      if (text !== undefined && text !== (shown?.[key] ?? '')) props[key] = text || null;
    }
    if (Object.keys(props).length > 0) onApply(props);
    onClose();
  }, [width, widthType, justification, edits, indentText, indentChanged, indentError, shown, currentProps, onApply, onClose]);

  const handleKeyDown = useCallback(
    (e: React.KeyboardEvent) => {
      // Enter and Escape here belong to the input method.
      if (e.nativeEvent.isComposing) return;
      if (e.key === 'Escape') onClose();
      // Enter starts a new line in the description.
      if (e.key === 'Enter' && !(e.target instanceof HTMLTextAreaElement)) handleApply();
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

          {shown && (
            <>
              <div style={rowStyle}>
                <label htmlFor={`${id}-indent`} style={labelStyle}>{t('dialogs.tableProperties.indentFromLeft')}</label>
                <input
                  id={`${id}-indent`}
                  type="number"
                  style={inputStyle}
                  min={-MAX_INDENT_TWIPS}
                  max={MAX_INDENT_TWIPS}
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
                  {t('dialogs.tableProperties.indentRange', { min: -MAX_INDENT_TWIPS, max: MAX_INDENT_TWIPS })}
                </div>
              )}
              <fieldset style={{ ...bodyStyle, border: 0, margin: 0, padding: 0 }}>
                <legend style={{ padding: '0 0 8px', fontSize: 13, fontWeight: 600 }}>
                  {t('dialogs.imageProperties.altText')}
                </legend>
                {ALT_TEXT_FIELDS.map(([key, label, Field]) => (
                  <div key={key} style={rowStyle}>
                    <label htmlFor={`${id}-${key}`} style={labelStyle}>{t(label)}</label>
                    <Field
                      id={`${id}-${key}`}
                      style={Field === 'textarea' ? textareaStyle : inputStyle}
                      value={edits[key] ?? shown[key] ?? ''}
                      onChange={(e: React.ChangeEvent<HTMLInputElement | HTMLTextAreaElement>) => {
                        const { value } = e.target;
                        setEdits((current) => ({ ...current, [key]: value }));
                      }}
                    />
                  </div>
                ))}
              </fieldset>
            </>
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
              opacity: indentError ? 0.6 : 1,
              cursor: indentError ? 'not-allowed' : 'pointer',
            }}
            disabled={indentError}
            onClick={handleApply}
          >
            {t('common.apply')}
          </button>
        </div>
      </div>
    </div>
  );
}
