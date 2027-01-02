import type { CSSProperties } from 'react';
import { isBuiltinTableStyle } from '@betteroffice/docx/yrs';
import type { DocxTableAction, DocxTableValue } from '../../commands/types';
import { TABLE_STYLE_OPTIONS, tableStyleLabel } from '../../commands/tableStyles';
import { useTranslation } from '../../i18n';
import { TableStylePreview } from './TableStylePreview';

export interface TableStyleGalleryProps {
  table: Pick<DocxTableValue, 'tableStyleId' | 'tableLook' | 'tableStyles'>;
  onAction: (action: DocxTableAction) => void;
  actionState?: (action: DocxTableAction) => { enabled: boolean; description?: string };
}

const labelStyles: CSSProperties = {
  padding: '6px 14px 2px',
  fontSize: 11,
  color: 'var(--doc-text-muted)',
  fontWeight: 500,
};

const optionStyles: CSSProperties = {
  border: 'none',
  padding: '4px 0',
  fontSize: 13,
  textAlign: 'left',
  backgroundColor: 'transparent',
};

/** The table styles of the document with a preview of each, and the style options of the table. */
export function TableStyleGallery({ table, onAction, actionState }: TableStyleGalleryProps) {
  const { t } = useTranslation();
  const { tableStyleId, tableLook: look, tableStyles } = table;
  if (!look) return null;
  const control = (action: DocxTableAction) => {
    const state = actionState?.(action) ?? { enabled: true, description: undefined };
    return {
      type: 'button' as const,
      disabled: !state.enabled,
      style: { cursor: state.enabled ? 'pointer' : 'not-allowed', color: state.enabled ? 'var(--doc-text)' : 'var(--doc-text-muted)' },
      description: state.enabled ? undefined : state.description,
      onClick: () => onAction(action),
    };
  };
  const selected = tableStyles?.find(({ styleId }) => tableStyleId === styleId)
    ?? tableStyles?.find(({ styleId, builtin }) => builtin && isBuiltinTableStyle(tableStyleId, styleId));
  const clear = control({ type: 'applyTableStyle', styleId: null });
  return (
    <>
      {tableStyles && tableStyles.length > 0 && (
        <>
          <div style={labelStyles}>{t('table.styles.title')}</div>
          <div
            role="group"
            aria-label={t('table.styles.title')}
            style={{ display: 'grid', gridTemplateColumns: 'repeat(3, max-content)', gap: 4, padding: '4px 14px', maxHeight: 176, overflowY: 'auto' }}
          >
            {tableStyles.map((option) => {
              const { styleId, name, regions } = option;
              const { description, style, ...button } = control({ type: 'applyTableStyle', styleId });
              const label = tableStyleLabel(name, t);
              const checked = option === selected;
              return (
                <button
                  key={styleId}
                  {...button}
                  role="menuitemradio"
                  aria-checked={checked}
                  aria-label={label}
                  title={description ?? label}
                  style={{
                    ...style,
                    lineHeight: 0,
                    padding: 2,
                    border: `2px solid ${checked ? 'var(--doc-primary)' : 'transparent'}`,
                    borderRadius: 4,
                    backgroundColor: 'transparent',
                  }}
                >
                  <TableStylePreview regions={regions} look={look} />
                </button>
              );
            })}
          </div>
          <button
            type="button"
            role="menuitem"
            disabled={clear.disabled}
            title={clear.description}
            onClick={clear.onClick}
            style={{ ...optionStyles, ...clear.style, padding: '7px 14px', width: '100%' }}
          >
            {t('table.styles.clear')}
          </button>
        </>
      )}
      <div style={labelStyles}>{t('table.styleOptions.title')}</div>
      <div role="group" aria-label={t('table.styleOptions.title')} style={{ display: 'flex', gap: 16, padding: '4px 14px' }}>
        {TABLE_STYLE_OPTIONS.map((options) => (
          <div key={options[0]!.part} style={{ display: 'flex', flexDirection: 'column' }}>
            {options.map(({ part, on, labelKey }) => {
              const { description, style, ...button } = control({ type: 'tableProperties', props: { look: { [part]: !look[part] } } });
              const checked = look[part] === on;
              return (
                <button key={part} {...button} role="menuitemcheckbox" aria-checked={checked} title={description} style={{ ...optionStyles, ...style }}>
                  <span aria-hidden="true" style={{ display: 'inline-block', width: 18 }}>{checked ? '\u2713' : ''}</span>
                  {t(labelKey)}
                </button>
              );
            })}
          </div>
        ))}
      </div>
    </>
  );
}
