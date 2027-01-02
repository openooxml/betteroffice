/**
 * TableMoreDropdown - Compact dropdown for less-used table actions
 *
 * Contains: delete row/column/table, vertical alignment, header row,
 * distribute columns, auto-fit, table alignment, cell margins,
 * text direction, no-wrap, row height, table properties.
 */

import { useState, useCallback, useId } from 'react';
import type { CSSProperties } from 'react';
import { Button } from './Button';
import { Tooltip } from './Tooltip';
import { MaterialSymbol } from './MaterialSymbol';
import { cn } from '../../lib/utils';
import { sortAtCursor, type TableSortTarget } from '../../commands/tableSort';
import type { TableAction } from './TableToolbar';
import { useFixedDropdown } from '../../hooks/useFixedDropdown';
import { useTranslation } from '../../i18n';
import type { TranslationKey } from '@betteroffice/docx-i18n';

export interface TableMoreDropdownProps {
  onAction: (action: TableAction) => void;
  disabled?: boolean;
  /** Availability of one action; disabled actions explain why. */
  actionState?: (action: TableAction) => { enabled: boolean; description?: string };
  tableContext?: {
    isInTable: boolean;
    rowCount?: number;
    columnCount?: number;
    canSplitCell?: boolean;
    hasMultiCellSelection?: boolean;
    table?: { attrs?: { justification?: string } };
    cellNoWrap?: boolean;
    cellVerticalAlign?: 'top' | 'center' | 'bottom';
    cellTextDirection?: string;
    /** What sorting by the current column starts from. */
    sort?: TableSortTarget | null;
  } | null;
}

/** Text directions of a cell; `values` are the names a file can use for each. */
export const TEXT_DIRECTIONS: readonly {
  direction: 'btLr' | 'tbRl' | null;
  icon: string;
  labelKey: TranslationKey;
  values: readonly (string | undefined)[];
}[] = [
  { direction: null, icon: 'text_rotation_none', labelKey: 'tableAdvanced.textHorizontal', values: [undefined, 'lr', 'lrTb'] },
  { direction: 'tbRl', icon: 'text_rotation_down', labelKey: 'tableAdvanced.textDown', values: ['tbRl'] },
  { direction: 'btLr', icon: 'text_rotation_up', labelKey: 'tableAdvanced.textUp', values: ['btLr'] },
];

const menuItemStyles: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  gap: 10,
  padding: '7px 14px',
  fontSize: 13,
  color: 'var(--doc-text)',
  cursor: 'pointer',
  border: 'none',
  backgroundColor: 'transparent',
  width: '100%',
  textAlign: 'left',
};

const separatorStyles: CSSProperties = {
  height: 1,
  backgroundColor: 'var(--doc-border)',
  margin: '4px 0',
};

const sectionLabelStyles: CSSProperties = {
  padding: '6px 14px 2px',
  fontSize: 11,
  color: 'var(--doc-text-muted)',
  fontWeight: 500,
};

export function TableMoreDropdown({
  onAction,
  disabled = false,
  actionState,
  tableContext,
}: TableMoreDropdownProps) {
  const { t } = useTranslation();
  const baseId = useId();
  const [isOpen, setIsOpen] = useState(false);
  const [hoveredItem, setHoveredItem] = useState<string | null>(null);
  const close = useCallback(() => setIsOpen(false), []);
  const { containerRef, dropdownRef, dropdownStyle, handleMouseDown } = useFixedDropdown({
    isOpen,
    onClose: close,
    align: 'right',
  });
  const currentJustification =
    (tableContext?.table?.attrs?.justification as 'left' | 'center' | 'right' | null | undefined) ??
    'left';

  const handleAction = useCallback(
    (action: TableAction) => {
      onAction(action);
      setIsOpen(false);
    },
    [onAction]
  );

  const menuItem = (
    id: string,
    icon: string,
    label: string,
    action: TableAction,
    opts?: { danger?: boolean; itemDisabled?: boolean; checked?: boolean }
  ) => {
    const state = actionState?.(action);
    const isItemDisabled = disabled || (state ? !state.enabled : opts?.itemDisabled);
    const reason = isItemDisabled ? state?.description : undefined;
    return (
      <button
        key={id}
        type="button"
        role={opts?.checked === undefined ? 'menuitem' : 'menuitemcheckbox'}
        aria-checked={opts?.checked}
        title={reason}
        style={{
          ...menuItemStyles,
          backgroundColor:
            hoveredItem === id && !isItemDisabled ? 'var(--doc-bg-hover)' : 'transparent',
          color: isItemDisabled
            ? 'var(--doc-text-muted)'
            : opts?.danger
              ? 'var(--doc-error)'
              : 'var(--doc-text)',
          cursor: isItemDisabled ? 'not-allowed' : 'pointer',
        }}
        onClick={() => !isItemDisabled && handleAction(action)}
        onMouseEnter={() => setHoveredItem(id)}
        onMouseLeave={() => setHoveredItem(null)}
        disabled={isItemDisabled && !reason}
        aria-disabled={isItemDisabled && reason ? true : undefined}
        aria-describedby={reason ? `${baseId}-${id}` : undefined}
      >
        {reason && (
          <span id={`${baseId}-${id}`} hidden>
            {reason}
          </span>
        )}
        <MaterialSymbol
          name={icon}
          size={16}
          className={opts?.danger && !isItemDisabled ? 'text-destructive' : ''}
        />
        <span style={{ flex: 1 }}>{label}</span>
        {opts?.checked && <MaterialSymbol name="check" size={16} />}
      </button>
    );
  };

  const cellChoice = (icon: string, label: string, action: TableAction, isActive: boolean) => {
    const state = actionState?.(action);
    const background = isActive ? 'var(--doc-primary-light)' : 'transparent';
    return (
      <button
        key={icon}
        type="button"
        aria-label={label}
        aria-pressed={isActive}
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          width: 32,
          height: 28,
          border: '1px solid var(--doc-border)',
          borderRadius: 4,
          backgroundColor: background,
          borderColor: isActive ? 'var(--doc-primary)' : 'var(--doc-border)',
          color: isActive ? 'var(--doc-primary)' : 'var(--doc-text)',
          cursor: 'pointer',
        }}
        onMouseDown={(e) => e.preventDefault()}
        onMouseEnter={(e) => {
          e.currentTarget.style.backgroundColor = 'var(--doc-bg-hover)';
        }}
        onMouseLeave={(e) => {
          e.currentTarget.style.backgroundColor = background;
        }}
        disabled={state ? !state.enabled : false}
        title={state?.description ?? label}
        onClick={() => handleAction(action)}
      >
        <MaterialSymbol name={icon} size={16} />
      </button>
    );
  };

  const button = (
    <Button
      variant="ghost"
      size="icon-sm"
      className={cn(
        'text-muted-foreground hover:text-foreground hover:bg-muted/80',
        isOpen && 'bg-muted',
        disabled && 'opacity-30 cursor-not-allowed'
      )}
      onMouseDown={handleMouseDown}
      onClick={() => !disabled && setIsOpen((prev) => !prev)}
      disabled={disabled}
      aria-label={t('table.moreOptions')}
      aria-expanded={isOpen}
      aria-haspopup="menu"
      data-testid="toolbar-table-more"
    >
      <MaterialSymbol name="more_vert" size={20} />
    </Button>
  );

  return (
    <div ref={containerRef} style={{ position: 'relative', display: 'inline-block' }}>
      {!isOpen ? <Tooltip content={t('table.moreOptions')}>{button}</Tooltip> : button}

      {isOpen && !disabled && (
        <div
          ref={dropdownRef}
          style={{
            ...dropdownStyle,
            backgroundColor: 'var(--doc-surface)',
            border: '1px solid var(--doc-border)',
            borderRadius: 8,
            boxShadow: '0 4px 16px var(--doc-shadow)',
            padding: '4px 0',
            minWidth: 200,
            maxHeight: '70vh',
            overflowY: 'auto',
          }}
          role="menu"
          onMouseDown={(e) => e.stopPropagation()}
        >
          {/* Insert actions */}
          {menuItem('addRowAbove', 'add', t('table.insertRowAbove'), 'addRowAbove')}
          {menuItem('addRowBelow', 'add', t('table.insertRowBelow'), 'addRowBelow')}
          {menuItem('addColumnLeft', 'add', t('table.insertColumnLeft'), 'addColumnLeft')}
          {menuItem('addColumnRight', 'add', t('table.insertColumnRight'), 'addColumnRight')}

          <div style={separatorStyles} role="separator" />

          {/* Merge/Split */}
          {menuItem('mergeCells', 'call_merge', t('table.mergeCells'), 'mergeCells', {
            itemDisabled: !tableContext?.hasMultiCellSelection,
          })}
          {menuItem('splitCell', 'call_split', t('table.splitCell'), 'splitCell', {
            itemDisabled: !tableContext?.canSplitCell,
          })}

          <div style={separatorStyles} role="separator" />

          {/* Select */}
          {menuItem('selectRow', 'table_rows', t('table.selectRow'), 'selectRow')}
          {menuItem('selectColumn', 'view_column', t('table.selectColumn'), 'selectColumn')}
          {menuItem('selectTable', 'select_all', t('table.selectTable'), 'selectTable')}

          <div style={separatorStyles} role="separator" />

          {/* Delete actions */}
          {menuItem('deleteRow', 'delete', t('table.deleteRow'), 'deleteRow', {
            danger: true,
            itemDisabled: (tableContext?.rowCount ?? 0) <= 1,
          })}
          {menuItem('deleteColumn', 'delete', t('table.deleteColumn'), 'deleteColumn', {
            danger: true,
            itemDisabled: (tableContext?.columnCount ?? 0) <= 1,
          })}
          {menuItem('deleteTable', 'delete', t('table.deleteTable'), 'deleteTable', {
            danger: true,
          })}

          <div style={separatorStyles} role="separator" />

          {/* Vertical alignment */}
          <div style={sectionLabelStyles}>{t('tableAdvanced.verticalAlignment')}</div>
          <div style={{ display: 'flex', gap: 4, padding: '4px 14px' }}>
            {cellChoice('vertical_align_top', t('tableAdvanced.top'), { type: 'cellVerticalAlign', align: 'top' }, tableContext?.cellVerticalAlign === 'top')}
            {cellChoice('vertical_align_center', t('tableAdvanced.middle'), { type: 'cellVerticalAlign', align: 'center' }, tableContext?.cellVerticalAlign === 'center')}
            {cellChoice('vertical_align_bottom', t('tableAdvanced.bottom'), { type: 'cellVerticalAlign', align: 'bottom' }, tableContext?.cellVerticalAlign === 'bottom')}
          </div>

          <div style={separatorStyles} role="separator" />

          {/* Text direction */}
          <div style={sectionLabelStyles}>{t('tableAdvanced.textDirection')}</div>
          <div style={{ display: 'flex', gap: 4, padding: '4px 14px' }}>
            {TEXT_DIRECTIONS.map(({ direction, icon, labelKey, values }) =>
              cellChoice(icon, t(labelKey), { type: 'cellTextDirection', direction }, values.includes(tableContext?.cellTextDirection))
            )}
          </div>

          <div style={separatorStyles} role="separator" />

          {/* Table alignment */}
          <div style={sectionLabelStyles}>{t('tableAdvanced.tableAlignment')}</div>
          <div style={{ display: 'flex', gap: 4, padding: '4px 14px' }}>
            {(['left', 'center', 'right'] as const).map((align) => {
              const icons = {
                left: 'format_align_left',
                center: 'format_align_center',
                right: 'format_align_right',
              };
              const isActive = currentJustification === align;
              return (
                <button
                  key={align}
                  type="button"
                  title={t(
                    {
                      left: 'tableAdvanced.alignTableLeft' as const,
                      center: 'tableAdvanced.alignTableCenter' as const,
                      right: 'tableAdvanced.alignTableRight' as const,
                    }[align]
                  )}
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'center',
                    width: 32,
                    height: 28,
                    border: '1px solid var(--doc-border)',
                    borderRadius: 4,
                    backgroundColor: isActive ? 'var(--doc-primary-light)' : 'transparent',
                    borderColor: isActive ? 'var(--doc-primary)' : 'var(--doc-border)',
                    color: isActive ? 'var(--doc-primary)' : 'var(--doc-text)',
                    cursor: 'pointer',
                  }}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() =>
                    handleAction({ type: 'tableProperties', props: { justification: align } })
                  }
                >
                  <MaterialSymbol name={icons[align]} size={16} />
                </button>
              );
            })}
          </div>

          <div style={separatorStyles} role="separator" />

          {menuItem('sortAscending', 'keyboard_arrow_up', t('table.sort.ascending'), sortAtCursor(tableContext?.sort, 'ascending'))}
          {menuItem('sortDescending', 'keyboard_arrow_down', t('table.sort.descending'), sortAtCursor(tableContext?.sort, 'descending'))}
          {menuItem('sort', 'swap_vert', t('table.sort.more'), { type: 'openTableSort' })}

          <div style={separatorStyles} role="separator" />

          {/* Other options */}
          {menuItem('headerRow', 'table_rows', t('tableAdvanced.toggleHeaderRow'), {
            type: 'toggleHeaderRow',
          })}
          {menuItem('distributeRows', 'table_rows', t('tableAdvanced.distributeRows'), {
            type: 'distributeRows',
          })}
          {menuItem('distribute', 'view_column', t('tableAdvanced.distributeColumns'), {
            type: 'distributeColumns',
          })}
          {menuItem('autoFit', 'fit_width', t('tableAdvanced.autoFit'), {
            type: 'autoFitContents',
          })}
          {menuItem('noWrap', 'wrap_text', t('tableAdvanced.toggleNoWrap'), {
            type: 'toggleNoWrap',
          }, { checked: tableContext?.cellNoWrap })}

          <div style={separatorStyles} role="separator" />

          {menuItem('properties', 'settings', t('tableAdvanced.tableProperties'), {
            type: 'openTableProperties',
          })}
        </div>
      )}
    </div>
  );
}

export default TableMoreDropdown;
