/**
 * MenuDropdown — a reusable dropdown menu with text label trigger
 *
 * Uses position:fixed so dropdowns escape overflow:auto/hidden ancestors.
 * Supports nested submenu panels.
 */

import { useState, useRef, useEffect, useLayoutEffect, useCallback, useId } from 'react';
import type { CSSProperties, KeyboardEvent, ReactNode } from 'react';
import { MaterialSymbol } from './MaterialSymbol';

export interface MenuItem {
  icon?: string;
  label: string;
  shortcut?: string;
  ariaShortcut?: string;
  checked?: boolean;
  onClick?: () => void;
  onPointerEnter?: () => void;
  onFocus?: () => void;
  disabled?: boolean;
  /** Why the item is disabled. */
  description?: string;
  /** Custom content to render instead of a simple menu item */
  customContent?: ReactNode;
  /** Content for a nested submenu. */
  submenuContent?: (closeMenu: () => void) => ReactNode;
  submenuRole?: 'menu' | 'dialog';
}

export interface MenuSeparator {
  type: 'separator';
}

export type MenuEntry = MenuItem | MenuSeparator;

function isSeparator(entry: MenuEntry): entry is MenuSeparator {
  return 'type' in entry && entry.type === 'separator';
}

interface MenuDropdownProps {
  label: string;
  items: MenuEntry[];
  disabled?: boolean;
  tabIndex?: number;
  onFocus?: () => void;
  onOpen?: () => void;
  /** Renders a down-arrow next to the trigger. */
  showChevron?: boolean;
  trigger?: ReactNode;
  triggerClassName?: string;
  title?: string;
  description?: string;
  hiddenToolbarUnits?: readonly HTMLElement[];
}

const triggerStyle: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  gap: 2,
  padding: '2px 8px',
  border: 'none',
  background: 'transparent',
  borderRadius: 4,
  cursor: 'pointer',
  fontSize: 13,
  fontWeight: 400,
  color: 'var(--doc-text)',
  whiteSpace: 'nowrap',
  height: 28,
  lineHeight: '28px',
};

const triggerOpenStyle: CSSProperties = {
  ...triggerStyle,
  background: 'var(--doc-bg-hover)',
};

const menuItemStyle: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  gap: 8,
  padding: '6px 12px',
  border: 'none',
  background: 'transparent',
  cursor: 'pointer',
  fontSize: 13,
  color: 'var(--doc-text)',
  width: '100%',
  textAlign: 'left',
  whiteSpace: 'nowrap',
};

const menuItemDisabledStyle: CSSProperties = {
  ...menuItemStyle,
  opacity: 0.4,
  cursor: 'default',
};

const separatorStyle: CSSProperties = {
  height: 1,
  backgroundColor: 'var(--doc-border)',
  margin: '4px 0',
};

const shortcutStyle: CSSProperties = {
  marginLeft: 'auto',
  fontSize: 12,
  color: 'var(--doc-text-muted)',
};

const VIEWPORT_MARGIN = 8;
const VIEWPORT_INSET = `calc(100vw - ${2 * VIEWPORT_MARGIN}px)`;
const DROPDOWN_GAP = 2;
const SUBMENU_TOP = -4;

const submenuPanelStyle: CSSProperties = {
  position: 'fixed',
  width: 'max-content',
  maxWidth: VIEWPORT_INSET,
  maxHeight: `calc(100vh - ${2 * VIEWPORT_MARGIN}px)`,
  boxSizing: 'border-box',
  overflow: 'auto',
  backgroundColor: 'var(--doc-surface)',
  border: '1px solid var(--doc-border)',
  borderRadius: 6,
  boxShadow: '0 4px 12px var(--doc-shadow)',
  padding: 8,
  zIndex: 1001,
};

function panelHeight(panel: HTMLElement, visibleHeight: number) {
  return Math.max(visibleHeight, panel.scrollHeight + panel.offsetHeight - panel.clientHeight);
}

function viewportLeft(left: number, width: number) {
  return Math.max(VIEWPORT_MARGIN, Math.min(left, window.innerWidth - VIEWPORT_MARGIN - width));
}

function positionDropdown(panel: HTMLElement, trigger: HTMLElement) {
  const anchor = trigger.getBoundingClientRect();
  const naturalHeight = panelHeight(panel, panel.getBoundingClientRect().height);
  const belowTop = Math.max(VIEWPORT_MARGIN, anchor.bottom + DROPDOWN_GAP);
  const aboveBottom = Math.min(window.innerHeight - VIEWPORT_MARGIN, anchor.top - DROPDOWN_GAP);
  const below = Math.max(0, window.innerHeight - VIEWPORT_MARGIN - belowTop);
  const above = Math.max(0, aboveBottom - VIEWPORT_MARGIN);
  const opensAbove = naturalHeight > below && above > below;

  panel.style.maxHeight = `${opensAbove ? above : below}px`;
  const { width, height } = panel.getBoundingClientRect();
  panel.style.left = `${viewportLeft(anchor.left, width)}px`;
  panel.style.top = `${opensAbove ? aboveBottom - height : belowTop}px`;
}

function positionSubmenu(panel: HTMLElement, menu: HTMLElement) {
  if (panel.style.position === 'static') return true;
  const anchor = panel.parentElement!.getBoundingClientRect();
  const menuBounds = menu.getBoundingClientRect();
  if (anchor.height === 0 && menuBounds.height === 0) return true;
  const scrollportTop = menuBounds.top + menu.clientTop;
  const rowTop = Math.max(anchor.top, scrollportTop);
  if (rowTop >= Math.min(anchor.bottom, scrollportTop + menu.clientHeight)) return false;

  const { width, height } = panel.getBoundingClientRect();
  const viewportRight = window.innerWidth - VIEWPORT_MARGIN;
  const viewportBottom = window.innerHeight - VIEWPORT_MARGIN;
  const fitsRight = menuBounds.right + width <= viewportRight;
  const fitsLeft = anchor.left - width >= VIEWPORT_MARGIN;

  if (fitsRight || fitsLeft) {
    const top = Math.min(rowTop + SUBMENU_TOP, viewportBottom - height);
    panel.style.left = `${fitsRight ? menuBounds.right : anchor.left - width}px`;
    panel.style.top = `${Math.max(VIEWPORT_MARGIN, top)}px`;
  } else {
    menu.style.width = `${menuBounds.width}px`;
    menu.style.height = `${menuBounds.height}px`;
    panel.style.position = 'static';
    panel.style.width = 'auto';
    panel.style.maxHeight = 'none';
    panel.style.setProperty('--docx-submenu-min-width', '0px');
  }
  return true;
}

function focusMenuItem(menu: HTMLElement, key: string) {
  const items = Array.from(menu.querySelectorAll<HTMLElement>('[role="menuitem"], [role="menuitemradio"]')).filter(
    (item) => item.closest('[role="menu"]') === menu
  );
  if (items.length === 0) return;
  const current = items.indexOf(document.activeElement as HTMLElement);
  const index =
    key === 'Home'
      ? 0
      : key === 'End'
      ? items.length - 1
      : key === 'ArrowDown'
      ? (current + 1) % items.length
      : (current <= 0 ? items.length : current) - 1;
  items[index]?.focus();
}

export function MenuDropdown({
  label,
  items,
  disabled,
  tabIndex = 0,
  onFocus,
  onOpen,
  showChevron = false,
  trigger,
  triggerClassName,
  title,
  description,
  hiddenToolbarUnits,
}: MenuDropdownProps) {
  const menuId = useId();
  const [isOpen, setIsOpen] = useState(false);
  const checkable = items.some((entry) => 'checked' in entry && entry.checked !== undefined);
  const [openSubmenuLabel, setOpenSubmenuLabel] = useState<string | null>(null);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const dropdownRef = useRef<HTMLDivElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const pendingFocus = useRef<'Home' | 'End' | 'submenu' | null>(null);

  const resetMenu = useCallback(() => {
    pendingFocus.current = null;
    setIsOpen(false);
    setOpenSubmenuLabel(null);
  }, []);

  const closeMenu = useCallback(() => {
    if (dropdownRef.current?.contains(document.activeElement)) triggerRef.current?.focus();
    resetMenu();
  }, [resetMenu]);

  useLayoutEffect(() => {
    if (isOpen && (disabled || hiddenToolbarUnits?.some((unit) => unit.contains(triggerRef.current)))) {
      resetMenu();
    }
  }, [disabled, hiddenToolbarUnits, isOpen, resetMenu]);

  const focusSubmenu = () => {
    submenuRef.current
      ?.querySelector<HTMLElement>('[role="gridcell"][tabindex="0"], [role="menuitem"], [role="menuitemradio"]')
      ?.focus();
  };

  const openMenu = (key: 'Home' | 'End') => {
    if (isOpen && dropdownRef.current) {
      focusMenuItem(dropdownRef.current, key);
    } else {
      pendingFocus.current = key;
      onOpen?.();
      setIsOpen(true);
    }
  };

  const openSubmenu = (submenuLabel: string) => {
    if (openSubmenuLabel === submenuLabel) {
      focusSubmenu();
    } else {
      pendingFocus.current = 'submenu';
      setOpenSubmenuLabel(submenuLabel);
    }
  };

  const updateSubmenuPosition = useCallback(() => {
    const submenu = submenuRef.current;
    const menu = dropdownRef.current;
    if (submenu && menu) {
      if (positionSubmenu(submenu, menu)) return;
      if (submenu.contains(document.activeElement)) {
        triggerRef.current?.focus({ preventScroll: true });
      }
    }
    if (pendingFocus.current === 'submenu') pendingFocus.current = null;
    setOpenSubmenuLabel(null);
  }, []);

  useLayoutEffect(() => {
    const menu = dropdownRef.current;
    if (menu && triggerRef.current && submenuRef.current?.style.position !== 'static') {
      menu.style.width = 'max-content';
      menu.style.height = '';
      positionDropdown(menu, triggerRef.current);
    }
    if (openSubmenuLabel !== null) updateSubmenuPosition();
  }, [disabled, isOpen, items, openSubmenuLabel, updateSubmenuPosition]);

  useLayoutEffect(() => {
    const target = pendingFocus.current;
    pendingFocus.current = null;
    if (target === 'submenu') focusSubmenu();
    else if (target && dropdownRef.current) focusMenuItem(dropdownRef.current, target);
  });

  useEffect(() => {
    if (!isOpen) return;

    function handleClickOutside(e: MouseEvent) {
      const target = e.target as Node;
      if (
        triggerRef.current &&
        !triggerRef.current.contains(target) &&
        dropdownRef.current &&
        !dropdownRef.current.contains(target)
      ) {
        closeMenu();
      }
    }

    function handleEscape(e: globalThis.KeyboardEvent) {
      if (e.key === 'Escape' && !e.defaultPrevented) {
        e.preventDefault();
        closeMenu();
        triggerRef.current?.focus();
      }
    }

    function handleScroll(event: Event) {
      if (event.target === submenuRef.current) return;
      const menu = dropdownRef.current;
      if (menu && event.target === menu) {
        if (submenuRef.current) updateSubmenuPosition();
        return;
      }
      closeMenu();
    }

    function handleFocusOutside(e: FocusEvent) {
      const target = e.target as Node;
      if (!triggerRef.current?.contains(target) && !dropdownRef.current?.contains(target)) {
        closeMenu();
      }
    }

    document.addEventListener('focusin', handleFocusOutside);
    document.addEventListener('mousedown', handleClickOutside);
    document.addEventListener('keydown', handleEscape);
    window.addEventListener('scroll', handleScroll, true);
    window.addEventListener('resize', closeMenu);
    return () => {
      document.removeEventListener('focusin', handleFocusOutside);
      document.removeEventListener('mousedown', handleClickOutside);
      document.removeEventListener('keydown', handleEscape);
      window.removeEventListener('scroll', handleScroll, true);
      window.removeEventListener('resize', closeMenu);
    };
  }, [isOpen, closeMenu, updateSubmenuPosition]);

  const handleItemClick = (item: MenuItem) => {
    if (item.disabled || item.submenuContent) return;
    if (!item.onClick) return;
    item.onClick();
    closeMenu();
  };

  const moveMenubarFocus = (key: string, open = false) => {
    const menubar = triggerRef.current?.closest('[role="menubar"]');
    if (!menubar) return false;
    const triggers = Array.from(
      menubar.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')
    ).filter((item) => item.closest('[role="menu"], [role="menubar"]') === menubar);
    const current = triggers.indexOf(triggerRef.current!);
    const index =
      key === 'Home'
        ? 0
        : key === 'End'
        ? triggers.length - 1
        : (current + (key === 'ArrowRight' ? 1 : -1) + triggers.length) % triggers.length;
    const next = triggers[index];
    if (next === triggerRef.current) {
      next?.focus();
      return true;
    }
    closeMenu();
    next?.focus();
    if (open) next?.click();
    return true;
  };

  const handleMenuKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (event.key === 'Tab') {
      closeMenu();
      return;
    }
    if (
      event.target instanceof Element &&
      event.target.closest('[role="menu"]') !== event.currentTarget
    )
      return;
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      closeMenu();
      triggerRef.current?.focus();
    } else if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') {
      event.preventDefault();
      event.stopPropagation();
      if (!moveMenubarFocus(event.key, true) && event.key === 'ArrowLeft') closeMenu();
    } else if (['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) {
      event.preventDefault();
      event.stopPropagation();
      focusMenuItem(event.currentTarget, event.key);
    }
  };

  return (
    <div style={{ position: 'relative' }}>
      <button
        ref={triggerRef}
        type="button"
        role={trigger ? undefined : 'menuitem'}
        className={triggerClassName}
        title={title}
        aria-label={label}
        aria-describedby={description ? `${menuId}-reason` : undefined}
        aria-haspopup="menu"
        aria-expanded={isOpen}
        aria-controls={menuId}
        tabIndex={tabIndex}
        onFocus={onFocus}
        onKeyDown={(event) => {
          if (event.key === 'Tab') {
            closeMenu();
            return;
          }
          if (['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) {
            if (moveMenubarFocus(event.key)) {
              event.preventDefault();
              return;
            }
          }
          if (disabled) return;
          if (['Enter', ' ', 'ArrowDown', 'ArrowUp', 'ArrowRight'].includes(event.key)) {
            event.preventDefault();
            openMenu(event.key === 'ArrowUp' ? 'End' : 'Home');
          }
        }}
        onClick={() => {
          if (disabled) return;
          if (isOpen) closeMenu();
          else {
            onOpen?.();
            setIsOpen(true);
          }
        }}
        onMouseDown={(e) => e.preventDefault()}
        aria-disabled={disabled || undefined}
        style={isOpen ? triggerOpenStyle : triggerStyle}
      >
        {trigger ?? label}
        {showChevron && <MaterialSymbol name="arrow_drop_down" size={16} />}
      </button>

      {description && <span id={`${menuId}-reason`} hidden>{description}</span>}
      {isOpen && !disabled && (
        <div
          ref={dropdownRef}
          id={menuId}
          role="menu"
          aria-label={label}
          data-docx-escape-layer="true"
          data-toolbar-popup={hiddenToolbarUnits ? '' : undefined}
          style={{
            position: 'fixed',
            width: 'max-content',
            minWidth: `min(200px, ${VIEWPORT_INSET})`,
            maxWidth: VIEWPORT_INSET,
            boxSizing: 'border-box',
            overflow: 'auto',
            backgroundColor: 'var(--doc-surface)',
            border: '1px solid var(--doc-border)',
            borderRadius: 6,
            boxShadow: '0 4px 12px var(--doc-shadow)',
            padding: '4px 0',
            zIndex: 10000,
          }}
          onMouseDown={(e) => e.preventDefault()}
          onMouseLeave={() => {
            const row = submenuRef.current?.parentElement;
            if (row && !row.contains(document.activeElement)) setOpenSubmenuLabel(null);
          }}
          onMouseOut={(event) => {
            if (event.target !== event.currentTarget) return;
            const submenu = submenuRef.current;
            const row = submenu?.parentElement;
            if (
              submenu?.style.position === 'fixed' &&
              row &&
              event.relatedTarget instanceof Node &&
              event.currentTarget.contains(event.relatedTarget) &&
              !row.contains(event.relatedTarget) &&
              !row.contains(document.activeElement)
            ) {
              setOpenSubmenuLabel(null);
            }
          }}
          onKeyDown={handleMenuKeyDown}
        >
          {items.map((entry, i) => {
            if (isSeparator(entry)) {
              return <div key={`sep-${i}`} role="separator" style={separatorStyle} />;
            }
            const item = entry;
            if (item.customContent) {
              return (
                <div key={item.label} onMouseDown={(e) => e.preventDefault()}>
                  {item.customContent}
                </div>
              );
            }

            const hasSubmenu = !!item.submenuContent;
            const isSubmenuOpen = hasSubmenu && openSubmenuLabel === item.label;
            const reason = item.disabled ? item.description : undefined;
            const reasonId = reason ? `${menuId}-${i}` : undefined;
            const submenuId = `${menuId}-submenu-${i}`;

            return (
              <div
                key={item.label}
                onMouseEnter={(event) => {
                  if (!hasSubmenu || item.disabled) return;
                  if (submenuRef.current?.contains(document.activeElement) && !isSubmenuOpen) {
                    event.currentTarget
                      .querySelector<HTMLButtonElement>('button[aria-haspopup]')
                      ?.focus();
                  }
                  setOpenSubmenuLabel(item.label);
                }}
                onMouseLeave={(event) => {
                  const submenu = submenuRef.current;
                  if (
                    !isSubmenuOpen ||
                    !submenu ||
                    submenu.style.position === 'static' ||
                    event.currentTarget.contains(document.activeElement)
                  ) {
                    return;
                  }
                  if (event.relatedTarget === dropdownRef.current) {
                    const { right } = event.currentTarget.getBoundingClientRect();
                    if (
                      event.clientX >= Math.floor(right) &&
                      submenu.getBoundingClientRect().left >= right
                    ) {
                      return;
                    }
                  }
                  setOpenSubmenuLabel(null);
                }}
              >
                <button
                  type="button"
                  role={item.checked === undefined ? 'menuitem' : 'menuitemradio'}
                  aria-keyshortcuts={item.ariaShortcut}
                  aria-checked={item.checked}
                  aria-haspopup={hasSubmenu ? item.submenuRole ?? 'menu' : undefined}
                  aria-expanded={hasSubmenu ? isSubmenuOpen : undefined}
                  aria-controls={hasSubmenu ? submenuId : undefined}
                  tabIndex={-1}
                  onFocus={() => {
                    item.onFocus?.();
                    if (!isSubmenuOpen) setOpenSubmenuLabel(null);
                  }}
                  onPointerEnter={item.onPointerEnter}
                  style={item.disabled ? menuItemDisabledStyle : menuItemStyle}
                  onKeyDown={(event) => {
                    if (
                      hasSubmenu &&
                      !item.disabled &&
                      (event.key === 'ArrowRight' || event.key === 'Enter' || event.key === ' ')
                    ) {
                      event.preventDefault();
                      event.stopPropagation();
                      openSubmenu(item.label);
                    }
                  }}
                  onClick={() => handleItemClick(item)}
                  onMouseDown={(e) => e.preventDefault()}
                  onMouseOver={(e) => {
                    if (!item.disabled) {
                      (e.currentTarget as HTMLButtonElement).style.backgroundColor =
                        'var(--doc-bg-hover)';
                    }
                  }}
                  onMouseOut={(e) => {
                    (e.currentTarget as HTMLButtonElement).style.backgroundColor = 'transparent';
                  }}
                  aria-disabled={item.disabled || undefined}
                  aria-describedby={reasonId}
                  title={reason}
                >
                  {reason && (
                    <span id={reasonId} hidden>
                      {reason}
                    </span>
                  )}
                  {item.icon ? (
                    <MaterialSymbol name={item.icon} size={18} />
                  ) : (
                    checkable && <span aria-hidden="true" style={{ width: 18, flexShrink: 0 }} />
                  )}
                  <span>{item.label}</span>
                  {item.shortcut && <span style={shortcutStyle}>{item.shortcut}</span>}
                  {hasSubmenu && (
                    <span style={{ marginLeft: 'auto' }}>
                      <MaterialSymbol name="keyboard_arrow_right" size={16} />
                    </span>
                  )}
                </button>
                {isSubmenuOpen && (
                  <div
                    ref={submenuRef}
                    id={submenuId}
                    role={item.submenuRole ?? 'menu'}
                    aria-label={item.label}
                    style={submenuPanelStyle}
                    onMouseDown={(e) => e.preventDefault()}
                    onKeyDown={(event) => {
                      if (event.key !== 'ArrowLeft' && event.key !== 'Escape') {
                        if (item.submenuRole !== 'dialog') handleMenuKeyDown(event);
                        return;
                      }
                      event.preventDefault();
                      event.stopPropagation();
                      setOpenSubmenuLabel(null);
                      event.currentTarget.parentElement
                        ?.querySelector<HTMLButtonElement>('button[aria-haspopup]')
                        ?.focus();
                    }}
                  >
                    {item.submenuContent!(closeMenu)}
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}
