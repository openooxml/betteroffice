import { useCallback, useLayoutEffect, useRef } from 'react';

export function useToolbarButtonRef(focusEditor: () => void) {
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const restoreFocus = useRef(false);
  const setButtonRef = useCallback((button: HTMLButtonElement | null) => {
    restoreFocus.current ||= !button && buttonRef.current === document.activeElement;
    buttonRef.current = button;
  }, []);

  useLayoutEffect(() => {
    if (!restoreFocus.current) return;
    restoreFocus.current = false;
    const active = document.activeElement;
    if (active === document.body || !active?.isConnected) focusEditor();
  });

  return [buttonRef, setButtonRef] as const;
}
