import { useEffect, useRef, type RefObject } from "react";

const FIELD = 'body > [data-testid="yrs-input"]';
const ownerOf = (field: Element) => document.querySelector(`[data-docx-input="${CSS.escape(field.id)}"]`);

/**
 * The editors put their input fields at the end of the page and focus them when they open. Here the focus enters a document
 * only after the visitor did something in `mine`, and never the other copy.
 */
export function useFocusGuard(mine: RefObject<HTMLElement | null>, ...editors: unknown[]) {
  const wanted = useRef(false);
  const entered = useRef(false);
  useEffect(() => {
    const isMine = (field: Element) => !!mine.current?.contains(ownerOf(field));
    const settle = () => {
      for (const field of document.querySelectorAll<HTMLElement>(FIELD)) {
        if (!ownerOf(field)) continue;
        field.tabIndex = -1;
        field.inert = !(entered.current && isMine(field));
      }
    };
    const act = ({ target }: Event) => {
      if (!(target instanceof Element)) return;
      wanted.current = !!mine.current?.contains(target) || (target.matches(FIELD) && isMine(target));
      if (!wanted.current || entered.current) return;
      entered.current = true;
      settle();
    };
    const guard = (event: FocusEvent) => {
      const field = event.target;
      if (!(field instanceof HTMLElement) || !field.matches(FIELD) || (wanted.current && isMine(field))) return;
      event.stopImmediatePropagation();
      if (event.relatedTarget instanceof HTMLElement) event.relatedTarget.focus({ preventScroll: true });
      else field.blur();
    };
    settle();
    const fields = new MutationObserver(settle);
    fields.observe(document.body, { childList: true });
    const actions = ["pointerdown", "keydown", "click"] as const;
    for (const action of actions) window.addEventListener(action, act, { capture: true });
    window.addEventListener("focusin", guard, { capture: true });
    return () => {
      fields.disconnect();
      for (const action of actions) window.removeEventListener(action, act, { capture: true });
      window.removeEventListener("focusin", guard, { capture: true });
    };
  }, [mine, ...editors]);
}
