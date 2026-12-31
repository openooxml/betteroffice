import { docxCommandController } from '../../commands/createDocxCommandStore';
import type { DocxCommandResult, DocxCommandStore } from '../../commands/types';

const TEXT = '.paged-editor__input';
let modality: 'pointer' | 'keyboard' = 'pointer';
let tracking = false;
interface Press {
  /** What was pressed. */
  target: Element | null;
  /** The text of a document that had the keyboard until then. */
  from: Element | null;
  /** By finger or pen: focus given to a text then opens the keyboard on the screen. */
  touch: boolean;
}
const NO_PRESS: Press = { target: null, from: null, touch: false };
let press = NO_PRESS;

/** The element that has the keyboard, also inside shadow roots. */
function focused(): Element | null {
  let active = document.activeElement;
  while (active?.shadowRoot?.activeElement) active = active.shadowRoot.activeElement;
  return active;
}

/** Follows presses from now on, once for the page. An editor calls it when it mounts, as this module may be older than the page. */
export function trackPresses(): void {
  if (tracking || typeof document === 'undefined') return;
  tracking = true;
  const targetOf = (event: Event) => {
    const [target] = event.composedPath();
    return target instanceof Element ? target : null;
  };
  const pointer = (event: Event) => {
    modality = 'pointer';
    const active = focused();
    press = { target: targetOf(event), from: active?.matches(TEXT) ? active : null,
      touch: event.type === 'pointerdown' ? /^(touch|pen)$/.test((event as PointerEvent).pointerType) : press.touch };
  };
  // A click that no press began, as a program or a screen reader makes it, moves no keyboard.
  document.addEventListener('click', (event) => {
    const target = targetOf(event);
    if (!target?.contains(press.target) && !press.target?.contains(target)) press = NO_PRESS;
  }, true);
  document.addEventListener('pointerdown', pointer, true);
  document.addEventListener('mousedown', pointer, true);
  document.addEventListener(
    'keydown',
    () => {
      modality = 'keyboard';
    },
    true
  );
}

trackPresses();

/**
 * Returns focus to the document after a pointer choice in a control that took
 * focus, such as a select. Keyboard choices and opened dialogs keep focus.
 */
export function restoreFocusAfterPointer(store: DocxCommandStore, result: DocxCommandResult): void {
  trackPresses();
  if (modality !== 'pointer' || (result.ok && result.status === 'opened')) return;
  requestAnimationFrame(() => docxCommandController(store)?.focusEditor());
}

/**
 * Gives the keyboard to the text of the document whose card was pressed, if
 * nobody has it by the next frame. Not when another document had it.
 */
function giveBack(store: DocxCommandStore, decided: boolean): void {
  const { target, from, touch } = press;
  press = NO_PRESS;
  const editor = target?.closest('.docx-editor');
  if (modality !== 'pointer' || !editor || (from ? !editor.contains(from) : !decided || touch)) return;
  const text = from ?? editor.querySelector(TEXT);
  requestAnimationFrame(() => {
    const active = focused();
    const free = !active || active === document.body || active.contains(text) || (decided && active.contains(target));
    if (free && (decided || document.getSelection()?.isCollapsed !== false)) docxCommandController(store)?.focusEditor();
  });
}

/**
 * Returns focus to the document at a pointer press on a button that goes away
 * with what it decides, so letters typed next reach the document. After a tap
 * only if the text had it, as it would open the keyboard on the screen.
 */
export function returnFocusAtPress(store: DocxCommandStore): void {
  giveBack(store, true);
}

/**
 * Leaves the keyboard with the text at a pointer press on a card beside it,
 * which cannot hold it. A field or button that took it keeps it, and so do
 * words marked in the card.
 */
export function keepFocusAtPress(store: DocxCommandStore): void {
  giveBack(store, false);
}

/** Returns focus to the document, as after committing a font size. */
export function restoreEditorFocus(store: DocxCommandStore): void {
  requestAnimationFrame(() => docxCommandController(store)?.focusEditor());
}
