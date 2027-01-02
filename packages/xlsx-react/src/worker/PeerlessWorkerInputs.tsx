import type { FormatConventions } from '../formatLocale';
import { memo, useCallback, useContext, useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react';
import type { CSSProperties, ReactNode } from 'react';
import type { Rect, TextCmd } from '@betteroffice/xlsx';
import { cellEditorColors } from '../viewer/cellEditorColors';
import { readsRightToLeft } from '../viewer/cellReadingOrder';
import { xlsxCommandController } from '../commands/createXlsxCommandStore';
import { XlsxCommandContext } from '../commands/XlsxCommandProvider';
import { KEYBOARD_FIELD } from '../commands/useCommandShortcuts';
import { FormulaBarContext, presentInputValue, type FormulaBarBinding } from '../components/toolbar/FormulaBar';
import { readWorkerCellInput } from './WorkerCellInputReader';
import { focusedIn, type WorkerDraftController } from './WorkerDraftController';
import type { PeerlessWorkbookSession } from './usePeerlessSessionWorkbook';
import { useTranslation } from '../i18n';
import { ActiveCellInputContext } from './PeerlessWorkerAnnouncer';
import type { WorkerPresentationStore } from './WorkerPresentationStore';

export const PeerlessWorkerInputs = memo(function PeerlessWorkerInputs({ conventions, controller, presentation, run, active,
  selectedChart, error, readOnly, navigation, onNavigate, cellEditable, children }: {
  conventions?: FormatConventions;
  controller: WorkerDraftController;
  presentation: WorkerPresentationStore;
  run: PeerlessWorkbookSession | null;
  active: number;
  selectedChart: boolean;
  error: boolean;
  readOnly: boolean;
  navigation: { current: number };
  onNavigate(cell: { row: number; col: number }): void;
  /** Whether plugins let the user type into a cell of the active sheet. */
  cellEditable(cell: { row: number; col: number }): boolean;
  /** Changes whenever plugin state may change `cellEditable`. */
  gateRevision: unknown;
  children: ReactNode;
}) {
  const { selection, view, painted } = useSyncExternalStore(presentation.subscribe, presentation.getSnapshot);
  const [focusedInput, setFocusedInput] = useState<{ at: string; value: string; painted: object | null } | null>(null);
  const inputRevision = painted?.coversThroughSeq ?? 0;
  const unavailable = usePeerlessReadOnly(run, readOnly);
  useEffect(() => {
    if (!run?.current || run.failure || !selection || selectedChart) return;
    const identity = `${run.generation}:${run.session.confirmedBasis.epoch}`;
    const at = navigation.current;
    const draftIdentity = controller.focusedCellIdentity;
    const cell = `${active}:${cellAddress(selection.anchor)}`;
    let cancelled = false;
    void readWorkerCellInput(run.session, active, cellAddress(selection.anchor), conventions).then((value) => {
      if (!cancelled && run.current && !run.failure && identity === `${run.generation}:${run.session.confirmedBasis.epoch}` &&
        navigation.current === at && controller.focusedCellIdentity === draftIdentity) {
        controller.focusedCellInput = { identity: draftIdentity, value };
        setFocusedInput({ at: cell, value, painted });
        controller.presented(inputRevision);
      }
    }).catch((failure) => { if (!cancelled && run.current) run.fail(failure); });
    return () => { cancelled = true; };
  }, [run, active, selection, selectedChart, painted, inputRevision, controller, navigation, conventions]);
  useLayoutEffect(() => { setFocusedInput(null); }, [run]);
  const state = useSyncExternalStore(controller.subscribe, controller.getSnapshot);
  const handlers = useMemo<Omit<FormulaBarBinding, 'a1' | 'value' | 'disabled' | 'readOnly'>>(() => ({
    native: true,
    onNavigate,
    inputRef: (input) => { controller.formulaInput = input; },
    isComposing: () => controller.isComposing('formula'),
    onChange: (value) => controller.change('formula', value, controller.formulaInput),
    onCommit: (move) => controller.commit('formula', move), onCancel: controller.cancel,
    onBlur: () => controller.commit('formula'),
    onCompositionStart: () => controller.start('formula'), onCompositionEnd: () => controller.end(undefined, controller.formulaInput?.value),
    onKeyDown: (event) => {
      const consumed = controller.key('formula', event);
      if (consumed) { event.stopPropagation(); return true; }
      return false;
    },
    onKeyUp: () => controller.keyUp(),
  }), [controller, onNavigate]);
  const a1 = selection ? cellAddress(selection.anchor) : '';
  const value = state.formula ?? (focusedInput?.at === `${active}:${a1}` ? focusedInput.value : '');
  useLayoutEffect(() => {
    const input = controller.formulaInput;
    if (input && !controller.isComposing('formula') && input.value !== value) presentInputValue(input, value);
  }, [controller, state, value]);
  const disabled = !view || !selection || error;
  const gated = selection !== null && !cellEditable(selection.anchor);
  const formula = useMemo<FormulaBarBinding>(() => ({ ...handlers, a1, value, disabled, readOnly: unavailable || selectedChart || gated,
    ...gated && { onChange: () => {} } }), [handlers, a1, value, disabled, unavailable, selectedChart, gated]);
  return <FormulaBarContext.Provider value={formula}><ActiveCellInputContext.Provider value={focusedInput}>{children}</ActiveCellInputContext.Provider>
    {state.refused.map((record) => <button key={record.seq ?? record.draft.revision}
      data-testid="xlsx-refused-draft" data-sheet={record.draft.sheet} data-row={record.draft.row}
      data-col={record.draft.col} onClick={() => controller.restore(record)}>
      {record.draft.value}
    </button>)}
  </FormulaBarContext.Provider>;
});

/** What the cell's input needs to have the keyboard while no cell is open. */
export interface KeyboardFieldOptions {
  label: string;
  /** Whether the user may type into this cell. */
  typing(cell: { row: number; col: number }): boolean;
}

export const PeerlessWorkerCellInput = memo(function PeerlessWorkerCellInput({ controller, keyboard, selected, rect, colors, text, disabled, zoom }: {
  controller: WorkerDraftController;
  keyboard?: KeyboardFieldOptions;
  /** The active cell, where the keyboard field waits. */
  selected?: { row: number; col: number; sheet: number } | null;
  rect(row: number, col: number, sheet: number): { x: number; y: number; w: number; h: number } | null;
  colors?(sheet: number, bounds: Rect): { color: string; background: string };
  /** The text that is painted in the cell. */
  text?(sheet: number, bounds: Rect): TextCmd | undefined;
  disabled: boolean;
  zoom: number;
}) {
  const { t } = useTranslation();
  const store = useContext(XlsxCommandContext);
  const commands = store ? xlsxCommandController(store) : null;
  const state = useSyncExternalStore(controller.subscribe, controller.getSnapshot);
  const draft = state.cell;
  const retained = useRef<{ target: string; rect: ReturnType<typeof rect> }>({ target: '', rect: null });
  const target = draft ? `${draft.generation}:${draft.sheet}:${draft.row}:${draft.col}` : '';
  if (target !== retained.current.target) retained.current = { target, rect: null };
  const current = draft ? rect(draft.row, draft.col, draft.sheet) : null;
  const composing = controller.isComposing('cell');
  if (current && (!composing || !retained.current.rect)) retained.current.rect = current;
  const bounds = retained.current.rect;
  const open = draft !== null && bounds !== null && !controller.fieldWaits;
  const waits = keyboard !== undefined && !disabled;
  const inputRef = useRef<HTMLInputElement | null>(null);
  const handOn = useRef<HTMLElement | null>(null);
  const attach = useCallback((input: HTMLInputElement | null) => {
    const previous = inputRef.current;
    inputRef.current = input;
    // The input still stands in the page here, with the keyboard; once it is gone, nothing has that.
    handOn.current = !input && previous && focusedIn(previous)
      ? previous.parentElement?.closest<HTMLElement>('[tabindex]') ?? null : null;
  }, []);
  // Not when the whole editor goes: then no effect runs, and the sheet goes too.
  useLayoutEffect(() => {
    const sheet = handOn.current;
    handOn.current = null;
    if (!sheet) return;
    const active = (sheet.getRootNode() as Document | ShadowRoot).activeElement ?? sheet.ownerDocument.activeElement;
    if (!active || active === sheet.ownerDocument.body) sheet.focus({ preventScroll: true });
  });
  const place = useRef<ReturnType<typeof rect>>(null);
  if (selected && !open) place.current = rect(selected.row, selected.col, selected.sheet) ?? place.current;
  useLayoutEffect(() => {
    const input = inputRef.current;
    if (open) { controller.cellInput = input; return; }
    if (input && controller.isComposing('cell') && !controller.fieldWaits) return;
    controller.cellInput = null;
    if (input?.value && !controller.fieldWaits) input.value = '';
  }, [controller, open, state]);
  useLayoutEffect(() => () => { controller.cellInput = null; }, [controller]);
  useLayoutEffect(() => {
    const input = inputRef.current;
    if (!waits || !input) return;
    controller.setKeyboardField(input);
    const root = input.getRootNode() as Document | ShadowRoot;
    const sheet = input.parentElement?.closest<HTMLElement>('[tabindex]');
    if (sheet && root.activeElement === sheet && !controller.tapped) input.focus({ preventScroll: true });
    // Only typed text opens a cell: a paste or an undo from the browser's own menu does nothing here.
    const beforeInput = (event: InputEvent) => {
      if (controller.cellInput || controller.isComposing('cell') || event.inputType === 'insertCompositionText') return;
      event.preventDefault();
      if (event.inputType === 'insertText' && event.data) controller.typeInField(event.data);
    };
    input.addEventListener('beforeinput', beforeInput);
    return () => {
      input.removeEventListener('beforeinput', beforeInput);
      controller.setKeyboardField(null);
    };
  }, [controller, waits]);
  useLayoutEffect(() => {
    const input = controller.cellInput;
    if (!input) return;
    const beforeInput = (event: InputEvent) => {
      if (controller.holdCellBeforeInput(event)) event.preventDefault();
    };
    const select = () => controller.captureCellSelection();
    input.addEventListener('beforeinput', beforeInput);
    input.addEventListener('select', select);
    return () => {
      input.removeEventListener('beforeinput', beforeInput);
      input.removeEventListener('select', select);
    };
  }, [controller, draft !== null, open]);
  useLayoutEffect(() => {
    const input = controller.cellInput;
    if (!draft || !input || controller.isComposing('cell')) return;
    if (input.value !== draft.value) input.value = draft.value;
    const active = (input.getRootNode() as Document | ShadowRoot).activeElement ?? input.ownerDocument.activeElement;
    if (active !== input) {
      const surface = input.parentElement?.closest('[tabindex]');
      if (active && active !== input.ownerDocument.body && !surface?.contains(active)) return;
      input.focus({ preventScroll: true }); input.setSelectionRange(input.value.length, input.value.length);
    }
    controller.restoreCellSelection();
  }, [controller, draft, open]);
  if (!open && !waits) return null;
  const at = (open ? bounds : place.current) ?? { x: 0, y: 0, w: 1, h: 1 };
  const box: CSSProperties = { position: 'absolute', left: at.x * zoom, top: at.y * zoom, width: at.w * zoom, height: at.h * zoom,
    boxSizing: 'border-box', padding: '0 3px', font: `${13 * zoom}px system-ui, sans-serif`, outline: 'none' };
  const shown = open ? draft.sheet : controller.showsField ? selected?.sheet : undefined;
  const style: CSSProperties = shown !== undefined
    ? { ...box, border: '2px solid #217346', ...colors?.(shown, at) ?? cellEditorColors(null, at), pointerEvents: open ? 'auto' : 'none' }
    : { ...box, border: 0, opacity: 0, caretColor: 'transparent', pointerEvents: 'none' };
  // One input from the first key to Enter: a composition ends when its element goes.
  const locked = !open && !composing && (draft !== null || !selected || !keyboard?.typing(selected));
  return <input ref={attach} data-testid={open ? 'xlsx-cell-editor' : 'xlsx-keyboard-field'} {...!open && { [KEYBOARD_FIELD]: '' }}
    tabIndex={open ? undefined : -1} readOnly={locked} autoComplete="off"
    dir={shown !== undefined && readsRightToLeft(draft?.value ?? '', text?.(shown, at)) ? 'rtl' : 'ltr'}
    aria-label={open ? t('a11y.cellInputLabel', { address: cellAddress(draft) }) : keyboard?.label}
    disabled={disabled} style={style}
    onChange={(event) => {
      if (!open && !event.target.value && !controller.isComposing('cell')) return;
      controller.change('cell', event.target.value, event.currentTarget);
    }}
    onCompositionStart={() => { if (open) controller.start('cell'); else controller.startInField(); }}
    onCompositionEnd={(event) => controller.end(event.nativeEvent.data, event.currentTarget.value)}
    onKeyDown={(event) => {
      if (!open) return;
      if (!commands?.claimsKey(event)) event.stopPropagation();
      if (controller.key('cell', event)) return;
      if (controller.holdCellKey(event)) { event.preventDefault(); event.stopPropagation(); return; }
      if (event.key === 'Enter') { controller.commit('cell', event.shiftKey ? 'up' : 'down'); event.preventDefault(); }
      else if (event.key === 'Tab') { controller.commit('cell', event.shiftKey ? 'left' : 'right'); event.preventDefault(); }
      else if (event.key === 'Escape') { controller.cancel(); event.preventDefault(); }
    }}
    onKeyUp={() => controller.keyUp()}
    onBlur={(event) => { if (open) controller.commit('cell', undefined, false, event.relatedTarget); }} />;
});

function cellAddress(cell: { row: number; col: number }): string {
  let column = '';
  for (let col = cell.col + 1; col > 0; col = Math.floor((col - 1) / 26)) {
    column = String.fromCharCode(65 + (col - 1) % 26) + column;
  }
  return `${column}${cell.row + 1}`;
}

export function usePeerlessReadOnly(run: PeerlessWorkbookSession | null, readOnly: boolean): boolean {
  const subscribe = useCallback((listener: () => void) => run?.subscribe(listener) ?? (() => {}), [run]);
  const getSnapshot = useCallback(() => !run || !run.ready || run.readOnly, [run]);
  return useSyncExternalStore(subscribe, getSnapshot) || readOnly;
}
