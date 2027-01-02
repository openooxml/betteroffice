import { useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore, type FocusEvent, type KeyboardEvent, type RefObject } from 'react';
import { flushSync } from 'react-dom';
import type { YrsContentControlValue } from '@betteroffice/docx/yrs';
import type { PeerlessFrameGeometry } from './viewStore';
import type { PeerlessWorkerQuery } from './shellController';
import { useWorkerQuery } from './useWorkerQuery';
import { applyWorkerProperty, type WorkerShellController } from './workerProperties';

/** How long an open text waits for the controls of a new layout. */
const TEXT_WAIT_MS = 5_000;

/** A text control in a line, on the page where its field opens. */
interface TextPlace { handle: string; pageId: string }

/** What a person types in the field: one text in the whole page. */
interface TextDraft extends TextPlace {
  /** The text of the control that the typed one goes by. */
  before: string;
  text: string;
  /** Why the text is on its way into the control and the field read only: somebody left it, or a save waits for it and the field stays open. */
  done: 'left' | 'saved' | null;
  /** Why it is not in the control: its write was refused, or somebody else changed the control. Only Enter writes it then. */
  held: 'refused' | 'changed' | null;
}

/** The field as the control stands on the page now. */
interface TextBox {
  label: string;
  value: string;
  multiLine: boolean;
  left: number;
  top: number;
  width: number;
  height: number;
  right: number;
  fontSize: number;
}

interface ShownControls { query: PeerlessWorkerQuery<'contentControlHandles'>; geometry: PeerlessFrameGeometry }
type ShownControl = ShownControls['query']['value']['controls'][number];

/** How far the pointer may move between press and release for a click that opens a text field. */
const CLICK_DISTANCE = 4;

/** The font size at which `text` fills a box of the page about as its painted lines do. */
function fontSizeIn({ width, height }: { width: number; height: number }, text: string) {
  const lines = (size: number) => text.split('\n').reduce((lines, line) => lines + Math.max(1, Math.ceil(line.length * size * 0.5 / Math.max(width, 1) - 0.25)), 0);
  let size = Math.round(height * 0.75);
  while (size > 12 && lines(size) * size * 1.2 > height * 1.1) size--;
  return Math.max(12, size);
}

const layoutOf = ({ layoutRevision, layoutEpoch }: PeerlessFrameGeometry) => `${layoutRevision}:${layoutEpoch ?? ''}`;

/** The text of a control, wherever its page is. */
function textOf({ query }: ShownControls, handle: string): string | undefined {
  const widget = query.value.controls.find(target => target.handle === handle)?.widget;
  return widget?.kind === 'text' ? widget.value ?? '' : undefined;
}

function textBox({ query, geometry }: ShownControls, { handle, pageId }: TextPlace, name: string): TextBox | null {
  const target = query.value.controls.find(target => target.handle === handle);
  const shownOn = target?.rects.some(rect => rect.pageId === pageId) ? pageId : target?.rects[0]?.pageId;
  const page = geometry.pages.find(({ page }) => page.pageId === shownOn);
  if (!target || target.widget?.kind !== 'text' || !page) return null;
  const rects = target.rects.filter(rect => rect.pageId === shownOn);
  const [left, top] = [Math.min(...rects.map(({ x }) => x)), Math.min(...rects.map(({ y }) => y))];
  const [width, height] = [Math.max(...rects.map(rect => rect.x + rect.width)) - left, Math.max(...rects.map(rect => rect.y + rect.height)) - top];
  const value = target.widget.value ?? '';
  return { label: target.control.alias ?? target.control.tag ?? name, value, multiLine: target.control.multiLine === true, left: page.bounds.x + left,
    top: page.bounds.y + top, width, height, right: page.bounds.x + page.bounds.width, fontSize: fontSizeIn({ width, height }, value) };
}

/** The text of a control in a line in a field over it. Enter and leaving the field write it, Escape does not. */
function TextField({ box, draft, field, onChange, onClose }: { box: TextBox; draft: TextDraft; field: RefObject<(HTMLInputElement & HTMLTextAreaElement) | null>;
  onChange: (change: Partial<TextDraft>) => void; onClose: () => void }) {
  const { text, done, held } = draft;
  /** Whether a pointer was pressed elsewhere since the last key. */
  const pressed = useRef(false);
  useEffect(() => {
    const elsewhere = (event: Event) => {
      const outside = event.composedPath()[0] !== field.current;
      pressed.current = event.type === 'pointerdown' && outside;
      if (!held && outside && (field.current?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement !== field.current) onChange({ done: 'left' });
    };
    for (const type of ['pointerdown', 'focusin']) document.addEventListener(type, elsewhere, true);
    return () => { for (const type of ['pointerdown', 'focusin']) document.removeEventListener(type, elsewhere, true); };
  });
  const props = {
    ref: field, autoFocus: true, 'aria-label': box.label, 'aria-invalid': held !== null, title: held === 'changed' ? box.value : undefined, value: text, readOnly: done !== null,
    'data-worker-control-text': draft.handle, 'data-docx-escape-layer': true,
    onChange: (event: { target: { value: string } }) => { onChange({ text: event.target.value }); },
    // A focus that goes to nobody without a press was taken by the app, as before a save: the text is written and the field stays.
    onBlur: (event: FocusEvent) => { if (!held) onChange({ done: event.relatedTarget || pressed.current ? 'left' : done ?? 'saved' }); },
    onKeyDown: (event: KeyboardEvent) => {
      // The editor takes its own keys for a text field, such as Save, and leaves the rest to the field. AltGr types a letter.
      if (!(event.ctrlKey || event.metaKey) || event.getModifierState('AltGraph')) event.stopPropagation();
      pressed.current = false;
      if (done || event.nativeEvent.isComposing || event.keyCode === 229) return;
      const ends = (event.key === 'Tab' && !held) || (event.key === 'Enter' && (!box.multiLine || event.ctrlKey || event.metaKey));
      if (!ends && event.key !== 'Escape') return;
      event.preventDefault();
      if (ends && text !== draft.before) onChange({ done: 'left', held: null }); else onClose();
    },
  };
  const longest = Math.max(...text.split('\n').map(line => line.length));
  const style = { position: 'absolute', left: box.left, top: box.top, width: `max(${Math.max(60, box.width + 8)}px, ${longest + 2}ch)`, maxWidth: Math.max(60, box.right - box.left),
    minHeight: Math.max(20, box.height), zIndex: 13, boxSizing: 'border-box', margin: 0, padding: '0 2px', fontSize: box.fontSize, lineHeight: 1.2, color: '#000', background: '#fff',
    border: 0, outline: `2px solid ${held ? '#d97706' : 'var(--doc-focus-ring)'}`, outlineOffset: 0, resize: 'none' } as const;
  return box.multiLine ? <textarea {...props} rows={text.split('\n').length} style={style} /> : <input type="text" {...props} style={style} />;
}

export function WorkerContentControls({ controller, onError }: { controller: WorkerShellController; onError?: (error: Error) => void }) {
  const state = useSyncExternalStore(controller.subscribe, controller.getSnapshot, controller.getSnapshot);
  const read = useWorkerQuery<'contentControlHandles'>(controller, { kind: 'contentControlHandles' });
  const [busy, setBusy] = useState<string | null>(null);
  const [draft, setDraft] = useState<TextDraft | null>(null);
  /** The control to open when the text of the one before it is written. */
  const after = useRef<TextPlace | null>(null);
  const field = useRef<(HTMLInputElement & HTMLTextAreaElement) | null>(null);
  /** The saves that wait for the open text, each told whether it is written. */
  const settled = useRef<((written: boolean) => void)[]>([]);
  /** The version that the last text was written to: its controls still hold the text before. */
  const passed = useRef<string | null>(null);
  const late = useRef<ReturnType<typeof setTimeout>>(undefined);
  const settle = (written: boolean) => { settled.current.splice(0).forEach(end => end(written)); };
  const writeOpen = useRef<() => Promise<void>>(async () => {});
  const layer = useRef<HTMLSpanElement>(null);
  const view = state.view?.geometry;
  const env = controller.environment();
  const current = read && view && read.value.layoutRevision === view.layoutRevision && view.coversThroughSeq >= (state.view?.throughSeq ?? 0)
    ? { query: read, geometry: view } : null;
  const name = env.translate('a11y.contentControl');
  const closed = ({ control: { effectiveLock: lock, dataBound } }: ShownControl) => env.readOnly || env.mode !== 'editing' || !lock.known || lock.content || dataBound;
  /** Whether nobody types in the text control: it is closed, holds another control or stands in one. The engine fills none of these. */
  const shutIn = ({ query }: ShownControls, handle: string) => {
    const target = query.value.controls.find(target => target.handle === handle);
    return !target || closed(target) || target.control.parentControlId != null || query.value.controls.some(({ control }) => control.parentControlId === target.control.controlId);
  };
  const shown = useRef<ShownControls | null>(null);
  /** Where the open text stands, also while its page is not built. */
  const place = useRef<TextBox | null>(null);
  // The controls of the layout the pages show. Those of an older one are not where the words stand.
  const placed = current ?? (shown.current && view && layoutOf(shown.current.geometry) === layoutOf(view) ? shown.current : null);
  const open = useRef<(place: TextPlace) => void>(() => {});
  const begin = (at: TextPlace, controls: ShownControls | null) => {
    const box = controls && !shutIn(controls, at.handle) ? textBox(controls, at, name) : null;
    if (box) setDraft({ ...at, before: box.value, text: box.value, done: null, held: null });
    return box !== null;
  };
  /** Whether nobody has gone elsewhere since the field had the focus. */
  const stayed = () => [field.current, document.body, null].includes(document.activeElement as HTMLInputElement | null);
  const close = () => {
    if (after.current === null && stayed()) controller.ref.focus();
    setDraft(null);
  };
  useLayoutEffect(() => {
    if (current) shown.current = current;
    open.current = at => {
      if (!draft) {
        after.current = null;
        flushSync(() => { if (!begin(at, placed) && !current) after.current = at; });
        if (!after.current) return;
        // The pages are laid out anew: until the text has its place, no key goes to the page.
        (document.activeElement as HTMLElement | null)?.blur();
        setTimeout(() => {
          if (after.current !== at) return;
          after.current = null;
          if (stayed()) controller.ref.focus();
        }, TEXT_WAIT_MS);
        return;
      }
      // The open text has the focus until it is written, so that no key goes to the page.
      after.current = draft.done && at.handle !== draft.handle ? at : null;
      field.current?.focus();
    };
    writeOpen.current = async () => {
      if (!draft || draft.held) return;
      // The app that saves may have taken the focus off the field.
      if (draft.done !== 'left' && document.hasFocus() && stayed()) field.current?.focus();
      if (draft.text === draft.before) return;
      const written = await new Promise<boolean>(resolve => {
        settled.current.push(resolve);
        setDraft(open => open && !open.held ? { ...open, done: open.done ?? 'saved' } : open);
      });
      if (!written) throw new Error('The text of the open field is not written');
    };
  });
  useEffect(() => {
    if (draft?.held) after.current = null;
    const home = draft?.text === draft?.before;
    if (!draft || draft.held || (home && !draft.done)) settle(!draft?.held);
    if (draft?.done && home) { if (draft.done === 'left') close(); else setDraft({ ...draft, done: null }); return; }
    if (!current) return;
    if (!draft) {
      const next = after.current;
      after.current = null;
      if (next && stayed() && !begin(next, current)) controller.ref.focus();
      return;
    }
    const { handle, before, text, done, held } = draft;
    if (busy === handle || current.query.version === passed.current) return;
    const value = textOf(current, handle);
    if (value !== undefined && (text === value || text === before)) {
      if (done === 'left') close(); else if (value !== before || held || done) setDraft({ ...draft, before: value, text: value, done: null, held: null });
    } else if (value === undefined && text === before) {
      setDraft(null);
    } else if (value !== before) {
      if (value !== undefined || done || held !== 'changed') setDraft({ ...draft, before: value ?? before, done: null, held: 'changed' });
    } else if (done && busy === null) {
      clearTimeout(late.current);
      setBusy(handle);
      const { version } = current.query;
      void applyWorkerProperty(controller, current.query, { kind: 'setContentControlValue', payload: { handle, expectVersion: version, value: text } }, onError, () => false)
        .then(written => {
          if (written) passed.current = version;
          setDraft(open => open && (written ? { ...open, before: text } : { ...open, done: null, held: 'refused' }));
        }).finally(() => { setBusy(null); });
    }
  });
  useEffect(() => {
    const release = controller.onManualSave(() => writeOpen.current());
    return () => { release(); after.current = null; settle(false); };
  }, [controller]);
  const waiting = draft !== null && draft.done !== null && busy !== draft.handle;
  useEffect(() => {
    if (!waiting) return;
    late.current = setTimeout(() => {
      setDraft(open => open?.done && open.text !== open.before ? { ...open, done: null, held: 'refused' } : open);
    }, TEXT_WAIT_MS);
    return () => { clearTimeout(late.current); };
  }, [waiting]);
  useEffect(() => {
    const pages = layer.current?.parentElement;
    if (!pages) return;
    // Found as the pointer goes down: what the press writes may take the buttons away for a moment.
    let pressed: { x: number; y: number; on: TextPlace } | null = null;
    const press = (event: Event) => {
      const { clientX: x, clientY: y, button, shiftKey } = event as MouseEvent;
      const texts = button === 0 && !shiftKey ? [...pages.querySelectorAll<HTMLButtonElement>('button[data-worker-control-open]:not(:disabled):not([data-between-words])')] : [];
      const on = texts.find(text => {
        const { left, right, top, bottom } = text.getBoundingClientRect();
        return x >= left && x <= right && y >= top && y <= bottom;
      });
      pressed = on ? { x, y, on: { handle: on.dataset.workerControl!, pageId: on.dataset.workerControlOpen! } } : null;
    };
    const click = (event: Event) => {
      const { clientX, clientY, target } = event as MouseEvent;
      const from = pressed;
      pressed = null;
      if (!from || (target as Element).closest('[data-worker-control-text]')) return;
      if (Math.hypot(clientX - from.x, clientY - from.y) <= CLICK_DISTANCE) open.current(from.on);
    };
    pages.addEventListener('pointerdown', press, true);
    pages.addEventListener('click', click);
    return () => { pages.removeEventListener('pointerdown', press, true); pages.removeEventListener('click', click); };
  }, []);
  const controls = current ?? shown.current;
  const box = draft && ((controls && textBox(controls, draft, name)) ?? place.current);
  place.current = box;
  const text = <><span ref={layer} hidden />{draft && box && <TextField key={draft.handle} box={box} draft={draft} field={field} onClose={close}
    onChange={change => { setDraft(open => open && { ...open, ...change }); }} />}</>;
  const change = async (query: ShownControls['query'], handle: string, value: YrsContentControlValue | 'add' | 'remove') => {
    if (busy) return;
    setBusy(handle);
    try {
      const payload = { handle, expectVersion: query.version };
      await applyWorkerProperty(controller, query, value === 'add' ? { kind: 'addRepeatingItem', payload } :
        value === 'remove' ? { kind: 'removeRepeatingItem', payload } : { kind: 'setContentControlValue', payload: { ...payload, value } }, onError);
    } finally { setBusy(null); }
  };
  const widgets = ({ query, geometry }: ShownControls) => query.value.controls.flatMap(target => {
    const widget = target.widget;
    if (!widget || (!current && widget.kind !== 'text')) return [];
    const label = target.control.alias ?? target.control.tag ?? name;
    const locked = target.control.effectiveLock;
    const disabled = busy !== null || closed(target);
    return target.rects.flatMap((rect, index) => {
      const page = geometry.pages.find(page => page.page.pageId === rect.pageId);
      if (!page) return [];
      const repeating = widget.kind === 'repeatingItem';
      const empty = widget.value === '' && !target.control.showingPlaceholder;
      return [<div key={`${target.handle}:${index}`} data-worker-control={target.handle} data-docx-escape-layer
        style={{ position: 'absolute', left: page.bounds.x + rect.x - (repeating ? 48 : 0), top: page.bounds.y + rect.y,
          width: repeating ? 44 : rect.width, minHeight: repeating ? 22 : rect.height, display: repeating ? 'flex' : undefined,
          zIndex: 12, pointerEvents: 'none' }}>
        {widget.kind === 'text' ? <button type="button" data-worker-control={target.handle} data-worker-control-open={rect.pageId} data-between-words={empty && rect.width <= 4 ? '' : undefined} aria-label={label} aria-hidden={index > 0} tabIndex={index > 0 ? -1 : 0}
          disabled={shutIn({ query, geometry }, target.handle)} style={{ width: rect.width, height: rect.height, opacity: empty ? 1 : 0, padding: 0, border: '1px dashed #94a3b8', borderRadius: 2, background: 'none', pointerEvents: 'none' }}
          onClick={event => { event.stopPropagation(); open.current({ handle: target.handle, pageId: rect.pageId }); }} /> :
          widget.kind === 'checkbox' ? <input type="checkbox" aria-label={label} checked={widget.checked === true} disabled={disabled}
          style={{ width: rect.width, height: rect.height, margin: 0, pointerEvents: 'auto' }} onChange={event => { void change(query, target.handle, { kind: 'checkbox', checked: event.target.checked }); }} /> :
          widget.kind === 'dropdown' ? <select aria-label={label} value={widget.value ?? ''} disabled={disabled}
            style={{ minWidth: rect.width, height: Math.max(20, rect.height), pointerEvents: 'auto' }} onChange={event => { void change(query, target.handle, { kind: 'dropdown', value: event.target.value }); }}>
            {!widget.items?.some(item => item.value === widget.value) && <option value={widget.value ?? ''}>{widget.value}</option>}
            {widget.items?.map(item => <option key={item.value} value={item.value}>{item.displayText}</option>)}
          </select> : widget.kind === 'date' ? <input type="date" aria-label={label} value={widget.value ?? ''} disabled={disabled}
            style={{ minWidth: rect.width, height: Math.max(20, rect.height), pointerEvents: 'auto' }} onChange={event => { if (event.target.value) void change(query, target.handle, { kind: 'date', date: event.target.value }); }} /> :
            <><button type="button" aria-label={env.translate('a11y.addRepeatingItem')} style={{ width: 22, height: 22, pointerEvents: 'auto' }} disabled={disabled || locked.control} onClick={() => { void change(query, target.handle, 'add'); }}>+</button>
              <button type="button" aria-label={env.translate('a11y.removeRepeatingItem')} style={{ width: 22, height: 22, pointerEvents: 'auto' }} disabled={disabled || locked.control} onClick={() => { void change(query, target.handle, 'remove'); }}>−</button></>}
      </div>];
    });
  });
  return <>{text}{placed && widgets(placed)}</>;
}
