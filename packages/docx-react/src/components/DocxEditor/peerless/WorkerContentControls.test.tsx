import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { WorkerContentControls } from './WorkerContentControls';
import type { WorkerShellController } from './workerProperties';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, createEvent, fireEvent, render, waitFor, within } = await import('@testing-library/react');
afterEach(cleanup);
/** The place of each text, as its holder on the page has it. */
const measured = HTMLButtonElement.prototype.getBoundingClientRect;
HTMLButtonElement.prototype.getBoundingClientRect = function (this: HTMLButtonElement) {
  const style = this.hasAttribute('data-worker-control-open') ? this.parentElement!.style : null;
  return style ? new DOMRect(...([style.left, style.top, style.width, this.style.height].map(Number.parseFloat) as [number, number, number, number])) : measured.call(this);
};
afterAll(() => { HTMLButtonElement.prototype.getBoundingClientRect = measured; });
afterAll(async () => { await new Promise(resolve => setTimeout(resolve, 10)); if (ownsDom) GlobalRegistrator.unregister(); });

function fixture(layoutRevision = 3, readOnly = false) {
  const listeners = new Set<() => void>();
  let state = { status: 'ready', view: { identity: { session: 's', incarnation: 1, epoch: 1 }, version: 1, throughSeq: 1,
    geometry: { frameEpoch: 2, layoutRevision: 3, layoutEpoch: 1, coversThroughSeq: 1, pages: [{ page: { pageId: '1', pageIndex: 0 }, bounds: { x: 0, y: 0, width: 600, height: 800 } }] } } };
  const query = { version: 'native', value: { version: 'native', frameEpoch: 1, layoutRevision, controls: [0, 1].map(index => ({
    handle: `physical-${index}`, control: { alias: 'Flag', dataBound: false, effectiveLock: { content: false, control: false, known: true } },
    widget: { kind: 'checkbox', checked: false }, rects: [{ pageId: '1', pageIndex: 0, x: index * 100, y: 40, width: 12, height: 12 }],
  })) } };
  const pending: ((value: typeof query) => void)[] = [];
  let held = false;
  const applyQuery = mock(async () => ({ ok: true, status: 'executed' }));
  const controller = { subscribe: (listener: () => void) => { listeners.add(listener); return () => { listeners.delete(listener); }; },
    getSnapshot: () => state, query: () => held ? new Promise(resolve => pending.push(resolve)) : Promise.resolve(query), applyQuery,
    environment: () => ({ readOnly, mode: 'editing', translate: () => 'Content control' }), onManualSave: () => () => {}, ref: { focus() {} } } as unknown as WorkerShellController;
  const relayout = async () => {
    held = true;
    const { geometry } = state.view;
    await act(async () => {
      state = { ...state, view: { ...state.view, geometry: { ...geometry, frameEpoch: geometry.frameEpoch + 1, layoutEpoch: geometry.layoutEpoch + 1 } } };
      for (const listener of listeners) listener();
    });
  };
  const release = async () => {
    held = false;
    await act(async () => { for (const resolve of pending.splice(0)) resolve(query); });
  };
  return { controller, applyQuery, relayout, release, pending: () => pending.length };
}

test('widget writes carry the clicked physical handle and captured native token', async () => {
  const { controller, applyQuery } = fixture();
  const ui = render(<WorkerContentControls controller={controller} />);
  await waitFor(() => expect(ui.getAllByRole('checkbox')).toHaveLength(2));
  fireEvent.click(ui.getAllByRole('checkbox')[1]);
  await waitFor(() => expect(applyQuery).toHaveBeenCalledTimes(1));
  expect((applyQuery.mock.calls[0] as unknown[])[1]).toEqual({ kind: 'setContentControlValue', payload: {
    handle: 'physical-1', value: { kind: 'checkbox', checked: true }, expectVersion: 'native',
  } });
});

test('stale layout projections expose no widget targets', async () => {
  const stale = fixture(2);
  const staleUi = render(<WorkerContentControls controller={stale.controller} />);
  await new Promise(resolve => setTimeout(resolve, 10));
  expect(staleUi.queryAllByRole('checkbox')).toHaveLength(0);
  staleUi.unmount();

  const { controller, relayout, release, pending } = fixture();
  const ui = render(<WorkerContentControls controller={controller} />);
  await waitFor(() => expect(ui.getAllByRole('checkbox')).toHaveLength(2));
  await relayout();
  await waitFor(() => expect(pending()).toBe(1));
  expect(ui.queryAllByRole('checkbox')).toHaveLength(0);
  await release();
  await waitFor(() => expect(ui.getAllByRole('checkbox')).toHaveLength(2));
});

test('read-only widgets remain discoverable and cannot submit edits', async () => {
  const { controller, applyQuery } = fixture(3, true);
  const ui = render(<WorkerContentControls controller={controller} />);
  await waitFor(() => expect(ui.getAllByRole('checkbox')).toHaveLength(2));
  expect(ui.getAllByRole('checkbox').every(input => (input as HTMLInputElement).disabled)).toBe(true);
  fireEvent.click(ui.getAllByRole('checkbox')[1]);
  expect(applyQuery).not.toHaveBeenCalled();
});

interface TextState { title: string; other?: string; x?: number; otherX?: number; hidden?: boolean; gone?: boolean; nested?: boolean }
function textFixture(multiLine = false, lock = false, dataBound = false, first: TextState = { title: 'title' }) {
  const listeners = new Set<() => void>();
  let version = 1;
  let shown = first;
  const text = (handle: string, alias: string, value: string, x: number) => ({ handle,
    control: { alias, controlId: handle, parentControlId: shown.nested ? 'outer' : null, dataBound, multiLine, effectiveLock: { content: lock, control: false, known: true } },
    widget: { kind: 'text', value }, rects: shown.hidden ? [] : [{ pageId: '1', pageIndex: 0, x, y: 40, width: 50, height: 16 }] });
  const stateOf = () => ({ status: 'ready', view: { identity: { session: 's', incarnation: 1, epoch: 1 }, version, throughSeq: version,
    geometry: { frameEpoch: version, layoutRevision: 3, layoutEpoch: version, coversThroughSeq: version, pages: [{ page: { pageId: '1', pageIndex: 0 }, bounds: { x: 0, y: 0, width: 600, height: 800 } }] } } });
  let state = stateOf();
  const show = async (next: TextState) => {
    await act(async () => { version++; shown = next; state = stateOf(); for (const listener of listeners) listener(); });
  };
  const applyQuery = mock(async (_query: unknown, intent: { payload: { handle: string; value: string } }) => {
    await show(intent.payload.handle === 'title' ? { ...shown, title: intent.payload.value } : { ...shown, other: intent.payload.value });
    return { ok: true, status: 'executed' } as { ok: boolean; status?: string; failure?: { message: string } };
  });
  const query = async () => ({ version: `v${version}`, value: { version: `v${version}`, frameEpoch: 1, layoutRevision: 3, controls: [
    ...(shown.gone ? [] : [text('title', 'Title', shown.title, shown.x ?? 10)]), ...(shown.other === undefined ? [] : [text('other', 'Other', shown.other, shown.otherX ?? 200)])] } });
  const focusPage = mock(() => {});
  let writeOpen = async () => {};
  let mode = 'editing';
  const controller = { subscribe: (listener: () => void) => { listeners.add(listener); return () => { listeners.delete(listener); }; }, getSnapshot: () => state, query, applyQuery,
    environment: () => ({ readOnly: false, mode, translate: () => 'Content control' }), onManualSave: (write: () => Promise<void>) => { writeOpen = write; return () => {}; },
    ref: { focus: focusPage } } as unknown as WorkerShellController;
  return { controller, applyQuery, show, focusPage, writeOpen: () => writeOpen(), setMode: (next: string) => { mode = next; } };
}
const openTitle = async (ui: ReturnType<typeof render>) => {
  await waitFor(() => expect(ui.getAllByRole('button', { name: 'Title' })).toHaveLength(1));
  fireEvent.click(ui.getByRole('button', { name: 'Title' }));
  await act(async () => {});
  return ui.queryByRole('textbox', { name: 'Title' }) as HTMLInputElement | null;
};
const written = ({ applyQuery }: Pick<ReturnType<typeof textFixture>, 'applyQuery'>) => applyQuery.mock.calls.map(([, intent]) => intent.payload.value);

test('the text of a control in a line is typed in a field and written once', async () => {
  for (const end of ['Enter', 'Tab', 'blur']) {
    const { controller, applyQuery } = textFixture();
    const ui = render(<WorkerContentControls controller={controller} />);
    const field = (await openTitle(ui))!;
    expect(field.value).toBe('title');
    fireEvent.change(field, { target: { value: 'new title' } });
    if (end === 'blur') fireEvent.blur(field, { relatedTarget: document.body });
    else fireEvent.keyDown(field, { key: end });
    await waitFor(() => expect(ui.queryByRole('textbox')).toBeNull());
    expect(written({ applyQuery })).toEqual(['new title']);
    ui.unmount();
  }
});

test('Escape and an unchanged text write nothing', async () => {
  for (const key of ['Escape', 'Enter']) {
    const { controller, applyQuery } = textFixture();
    const ui = render(<WorkerContentControls controller={controller} />);
    const field = (await openTitle(ui))!;
    if (key === 'Escape') fireEvent.change(field, { target: { value: 'other' } });
    fireEvent.keyDown(field, { key });
    await waitFor(() => expect(ui.queryByRole('textbox')).toBeNull());
    expect(applyQuery).not.toHaveBeenCalled();
    ui.unmount();
  }
});

test('Enter is a new line only where the control takes several, and a locked or a data-bound control opens no field', async () => {
  const several = textFixture(true);
  const ui = render(<WorkerContentControls controller={several.controller} />);
  const field = (await openTitle(ui))!;
  expect(field.tagName).toBe('TEXTAREA');
  fireEvent.change(field, { target: { value: 'one\ntwo' } });
  fireEvent.keyDown(field, { key: 'Enter' });
  expect(several.applyQuery).not.toHaveBeenCalled();
  fireEvent.keyDown(field, { key: 'Enter', ctrlKey: true });
  await waitFor(() => expect(written(several)).toEqual(['one\ntwo']));
  ui.unmount();
  for (const closed of [textFixture(false, true), textFixture(false, false, true)]) {
    const ui = render(<WorkerContentControls controller={closed.controller} />);
    expect(await openTitle(ui)).toBeNull();
    ui.unmount();
  }
});

test('a field stays open with its text when a write is refused', async () => {
  const { controller, applyQuery } = textFixture();
  applyQuery.mockImplementation(async () => ({ ok: false, failure: { message: 'stale' } }));
  const ui = render(<WorkerContentControls controller={controller} />);
  fireEvent.change((await openTitle(ui))!, { target: { value: 'kept' } });
  fireEvent.keyDown(ui.getByRole('textbox'), { key: 'Enter' });
  await waitFor(() => expect(applyQuery).toHaveBeenCalledTimes(1));
  await waitFor(() => expect((ui.getByRole('textbox') as HTMLInputElement).readOnly).toBe(false));
  expect((ui.getByRole('textbox') as HTMLInputElement).value).toBe('kept');
});

test('a field keeps its text and goes along when the pages are laid out again', async () => {
  const { controller, show } = textFixture();
  const ui = render(<WorkerContentControls controller={controller} />);
  const field = (await openTitle(ui))!;
  fireEvent.change(field, { target: { value: 'kept' } });
  expect(field.style.left).toBe('10px');
  await show({ title: 'title', x: 90 });
  await waitFor(() => expect(field.style.left).toBe('90px'));
  expect(ui.getByRole('textbox')).toBe(field);
  expect(field.value).toBe('kept');
});

test('a text that somebody else changes is marked at once, a refused one too, and only Enter writes it', async () => {
  for (const refused of [false, true]) {
    const fixture = textFixture();
    if (refused) fixture.applyQuery.mockImplementationOnce(async () => ({ ok: false, failure: { message: 'stale' } }));
    const ui = render(<WorkerContentControls controller={fixture.controller} />);
    fireEvent.change((await openTitle(ui))!, { target: { value: 'Mine' } });
    if (refused) {
      fireEvent.keyDown(fieldOf(ui, 'Title'), { key: 'Enter' });
      await waitFor(() => expect(fieldOf(ui, 'Title').getAttribute('aria-invalid')).toBe('true'));
      expect(fieldOf(ui, 'Title').title).toBe('');
    }
    await fixture.show({ title: 'Ada' });
    await waitFor(() => expect(fieldOf(ui, 'Title').title).toBe('Ada'));
    expect([fieldOf(ui, 'Title').value, fieldOf(ui, 'Title').getAttribute('aria-invalid')]).toEqual(['Mine', 'true']);
    fireEvent.blur(fieldOf(ui, 'Title'));
    fireEvent.keyDown(fieldOf(ui, 'Title'), { key: 'Tab' });
    await act(async () => {});
    expect(written(fixture)).toEqual(refused ? ['Mine'] : []);
    fireEvent.keyDown(fieldOf(ui, 'Title'), { key: 'Enter' });
    await waitFor(() => expect(ui.queryByRole('textbox')).toBeNull());
    expect(written(fixture)).toEqual(refused ? ['Mine', 'Mine'] : ['Mine']);
    ui.unmount();
  }
});

test('a text on a page that is not built is compared too, and one that is gone is not written', async () => {
  for (const meanwhile of [{ title: 'Ada', hidden: true }, { title: 'title', gone: true }]) {
    const fixture = textFixture();
    const ui = render(<WorkerContentControls controller={fixture.controller} />);
    fireEvent.change((await openTitle(ui))!, { target: { value: 'Mine' } });
    await fixture.show(meanwhile);
    await waitFor(() => expect(fieldOf(ui, 'Title').getAttribute('aria-invalid')).toBe('true'));
    if ('gone' in meanwhile) fireEvent.keyDown(fieldOf(ui, 'Title'), { key: 'Enter' });
    await act(async () => {});
    expect([written(fixture), fieldOf(ui, 'Title').value, fieldOf(ui, 'Title').getAttribute('aria-invalid')]).toEqual([[], 'Mine', 'true']);
    ui.unmount();
  }
});

test('the Enter that ends a composition writes nothing', async () => {
  const fixture = textFixture();
  const ui = render(<WorkerContentControls controller={fixture.controller} />);
  const field = (await openTitle(ui))!;
  fireEvent.change(field, { target: { value: '題名' } });
  fireEvent.keyDown(field, { key: 'Enter', keyCode: 229 });
  await act(async () => {});
  expect([written(fixture), fieldOf(ui, 'Title').value]).toEqual([[], '題名']);
  fireEvent.keyDown(field, { key: 'Enter', keyCode: 13 });
  await waitFor(() => expect(written(fixture)).toEqual(['題名']));
});

test('a text control in another control opens no field', async () => {
  const ui = render(<WorkerContentControls controller={textFixture(false, false, false, { title: 'title', nested: true }).controller} />);
  expect(await openTitle(ui)).toBeNull();
});

test('a field nobody typed in follows the text of somebody else', async () => {
  const fixture = textFixture();
  const ui = render(<WorkerContentControls controller={fixture.controller} />);
  const field = (await openTitle(ui))!;
  await fixture.show({ title: 'Ada' });
  await waitFor(() => expect(field.value).toBe('Ada'));
  fireEvent.keyDown(field, { key: 'Enter' });
  await waitFor(() => expect(ui.queryByRole('textbox')).toBeNull());
  expect(written(fixture)).toEqual([]);
});

/** A press and a click at `x` of the line, as the page gets them. */
function clickAt(ui: ReturnType<typeof render>, x: number, leaving?: HTMLElement) {
  const at = { clientX: x, clientY: 45, button: 0 };
  fireEvent.pointerDown(ui.container, at);
  if (leaving) fireEvent.blur(leaving);
  fireEvent.click(ui.container, at);
}
/** A click on the text of the control `name`. */
const clickOn = (ui: ReturnType<typeof render>, name: string, leaving?: HTMLElement) =>
  clickAt(ui, Number.parseFloat(ui.getByRole('button', { name }).parentElement!.style.left) + 5, leaving);
const fieldOf = (ui: ReturnType<typeof render>, name: string) => ui.getByRole('textbox', { name }) as HTMLInputElement;

test('a click opens the field before the next key', async () => {
  const fixture = textFixture();
  const ui = render(<WorkerContentControls controller={fixture.controller} />);
  await waitFor(() => expect(ui.getAllByRole('button', { name: 'Title' })).toHaveLength(1));
  clickOn(ui, 'Title');
  expect(document.activeElement).toBe(fieldOf(ui, 'Title'));
});

/** Holds back what the worker says of the controls until the returned function is called. */
function holdPlaces(fixture: ReturnType<typeof textFixture>) {
  const read = fixture.controller.query;
  let answer = () => {};
  const held = new Promise<void>(resolve => { answer = resolve; });
  Object.assign(fixture.controller, { query: async (...request: Parameters<typeof read>) => { await held; return read(...request); } });
  return () => answer();
}

test('a click on pages whose texts are not read yet opens nothing, then or later', async () => {
  const fixture = textFixture(false, false, false, { title: 'title', other: 'other' });
  const ui = render(<><input aria-label="page" /><WorkerContentControls controller={fixture.controller} /></>);
  await waitFor(() => expect(ui.getAllByRole('button', { name: 'Title' })).toHaveLength(1));
  const answer = holdPlaces(fixture);
  await fixture.show({ title: 'Ada', x: 200, other: 'other', otherX: 400 });
  clickAt(ui, 205);
  ui.getByRole('textbox', { name: 'page' }).focus();
  answer();
  await waitFor(() => expect(ui.getAllByRole('button', { name: 'Title' })).toHaveLength(1));
  await act(async () => {});
  expect(ui.getAllByRole('textbox')).toEqual([ui.getByRole('textbox', { name: 'page' })]);
  expect(document.activeElement).toBe(ui.getByRole('textbox', { name: 'page' }));
  clickAt(ui, 205);
  expect(fieldOf(ui, 'Title').value).toBe('Ada');
});

test('an emptied text with no room beside it leaves the click to the words, and opens as a button', async () => {
  const fixture = textFixture(false, false, false, { title: '' });
  const read = fixture.controller.query;
  Object.assign(fixture.controller, { query: async (...request: Parameters<typeof read>) => {
    const result = await read(...request);
    for (const target of (result.value as { controls: { rects: { width: number }[] }[] }).controls) target.rects[0].width = 4;
    return result;
  } });
  const ui = render(<WorkerContentControls controller={fixture.controller} />);
  await waitFor(() => expect(ui.getAllByRole('button', { name: 'Title' })).toHaveLength(1));
  clickAt(ui, 12);
  expect(ui.queryByRole('textbox')).toBeNull();
  expect((await openTitle(ui))!.value).toBe('');
});

/** Two titles, the first typed in, and its write held back until `release` is called. */
async function twoTitles(answer?: { ok: boolean; failure?: { message: string } }) {
  const fixture = textFixture(false, false, false, { title: 'title', other: 'other' });
  const write = fixture.applyQuery.getMockImplementation()!;
  let release = () => {};
  const held = new Promise<void>(resolve => { release = resolve; });
  fixture.applyQuery.mockImplementationOnce(async (query, intent) => { await held; return answer ?? write(query, intent); });
  const ui = render(<><input aria-label="page" /><WorkerContentControls controller={fixture.controller} /></>);
  const first = (await openTitle(ui))!;
  fireEvent.change(first, { target: { value: 'new title' } });
  return { fixture, ui, first, release, page: ui.getByRole('textbox', { name: 'page' }), fields: () => ui.queryAllByRole('textbox').filter(box => box.hasAttribute('data-worker-control-text')) };
}

test('a click on another text writes the open one and opens the other', async () => {
  for (const late of [false, true]) {
    const { fixture, ui, first, release } = await twoTitles();
    if (!late) release();
    clickOn(ui, 'Other', first);
    if (late) {
      // Until it is written the open text has the focus: no key goes to the page, and none to it.
      expect([document.activeElement === first, first.readOnly]).toEqual([true, true]);
      fireEvent.keyDown(first, { key: 'Escape' });
      expect(fieldOf(ui, 'Title')).toBe(first);
      release();
    }
    await waitFor(() => expect(fieldOf(ui, 'Other').value).toBe('other'));
    expect(document.activeElement).toBe(fieldOf(ui, 'Other'));
    expect([written(fixture), ui.queryByRole('textbox', { name: 'Title' })]).toEqual([['new title'], null]);
    fireEvent.change(fieldOf(ui, 'Other'), { target: { value: 'mine' } });
    fireEvent.keyDown(fieldOf(ui, 'Other'), { key: 'Enter' });
    await waitFor(() => expect(written(fixture)).toEqual(['new title', 'mine']));
    ui.unmount();
  }
});

test('a refused text stays the one that is open, and a click on another leads back to it', async () => {
  const { ui, first, release, page, fields } = await twoTitles({ ok: false, failure: { message: 'stale' } });
  clickOn(ui, 'Other', first);
  release();
  await waitFor(() => expect(first.getAttribute('aria-invalid')).toBe('true'));
  expect([document.activeElement === first, fields(), first.value]).toEqual([true, [first], 'new title']);
  page.focus();
  await act(async () => {});
  expect([document.activeElement === page, fields()]).toEqual([true, [first]]);
  clickOn(ui, 'Other');
  expect([document.activeElement === first, fields()]).toEqual([true, [first]]);
  fireEvent.keyDown(first, { key: 'Escape' });
  await waitFor(() => expect(fields()).toEqual([]));
});

test('the other text does not open where somebody has gone elsewhere, nor where it is gone', async () => {
  for (const gone of [false, true]) {
    const { fixture, ui, first, release, page, fields } = await twoTitles(gone ? { ok: true } : undefined);
    clickOn(ui, 'Other', first);
    if (!gone) page.focus();
    release();
    if (gone) await fixture.show({ title: 'new title' });
    await waitFor(() => expect(fields()).toEqual([]));
    await act(async () => {});
    await waitFor(() => expect([fields(), document.activeElement === page, fixture.focusPage.mock.calls.length > 0]).toEqual([[], !gone, gone]));
    ui.unmount();
  }
});

test('a save by hand writes the open text first and leaves its field open, and waits for no marked and no unchanged one', async () => {
  const { fixture, ui, first, release } = await twoTitles();
  let done = false;
  const saving = fixture.writeOpen().then(() => { done = true; });
  await act(async () => {});
  expect(done).toBe(false);
  release();
  await waitFor(() => expect(done).toBe(true));
  await saving;
  await act(() => fixture.writeOpen());
  expect([written(fixture), ui.queryAllByRole('textbox', { name: 'Title' }), first.value]).toEqual([['new title'], [first], 'new title']);
  fireEvent.change(first, { target: { value: 'Mine' } });
  await fixture.show({ title: 'Ada', other: 'other' });
  await waitFor(() => expect(first.getAttribute('aria-invalid')).toBe('true'));
  await act(() => fixture.writeOpen());
  expect([written(fixture), first.value]).toEqual([['new title'], 'Mine']);
});

test('the keys of the editor reach it from the field, and a letter typed with AltGr does not', async () => {
  const { first } = await twoTitles();
  const keys: string[] = [];
  const hear = (event: KeyboardEvent) => { keys.push(event.key); };
  document.addEventListener('keydown', hear);
  for (const key of [{ key: 'a' }, { key: 'Delete' }, { key: 's', ctrlKey: true }, { key: 's', metaKey: true }]) fireEvent.keyDown(first, key);
  const letter = createEvent.keyDown(first, { key: '\u015b', code: 'KeyS', ctrlKey: true, altKey: true });
  Object.defineProperty(letter, 'getModifierState', { value: (name: string) => name === 'AltGraph' });
  fireEvent(first, letter);
  document.removeEventListener('keydown', hear);
  expect(keys).toEqual(['s', 's']);
});

test('the field stays open over a save with the keys, also where the app takes its focus off, and is read only until its text is written', async () => {
  for (const app of [false, true]) {
    const { fixture, ui, first, release } = await twoTitles();
    first.setSelectionRange(3, 3);
    let saves = 0;
    const save = async () => {
      fireEvent.pointerDown(first);
      fireEvent.keyDown(first, { key: app ? 'Control' : 's', ctrlKey: true });
      if (app) act(() => { first.blur(); });
      void fixture.writeOpen().then(() => { saves++; });
      await act(async () => {});
    };
    await save();
    // The second one waits for the same write.
    await save();
    await waitFor(() => expect([document.activeElement === first, first.readOnly, written(fixture), saves]).toEqual([true, true, ['new title'], 0]));
    release();
    await waitFor(() => expect([saves, first.readOnly]).toEqual([2, false]));
    expect([document.activeElement === first, first.value, first.selectionStart, first.getAttribute('aria-invalid'), written(fixture).length]).toEqual([true, 'new title', 3, 'false', 1]);
    fireEvent.change(first, { target: { value: 'the last' } });
    fireEvent.keyDown(first, { key: 'Enter' });
    await waitFor(() => expect(ui.queryByRole('textbox', { name: 'Title' })).toBeNull());
    expect([written(fixture), fixture.focusPage.mock.calls.length]).toEqual([['new title', 'the last'], 1]);
    ui.unmount();
  }
});

test('a press or a focus elsewhere leaves the field, and an app that only takes the focus has its text written', async () => {
  for (const way of ['press', 'app, then focus', 'app, then press'] as const) {
    const { fixture, ui, first, release, page } = await twoTitles();
    fireEvent.keyDown(first, { key: 'c', ctrlKey: true });
    if (way === 'press') fireEvent.pointerDown(document.body);
    act(() => { first.blur(); });
    release();
    if (way !== 'press') {
      await waitFor(() => expect([written(fixture), first.readOnly]).toEqual([['new title'], false]));
      expect([first.isConnected, document.activeElement]).toEqual([true, document.body]);
      if (way === 'app, then focus') act(() => { page.focus(); });
      else fireEvent.pointerDown(document.body);
    }
    await waitFor(() => expect(ui.queryByRole('textbox', { name: 'Title' })).toBeNull());
    expect([written(fixture), document.activeElement === page]).toEqual([['new title'], way === 'app, then focus']);
    ui.unmount();
  }
});

test('a press inside the open text leaves it open in a shadow root too', async () => {
  const host = document.body.appendChild(document.createElement('div'));
  const container = host.attachShadow({ mode: 'open' }).appendChild(document.createElement('div'));
  const fixture = textFixture();
  const ui = render(<WorkerContentControls controller={fixture.controller} />, { container });
  try {
    const inside = within(container);
    await waitFor(() => expect(inside.getAllByRole('button', { name: 'Title' })).toHaveLength(1));
    fireEvent.click(inside.getByRole('button', { name: 'Title' }));
    const field = inside.getByRole('textbox', { name: 'Title' }) as HTMLInputElement;
    fireEvent.change(field, { target: { value: 'new title' } });
    const press = createEvent.pointerDown(field, { composed: true });
    // A listener of the document is told of the host alone.
    Object.defineProperty(press, 'target', { get() { return this.currentTarget === document ? host : field; } });
    fireEvent(field, press);
    await act(async () => {});
    expect([document.activeElement === host, inside.queryByRole('textbox', { name: 'Title' }) === field, field.readOnly, written(fixture)]).toEqual([true, true, false, []]);
  } finally {
    ui.unmount();
    host.remove();
  }
});

test('a save does not bring somebody back into a marked text they have left', async () => {
  const { fixture, ui, first, release } = await twoTitles({ ok: false, failure: { message: 'stale' } });
  fireEvent.keyDown(first, { key: 'Enter' });
  release();
  await waitFor(() => expect(first.getAttribute('aria-invalid')).toBe('true'));
  fireEvent.pointerDown(document.body);
  act(() => { first.blur(); });
  await act(() => fixture.writeOpen());
  expect([document.activeElement, first.isConnected, first.value]).toEqual([document.body, true, 'new title']);
  ui.unmount();
});

/** Lets a wait for the controls of a layout end as soon as the returned function is called. */
function endWaits() {
  const later = globalThis.setTimeout;
  const stop = globalThis.clearTimeout;
  const waits = new Map<object, () => void>();
  globalThis.setTimeout = ((act: () => void, time?: number, ...rest: unknown[]) => {
    if (time !== 5_000) return later(act, time, ...rest);
    const wait = {};
    waits.set(wait, act);
    return wait;
  }) as typeof setTimeout;
  globalThis.clearTimeout = ((wait: object) => { if (!waits.delete(wait)) stop(wait as never); }) as typeof clearTimeout;
  const now = () => { for (const [wait, act] of waits) { waits.delete(wait); act(); } };
  return { now, end: () => act(async () => { now(); }), restore: () => { globalThis.setTimeout = later; globalThis.clearTimeout = stop; } };
}

test('a save ends as refused where the open text is not written, and the field stays writable', async () => {
  for (const why of ['refused', 'changed', 'no controls'] as const) {
    const waits = endWaits();
    try {
      const { fixture, ui, first, release } = await twoTitles(why === 'refused' ? { ok: false, failure: { message: 'stale' } } : undefined);
      if (why === 'no controls') Object.assign(fixture.controller, { query: async () => { throw new Error('No controls'); } });
      const answer = why === 'changed' ? holdPlaces(fixture) : () => {};
      if (why !== 'refused') await fixture.show({ title: 'title', other: 'other', x: 30 });
      const end = fixture.writeOpen().then(() => 'saved', () => 'not saved');
      await act(async () => {});
      if (why === 'changed') await fixture.show({ title: 'Ada', other: 'other' });
      if (why === 'no controls') await waits.end();
      answer();
      release();
      await waitFor(() => expect(first.getAttribute('aria-invalid')).toBe('true'));
      expect(await end).toBe('not saved');
      expect([first.readOnly, first.value]).toEqual([false, 'new title']);
      fireEvent.keyDown(first, { key: 'Escape' });
      await waitFor(() => expect(ui.queryByRole('textbox', { name: 'Title' })).toBeNull());
      ui.unmount();
    } finally { waits.restore(); }
  }
});

test('a wait that ends as the write begins leaves the write alone', async () => {
  const waits = endWaits();
  try {
    const { fixture, first, release } = await twoTitles();
    const answer = holdPlaces(fixture);
    await fixture.show({ title: 'title', other: 'other', x: 30 });
    const write = fixture.applyQuery.getMockImplementation()!;
    const held = new Promise<void>(resolve => { Object.assign(fixture, { let: resolve }); });
    fixture.applyQuery.mockReset();
    fixture.applyQuery.mockImplementation(async (query, intent) => { waits.now(); await held; return write(query, intent); });
    const end = fixture.writeOpen().then(() => 'saved', () => 'not saved');
    await act(async () => {});
    answer();
    await waitFor(() => expect(fixture.applyQuery).toHaveBeenCalledTimes(1));
    expect([first.readOnly, first.getAttribute('aria-invalid')]).toEqual([true, 'false']);
    (fixture as unknown as { let: () => void }).let();
    release();
    expect(await end).toBe('saved');
    await waitFor(() => expect([first.isConnected, first.readOnly, first.value, first.getAttribute('aria-invalid')]).toEqual([true, false, 'new title', 'false']));
  } finally { waits.restore(); }
});

test('a text pressed while the one before it is written opens when its place is known', async () => {
  for (const then of ['waits', 'goes elsewhere', 'no controls', 'views'] as const) {
    const waits = endWaits();
    try {
      const { fixture, ui, release, page, fields } = await twoTitles();
      const answer = holdPlaces(fixture);
      const at = { clientX: Number.parseFloat(ui.getByRole('button', { name: 'Other' }).parentElement!.style.left) + 5, clientY: 45, button: 0 };
      fireEvent.pointerDown(ui.container, at);
      act(() => { page.focus(); });
      release();
      await waitFor(() => expect([fields(), ui.queryAllByRole('button')]).toEqual([[], []]));
      page.focus();
      fireEvent.click(ui.container, at);
      expect(document.activeElement).toBe(document.body);
      if (then === 'goes elsewhere') page.focus();
      if (then === 'no controls') {
        await waits.end();
        await waitFor(() => expect(fixture.focusPage).toHaveBeenCalled());
      }
      if (then === 'views') fixture.setMode('viewing');
      answer();
      await waitFor(() => expect(ui.getAllByRole('button', { name: 'Other' })).toHaveLength(1));
      await act(async () => {});
      await waitFor(() => {
        expect(fields().map(field => field.getAttribute('aria-label'))).toEqual(then === 'waits' ? ['Other'] : []);
        if (then === 'views') expect(fixture.focusPage).toHaveBeenCalled();
        else if (then !== 'no controls') expect(document.activeElement).toBe(then === 'waits' ? fieldOf(ui, 'Other') : page);
      });
      ui.unmount();
    } finally { waits.restore(); }
  }
});

test('a press on words beside the second line of a text opens no field', async () => {
  const fixture = textFixture(true);
  const read = fixture.controller.query;
  const lines = [{ x: 10, y: 40, width: 300 }, { x: 10, y: 60, width: 50 }].map(rect => ({ ...rect, pageId: '1', pageIndex: 0, height: 16 }));
  Object.assign(fixture.controller, { query: async (...request: Parameters<typeof read>) => {
    const result = await read(...request);
    for (const target of (result.value as { controls: { rects: unknown }[] }).controls) target.rects = lines;
    return result;
  } });
  const ui = render(<WorkerContentControls controller={fixture.controller} />);
  await waitFor(() => expect(ui.container.querySelectorAll('button[data-worker-control-open]')).toHaveLength(2));
  for (const [x, fields] of [[200, 0], [30, 1]]) {
    fireEvent.pointerDown(ui.container, { clientX: x, clientY: 68, button: 0 });
    fireEvent.click(ui.container, { clientX: x, clientY: 68, button: 0 });
    expect(ui.queryAllByRole('textbox')).toHaveLength(fields);
  }
});

test('a drag over a text and a press beside it open no field', async () => {
  const { controller } = textFixture();
  const ui = render(<WorkerContentControls controller={controller} />);
  await waitFor(() => expect(ui.getAllByRole('button', { name: 'Title' })).toHaveLength(1));
  for (const [from, to] of [[15, 45], [80, 80]]) {
    fireEvent.pointerDown(ui.container, { clientX: from, clientY: 45, button: 0 });
    fireEvent.click(ui.container, { clientX: to, clientY: 45, button: 0 });
    await act(async () => {});
    expect(ui.queryByRole('textbox')).toBeNull();
  }
});
