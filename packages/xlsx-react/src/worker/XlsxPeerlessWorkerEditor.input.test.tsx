import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it, mock, spyOn } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import * as xlsx from '@betteroffice/xlsx';
import { formatConventions, useInputConventions } from '../formatLocale';
import { en, type LocaleStrings, type Translations } from '@betteroffice/xlsx-i18n';
import { systemAutosaveTimers } from '@betteroffice/shared/autosave/autosave';
import { initWasm } from '../../../xlsx/src/wasm/loader';
import { capturedWorkbookCommand, createTestWorkbookSession } from '../../../xlsx/src/session/testHelpers';
import { workbookSessionInternals } from '../../../xlsx/src/session/replay';
import type { WorkbookCommand } from '@betteroffice/xlsx/worker';
import { XlsxWorkerEditor } from './XlsxWorkerEditor';
import { editableWorkbookSessionBackend } from './useEditableSessionWorkbook';
import type { XlsxAsyncEditorApi } from './createAsyncEditorApi';
import { MOUNTED } from '../__fixtures__/mounted';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, renderHook, waitFor } = await import('@testing-library/react');
const restorers: (() => void)[] = [];
let frames: Map<number, FrameRequestCallback>;
let nextFrame = 0;
let sessionToDispose: xlsx.WorkbookSession | undefined;
let sized = true;

beforeAll(async () => {
  await initWasm(await readFile(new URL('../../../xlsx/src/wasm/generated/xlsx_wasm_bg.wasm', import.meta.url)));
});

beforeEach(() => {
  frames = new Map();
  const raf = globalThis.requestAnimationFrame;
  const cancel = globalThis.cancelAnimationFrame;
  const resize = globalThis.ResizeObserver;
  globalThis.requestAnimationFrame = (callback) => { const id = ++nextFrame; frames.set(id, callback); return id; };
  globalThis.cancelAnimationFrame = (id) => { frames.delete(id); };
  globalThis.ResizeObserver = class { observe() {} unobserve() {} disconnect() {} } as unknown as typeof ResizeObserver;
  restorers.push(() => {
    globalThis.requestAnimationFrame = raf;
    globalThis.cancelAnimationFrame = cancel;
    globalThis.ResizeObserver = resize;
  });
  sized = true;
  for (const [key, value] of [['clientWidth', 800], ['clientHeight', 600]] as const) {
    const original = Object.getOwnPropertyDescriptor(HTMLElement.prototype, key);
    Object.defineProperty(HTMLElement.prototype, key, { configurable: true, get: () => sized ? value : 0 });
    restorers.push(() => {
      if (original) Object.defineProperty(HTMLElement.prototype, key, original);
      else Reflect.deleteProperty(HTMLElement.prototype, key);
    });
  }
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
    save() {}, restore() {}, setTransform() {}, beginPath() {}, rect() {}, clip() {},
  } as unknown as CanvasRenderingContext2D);
  const paint = spyOn(xlsx, 'paintDisplayList').mockImplementation(() => {});
  const proposals = spyOn(xlsx, 'isProposalsAvailable').mockReturnValue(false);
  restorers.push(() => context.mockRestore(), () => paint.mockRestore(), () => proposals.mockRestore());
});

afterEach(async () => {
  await act(async () => { cleanup(); });
  await sessionToDispose?.dispose();
  sessionToDispose = undefined;
  for (const restore of restorers.reverse()) restore();
  restorers.length = 0;
});
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

async function workbook(protectedSheet: boolean, formatCells = false) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file('xl/styles.xml', '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>');
  zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"><v>2</v></c><c r="C1" t="inlineStr"><is><t>one</t></is></c></row></sheetData>${protectedSheet ? `<sheetProtection sheet="1"${formatCells ? ' formatCells="0"' : ''}/>` : ''}</worksheet>`);
  return zip.generateAsync({ type: 'uint8array' });
}

async function flushFrames() {
  await act(async () => {
    const callbacks = [...frames.values()];
    frames.clear();
    for (const callback of callbacks) callback(0);
  });
}

async function mount(protectedSheet: boolean, formatCells = false, i18n?: Translations, formatLocale?: string,
  container?: HTMLElement) {
  const bytes = await workbook(protectedSheet, formatCells);
  const edits: Extract<WorkbookCommand, { kind: 'editCell' }>[] = [];
  const session = await createTestWorkbookSession(bytes, transport => ({ ...transport,
    listen: listener => transport.listen(message => {
      const command = capturedWorkbookCommand(message);
      if (command?.kind === 'editCell') edits.push(command);
      listener(message);
    }),
  }), { includeEditState: true });
  sessionToDispose = session;
  const open = spyOn(editableWorkbookSessionBackend, 'open').mockResolvedValue(session);
  restorers.push(() => open.mockRestore());
  const ready = mock((_api: XlsxAsyncEditorApi) => {});
  const view = render(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} i18n={i18n} formatLocale={formatLocale} />,
    container && { container });
  await waitFor(async () => {
    await flushFrames();
    expect(ready).toHaveBeenCalledTimes(1);
  }, MOUNTED);
  return { view, session, api: ready.mock.calls[0][0], bytes, ready, edits };
}

async function enter(view: ReturnType<typeof render>, value: string) {
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
  const input = await waitFor(() => view.getByTestId('xlsx-cell-editor') as HTMLInputElement);
  await waitFor(() => expect(input.value).not.toBe(''));
  fireEvent.change(input, { target: { value } });
  fireEvent.keyDown(input, { key: 'Enter' });
}

for (const where of ['page', 'host', 'host beside a shadow root'] as const) {
  const taken = where !== 'page';
  it(`${taken ? `leaves the keyboard to a field of the ${where}` : 'gives the keyboard back to the sheet'} after a save out of an open cell`, async () => {
    const outer = document.body.appendChild(document.createElement('div'));
    const field = document.body.appendChild(document.createElement('input'));
    restorers.push(() => { outer.remove(); field.remove(); });
    const shadow = where.endsWith('shadow root') ? outer.attachShadow({ mode: 'open' }) : null;
    const { view, api } = await mount(false, false, undefined, undefined,
      shadow?.appendChild(document.createElement('div')));
    const sheet = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(sheet, { key: 'F2' });
    const input = await waitFor(() => view.getByTestId('xlsx-cell-editor') as HTMLInputElement);
    await waitFor(() => expect(input.value).not.toBe(''));
    fireEvent.change(input, { target: { value: 'typed' } });
    input.focus();
    await act(async () => {
      const saving = api.commands.execute('save', null);
      if (taken) field.focus();
      await saving;
    });
    await waitFor(() => expect(view.queryByTestId('xlsx-cell-editor')).toBeNull());
    if (taken) { expect(document.activeElement).toBe(field); return; }
    // The next key a person presses reaches the sheet.
    expect(sheet.contains(document.activeElement)).toBe(true);
    fireEvent.keyDown(document.activeElement!, { key: 'n' });
    await waitFor(() => expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('n'));
  });
}

for (const [call, typing] of [['save', 'before the old value has loaded'], ['save', 'in an open cell'], ['version', 'in an open cell']] as const) {
  it(`sends the text typed ${typing} once and saves it when the host calls ${call}() as the sheet takes the keyboard`, async () => {
    const { view, session, api, edits } = await mount(false);
    const sheet = view.getByTestId('xlsx-scroll');
    // after a tap the sheet itself has the keyboard, not the field in it
    fireEvent.pointerDown(sheet, { pointerType: 'touch' });
    let load = () => {};
    if (typing !== 'in an open cell') {
      const read = session.call.cellInputs.bind(session.call);
      const loaded = new Promise<void>((resolve) => { load = resolve; });
      const held = spyOn(session.call, 'cellInputs').mockImplementationOnce(async (...args) => { await loaded; return read(...args); });
      restorers.push(() => held.mockRestore());
    }
    fireEvent.keyDown(sheet, { key: 'F2' });
    const input = await waitFor(() => view.getByTestId('xlsx-cell-editor') as HTMLInputElement);
    input.focus();
    if (typing === 'in an open cell') {
      await waitFor(() => expect(input.value).toBe('1'));
      fireEvent.change(input, { target: { value: '17' } });
    } else {
      const typed = new InputEvent('beforeinput', { data: '7', inputType: 'insertText', bubbles: true, cancelable: true });
      if (fireEvent(input, typed)) fireEvent.change(input, { target: { value: '7' } });
    }
    const calls: Promise<unknown>[] = [];
    sheet.addEventListener('focus', () => { calls.push(api[call]()); }, { once: true });
    await act(async () => {
      const saving = api.commands.execute('save', null);
      load();
      await saving;
    });
    await waitFor(() => expect(calls).toHaveLength(1));
    const result = await calls[0];
    expect(edits.map(({ payload }) => payload.args[3])).toEqual(['17']);
    if (call !== 'save') return;
    const saved = await JSZip.loadAsync(result as Uint8Array);
    expect(await saved.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('<v>17</v>');
  });
}

it('resolves host separators independently of the UI and rejects bad locale tags', () => {
  expect(formatConventions()).toBeUndefined();
  expect(formatConventions('en-US')).toBeUndefined();
  expect(formatConventions('de-DE')).toMatchObject({ decimal: ',', group: '.' });
  expect(formatConventions('de-CH')?.group).toMatch(/['’]/);
  expect(formatConventions('fr-FR')?.group).toMatch(/\s/);
  expect(() => formatConventions('de_DE')).toThrow(RangeError);
  expect(() => formatConventions('zz-ZZ')).toThrow(RangeError);
});

it('uses formatLocale for typing, the grid and F2 while workbook reads stay invariant', async () => {
  const { view, session, bytes, ready } = await mount(false, false, undefined, 'de-DE');
  await enter(view, '1.234,56');
  const read = async () => (await session.call.cellInputs(0, 'A1')).cells[0][0].input;
  const expectGrid = (text: string) => waitFor(async () => {
    await flushFrames();
    expect(view.getByRole('grid').textContent).toContain(text);
  }, MOUNTED);
  await expectGrid('1.234,56');
  expect(await read()).toBe('1234.56');
  const name = view.getByTestId('xlsx-name-box');
  fireEvent.change(name, { target: { value: 'A1' } });
  fireEvent.keyDown(name, { key: 'Enter' });
  const formula = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
  await waitFor(() => expect(formula.value).toBe('1234,56'));
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
  const input = await waitFor(() => view.getByTestId('xlsx-cell-editor') as HTMLInputElement);
  await waitFor(() => expect(input.value).toBe('1234,56'));
  const version = session.confirmedBasis.version;
  fireEvent.keyDown(input, { key: 'Enter' });
  expect(await read()).toBe('1234.56');
  expect(session.confirmedBasis.version).toBe(version);
  const reopened = xlsx.openWorkbook(await session.save());
  try {
    const result = reopened.readCells({ ranges: [{ sheetId: reopened.sheetInfo().sheetIds[0], range: { kind: 'a1', a1: 'A1' } }] });
    expect(result).toMatchObject({ ok: true, ranges: [{ cells: [[{
      value: { kind: 'number', value: 1234.56 }, displayText: '1,234.56',
    }]] }] });
  } finally { reopened.dispose(); }
  fireEvent.change(name, { target: { value: 'A1' } });
  fireEvent.keyDown(name, { key: 'Enter' });
  await waitFor(() => expect(formula.value).toBe('1234,56'));
  view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} formatLocale="en-US" />);
  await expectGrid('1,234.56');
  await waitFor(() => expect(formula.value).toBe('1234.56'));
  expect(ready).toHaveBeenCalledTimes(1);
  expect(await read()).toBe('1234.56');
});

it('names English after another formula language in the same file only', () => {
  const [first, second] = [new Uint8Array(1), new Uint8Array(1)];
  const { result, rerender } = renderHook(
    ({ language, file }: { language?: string; file: Uint8Array }) => useInputConventions(undefined, language, file),
    { initialProps: { language: 'nl', file: first } as { language?: string; file: Uint8Array } });
  expect(result.current?.formulaLocale).toBe('nl');
  rerender({ file: first });
  expect(result.current?.formulaLocale).toBe('en');
  for (const file of [second, first]) {
    rerender({ file });
    expect(result.current).toBeUndefined();
  }
});

it('reads conditions in formulaLocale from opening on, without a size, and in English after it', async () => {
  const book = xlsx.openWorkbook(await workbook(false));
  book.editCell(0, 0, 3, '=COUNTIF(A1:B1,">1,5")');
  const bytes = book.save();
  book.dispose();
  const open = spyOn(editableWorkbookSessionBackend, 'open').mockImplementation(async (file, options) => {
    sized = true;
    return sessionToDispose = await createTestWorkbookSession(file as Uint8Array, undefined, options);
  });
  restorers.push(() => open.mockRestore());
  sized = false;
  const ready = mock((_api: XlsxAsyncEditorApi) => {});
  const view = render(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} formulaLocale="nl" />);
  await waitFor(async () => {
    await flushFrames();
    expect(ready).toHaveBeenCalledTimes(1);
  }, MOUNTED);
  expect(open.mock.calls[0][1]?.initialViewport).toBeUndefined();
  const count = async () => {
    const read = await ready.mock.calls[0][0].readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'D1' } }] });
    return read.ok && read.ranges[0].cells[0][0].displayText;
  };
  expect(await count()).toBe('1');
  view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} />);
  await enter(view, '3');
  await waitFor(async () => expect(await count()).toBe('0'));
});

it('types and shows Dutch formulas with formulaLocale while the workbook keeps English', async () => {
  const { view, session, bytes, ready } = await mount(false);
  view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} formulaLocale="nl-NL" />);
  await enter(view, '=ALS(B1>1,5;SOM(B1;0,5);"nee")');
  const read = async () => (await session.call.cellInputs(0, 'A1')).cells[0][0].input;
  await waitFor(async () => expect(await read()).toBe('=IF(B1>1.5,SUM(B1,0.5),"nee")'));
  await waitFor(async () => {
    await flushFrames();
    expect(view.getByRole('grid').textContent).toContain('2.5');
  }, MOUNTED);
  const name = view.getByTestId('xlsx-name-box');
  fireEvent.change(name, { target: { value: 'A1' } });
  fireEvent.keyDown(name, { key: 'Enter' });
  const formula = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
  await waitFor(() => expect(formula.value).toBe('=ALS(B1>1,5;SOM(B1;0,5);"nee")'));
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
  const input = await waitFor(() => view.getByTestId('xlsx-cell-editor') as HTMLInputElement);
  await waitFor(() => expect(input.value).toBe('=ALS(B1>1,5;SOM(B1;0,5);"nee")'));
  const version = session.confirmedBasis.version;
  fireEvent.keyDown(input, { key: 'Enter' });
  expect(await read()).toBe('=IF(B1>1.5,SUM(B1,0.5),"nee")');
  expect(session.confirmedBasis.version).toBe(version);

  fireEvent.change(name, { target: { value: 'C1' } });
  fireEvent.keyDown(name, { key: 'Enter' });
  await waitFor(() => expect(formula.value).toBe('one'));
  await enter(view, '=SOM(A1;');
  await waitFor(async () => expect((await session.call.cellInputs(0, 'C1')).cells[0][0].input).toContain('=SOM(A1;'));

  fireEvent.change(name, { target: { value: 'A1' } });
  fireEvent.keyDown(name, { key: 'Enter' });
  view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} />);
  await waitFor(() => expect(formula.value).toBe('=IF(B1>1.5,SUM(B1,0.5),"nee")'));
  expect(ready).toHaveBeenCalledTimes(1);
});

for (const [locale, typed, shown, editable] of [
  [undefined, '2026-12-31', '12/31/26', '12/31/2026'],
  ['en-US', '2026-12-31', '12/31/26', '12/31/2026'],
  ['de-DE', '31.12.2026', '31.12.2026', '31.12.2026'],
  ['de-DE', '31. Dez 2026', '31.12.2026', '31.12.2026'],
] as const) {
  it(`preserves the date and format on Enter for ${typed} in ${locale ?? 'the default locale'}`, async () => {
    const { view, session, api, edits } = await mount(false, false, undefined, locale);
    await enter(view, typed);
    const version = await api.version();
    const format = await session.call.captureFormat(0, 'A1');
    await waitFor(async () => {
      await flushFrames();
      expect(view.getByRole('grid').textContent).toContain(shown);
    }, MOUNTED);
    const dates = edits[0].payload.formatConventions?.dates;
    if (locale === 'de-DE') {
      expect(Object.keys(dates!).sort()).toEqual(typed.includes('Dez')
        ? ['language', 'longDate', 'months', 'monthsGenitive', 'monthsShort', 'shortDate', 'time']
        : ['language', 'longDate', 'shortDate', 'time']);
    } else expect(dates).toBeUndefined();
    const name = view.getByTestId('xlsx-name-box');
    fireEvent.change(name, { target: { value: 'A1' } });
    fireEvent.keyDown(name, { key: 'Enter' });
    const formula = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    await waitFor(() => expect(formula.value).toBe(editable));
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const input = await waitFor(() => view.getByTestId('xlsx-cell-editor') as HTMLInputElement);
    await waitFor(() => expect(input.value).toBe(editable));
    fireEvent.keyDown(input, { key: 'Enter' });
    expect(await api.version()).toBe(version);
    expect(await session.call.captureFormat(0, 'A1')).toEqual(format);
    expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('46387');
    expect(edits).toHaveLength(1);
  });
}

for (const [author, reader, serial] of [['de-DE', 'en-US', '46054'], ['en-US', 'de-DE', '46024']]) {
  it(`replays a date from ${author} in ${reader}`, async () => {
    const { view, session, bytes, edits, api } = await mount(false, false, undefined, author);
    await enter(view, '1/2/2026');
    await api.version();
    expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe(serial);
    const peer = await createTestWorkbookSession(bytes, undefined, {
      initialViewport: { width: 800, height: 600, zoom: 1, dpr: 1, requestGeneration: 0,
        formatConventions: formatConventions(reader) },
    });
    try {
      const { args, formatConventions: conventions, calculation } = edits[0].payload;
      await workbookSessionInternals.get(peer)!.replay({ sequence: 1, calculation: calculation!,
        op: { method: 'editCell', args, formatConventions: conventions } });
      expect((await peer.call.cellInputs(0, 'A1')).cells[0][0].input).toBe(serial);
    } finally { await peer.dispose(); }
  });
}

for (const [start, finish, expected] of [
  ['de-DE', 'de-DE', 1.234],
  ['de-DE', 'en-US', 1.234],
  ['en-US', 'de-DE', 1234],
  ['en-US', 'en-US', 1234],
] as const) {
  it(`reads 1,234 as ${expected} when typing in ${start} and committing in ${finish}`, async () => {
    const { view, session, bytes, ready } = await mount(false, false, undefined, start);
    const formula = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    await waitFor(() => expect(formula.value).toBe('1'));
    fireEvent.change(formula, { target: { value: '1,234' } });
    if (finish !== start) view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} formatLocale={finish} />);
    fireEvent.keyDown(formula, { key: 'Enter' });
    const sheetId = session.state.sheets[0].id;
    await waitFor(async () => {
      const result = await session.call.readCells({ ranges: [{ sheetId, range: { kind: 'a1', a1: 'A1' } }] });
      expect(result).toMatchObject({ ok: true, ranges: [{ cells: [[{ value: { kind: 'number', value: expected } }]] }] });
    });
  });
}

for (const [start, finish, typedBefore, expected] of [
  ['de-DE', 'en-US', true, 1.234],
  ['en-US', 'de-DE', true, 1234],
  ['de-DE', 'en-US', false, 1234],
] as const) {
  it(`reads queued 1,234 as ${expected} when formatLocale changes ${typedBefore ? 'after' : 'before'} typing behind a held selection`, async () => {
    const { view, session, bytes, ready } = await mount(false, false, undefined, start);
    let release!: (value: xlsx.SelectionData) => void;
    const answer = new Promise<xlsx.SelectionData>((resolve) => { release = resolve; });
    const selectionData = spyOn(session.call, 'selectionData').mockReturnValueOnce(answer);
    restorers.push(() => selectionData.mockRestore());
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true });
    const type = () => {
      for (const key of [...'1,234']) fireEvent.keyDown(scroll, { key });
      fireEvent.keyDown(scroll, { key: 'Enter' });
    };
    if (typedBefore) type();
    view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} formatLocale={finish} />);
    if (!typedBefore) type();
    await act(async () => release({ edge: { row: 1, col: 0 } }));
    const sheetId = session.state.sheets[0].id;
    await waitFor(async () => {
      const result = await session.call.readCells({ ranges: [{ sheetId, range: { kind: 'a1', a1: 'A2' } }] });
      expect(result).toMatchObject({ ok: true, ranges: [{ cells: [[{ value: { kind: 'number', value: expected } }]] }] });
    }, MOUNTED);
  });
}

it('does not reuse separators from a draft committed without moving after formatLocale changes', async () => {
  const { view, session, bytes, ready } = await mount(false, false, undefined, 'de-DE');
  const formula = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
  await waitFor(() => expect(formula.value).toBe('1'));
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight', shiftKey: true });
  fireEvent.change(formula, { target: { value: '5' } });
  fireEvent.blur(formula);
  await waitFor(async () => expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('5'));
  view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} />);
  await waitFor(() => expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('5'));
  await enter(view, '1,234');
  const sheetId = session.state.sheets[0].id;
  await waitFor(async () => {
    const result = await session.call.readCells({ ranges: [{ sheetId, range: { kind: 'a1', a1: 'A1' } }] });
    expect(result).toMatchObject({ ok: true, ranges: [{ cells: [[{ value: { kind: 'number', value: 1234 } }]] }] });
  });
});

it('keeps an undelivered workbook dirty and autosaves once when onSave returns', async () => {
  const { view, session, bytes, ready } = await mount(false);
  const timer = spyOn(systemAutosaveTimers, 'setTimeout').mockReturnValue(undefined);
  let finish!: (bytes: Uint8Array) => void;
  const retryBytes = Uint8Array.of(2);
  const save = spyOn(session, 'save').mockResolvedValue(retryBytes)
    .mockImplementationOnce(() => new Promise<Uint8Array>(resolve => { finish = resolve; }));
  restorers.push(() => timer.mockRestore(), () => save.mockRestore());
  const states: string[] = [];
  const onSave = mock((_bytes: Uint8Array) => {});
  const editor = (online: boolean) => <XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready}
    autosave onSave={online ? onSave : undefined} onSaveState={state => states.push(state)} />;
  view.rerender(editor(true));
  await enter(view, 'edited');
  await waitFor(() => expect(timer).toHaveBeenCalledTimes(1));
  await act(async () => { timer.mock.calls[0]![0](); });
  expect(save).toHaveBeenCalledTimes(1);
  view.rerender(editor(false));
  await act(async () => { finish(Uint8Array.of(1)); });
  expect(states).toEqual(['idle', 'dirty', 'saving', 'dirty']);
  expect(onSave).not.toHaveBeenCalled();
  expect(timer).toHaveBeenCalledTimes(1);

  view.rerender(editor(true));
  expect(timer).toHaveBeenCalledTimes(2);
  await act(async () => { timer.mock.calls[1]![0](); });
  await waitFor(() => expect(states.slice(-2)).toEqual(['saving', 'saved']));
  expect(save).toHaveBeenCalledTimes(2);
  expect(onSave).toHaveBeenCalledTimes(1);
  expect(onSave).toHaveBeenCalledWith(retryBytes);
});

it('delivers an in-flight autosave to the current onSave when autosave is turned off before the bytes arrive', async () => {
  const { view, session, bytes, ready } = await mount(false);
  const timer = spyOn(systemAutosaveTimers, 'setTimeout').mockReturnValue(undefined);
  let finish!: (bytes: Uint8Array) => void;
  const save = spyOn(session, 'save')
    .mockImplementationOnce(() => new Promise<Uint8Array>(resolve => { finish = resolve; }));
  restorers.push(() => timer.mockRestore(), () => save.mockRestore());
  const onSave = mock((_bytes: Uint8Array) => {});
  const replaced = mock((_bytes: Uint8Array) => {});
  const editor = (autosave: boolean) => <XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready}
    autosave={autosave || undefined} onSave={autosave ? onSave : replaced} />;
  view.rerender(editor(true));
  await enter(view, 'edited');
  await waitFor(() => expect(timer).toHaveBeenCalledTimes(1));
  await act(async () => { timer.mock.calls[0]![0](); });
  expect(save).toHaveBeenCalledTimes(1);
  view.rerender(editor(false));
  const delivered = Uint8Array.of(1);
  await act(async () => { finish(delivered); });
  expect(onSave).not.toHaveBeenCalled();
  expect(replaced).toHaveBeenCalledTimes(1);
  expect(replaced).toHaveBeenCalledWith(delivered);
});

describe('printing', () => {
  function printer() {
    const print = mock(() => {});
    const original = Object.getOwnPropertyDescriptor(window, 'print');
    Object.defineProperty(window, 'print', { configurable: true, value: print });
    restorers.push(() => {
      if (original) Object.defineProperty(window, 'print', original);
      else Reflect.deleteProperty(window, 'print');
    });
    return print;
  }

  it('goes on after a command the engine refused', async () => {
    const { view, session, api } = await mount(false);
    const print = printer();
    await enter(view, 'kept');
    const input = async () => (await session.call.cellInputs(0, 'A1')).cells[0][0].input;
    await waitFor(async () => expect(await input()).toBe('kept'));
    const name = view.getByTestId('xlsx-name-box') as HTMLInputElement;
    fireEvent.change(name, { target: { value: 'A1048576' } });
    fireEvent.keyDown(name, { key: 'Enter' });
    await waitFor(() => expect(session.selection?.activeCell).toMatchObject({ row: 1_048_575, col: 0 }));
    await act(async () => {
      expect(await api.commands.execute('insertRows', { position: 'below' }))
        .toMatchObject({ ok: false, failure: { code: 'edit-unsupported' } });
      expect(await api.commands.execute('print', null)).toEqual({ ok: true, status: 'executed' });
    });
    expect(print).toHaveBeenCalledTimes(1);
    expect(api.failure).toBeFalsy();
    expect(view.queryByTestId('xlsx-error')).toBeNull();
    expect(await input()).toBe('kept');
  });

  it('is refused and leaves the workbook open when the sheet cannot be drawn', async () => {
    const { view, session, api, bytes, ready } = await mount(false);
    const print = printer();
    const onError = mock((_error: Error) => {});
    view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} onError={onError} />);
    const drawn = spyOn(session, 'whenPresented').mockRejectedValueOnce(new Error('Presentation was dropped'));
    restorers.push(() => drawn.mockRestore());
    const execute = async () => {
      let result: unknown;
      await act(async () => { result = await api.commands.execute('print', null); });
      return result;
    };
    expect(await execute()).toMatchObject({ ok: false, failure: { code: 'render-failed' } });
    expect(print).not.toHaveBeenCalled();
    expect(onError.mock.calls.map(([error]) => error.message)).toEqual(['Presentation was dropped']);
    expect(view.getByTestId('xlsx-input-refusal').textContent).toBe('The sheet could not be drawn for printing.');
    expect(api.failure).toBeFalsy();
    expect(view.queryByTestId('xlsx-error')).toBeNull();
    expect(await execute()).toMatchObject({ ok: true });
    expect(print).toHaveBeenCalledTimes(1);
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    expect(onError).toHaveBeenCalledTimes(1);
  });
});

describe('a save the engine refuses', () => {
  for (const how of ['key', 'command'] as const) {
    it(`leaves the workbook open for the ${how}`, async () => {
      const { view, session, api, bytes, ready } = await mount(false);
      const save = spyOn(session, 'save').mockRejectedValueOnce(new Error('The file could not be written'));
      restorers.push(() => save.mockRestore());
      const onError = mock((_error: Error) => {});
      const onSave = mock((_bytes: Uint8Array) => {});
      view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} onError={onError} onSave={onSave} />);
      const input = async () => (await session.call.cellInputs(0, 'A1')).cells[0][0].input;
      const saveNow = () => act(async () => {
        if (how === 'key') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 's', ctrlKey: true });
        else await api.commands.execute('save', null);
      });
      await enter(view, 'kept');
      await waitFor(async () => expect(await input()).toBe('kept'));

      await saveNow();
      await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
      expect(onError.mock.calls[0][0].message).toBe('The file could not be written');
      expect(view.getByTestId('xlsx-input-refusal').textContent)
        .toBe('The workbook could not be saved. Your changes are still here.');
      expect(onSave).not.toHaveBeenCalled();
      expect(api.failure).toBeFalsy();
      expect(view.queryByTestId('xlsx-error')).toBeNull();
      expect(await input()).toBe('kept');

      await saveNow();
      await waitFor(() => expect(onSave).toHaveBeenCalledTimes(1));
      expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
      const saved = await JSZip.loadAsync(onSave.mock.calls[0][0]);
      expect(await saved.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('kept');
      expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true });
      await waitFor(async () => expect(await input()).toBe('1'));
      expect(onError).toHaveBeenCalledTimes(1);
    });
  }

  it('does not stop a second save asked for before the first has failed', async () => {
    const { view, session, api, bytes, ready } = await mount(false);
    let refuse!: (error: Error) => void;
    const save = spyOn(session, 'save').mockImplementationOnce(() => new Promise((_, reject) => { refuse = reject; }));
    restorers.push(() => save.mockRestore());
    const onError = mock((_error: Error) => {});
    const onSave = mock((_bytes: Uint8Array) => {});
    view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} onError={onError} onSave={onSave} />);
    let results!: Promise<unknown[]>;
    await act(async () => {
      results = Promise.all([api.commands.execute('save', null), api.commands.execute('save', null)]);
    });
    await waitFor(() => expect(save).toHaveBeenCalled());
    await act(async () => { refuse(new Error('The file could not be written')); });
    expect(await results).toMatchObject([{ ok: false, failure: { code: 'command-failed' } }, { ok: true }]);
    expect(onError).toHaveBeenCalledTimes(1);
    expect(onSave).toHaveBeenCalledTimes(1);
    expect(api.failure).toBeFalsy();
  });

  it('says so without the text of the host when the save request of the host fails', async () => {
    const { view, bytes, ready } = await mount(false);
    const onError = mock((_error: Error) => {});
    const onSave = mock((_bytes: Uint8Array) => {});
    const onSaveRequest = mock(async () => true).mockRejectedValueOnce(new Error('Upload failed: HTTP 503'));
    view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} onError={onError} onSave={onSave}
      onSaveRequest={onSaveRequest} />);
    const save = () => act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 's', ctrlKey: true }); });
    await save();
    await waitFor(() => expect(view.getByTestId('xlsx-input-refusal').textContent)
      .toBe('The workbook could not be saved. Your changes are still here.'));
    expect(view.container.textContent).not.toContain('HTTP 503');
    expect(onError.mock.calls.map(([error]) => error.message)).toEqual(['Upload failed: HTTP 503']);
    await save();
    await waitFor(() => expect(onSave).toHaveBeenCalledTimes(1));
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
  });

  it('says so in English with a complete translation of the host that lacks the text', async () => {
    const complete: LocaleStrings = { ...en, editor: { ...en.editor, appLabel: 'Own editor' } };
    Reflect.deleteProperty(complete.editor, 'failedToSave');
    const { view, bytes, ready } = await mount(false, false, complete);
    view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} i18n={complete}
      onSave={() => { throw new Error('Upload refused'); }} />);
    view.getByRole('application', { name: 'Own editor' });
    await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 's', ctrlKey: true }); });
    await waitFor(() => expect(view.getByTestId('xlsx-input-refusal').textContent)
      .toBe('The workbook could not be saved. Your changes are still here.'));
  });

  for (const [kind, thrown] of [
    ['an error', new Error('Upload refused')],
    ['a denied file access', new DOMException('Upload refused', 'NotAllowedError')],
  ] as const) it(`reports ${kind} the host throws in onSave once and stays open`, async () => {
    const { view, session, api, bytes, ready } = await mount(false);
    const onError = mock((_error: Error) => {});
    const onSave = mock((_bytes: Uint8Array) => {}).mockImplementationOnce(() => { throw thrown; });
    view.rerender(<XlsxWorkerEditor backend="peerless" file={bytes} onReady={ready} onError={onError} onSave={onSave} />);
    const save = async () => {
      let result: unknown;
      await act(async () => { result = await api.commands.execute('save', null); });
      return result;
    };
    expect(await save()).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
    expect(onError.mock.calls.map(([error]) => error.message)).toEqual(['Upload refused']);
    expect(api.failure).toBeFalsy();

    await enter(view, 'after');
    await waitFor(async () => expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('after'));
    expect(await save()).toMatchObject({ ok: true });
    expect(onSave).toHaveBeenCalledTimes(2);
    expect(onError).toHaveBeenCalledTimes(1);
  });
});

describe('peerless protected cell input', () => {
  for (const formatCells of [false, true]) {
    it(`reports protection, drops the text and still saves when formatCells=${formatCells}`, async () => {
      const { view, session, api } = await mount(true, formatCells);
      const before = session.confirmedBasis.version;
      await enter(view, 'changed');
      await waitFor(() => expect(view.getByTestId('xlsx-input-refusal').textContent).toBe('This cell is on a protected sheet.'));
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      expect((await api.save()).byteLength).toBeGreaterThan(0);
      expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('1');
      expect(session.confirmedBasis.version).toBe(before);
      expect(session.failure).toBeUndefined();
    });
  }

  it('commits an unlocked cell on a protected sheet', async () => {
    const { view, session } = await mount(true);
    const name = view.getByTestId('xlsx-name-box');
    fireEvent.change(name, { target: { value: 'B1' } });
    fireEvent.keyDown(name, { key: 'Enter' });
    await waitFor(() => expect(session.selection?.range).toMatchObject({ kind: 'rowCol', start: { row: 0, col: 1 } }));
    await enter(view, 'unlocked');
    await waitFor(async () => expect((await session.call.cellInputs(0, 'B1')).cells[0][0].input).toBe('unlocked'));
    expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('1');
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    expect(session.failure).toBeUndefined();
  });

  it('commits a cell on an unprotected sheet', async () => {
    const { view, session } = await mount(false);
    await enter(view, 'unprotected');
    await waitFor(async () => expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('unprotected'));
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    expect(session.failure).toBeUndefined();
  });

  it('localizes the protection refusal', async () => {
    const { view } = await mount(true, false, { commands: { reasons: { sheetProtected: 'Diese Zelle liegt auf einem geschützten Blatt.' } } });
    await enter(view, 'changed');
    await waitFor(() => expect(view.getByTestId('xlsx-input-refusal').textContent).toBe('Diese Zelle liegt auf einem geschützten Blatt.'));
  });
});

describe('peerless replace dialog', () => {
  it('opens from the keyboard and applies a replacement', async () => {
    const { view, session } = await mount(false);
    const name = view.getByTestId('xlsx-name-box');
    fireEvent.change(name, { target: { value: 'C1' } });
    fireEvent.keyDown(name, { key: 'Enter' });
    await waitFor(() => expect(session.selection?.range).toMatchObject({ kind: 'rowCol', start: { row: 0, col: 2 } }));

    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'h', ...(navigator.platform.match(/Mac|iPod|iPhone|iPad/) ? { metaKey: true } : { ctrlKey: true }) });
    const dialog = await waitFor(() => view.getByRole('dialog'));
    expect(dialog.textContent).toContain('All sheets');
    fireEvent.change(view.getByRole('textbox', { name: 'Find' }), { target: { value: 'one' } });
    fireEvent.change(view.getByRole('textbox', { name: 'Replace with' }), { target: { value: 'two' } });
    const apply = view.getByRole('button', { name: 'Replace all' }) as HTMLButtonElement;
    fireEvent.click(apply);
    await waitFor(async () => {
      await act(async () => {
        const callbacks = [...frames.values()];
        frames.clear();
        for (const callback of callbacks) callback(0);
      });
      expect((await session.call.cellInputs(0, 'C1')).cells[0][0].input).toBe('two');
    });
  });
});

