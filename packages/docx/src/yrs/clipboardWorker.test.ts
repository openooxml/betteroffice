import { beforeAll, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from './wasm/index';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { ResidentEngineWorkerClient } from './residentEngineWorkerClient';
import type { DocxCommandEnvelope, DocxCommandInitRequest } from './residentCommandProtocol';
import type { DocxClipboardFragment, DocxTableFragment } from './clipboardFragment';
import { MAX_PASTE_FORMATTED_RUNS } from './clipboardFragment';
import type { YrsCellLoc } from './index';
import { createYrsSession } from './index';

const TIMEOUT = 20_000;
const LAYOUT = JSON.stringify({
  bodyStory: 'body',
  regions: { sections: [{ sectionId: 'main', properties: {} }] },
  measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } },
  renderEnv: {},
});
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm'
  ))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'
  ))));
  startWorker = await residentWorkerFactory();
}, 30_000);

function seedDoc(): Uint8Array {
  const parts = new Map<string, Uint8Array>();
  parts.set('[Content_Types].xml', toBytes(
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
  ));
  parts.set('_rels/.rels', toBytes(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
  ));
  parts.set('word/document.xml', toBytes(
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>' +
    '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p><w:sectPr/></w:body></w:document>'
  ));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

function intent(seq: number, version: number, kind: string, payload: DocxCommandEnvelope['payload']): DocxCommandEnvelope {
  return { session: 'tclip-worker', incarnation: 1, seq, basis: { epoch: 1, version }, kind, payload };
}

function cellLoc(story: string, tableIndex: number, row: number, column: number): YrsCellLoc {
  return { story, tableIndex, row, column };
}

function bodyTables(engine: { storySegments(story: string): { kind: string; embedKind?: string }[] }): number {
  return engine.storySegments('body').filter((segment) => segment.kind === 'embed' && segment.embedKind === 'table').length;
}

async function openTableWorker(cellObject?: { kind: string; depth: number; controlKind: string | null }) {
  const worker = startWorker(8401);
  const client = new ResidentEngineWorkerClient(worker);
  try {
    await client.open(seedDoc(), { generation: 'tclip-table' });
    const engine = worker.sessions[0]!;
    const anchor = engine.paragraphs('body')[0]!;
    const receipt = engine.insertTable({ story: 'body', paraId: anchor.paraId, offset: 0 }, 2, 2);
    const payload = engine.tablePayload('body', 0);
    const rows = (payload?.rows ?? []) as Array<{ cells: Array<{ story: string }> }>;
    const texts = ['a', 'b', 'c', 'd'];
    rows.forEach((row, rowIndex) =>
      row.cells.forEach((cell, columnIndex) => {
        const paraId = engine.paragraphs(cell.story)[0]!.paraId;
        engine.insertText({ story: cell.story, paraId, offset: 0 }, texts[rowIndex * 2 + columnIndex]!);
      }),
    );
    if (cellObject) {
      let story = rows[0]!.cells[0]!.story;
      for (let level = 0; level < cellObject.depth; level++) {
        engine.insertTable({ story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 }, 1, 1);
        const nested = engine.tablePayload(story, 0)?.rows as Array<{ cells: Array<{ story: string }> }>;
        story = nested[0]!.cells[0]!.story;
      }
      const imagePayload = { src: 'data:image/png;base64,AA==' };
      const payload = cellObject.kind === 'chart' ? { chartJson: '{}', width: 8, height: 8 } : imagePayload;
      const object = { op: 'insertEmbed' as const, index: 0, kind: cellObject.kind, payload };
      if (cellObject.controlKind === 'sdt') {
        engine.applyRawOps(story, [{ ...object, kind: 'sdt', payload: { content: [{ kind: 'text', text: 'kept' }, { kind: cellObject.kind, payload }] } }]);
      } else if (cellObject.controlKind === 'blockSdt') {
        engine.insertTable({ story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 }, 1, 1);
        const controlRows = engine.tablePayload(story, 0)?.rows as Array<{ cells: Array<{ story: string }> }>;
        const controlStory = controlRows[0]!.cells[0]!.story;
        engine.applyRawOps(controlStory, [{ op: 'insert', index: 0, text: 'kept' }, { ...object, index: 4 }]);
        engine.applyRawOps(story, [{ op: 'delete', index: 0, len: 1 }, { ...object, kind: 'blockSdt', payload: { story: controlStory } }]);
      } else engine.applyRawOps(story, [object]);
      engine.applyRawOps('body', [{ ...object, index: 1, kind: 'image', payload: imagePayload }]);
    }
    const point = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
    const fonts = [new Uint8Array(readFileSync(resolve(
      process.cwd(), 'crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'
    )))];
    const fontId = engine.registerFont(fonts[0]!);
    const measurement = {
      defaults: { fontSize: 11, fontFamily: 'Liberation Sans' },
      fontChains: { 'liberation sans|0|0': [fontId] },
    };
    const layoutInput = JSON.stringify({ ...JSON.parse(LAYOUT), measurement });
    const extras = JSON.stringify({ fontChains: { ...measurement.fontChains, 'calibri|0|0': [fontId] } });
    const init: DocxCommandInitRequest = {
      session: 'tclip-worker', incarnation: 1, epoch: 1, readOnly: false,
      selection: { anchor: point, focus: point },
      fonts, layoutInput, layoutWithRegions: true, layoutRevision: 1, extras,
    };
    const initial = await client.commandInit(init);
    return { worker, client, engine, table: receipt.table, initial };
  } catch (error) {
    client.destroy();
    throw error;
  }
}

test('clipboard slice reads a multi-cell selection as text and fragment', async () => {
  const { client, engine } = await openTableWorker();
  try {
    engine.setCellSelection({
      anchor: cellLoc('body', 0, 0, 0),
      head: cellLoc('body', 0, 1, 1),
    });
    const payload = engine.tablePayload('body', 0);
    const cellStory = ((payload?.rows ?? []) as Array<{ cells: Array<{ story: string }> }>)[0]?.cells[0]?.story;
    if (!cellStory) throw new Error('cell story is missing');
    const paraId = engine.paragraphs(cellStory)[0]!.paraId;
    const focus = { story: cellStory, paraId, offset: 1 };
    const { value } = await client.documentRead({
      kind: 'clipboardSlice',
      selection: { anchor: focus, focus },
    });
    expect(value.text).toBe('a\tb\nc\td');
    expect(value.fragment?.paragraphs).toHaveLength(1);
    expect(value.fragment?.paragraphs[0]?.tables?.[0]?.rows).toHaveLength(2);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('clipboard slice reads the cell selection the read names, not the live one', async () => {
  const { client, engine } = await openTableWorker();
  try {
    engine.setCellSelection({ anchor: cellLoc('body', 0, 0, 0), head: cellLoc('body', 0, 1, 1) });
    const rows = (engine.tablePayload('body', 0)?.rows ?? []) as Array<{ cells: Array<{ story: string }> }>;
    const cellStory = rows[0]!.cells[0]!.story;
    const paraId = engine.paragraphs(cellStory)[0]!.paraId;
    const selection = { anchor: { story: cellStory, paraId, offset: 0 }, focus: { story: cellStory, paraId, offset: 1 } };
    const text = await client.documentRead({ kind: 'clipboardSlice', selection, cells: null });
    expect(text.value.text).toBe('a');
    const row = await client.documentRead({ kind: 'clipboardSlice', selection,
      cells: { anchor: cellLoc('body', 0, 0, 0), head: cellLoc('body', 0, 0, 1) } });
    expect(row.value.text).toBe('a\tb');
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('clipboard slice reads a body range spanning a table', async () => {
  const { client, engine } = await openTableWorker();
  try {
    const paragraphs = engine.paragraphs('body');
    const last = paragraphs[paragraphs.length - 1]!;
    const { value } = await client.documentRead({
      kind: 'clipboardSlice',
      selection: {
        anchor: { story: 'body', paraId: paragraphs[0]!.paraId, offset: 0 },
        focus: { story: 'body', paraId: last.paraId, offset: last.text.length },
      },
    });
    expect(value.text).toContain('a\tb\nc\td\n');
    const tables = value.fragment?.paragraphs.flatMap((paragraph) => paragraph.tables ?? []);
    expect(tables).toHaveLength(1);
    expect(tables?.[0]?.rows).toHaveLength(2);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

for (const kind of ['chart', 'shape', 'image']) {
  for (const depth of [0, 2]) {
    for (const controlKind of [null, 'sdt', 'blockSdt']) {
      test(`worker clipboard refuses a picture with ${kind} in a table at depth ${depth} through ${controlKind ?? 'no control'}`, async () => {
        const { client, engine } = await openTableWorker({ kind, depth, controlKind });
        try {
          const paragraphs = engine.paragraphs('body');
          const last = paragraphs.at(-1)!;
          const span = engine.geometryReader.locateParagraph('body', last.paraId);
          const before = engine.encodeStateVector();
          const segments = engine.storySegments('body');
          await expect(client.documentRead({ kind: 'clipboardSlice', selection: {
            anchor: { story: 'body', paraId: paragraphs[0]!.paraId, offset: 0 },
            focus: { story: 'body', paraId: last.paraId, offset: span.end - span.start },
          } })).rejects.toThrow('Picture selection contains unsupported clipboard objects');
          expect(engine.encodeStateVector()).toEqual(before);
          expect(engine.storySegments('body')).toEqual(segments);
        } finally {
          client.destroy();
        }
      }, TIMEOUT);
    }
  }
}

test('paste creates an identical table and one undo removes it', async () => {
  const { client, engine } = await openTableWorker();
  try {
    let version = 0;
    let seq = 0;
    const paragraphs = engine.paragraphs('body');
    const last = paragraphs[paragraphs.length - 1]!;
    const copy = await client.documentRead({
      kind: 'clipboardSlice',
      selection: {
        anchor: { story: 'body', paraId: paragraphs[0]!.paraId, offset: 0 },
        focus: { story: 'body', paraId: last.paraId, offset: last.text.length },
      },
    });
    expect(copy.value.fragment).not.toBeNull();
    const span = engine.geometryReader.locateParagraph('body', last.paraId);
    const split = engine.splitParagraph({ story: 'body', paraId: last.paraId, offset: span.end - span.start });
    const target = { story: 'body', paraId: split.secondParaId, offset: 0 };
    const pasted = await client.edit(intent(++seq, version, 'pasteFragment', {
      selection: { anchor: target, focus: target },
      fragment: copy.value.fragment!,
    }));
    expect(pasted.outcomes[0]?.status).toBe('applied');
    version = pasted.version;
    expect(bodyTables(engine)).toBe(2);
    const first = engine.tablePayload('body', 0);
    const second = engine.tablePayload('body', 1);
    expect(second?.tblPr).toEqual(first?.tblPr);
    expect(second?.grid).toEqual(first?.grid);
    const textsOf = (index: number): string[] => {
      const rows = (engine.tablePayload('body', index)?.rows ?? []) as Array<{ cells: Array<{ story: string }> }>;
      return rows.flatMap((row) =>
        row.cells.map((cell) =>
          engine.storySegments(cell.story).filter((segment) => segment.kind === 'text').map((segment) =>
            segment.kind === 'text' ? segment.text : '').join(''),
        ),
      );
    };
    expect(textsOf(1)).toEqual(textsOf(0));
    expect(pasted.selection).toMatchObject({ anchor: { story: 'body' } });
    const undone = await client.edit(intent(++seq, version, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect(bodyTables(engine)).toBe(1);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

const PICTURE = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=';

async function pasteAlternatingRuns(count: number, picture = false) {
  const { client, engine } = await openTableWorker();
  try {
    const paragraph = engine.paragraphs('body').at(-1)!;
    const span = engine.geometryReader.locateParagraph('body', paragraph.paraId);
    const at = { story: 'body', paraId: paragraph.paraId, offset: span.end - span.start };
    const words = Array.from({ length: count }, (_, i) => `w${String(i).padStart(4, '0')}${i + 1 < count ? ' ' : ''}`);
    const runs = words.map((text, i) => ({ text, format: { other: i % 2 === 0 ? { bold: true } : { italic: true } } }));
    const text = words.join('');
    const inlines = picture
      ? [...words.map(word => ({ text: word })), { image: { src: `data:image/png;base64,${PICTURE}`, alt: 'picture', width: 120, height: 60 } }]
      : undefined;
    const fragment = { paragraphs: [{ text, runs, ...(inlines ? { inlines } : {}) }] };
    const inserts = spyOn(engine, 'insertText');
    const formats = spyOn(engine, 'formatRange');
    const clears = spyOn(engine, 'clearFormatting');
    const start = performance.now();
    const pasted = await client.edit(intent(1, 0, 'pasteFragment', { selection: { anchor: at, focus: at }, fragment }));
    const ms = performance.now() - start;
    const calls = { inserts: inserts.mock.calls.length, formats: formats.mock.calls.length + clears.mock.calls.length };
    inserts.mockRestore();
    formats.mockRestore();
    clears.mockRestore();
    console.log(`PASTE_RUNS_MS runs=${count} picture=${picture ? 1 : 0} ms=${Math.round(ms)} inserts=${calls.inserts} formats=${calls.formats}`);
    expect(pasted.outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body').at(-1)!.text.startsWith(paragraph.text + text)).toBe(true);
    const bold = engine.storySegments('body').some(segment => segment.kind === 'text' && segment.text.includes('w0000') && segment.attributes?.bold === true);
    return { bold, ...calls };
  } finally {
    client.destroy();
  }
}

test('a paste keeps its run formatting up to the limit and drops it above', async () => {
  const within = await pasteAlternatingRuns(MAX_PASTE_FORMATTED_RUNS);
  expect(within.bold).toBe(true);
  expect(within.inserts).toBe(MAX_PASTE_FORMATTED_RUNS);
  expect((await pasteAlternatingRuns(MAX_PASTE_FORMATTED_RUNS + 2)).bold).toBe(false);
}, 300_000);

for (const picture of [false, true]) {
  test(`a paste over the limit${picture ? ' with a picture' : ''} inserts its text in one call and formats nothing`, async () => {
    const over = await pasteAlternatingRuns(4_000, picture);
    expect(over.bold).toBe(false);
    expect(over.inserts).toBe(1);
    expect(over.formats).toBe(0);
  }, 300_000);
}

test('replacePasteFragment swaps the paste variant in a single undo step', async () => {
  const { client, engine } = await openTableWorker();
  try {
    let version = 0;
    let seq = 0;
    const paragraphs = engine.paragraphs('body');
    const atPara = paragraphs[paragraphs.length - 1]!;
    const atSpan = engine.geometryReader.locateParagraph('body', atPara.paraId);
    const at = { story: 'body', paraId: atPara.paraId, offset: atSpan.end - atSpan.start };
    const before = engine.paragraphs('body').map((paragraph) => paragraph.text);
    const pasted = await client.edit(intent(++seq, version, 'pasteFragment', {
      selection: { anchor: at, focus: at },
      fragment: { paragraphs: [{ text: 'Rich', runs: [{ text: 'Rich', format: { other: { bold: true } } }] }] },
    }));
    expect(pasted.outcomes[0]?.status).toBe('applied');
    version = pasted.version;
    const pastedEnd = pasted.selection!.focus;
    const replaced = await client.edit(intent(++seq, version, 'replacePasteFragment', {
      selection: { anchor: at, focus: pastedEnd },
      fragment: { paragraphs: [{ text: 'Plain' }] },
    }));
    expect(replaced.outcomes[0]?.status).toBe('applied');
    version = replaced.version;
    expect(engine.paragraphs('body').map((paragraph) => paragraph.text)).not.toContain('SeedRich');
    expect(engine.paragraphs('body').map((paragraph) => paragraph.text)).toContain('SeedPlain');
    const undone = await client.edit(intent(++seq, version, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    version = undone.version;
    expect(engine.paragraphs('body').map((paragraph) => paragraph.text)).toEqual(before);
    const redone = await client.edit(intent(++seq, version, 'redo', {}));
    expect(redone.outcomes[0]?.status).toBe('applied');
    expect(engine.paragraphs('body').map((paragraph) => paragraph.text)).toContain('SeedPlain');
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('replacePasteFragment over a replaced selection restores the replaced text on one undo', async () => {
  const { client, engine } = await openTableWorker();
  try {
    let version = 0;
    let seq = 0;
    const paragraphs = engine.paragraphs('body');
    const last = paragraphs[paragraphs.length - 1]!;
    const lastSpan = engine.geometryReader.locateParagraph('body', last.paraId);
    const split = engine.splitParagraph({ story: 'body', paraId: last.paraId, offset: lastSpan.end - lastSpan.start });
    const base = { story: 'body', paraId: split.secondParaId, offset: 0 };
    const paragraphText = () => engine.paragraphs('body').find((paragraph) => paragraph.paraId === split.secondParaId)?.text;
    const typed = await client.edit(intent(++seq, version, 'insertText', {
      selection: { anchor: base, focus: base },
      text: 'a foo b',
    }));
    expect(typed.outcomes[0]?.status).toBe('applied');
    version = typed.version;
    expect(paragraphText()).toBe('a foo b');
    const fooStart = { ...base, offset: 2 };
    const fooEnd = { ...base, offset: 5 };
    const pasted = await client.edit(intent(++seq, version, 'pasteFragment', {
      selection: { anchor: fooStart, focus: fooEnd },
      fragment: { paragraphs: [{ text: 'BAR', runs: [{ text: 'BAR', format: { other: { bold: true } } }] }] },
    }));
    expect(pasted.outcomes[0]?.status).toBe('applied');
    version = pasted.version;
    expect(paragraphText()).toBe('a BAR b');
    const replaced = await client.edit(intent(++seq, version, 'replacePasteFragment', {
      selection: { anchor: fooStart, focus: pasted.selection!.focus },
      fragment: { paragraphs: [{ text: 'BAR' }] },
    }));
    expect(replaced.outcomes[0]?.status).toBe('applied');
    version = replaced.version;
    expect(paragraphText()).toBe('a BAR b');
    const undone = await client.edit(intent(++seq, version, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect(paragraphText()).toBe('a foo b');
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('replacePasteFragment without a preceding paste is refused and changes nothing', async () => {
  const { client, engine } = await openTableWorker();
  try {
    const paragraphs = engine.paragraphs('body');
    const atPara = paragraphs[paragraphs.length - 1]!;
    const atSpan = engine.geometryReader.locateParagraph('body', atPara.paraId);
    const at = { story: 'body', paraId: atPara.paraId, offset: atSpan.end - atSpan.start };
    const before = engine.paragraphs('body').map((paragraph) => paragraph.text);
    const replaced = await client.edit(intent(1, 0, 'replacePasteFragment', {
      selection: { anchor: at, focus: at },
      fragment: { paragraphs: [{ text: 'Plain' }] },
    }));
    expect(replaced.outcomes[0]).toMatchObject({ status: 'refused', reason: 'paste-changed' });
    expect(engine.paragraphs('body').map((paragraph) => paragraph.text)).toEqual(before);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('replacePasteFragment after a later edit is refused and keeps both edits', async () => {
  const { client, engine } = await openTableWorker();
  try {
    let version = 0;
    let seq = 0;
    const paragraphs = engine.paragraphs('body');
    const last = paragraphs[paragraphs.length - 1]!;
    const lastSpan = engine.geometryReader.locateParagraph('body', last.paraId);
    const split = engine.splitParagraph({ story: 'body', paraId: last.paraId, offset: lastSpan.end - lastSpan.start });
    const base = { story: 'body', paraId: split.secondParaId, offset: 0 };
    const paragraphText = () => engine.paragraphs('body').find((paragraph) => paragraph.paraId === split.secondParaId)?.text;
    const pasted = await client.edit(intent(++seq, version, 'pasteFragment', {
      selection: { anchor: base, focus: base },
      fragment: { paragraphs: [{ text: 'BAR', runs: [{ text: 'BAR', format: { other: { bold: true } } }] }] },
    }));
    expect(pasted.outcomes[0]?.status).toBe('applied');
    version = pasted.version;
    const end = pasted.selection!.focus;
    const typed = await client.edit(intent(++seq, version, 'insertText', {
      selection: { anchor: end, focus: end },
      text: '!',
    }));
    expect(typed.outcomes[0]?.status).toBe('applied');
    version = typed.version;
    expect(paragraphText()).toBe('BAR!');
    const replaced = await client.edit(intent(++seq, version, 'replacePasteFragment', {
      selection: { anchor: base, focus: { ...base, offset: 3 } },
      fragment: { paragraphs: [{ text: 'BAR' }] },
    }));
    expect(replaced.outcomes[0]).toMatchObject({ status: 'refused', reason: 'paste-changed' });
    expect(paragraphText()).toBe('BAR!');
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('a choice made for a paste that directly follows typing leaves the typing in place', async () => {
  const { client, engine } = await openTableWorker();
  try {
    let version = 0;
    let seq = 0;
    const paragraphs = engine.paragraphs('body');
    const last = paragraphs[paragraphs.length - 1]!;
    const lastSpan = engine.geometryReader.locateParagraph('body', last.paraId);
    const split = engine.splitParagraph({ story: 'body', paraId: last.paraId, offset: lastSpan.end - lastSpan.start });
    const base = { story: 'body', paraId: split.secondParaId, offset: 0 };
    const paragraphText = () => engine.paragraphs('body').find((paragraph) => paragraph.paraId === split.secondParaId)?.text;
    const typed = await client.edit({ ...intent(++seq, version, 'insertText', {
      selection: { anchor: base, focus: base },
      text: 'abc',
    }), inputTime: 1000 });
    expect(typed.outcomes[0]?.status).toBe('applied');
    version = typed.version;
    const at = typed.selection!.focus;
    const pasted = await client.edit({ ...intent(++seq, version, 'pasteFragment', {
      selection: { anchor: at, focus: at },
      fragment: { paragraphs: [{ text: 'BAR', runs: [{ text: 'BAR', format: { other: { bold: true } } }] }] },
    }), inputTime: 1100 });
    expect(pasted.outcomes[0]?.status).toBe('applied');
    version = pasted.version;
    expect(paragraphText()).toBe('abcBAR');
    const end = pasted.selection!.focus;
    const replaced = await client.edit({ ...intent(++seq, version, 'replacePasteFragment', {
      selection: { anchor: end, focus: end },
      fragment: { paragraphs: [{ text: 'BAR' }] },
      plain: true,
    }), inputTime: 1200 });
    expect(replaced.outcomes[0]?.status).toBe('applied');
    version = replaced.version;
    expect(paragraphText()).toBe('abcBAR');
    const undone = await client.edit(intent(++seq, version, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect(paragraphText()).toBe('abc');
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('merge formatting keeps the source marks and the destination run formatting', async () => {
  const { client, engine } = await openTableWorker();
  try {
    let version = 0;
    let seq = 0;
    const paragraphs = engine.paragraphs('body');
    const last = paragraphs[paragraphs.length - 1]!;
    const lastSpan = engine.geometryReader.locateParagraph('body', last.paraId);
    const split = engine.splitParagraph({ story: 'body', paraId: last.paraId, offset: lastSpan.end - lastSpan.start });
    const paraId = split.secondParaId;
    engine.insertText({ story: 'body', paraId, offset: 0 }, 'ab');
    engine.formatRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 2 } }, {
      other: { fontFamily: { ascii: 'Arial', hAnsi: 'Arial' }, textColor: { rgb: '0000FF' }, fontSize: { size: 24, sizeCs: 24 } },
    });
    const at = { story: 'body', paraId, offset: 1 };
    const source: DocxClipboardFragment = { paragraphs: [{ text: 'Bold', runs: [{
      text: 'Bold',
      format: { other: { bold: true, textColor: { rgb: 'FF0000' }, fontSize: { size: 40, sizeCs: 40 }, fontFamily: { ascii: 'Georgia', hAnsi: 'Georgia' } } },
    }] }] };
    const pasted = await client.edit(intent(++seq, version, 'pasteFragment', { selection: { anchor: at, focus: at }, fragment: source }));
    expect(pasted.outcomes[0]?.status).toBe('applied');
    version = pasted.version;
    const end = pasted.selection!.focus;
    const replaced = await client.edit(intent(++seq, version, 'replacePasteFragment', {
      selection: { anchor: end, focus: end },
      fragment: { paragraphs: [{ text: 'Bold', runs: [{ text: 'Bold', format: { other: { bold: true } } }] }] },
      merge: true,
    }));
    expect(replaced.outcomes[0]?.status).toBe('applied');
    const bold = engine.storySegments('body').filter((segment) => segment.kind === 'text' && segment.text === 'Bold');
    expect(bold).toHaveLength(1);
    const attributes = bold[0]!.kind === 'text' ? bold[0]!.attributes : {};
    expect(attributes).toMatchObject({
      bold: true, fontFamily: { ascii: 'Arial' }, textColor: { rgb: '0000FF' }, fontSize: { size: 24 },
    });
    expect(JSON.stringify(attributes)).not.toContain('FF0000');
    expect(JSON.stringify(attributes)).not.toContain('Georgia');
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('keep text only applies the typing settings the caret had before the paste', async () => {
  const { client, engine } = await openTableWorker();
  try {
    let version = 0;
    let seq = 0;
    const paragraphs = engine.paragraphs('body');
    const last = paragraphs[paragraphs.length - 1]!;
    const lastSpan = engine.geometryReader.locateParagraph('body', last.paraId);
    const split = engine.splitParagraph({ story: 'body', paraId: last.paraId, offset: lastSpan.end - lastSpan.start });
    const at = { story: 'body', paraId: split.secondParaId, offset: 0 };
    const toggled = await client.edit(intent(++seq, version, 'toggleMark', { selection: { anchor: at, focus: at }, mark: { type: 'bold' } }));
    version = toggled.version;
    const pasted = await client.edit(intent(++seq, version, 'pasteFragment', {
      selection: { anchor: at, focus: at },
      fragment: { paragraphs: [{ text: 'Rich', runs: [{ text: 'Rich', format: { other: { italic: true } } }] }] },
    }));
    expect(pasted.outcomes[0]?.status).toBe('applied');
    version = pasted.version;
    const end = pasted.selection!.focus;
    const replaced = await client.edit(intent(++seq, version, 'replacePasteFragment', {
      selection: { anchor: end, focus: end },
      fragment: { paragraphs: [{ text: 'Rich' }] },
      plain: true,
    }));
    expect(replaced.outcomes[0]?.status).toBe('applied');
    const rich = engine.storySegments('body').filter((segment) => segment.kind === 'text' && segment.text === 'Rich');
    expect(rich.map((segment) => segment.kind === 'text' ? [segment.attributes.bold === true, segment.attributes.italic === true] : []))
      .toEqual([[true, false]]);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('keep text only over several lines matches a plain paste with the same typing settings', async () => {
  const lines = async (useOptions: boolean, between: boolean) => {
    const { client, engine } = await openTableWorker();
    try {
      let version = 0;
      let seq = 0;
      const paragraphs = engine.paragraphs('body');
      const last = paragraphs[paragraphs.length - 1]!;
      const lastSpan = engine.geometryReader.locateParagraph('body', last.paraId);
      const split = engine.splitParagraph({ story: 'body', paraId: last.paraId, offset: lastSpan.end - lastSpan.start });
      let at = { story: 'body', paraId: split.secondParaId, offset: 0 };
      if (between) {
        const typed = await client.edit(intent(++seq, version, 'insertText', { selection: { anchor: at, focus: at }, text: 'AB' }));
        expect(typed.outcomes[0]?.status).toBe('applied');
        version = typed.version;
        at = { ...at, offset: 1 };
      }
      const toggled = await client.edit(intent(++seq, version, 'toggleMark', { selection: { anchor: at, focus: at }, mark: { type: 'bold' } }));
      version = toggled.version;
      if (useOptions) {
        const pasted = await client.edit(intent(++seq, version, 'pasteFragment', {
          selection: { anchor: at, focus: at },
          fragment: { paragraphs: [
            { text: 'Alpha', runs: [{ text: 'Alpha', format: { other: { italic: true } } }] },
            { text: 'Beta', runs: [{ text: 'Beta', format: { other: { italic: true } } }] },
          ] },
        }));
        expect(pasted.outcomes[0]?.status).toBe('applied');
        version = pasted.version;
        const end = pasted.selection!.focus;
        const replaced = await client.edit(intent(++seq, version, 'replacePasteFragment', {
          selection: { anchor: end, focus: end },
          fragment: { paragraphs: [{ text: 'Alpha' }, { text: 'Beta' }] },
          plain: true,
        }));
        expect(replaced.outcomes[0]?.status).toBe('applied');
      } else {
        for (const [kind, payload] of [
          ['replaceSelection', { selection: { anchor: at, focus: at }, text: 'Alpha' }],
          ['paragraphBreak', {}],
          ['insertText', { text: 'Beta' }],
        ] as const) {
          const edited = await client.edit(intent(++seq, version, kind, payload));
          expect(edited.outcomes[0]?.status).toBe('applied');
          version = edited.version;
        }
      }
      return engine.storySegments('body')
        .filter((segment) => segment.kind === 'text' && (segment.text === 'Alpha' || segment.text === 'Beta'))
        .map((segment) => segment.kind === 'text' ? [segment.text, segment.attributes.bold === true, segment.attributes.italic === true] : []);
    } finally {
      client.destroy();
    }
  };
  for (const between of [false, true]) {
    const plain = await lines(false, between);
    expect(plain.map((line) => line[0])).toEqual(['Alpha', 'Beta']);
    expect(await lines(true, between)).toEqual(plain);
  }
}, TIMEOUT);

for (const option of ['keep source', 'merge formatting', 'keep text only'] as const) {
  test(`${option} after pasting a link ${option === 'keep text only' ? 'drops the link' : 'keeps the link and its tooltip'}`, async () => {
    const { client, engine } = await openTableWorker();
    try {
      let version = 0;
      let seq = 0;
      const paragraphs = engine.paragraphs('body');
      const last = paragraphs[paragraphs.length - 1]!;
      const lastSpan = engine.geometryReader.locateParagraph('body', last.paraId);
      const split = engine.splitParagraph({ story: 'body', paraId: last.paraId, offset: lastSpan.end - lastSpan.start });
      const at = { story: 'body', paraId: split.secondParaId, offset: 0 };
      const source: DocxClipboardFragment = { paragraphs: [{ text: 'Link', runs: [
        { text: 'Link', format: { other: { bold: true } }, href: 'https://example.test/', tooltip: 'Tip' },
      ] }] };
      const pasted = await client.edit(intent(++seq, version, 'pasteFragment', { selection: { anchor: at, focus: at }, fragment: source }));
      expect(pasted.outcomes[0]?.status).toBe('applied');
      version = pasted.version;
      const end = pasted.selection!.focus;
      const replaced = await client.edit(intent(++seq, version, 'replacePasteFragment', {
        selection: { anchor: end, focus: end },
        ...(option === 'merge formatting' ? { fragment: { paragraphs: [{ text: 'Link', runs: [
          { text: 'Link', format: { other: { bold: true } }, href: 'https://example.test/', tooltip: 'Tip' },
        ] }] }, merge: true as const }
          : option === 'keep text only' ? { fragment: { paragraphs: [{ text: 'Link' }] }, plain: true as const }
            : { fragment: source }),
      }));
      expect(replaced.outcomes[0]?.status).toBe('applied');
      const linked = engine.storySegments('body').filter((segment) => segment.kind === 'text' && segment.text === 'Link');
      expect(linked).toHaveLength(1);
      const hyperlink = linked[0]!.kind === 'text' ? linked[0]!.attributes.hyperlink : undefined;
      if (option === 'keep text only') expect(hyperlink).toBeUndefined();
      else expect(hyperlink).toMatchObject({ href: 'https://example.test/', tooltip: 'Tip' });
    } finally {
      client.destroy();
    }
  }, TIMEOUT);
}

for (const suggesting of [undefined, { name: 'Ada', date: '2026-01-01T00:00:00Z' }]) {
  test(`a merged ${suggesting ? 'suggested ' : ''}paste takes the text before it, keeps its own emphasis and undoes in one step`, async () => {
    const { client, engine } = await openTableWorker();
    try {
      let version = 0;
      let seq = 0;
      const last = engine.paragraphs('body').at(-1)!;
      const span = engine.geometryReader.locateParagraph('body', last.paraId);
      const at = { story: 'body', paraId: last.paraId, offset: span.end - span.start };
      engine.formatRange({ story: 'body', start: { ...at, offset: 0 }, end: at }, { other: { fontSize: { size: 36 }, textColor: { rgb: '0000FF' } } });
      const texts = () => engine.storySegments('body').flatMap((segment) => segment.kind === 'text' ? [segment] : []);
      const before = texts();
      const pasted = await client.edit(intent(++seq, version, 'pasteFragment', {
        selection: { anchor: at, focus: at },
        ...(suggesting ? { suggesting } : {}),
        fragment: { paragraphs: [{ text: 'one two', runs: [
          { text: 'one ', format: { other: {} } }, { text: 'two', format: { other: { bold: true } } },
        ] }] },
        merge: true,
      }));
      expect(pasted.outcomes[0]?.status).toBe('applied');
      version = pasted.version;
      expect(texts().map((segment) => segment.text).join('')).toBe(`${last.text}one two`);
      expect(texts().every((segment) => JSON.stringify(segment.attributes.fontSize) === JSON.stringify(before.at(-1)!.attributes.fontSize) &&
        JSON.stringify(segment.attributes.textColor) === JSON.stringify(before.at(-1)!.attributes.textColor))).toBe(true);
      expect(texts().filter((segment) => segment.attributes.bold === true).map((segment) => segment.text)).toEqual(['two']);
      expect(texts().filter((segment) => segment.attributes.ins).map((segment) => segment.text).join('')).toBe(suggesting ? 'one two' : '');
      const undone = await client.edit(intent(++seq, version, 'undo', {}));
      expect(undone.outcomes[0]?.status).toBe('applied');
      expect(texts()).toEqual(before);
      const refused = await client.edit(intent(++seq, undone.version, 'pasteFragment', {
        selection: { anchor: at, focus: at }, fragment: { paragraphs: [{ text: 'x' }] }, merge: 'yes' as never,
      }));
      expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    } finally {
      client.destroy();
    }
  }, TIMEOUT);
}

for (const selected of [true, false]) {
  test(`suggesting keep text only ${selected ? 'over a selection leaves the struck original as it was' : 'at a caret formats only the inserted text'}`, async () => {
    const { client, engine } = await openTableWorker();
    try {
      let version = 0;
      let seq = 0;
      const author = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
      const paragraphs = engine.paragraphs('body');
      const last = paragraphs[paragraphs.length - 1]!;
      const lastSpan = engine.geometryReader.locateParagraph('body', last.paraId);
      const split = engine.splitParagraph({ story: 'body', paraId: last.paraId, offset: lastSpan.end - lastSpan.start });
      const paraId = split.secondParaId;
      engine.insertText({ story: 'body', paraId, offset: 0 }, 'a orig b');
      const start = { story: 'body', paraId, offset: 2 };
      const selection = { anchor: start, focus: selected ? { ...start, offset: 6 } : start };
      if (!selected) {
        const toggled = await client.edit(intent(++seq, version, 'toggleMark', { selection, mark: { type: 'bold' } }));
        version = toggled.version;
      }
      const pasted = await client.edit(intent(++seq, version, 'pasteFragment', {
        selection,
        suggesting: author,
        fragment: { paragraphs: [{ text: 'NEW', runs: [{ text: 'NEW', format: { other: { italic: true } } }] }] },
      }));
      expect(pasted.outcomes[0]?.status).toBe('applied');
      version = pasted.version;
      const end = pasted.selection!.focus;
      const replaced = await client.edit(intent(++seq, version, 'replacePasteFragment', {
        selection: { anchor: end, focus: end },
        suggesting: author,
        fragment: { paragraphs: [{ text: 'NEW' }] },
        plain: true,
      }));
      expect(replaced.outcomes[0]?.status).toBe('applied');
      const texts = () => engine.storySegments('body').filter((segment) => segment.kind === 'text');
      const inserted = texts().filter((segment) => segment.kind === 'text' && segment.text === 'NEW');
      expect(inserted).toHaveLength(1);
      expect(inserted[0]!.kind === 'text' ? inserted[0]!.attributes.ins : undefined).toMatchObject({ author: 'Ada' });
      expect(inserted[0]!.kind === 'text' ? inserted[0]!.attributes.italic : undefined).not.toBe(true);
      expect(texts().filter((segment) => segment.kind === 'text' && segment.attributes.bold === true)
        .map((segment) => segment.kind === 'text' ? segment.text : '')).toEqual(selected ? [] : ['NEW']);
      if (selected) {
        const struck = texts().filter((segment) => segment.kind === 'text' && segment.attributes.del);
        expect(struck.map((segment) => segment.kind === 'text' ? segment.text : '')).toEqual(['orig']);
        for (const revisionId of new Set(engine.geometryReader.listRevisions().map((revision) => revision.revisionId))) {
          engine.rejectChange({ revisionId });
        }
        expect(engine.paragraphs('body').find((paragraph) => paragraph.paraId === paraId)?.text).toBe('a orig b');
        expect(texts().some((segment) => segment.kind === 'text' && (segment.attributes.bold === true || segment.attributes.italic === true))).toBe(false);
      }
    } finally {
      client.destroy();
    }
  }, TIMEOUT);
}

test('paste replays text, tables and splits across paragraphs', async () => {
  const { client, engine } = await openTableWorker();
  try {
    let version = 0;
    let seq = 0;
    const paragraphs = engine.paragraphs('body');
    const last = paragraphs[paragraphs.length - 1]!;
    const copy = await client.documentRead({
      kind: 'clipboardSlice',
      selection: {
        anchor: { story: 'body', paraId: paragraphs[0]!.paraId, offset: 0 },
        focus: { story: 'body', paraId: last.paraId, offset: last.text.length },
      },
    });
    const table = copy.value.fragment?.paragraphs[0]?.tables?.[0];
    expect(table).toBeDefined();
    const fragment: DocxClipboardFragment = {
      paragraphs: [{ text: 'pre' }, { tables: [table!], text: 'mid' }, { text: 'post' }],
    };
    const refreshed = engine.paragraphs('body');
    const atPara = refreshed[refreshed.length - 1]!;
    const atSpan = engine.geometryReader.locateParagraph('body', atPara.paraId);
    const at = { story: 'body', paraId: atPara.paraId, offset: atSpan.end - atSpan.start };
    const pasted = await client.edit(intent(++seq, version, 'pasteFragment', {
      selection: { anchor: at, focus: at },
      fragment,
    }));
    expect(pasted.outcomes[0]?.status).toBe('applied');
    version = pasted.version;
    expect(bodyTables(engine)).toBe(2);
    expect(engine.paragraphs('body').map((paragraph) => paragraph.text)).toContain('Seedpre');
    expect(engine.paragraphs('body').map((paragraph) => paragraph.text)).toContain('mid');
    expect(engine.paragraphs('body').map((paragraph) => paragraph.text)).toContain('post');
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('paste into a table cell nests the table', async () => {
  const { client, engine } = await openTableWorker();
  try {
    let version = 0;
    let seq = 0;
    const payload = engine.tablePayload('body', 0);
    const story = ((payload?.rows ?? []) as Array<{ cells: Array<{ story: string }> }>)[1]?.cells[1]?.story;
    if (!story) throw new Error('cell story is missing');
    const paraId = engine.paragraphs(story)[0]!.paraId;
    const at = { story, paraId, offset: 1 };
    const fragment: DocxClipboardFragment = {
      paragraphs: [{ tables: [{
        tblPr: {},
        grid: [],
        rows: [{ trPr: {}, cells: [{
          tcPr: {},
          content: [
            { kind: 'text', text: 'nested', attributes: {} },
            { kind: 'pilcrow', properties: {}, attributes: {} },
          ],
        }] }],
      }], text: '' }],
    };
    const pasted = await client.edit(intent(++seq, version, 'pasteFragment', {
      selection: { anchor: at, focus: at },
      fragment,
    }));
    expect(pasted.outcomes[0]?.status).toBe('applied');
    const nested = engine.storySegments(story).filter((segment) => segment.kind === 'embed' && segment.embedKind === 'table');
    expect(nested).toHaveLength(1);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('paste refuses invalid payloads and read-only sessions without moving the version', async () => {
  const { client, engine } = await openTableWorker();
  try {
    let version = 0;
    let seq = 0;
    const before = engine.encodeStateVector();
    const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
    const invalid = await client.edit(intent(++seq, version, 'pasteFragment', {
      selection: { anchor: at, focus: at },
      fragment: { paragraphs: [] },
    }));
    expect(invalid.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    expect(invalid.version).toBe(version);
    expect(engine.encodeStateVector()).toEqual(before);
    expect(bodyTables(engine)).toBe(1);
    const locked = await client.edit(intent(++seq, version, 'setReadOnly', { readOnly: true }));
    expect(locked.outcomes[0]?.status).toBe('noop');
    const fragment: DocxClipboardFragment = {
      paragraphs: [{ text: 'x' }],
    };
    const refused = await client.edit(intent(++seq, version, 'pasteFragment', {
      selection: { anchor: at, focus: at },
      fragment,
    }));
    expect(refused.outcomes[0]).toMatchObject({ status: 'refused', reason: 'read-only' });
    expect(engine.encodeStateVector()).toEqual(before);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('a text-only fragment of 1000 paragraphs is accepted by the worker and one of 1001 is refused, as the offered options say', async () => {
  const { client, engine } = await openTableWorker();
  try {
    const version = 0;
    let seq = 0;
    const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
    const lines = (count: number): DocxClipboardFragment => ({ paragraphs: Array.from({ length: count }, () => ({ text: 'x' })) });
    const over = await client.edit(intent(++seq, version, 'pasteFragment', { selection: { anchor: at, focus: at }, fragment: lines(1001) }));
    expect(over.outcomes[0]).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    expect(over.version).toBe(version);
    const within = await client.edit(intent(++seq, version, 'pasteFragment', { selection: { anchor: at, focus: at }, fragment: lines(1000) }));
    expect(within.outcomes[0]?.status).toBe('applied');
  } finally {
    client.destroy();
  }
}, TIMEOUT);


for (const another of [false, true]) {
  test(`mixed picture paste into ${another ? 'another' : 'the same'} worker creates independent media and one undo step`, async () => {
    const source = await openTableWorker();
    const target = another ? await openTableWorker() : source;
    const data = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=';
    const images = (engine: typeof source.engine) => engine.storySegments('body').filter(segment => segment.kind === 'embed' && segment.embedKind === 'image');
    try {
      const freshParagraph = (engine: typeof source.engine) => {
        const last = engine.paragraphs('body').at(-1)!;
        const lastSpan = engine.geometryReader.locateParagraph('body', last.paraId);
        const split = engine.splitParagraph({ story: 'body', paraId: last.paraId, offset: lastSpan.end - lastSpan.start });
        return { story: 'body', paraId: split.secondParaId, offset: 0 };
      };
      const at = freshParagraph(source.engine);
      const typed = await source.client.edit(intent(1, 0, 'insertText', {
        selection: { anchor: at, focus: at }, text: 'abcd',
      }));
      expect(typed.outcomes[0]?.status).toBe('applied');
      const imageAt = { ...at, offset: 2 };
      const pictured = await source.client.edit(intent(2, typed.version, 'insertImage', {
        selection: { anchor: imageAt, focus: imageAt },
        image: { src: `data:image/png;base64,${data}`, alt: 'picture', width: 120, height: 60 },
      }));
      expect(pictured.outcomes[0]?.status).toBe('applied');
      let seq = another ? 0 : 2;
      const version = another ? 0 : pictured.version;
      const copy = await source.client.documentRead({ kind: 'clipboardSlice', selection: { anchor: at, focus: { ...at, offset: 5 } } });
      expect(copy.value.text).toBe('abcd');
      expect(copy.value.fragment).not.toBeNull();
      const destination = freshParagraph(target.engine);
      const destinationPara = target.engine.paragraphs('body').at(-1)!;
      const beforeImages = images(target.engine).length;
      const pasted = await target.client.edit(intent(++seq, version, 'pasteFragment', {
        selection: { anchor: destination, focus: destination }, fragment: copy.value.fragment!,
      }));
      expect(pasted.outcomes[0]?.status).toBe('applied');
      expect(images(target.engine)).toHaveLength(beforeImages + 1);
      const saved = await target.client.save({ comments: [] });
      const parts = unzipContainer(new Uint8Array(saved.bytes));
      const xml = new TextDecoder().decode(parts['word/document.xml']);
      const rels = new TextDecoder().decode(parts['word/_rels/document.xml.rels']);
      const types = new TextDecoder().decode(parts['[Content_Types].xml']);
      const ids = [...xml.matchAll(/<wp:docPr[^>]* id="([^"]+)"/g)].map(match => match[1]);
      const embeds = [...xml.matchAll(/r:embed="([^"]+)"/g)].map(match => match[1]!);
      expect(ids).toHaveLength(beforeImages + 1);
      expect(new Set(ids).size).toBe(ids.length);
      expect(embeds).toHaveLength(beforeImages + 1);
      expect(new Set(embeds).size).toBe(embeds.length);
      const mediaPaths = embeds.map(id => {
        const relationship = [...rels.matchAll(/<Relationship\b[^>]+>/g)].find(match => match[0].includes(`Id="${id}"`))?.[0];
        const path = /Target="([^"]+)"/.exec(relationship ?? '')?.[1];
        if (!path) throw new Error('Missing picture relationship');
        return path.startsWith('/') ? path.slice(1) : `word/${path}`;
      });
      expect(new Set(mediaPaths).size).toBe(mediaPaths.length);
      for (const path of mediaPaths) {
        expect(parts[path]).toEqual(new Uint8Array(Buffer.from(data, 'base64')));
        expect(types).toContain('image/png');
      }
      const reopenedWorker = startWorker(8402);
      const reopened = new ResidentEngineWorkerClient(reopenedWorker);
      try {
        await reopened.open(new Uint8Array(saved.bytes), { generation: 'clipboard-reopened' });
        const reopenedAt = { story: 'body', paraId: reopenedWorker.sessions[0]!.paragraphs('body').at(-1)!.paraId, offset: 0 };
        const read = await reopened.documentRead({ kind: 'clipboardSlice', selection: {
          anchor: reopenedAt, focus: { ...reopenedAt, offset: 5 },
        } });
        expect(read.value.text).toBe('abcd');
        expect(read.value.fragment?.paragraphs[0]?.inlines?.[1]).toMatchObject({ image: { src: `data:image/png;base64,${data}` } });
      } finally { reopened.destroy(); }
      const undone = await target.client.edit(intent(++seq, pasted.version, 'undo', {}));
      expect(undone.outcomes[0]?.status).toBe('applied');
      expect(images(target.engine)).toHaveLength(beforeImages);
      expect(target.engine.paragraphs('body').at(-1)!.text).toBe(destinationPara.text);
    } finally {
      source.client.destroy();
      if (another) target.client.destroy();
    }
  }, TIMEOUT);
}

test('replacePasteFragment after a remote update is refused, changes nothing, and a second choice is refused too', async () => {
  const { client, engine } = await openTableWorker();
  const remote = await createYrsSession({ clientId: 8432 });
  try {
    let version = 0;
    let seq = 0;
    const paragraphs = engine.paragraphs('body');
    const last = paragraphs[paragraphs.length - 1]!;
    const lastSpan = engine.geometryReader.locateParagraph('body', last.paraId);
    const split = engine.splitParagraph({ story: 'body', paraId: last.paraId, offset: lastSpan.end - lastSpan.start });
    const base = { story: 'body', paraId: split.secondParaId, offset: 0 };
    const texts = () => engine.paragraphs('body').map((paragraph) => paragraph.text);
    const boldText = () => engine.storySegments('body')
      .map((segment) => segment.kind === 'text' && segment.attributes.bold === true ? segment.text : '').join('');
    const pasted = await client.edit(intent(++seq, version, 'pasteFragment', {
      selection: { anchor: base, focus: base },
      fragment: { paragraphs: [{ text: 'BAR', runs: [{ text: 'BAR', format: { other: { bold: true } } }] }] },
    }));
    expect(pasted.outcomes[0]?.status).toBe('applied');
    version = pasted.version;
    const end = pasted.selection!.focus;
    remote.loadState(engine.encodeState());
    remote.insertText({ story: 'body', paraId: last.paraId, offset: 0 }, 'R');
    await client.applyRemoteUpdate(remote.encodeStateAsUpdate(engine.encodeStateVector()));
    expect(engine.paragraphs('body').find((paragraph) => paragraph.paraId === last.paraId)?.text).toBe('RSeed');
    const before = texts();
    expect(boldText()).toBe('BAR');
    for (const attempt of ['first', 'second']) {
      const replaced = await client.edit(intent(++seq, version, 'replacePasteFragment', {
        selection: { anchor: end, focus: end },
        fragment: { paragraphs: [{ text: 'BAR' }] },
        plain: true,
      }));
      expect({ attempt, outcome: replaced.outcomes[0] }).toMatchObject({ attempt, outcome: { status: 'refused', reason: 'paste-changed' } });
      expect(texts()).toEqual(before);
      expect(boldText()).toBe('BAR');
    }
  } finally {
    remote.destroy();
    client.destroy();
  }
}, TIMEOUT);

for (const variant of ['plain', 'merge'] as const) {
  test(`after ${variant === 'plain' ? 'keep text only' : 'merge formatting'} one undo returns to the document before the paste and redo brings the choice back`, async () => {
    const { client, engine } = await openTableWorker();
    try {
      let version = 0;
      let seq = 0;
      const paragraphs = engine.paragraphs('body');
      const atPara = paragraphs[paragraphs.length - 1]!;
      const atSpan = engine.geometryReader.locateParagraph('body', atPara.paraId);
      const at = { story: 'body', paraId: atPara.paraId, offset: atSpan.end - atSpan.start };
      const texts = () => engine.paragraphs('body').map((paragraph) => paragraph.text);
      const pastedBold = () => engine.storySegments('body')
        .flatMap((segment) => segment.kind === 'text' && segment.text.includes('Rich') ? [segment.attributes.bold === true] : []);
      const before = texts();
      const source: DocxClipboardFragment = { paragraphs: [{ text: 'Rich', runs: [{ text: 'Rich', format: { other: { bold: true } } }] }] };
      const pasted = await client.edit(intent(++seq, version, 'pasteFragment', { selection: { anchor: at, focus: at }, fragment: source }));
      expect(pasted.outcomes[0]?.status).toBe('applied');
      version = pasted.version;
      expect(pastedBold()).toEqual([true]);
      const end = pasted.selection!.focus;
      const replaced = await client.edit(intent(++seq, version, 'replacePasteFragment', {
        selection: { anchor: end, focus: end },
        ...(variant === 'plain'
          ? { fragment: { paragraphs: [{ text: 'Rich' }] }, plain: true as const }
          : { fragment: { paragraphs: [{ text: 'Rich', runs: [{ text: 'Rich', format: { other: { bold: true } } }] }] }, merge: true as const }),
      }));
      expect(replaced.outcomes[0]?.status).toBe('applied');
      version = replaced.version;
      const chosen = texts();
      expect(chosen).toContain('SeedRich');
      expect(pastedBold()).toEqual([variant === 'merge']);
      const undone = await client.edit(intent(++seq, version, 'undo', {}));
      expect(undone.outcomes[0]?.status).toBe('applied');
      version = undone.version;
      expect(texts()).toEqual(before);
      expect(pastedBold()).toEqual([]);
      const redone = await client.edit(intent(++seq, version, 'redo', {}));
      expect(redone.outcomes[0]?.status).toBe('applied');
      expect(texts()).toEqual(chosen);
      expect(pastedBold()).toEqual([variant === 'merge']);
    } finally {
      client.destroy();
    }
  }, TIMEOUT);
}

async function untimedTextAndTablePaste(opened: Awaited<ReturnType<typeof openTableWorker>>) {
  const { client, engine } = opened;
  const paragraphs = engine.paragraphs('body');
  const last = paragraphs[paragraphs.length - 1]!;
  const copy = await client.documentRead({
    kind: 'clipboardSlice',
    selection: {
      anchor: { story: 'body', paraId: paragraphs[0]!.paraId, offset: 0 },
      focus: { story: 'body', paraId: last.paraId, offset: last.text.length },
    },
  });
  const table: DocxTableFragment | undefined = copy.value.fragment?.paragraphs[0]?.tables?.[0];
  expect(table).toBeDefined();
  const fragment: DocxClipboardFragment = { paragraphs: [
    { text: 'pre', runs: [{ text: 'pre', format: { other: { bold: true } } }] },
    { tables: [table!], text: 'post' },
  ] };
  const atPara = engine.paragraphs('body').at(-1)!;
  const atSpan = engine.geometryReader.locateParagraph('body', atPara.paraId);
  const at = { story: 'body', paraId: atPara.paraId, offset: atSpan.end - atSpan.start };
  const before = { texts: engine.paragraphs('body').map((paragraph) => paragraph.text), tables: bodyTables(engine) };
  let clock = Date.now();
  const now = spyOn(Date, 'now').mockImplementation(() => (clock += 1000));
  const pasted = await client.edit(intent(1, 0, 'pasteFragment', { selection: { anchor: at, focus: at }, fragment }))
    .finally(() => { now.mockRestore(); });
  expect(pasted.outcomes[0]?.status).toBe('applied');
  expect(bodyTables(engine)).toBe(before.tables + 1);
  return { before, at, pasted };
}

test('a paste of text and a table without an input time is one undo step even when the clock moves between its writes', async () => {
  const opened = await openTableWorker();
  const { client, engine } = opened;
  try {
    const { before, pasted } = await untimedTextAndTablePaste(opened);
    const undone = await client.edit(intent(2, pasted.version, 'undo', {}));
    expect(undone.outcomes[0]?.status).toBe('applied');
    expect({ texts: engine.paragraphs('body').map((paragraph) => paragraph.text), tables: bodyTables(engine) }).toEqual(before);
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('keep text only after a paste of text and a table without an input time holds the pasted text exactly once', async () => {
  const opened = await openTableWorker();
  const { client, engine } = opened;
  try {
    const { before, at, pasted } = await untimedTextAndTablePaste(opened);
    const replaced = await client.edit(intent(2, pasted.version, 'replacePasteFragment', {
      selection: { anchor: at, focus: pasted.selection!.focus },
      fragment: { paragraphs: [{ text: 'pre' }, { text: 'post' }] },
      plain: true,
    }));
    expect(replaced.outcomes[0]?.status).toBe('applied');
    const body = engine.paragraphs('body').map((paragraph) => paragraph.text).join('\n');
    expect({ pre: body.split('pre').length - 1, post: body.split('post').length - 1, tables: bodyTables(engine) })
      .toEqual({ pre: 1, post: 1, tables: before.tables });
  } finally {
    client.destroy();
  }
}, TIMEOUT);

test('a clipboard PNG without surrounding text or dimensions survives save and reopen', async () => {
  const { client, engine } = await openTableWorker();
  const next = startWorker(8402);
  const reopened = new ResidentEngineWorkerClient(next);
  try {
    const at = { story: 'body', paraId: engine.paragraphs('body').at(-1)!.paraId, offset: 0 };
    const src = `data:image/png;base64,${PICTURE}`;
    const pasted = await client.edit(intent(1, 0, 'pasteFragment', {
      selection: { anchor: at, focus: at },
      fragment: { paragraphs: [{ text: '', inlines: [{ image: { src } }] }] },
    }));
    expect(pasted.outcomes[0]?.status).toBe('applied');
    const saved = await client.save({ comments: [] });
    const bytes = new Uint8Array(saved.bytes);
    const parts = unzipContainer(bytes);
    expect(new TextDecoder().decode(parts['word/document.xml'])).toContain('r:embed=');
    expect(Object.keys(parts).some(path => path.startsWith('word/media/') &&
      Buffer.from(parts[path]).toString('base64') === PICTURE)).toBe(true);
    await reopened.open(bytes, { generation: 'reopened-picture' });
    expect(next.sessions[0]!.storySegments('body').some(segment =>
      segment.kind === 'embed' && segment.embedKind === 'image')).toBe(true);
  } finally {
    reopened.destroy();
    client.destroy();
  }
}, TIMEOUT);
