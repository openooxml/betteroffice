import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadOpcWasm } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { openPages, sectionPages } from './__fixtures__/sectionPages';
import { createYrsSession, saveYrsDocx } from './index';
import { closeCommandEngines, openCommandEngine, TIMEOUT } from './residentCommandTestSupport';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(closeCommandEngines);

const pagesOf = async (file: Uint8Array) => {
  const reader = await openPages(start, file, undefined, 9509);
  try { return await reader.pages(); } finally { reader.session.dispose(); }
};

for (const shared of [false, true]) for (const [name, page] of [['first', 0], ['middle', 2], ['last', 4]] as const)
  test(`the ${name} section has the page size a program gives it, on the page of who ran it${shared ? ', of everybody else' : ''} and in the file`, async () => {
    const bytes = sectionPages([{ default: 'H0' }, {}, { default: 'H2' }]), server = await createYrsSession({ clientId: 9500 });
    server.openDocx(bytes.slice(), true);
    const people = [await openPages(start, bytes, shared ? server.encodeState().slice() : undefined)];
    try {
      if (shared) people.push(await openPages(start, bytes, server.encodeState().slice(), 9502));
      const [writer, ...others] = people, before = await writer!.pages();
      const expected = before.map((text, at) => at === page || at === page + 1 ? text.replace(/^\d+/, '14370') : text);
      await writer!.act('applyEdits', { request: { expectVersion: writer!.version(), steps: [{ op: 'setSectionProperties', section: await writer!.sectionOf(page), properties: { pageHeight: 14370 } }] } });
      expect(await writer!.pages()).toEqual(expected);
      if (shared) {
        server.applyUpdate(writer!.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
        for (const other of others) await other.session.submit('applyRemoteUpdate', { update: server.encodeStateAsUpdate(other.engine.encodeStateVector()).slice().buffer }, { lane: 'collab', fence: true }).ack;
        for (const other of others) expect(await other.pages()).toEqual(expected);
        expect(await pagesOf((await saveYrsDocx(server)).bytes)).toEqual(expected);
      }
      for (const person of people) expect(await pagesOf(await person.file())).toEqual(expected);
      await writer!.act('undo');
      expect(await writer!.pages()).toEqual(before);
    } finally { for (const { session } of people) session.dispose(); server.destroy(); }
  }, TIMEOUT);

for (const kind of ['nextPage', 'evenPage', 'continuous'] as const) for (const [then, height, properties] of [
  ['', 15840], [' and another page size behind it', 14370, { pageHeight: 14370 }], [' and turned pages behind it', 12240, { orientation: 'landscape' }],
] as const) test(`a ${kind} break a program puts into the first section${then} leaves every other page as it is`, async () => {
  const { engine, session, act, version, pages, names, numbers, file } = await openPages(start, sectionPages([{ default: 'H0', unread: '<w:pgNumType w:start="5"/>' }, { default: 'H1' }, { default: 'H2' }]));
  try {
    const before = await pages(), [first, last] = engine.paragraphs('body'), step = (one: object) => act('applyEdits', { request: { expectVersion: version(), steps: [one] } });
    await step({ op: 'insertSectionBreakAfter', target: { story: 'body', paraId: first!.paraId }, kind });
    if (properties) await step({ op: 'setSectionProperties', section: last!.paraId, properties });
    expect(await pages()).toEqual(before.map((text, at) => at === 1 ? `${height} | H0 | b0` : text));
    expect((await numbers())[0]).toBe(5);
    expect(await names()).toHaveLength(4);
    expect(await pagesOf(await file())).toEqual(await pages());
  } finally { session.dispose(); }
}, TIMEOUT);

const PROGRAM = 'a program gives the first section another page size', MARGIN = 'the first section gets another margin', ENTER = 'Enter in the line that closes the first section';
for (const [mark, how] of [['DRAFT', PROGRAM], ['DRAFT', MARGIN], ['DRAFT', ENTER], ['[picture]', PROGRAM], ['[picture]', ENTER]] as const) test(`a watermark (${mark}) stands where it stood, and not on the blank page before an even page, after ${how}`, async () => {
  const { engine, session, submit, act, version, sectionOf, pages, file } = await openPages(start, sectionPages([{}, { default: 'H1', starts: 'evenPage', watermark: mark }]));
  try {
    const before = await pages(), height = how === PROGRAM ? 14370 : 15840;
    expect(before[2]).toBe('15840 | - | ');
    if (mark === 'DRAFT') expect(before.slice(3)).toEqual(['15540 | H1 | DRAFTa1', '15540 | H1 | DRAFTb1']);
    if (how === MARGIN) await act('setSectionMargins', { section: await sectionOf(0), margins: { marginLeft: 1700 }, expectVersion: version() });
    else if (how === PROGRAM) await act('applyEdits', { request: { expectVersion: version(), steps: [{ op: 'setSectionProperties', section: await sectionOf(0), properties: { pageHeight: height } }] } });
    else {
      const end = { story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: engine.paragraphs('body')[1]!.text.length };
      await submit('select', { selection: { anchor: end, focus: end } });
      await act('paragraphBreak');
    }
    const expected = [`${height} | - | a0`, `${height} | - | b0`, `${height} | - | `, ...before.slice(3)];
    expect(await pages()).toEqual(expected);
    expect(await pagesOf(await file())).toEqual(expected);
  } finally { session.dispose(); }
}, TIMEOUT);

const UNDO = 'a page size a program gives it and Undo', BEHIND = 'Enter behind its last line', JOIN = 'Backspace at the start of the next one';
for (const shared of [false, true]) for (const how of [BEHIND, JOIN, PROGRAM, UNDO, MARGIN]) test(`an app reads the pages${shared ? ' of a shared document' : ''} as the file has them after ${how}`, async () => {
  const bytes = sectionPages([{ default: 'H0' }, {}]), server = await createYrsSession({ clientId: 9500 });
  server.openDocx(bytes.slice(), true);
  const { engine, session, submit, act, version, sectionOf, pages, names, exported, file } = await openPages(start, bytes, shared ? server.encodeState().slice() : undefined);
  const read = async (from: typeof exported) => { const answer = await from(); return answer.ok ? answer.content.layout.pages : answer.failure; };
  try {
    const before = await names(), [, end, next] = engine.paragraphs('body'), at = how === BEHIND ? { story: 'body', paraId: end!.paraId, offset: end!.text.length } : { story: 'body', paraId: next!.paraId, offset: 0 };
    if (how === BEHIND || how === JOIN) { await submit('select', { selection: { anchor: at, focus: at } }); await act(how === BEHIND ? 'paragraphBreak' : 'deleteBackward'); }
    else if (how === MARGIN) await act('setSectionMargins', { section: await sectionOf(0), margins: { marginLeft: 1700 }, expectVersion: version() });
    else await act('applyEdits', { request: { expectVersion: version(), steps: [{ op: 'setSectionProperties', section: await sectionOf(0), properties: { pageHeight: 14370 } }] } });
    if (how === UNDO) await act('undo');
    if (how !== PROGRAM && how !== MARGIN) expect(await names()).toEqual(before);
    const again = await openPages(start, await file(), undefined, 9509), told = await read(exported);
    try { expect(told).toEqual(await read(again.exported)); } finally { again.session.dispose(); }
    expect((await pages()).map(text => parseInt(text))).toEqual(how === PROGRAM ? [14370, 14370, 15540, 15540] : how === JOIN ? [15840, 15840, 15540] : [15840, 15840, 15540, 15540]);
    expect(told).toMatchObject((await pages()).map(text => ({ size: { height: parseInt(text) / 15 } })));
  } finally { session.dispose(); server.destroy(); }
}, TIMEOUT);

for (const ends of [true, false]) test(`the pages keep the paper they were opened on after a program's page size ${ends ? 'in a text that ends in a section break' : 'when the break of another section goes'}`, async () => {
  const { engine, session, submit, act, version, pages } = await openPages(start, sectionPages([{ default: 'H0' }, { default: 'H1' }, { default: 'H2' }], { ends }));
  try {
    const before = (await pages()).map(text => parseInt(text)), [, b0, , b1] = engine.paragraphs('body');
    expect(before).toEqual([15840, 15840, 15540, 15540, 15240, 15240, ...(ends ? [15240] : [])]);
    await act('applyEdits', { request: { expectVersion: version(), steps: [{ op: 'setSectionProperties', section: b0!.paraId, properties: { pageHeight: 14370 } }] } });
    if (!ends) {
      await submit('select', { selection: { anchor: { story: 'body', paraId: b0!.paraId, offset: 0 }, focus: { story: 'body', paraId: b1!.paraId, offset: 0 } } });
      await act('deleteBackward');
    }
    expect((await pages()).map(text => parseInt(text))).toEqual(ends ? before : [15840, 15840, 15240, 15240]);
  } finally { session.dispose(); }
}, TIMEOUT);

for (const count of [2, 3]) test(`a margin of the end shows on the page behind a section break that ends a text of ${count} sections`, async () => {
  const { session, act, version, lefts } = await openPages(start, sectionPages([{ default: 'H0' }, { default: 'H1' }, { default: 'H2' }].slice(0, count), { ends: true }));
  try {
    const before = await lefts();
    expect(before).toEqual(Array(count * 2 + 1).fill(1440));
    await act('setSectionMargins', { section: 'final', margins: { marginLeft: 2880 }, expectVersion: version() });
    expect(await lefts()).toEqual([...before.slice(0, -1), 2880]);
  } finally { session.dispose(); }
}, TIMEOUT);

for (const how of ['plain', 'bold', 'suggested'] as const) test(`typing over ${how} text and deleting it reads no line anew after a page size a program gives`, async () => {
  const { engine, session, submit, act, version, sectionOf, pages } = await openPages(start, sectionPages([{ default: 'H0' }, { default: 'H1' }]));
  const own = engine.paragraphs, at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 2 }, suggesting = how === 'suggested' ? { suggesting: { name: 'Ada', date: '2026-01-01' } } : {};
  try {
    await act('applyEdits', { request: { expectVersion: version(), steps: [{ op: 'setSectionProperties', section: await sectionOf(0), properties: { pageHeight: 14370 } }] } });
    await submit('select', { selection: { anchor: at, focus: at } });
    if (how === 'bold') await submit('toggleMark', { mark: { type: 'bold' } });
    await act('insertText', { text: 'k', ...suggesting });
    let read = 0;
    engine.paragraphs = (...args) => { read += 1; return own(...args); };
    await act('insertText', { text: 'ka', replaceBefore: 'k', ...suggesting });
    await act('insertText', { text: 'kan', replaceBefore: 'ka', ...suggesting });
    await act('deleteBackward', suggesting);
    expect(read).toBe(0);
    expect((await pages()).slice(0, 2)).toEqual(['14370 | H0 | a0ka', '14370 | H0 | b0']);
  } finally { engine.paragraphs = own; session.dispose(); }
}, TIMEOUT);

test('a page size a listener sets while text is typed over shows at once', async () => {
  const { engine, session, submit, act, version, pages } = await openPages(start, sectionPages([{ default: 'H0' }, { default: 'H1' }, { default: 'H2' }]));
  const [first, end, , middle] = engine.paragraphs('body'), at = { story: 'body', paraId: first!.paraId, offset: 2 }, mark = { paraId: end!.paraId, offset: 0 };
  try {
    await act('applyEdits', { request: { expectVersion: version(), steps: [{ op: 'setSectionProperties', section: middle!.paraId, properties: { pageHeight: 14370 } }] } });
    await submit('select', { selection: { anchor: at, focus: at } });
    await act('insertText', { text: 'k' });
    const stop = engine.onUpdate(() => {
      stop();
      engine.setParagraphAttrs({ story: 'body', start: mark, end: mark }, { other: { sectPr: { ...end!.properties.sectPr as object, pageHeight: 13370 } } });
    });
    await act('insertText', { text: 'ka', replaceBefore: 'k' });
    expect(await pages()).toEqual(['13370 | H0 | a0ka', '13370 | H0 | b0', '14370 | H1 | a1', '14370 | H1 | b1', '15240 | H2 | a2', '15240 | H2 | b2']);
  } finally { session.dispose(); }
}, TIMEOUT);
