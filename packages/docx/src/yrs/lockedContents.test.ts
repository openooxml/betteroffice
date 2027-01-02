import { afterEach, expect, test } from 'bun:test';
import { createYrsSession, type YrsSession, type YrsStoryRange } from './index';
import { isTransferResult } from '../../../../shared/office-session/protocol';
import { createResidentCollaboration } from './residentCollaboration';
import { createResidentDocxCommandHooks, staysAtCaret } from './residentCommandActions';
import { createResidentCommandHost } from './residentCommandHost';
import type { DocxCommandIntent, DocxCommandKind, DocxCommandPayloads } from './residentCommandProtocol';
import {
  TIMEOUT, closeCommandEngines, command, execute, openCommandEngine, selection, snapshot, storyRange,
} from './residentCommandTestSupport';

const sessions: YrsSession[] = [];
afterEach(() => {
  closeCommandEngines();
  for (const session of sessions.splice(0)) session.destroy();
});

const paragraph = (text: string) => `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const table = (text: string) => '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>' +
  `${paragraph(text)}</w:tc></w:tr></w:tbl>`;
const control = (properties: string, content: string) =>
  `<w:sdt><w:sdtPr>${properties}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const field = control('<w:id w:val="11"/>', paragraph('Field words') + table('Field cell'));
const inside = paragraph('Beside words') + table('Locked cell') + field + paragraph('Behind words');
const areas = (lock: string): Record<string, string> => ({
  control: control(`<w:id w:val="9"/>${lock}`, inside),
  group: control(`<w:id w:val="9"/>${lock}<w:group/>`, inside),
  section: control(`<w:id w:val="9"/>${lock}<w15:repeatingSection ${W15}/>`,
    control(`<w:id w:val="10"/><w15:repeatingSectionItem ${W15}/>`, inside)),
});
const LOCKED = ['contentLocked', 'sdtContentLocked'].map((lock) => `<w:lock w:val="${lock}"/>`);
const PICTURE = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const ADA = { name: 'Ada', date: '2026-01-01T00:00:00Z' };

function find(source: Pick<YrsSession, 'storyIds' | 'paragraphs'>, text: string): { story: string; paraId: string } {
  for (const story of source.storyIds()) for (const entry of source.paragraphs(story)) {
    if (entry.text === text) return { story, paraId: entry.paraId };
  }
  throw new Error(`${text} missing`);
}

async function arm(lock: string, area = 'control') {
  const opened = await openCommandEngine([], { bodyXml: paragraph('Before') + areas(lock)[area]! + paragraph('After') });
  const at = (text: string) => find({
    storyIds: () => opened.engine.geometryReader.storyIds(), paragraphs: (story) => opened.engine.paragraphs(story),
  }, text);
  return { opened, at };
}

const WRITES: { [K in DocxCommandKind]?: DocxCommandPayloads[K] } = {
  insertText: { text: 'x' }, replaceSelection: { text: 'x' }, deleteBackward: {}, deleteForward: {},
  paragraphBreak: {}, lineBreak: {}, toggleMark: { mark: { type: 'bold' } }, clearFormatting: {},
  setParagraphAttrs: { attrs: { alignment: 'center' } }, changeIndent: { direction: 'increase' },
  insertTable: { rows: 1, columns: 1 },
  insertImage: { image: { src: PICTURE, alt: 'picture', width: 40, height: 20 } },
  pasteFragment: { fragment: { paragraphs: [{ text: 'pasted', runs: [{ text: 'pasted' }] }] } },
};

test('every command leaves locked contents as they are and changes an open field in them', async () => {
  for (const area of Object.keys(areas(''))) {
    for (const [kind, payload] of Object.entries(WRITES) as [DocxCommandKind, object][]) {
      const { opened, at } = await arm(LOCKED[0]!, area);
      for (const text of ['Beside words', 'Locked cell', 'Behind words']) {
        const { story, paraId } = at(text);
        // The field stands in front of the last of them, in its first two places.
        const selected = selection(paraId, 3, 5, story);
        opened.state.selection = selected;
        const before = snapshot(opened);
        const result = execute(opened, command(opened, kind, { ...payload, selection: selected } as never));
        expect([area, kind, text, result]).toEqual([area, kind, text,
          expect.objectContaining({ status: 'refused', reason: 'locked-target', selection: expect.objectContaining(selected) })]);
        expect(snapshot(opened)).toEqual(before);
      }
      for (const text of ['Field cell', 'Field words']) {
        const { story, paraId } = at(text);
        const payloadHere = { ...payload, selection: selection(paraId, 1, 3, story) };
        expect([area, kind, text, execute(opened, command(opened, kind, payloadHere as never)).status])
          .toEqual([area, kind, text, 'applied']);
      }
      closeCommandEngines();
    }
  }
}, TIMEOUT * 3);

/** Whether the letters of the paragraph `text` carry `key`. */
function carries(opened: Awaited<ReturnType<typeof openCommandEngine>>, text: string, key: string): boolean {
  const reader = { storyIds: () => opened.engine.geometryReader.storyIds(), paragraphs: (story: string) => opened.engine.paragraphs(story) };
  const segment = opened.engine.storySegments(find(reader, text).story).find((entry) => entry.kind === 'text' && entry.text === text);
  return segment?.kind === 'text' && segment.attributes[key] != null;
}

test('a format over a selection changes its open text, says that it left some out, and a second press takes it off', async () => {
  const OPEN = ['Before', 'Field words', 'Field cell', 'After'], HELD = ['Beside words', 'Locked cell', 'Behind words'];
  const italic = { type: 'italic' } as const;
  const formats: [DocxCommandKind, object, string, boolean][] = [
    ['toggleMark', { mark: italic }, 'italic', true], ['toggleStrike', {}, 'strike', true],
    ['formatSelection', { delta: { italic: true } }, 'italic', false], ['toggleMark', { mark: { type: 'fontSize', value: 20 } }, 'fontSize', false],
  ];
  for (const lock of ['', '<w:lock w:val="sdtLocked"/>', ...LOCKED]) for (const area of Object.keys(areas(''))) {
    for (const [kind, payload, key, toggles] of formats) {
      const { opened, at } = await arm(lock, area);
      const across = { anchor: { ...at('Before'), offset: 0 }, focus: { ...at('After'), offset: opened.engine.geometryReader.paragraphSpans('body').at(-1)!.length } };
      const held = LOCKED.includes(lock) ? HELD : [], open = [...OPEN, ...(held.length ? [] : HELD)];
      const press = () => execute(opened, command(opened, kind, { ...payload, selection: across } as never));
      const first = press();
      expect([lock, area, kind, first.status, first.reason]).toEqual([lock, area, kind, 'applied', held.length ? 'locked-target' : undefined]);
      expect(open.map((text) => carries(opened, text, key))).toEqual(open.map(() => true));
      expect(held.map((text) => carries(opened, text, key))).toEqual(held.map(() => false));
      if (!toggles) { closeCommandEngines(); continue; }
      expect(first.editState?.effectiveFormatting).toMatchObject({ [key]: true });
      opened.engine.addUndoBoundary();
      expect(press().status).toBe('applied');
      expect([...open, ...held].filter((text) => carries(opened, text, key))).toEqual([]);
      expect(execute(opened, command(opened, 'undo', {})).status).toBe('applied');
      expect(open.every((text) => carries(opened, text, key))).toBe(true);
      closeCommandEngines();
    }
  }
}, TIMEOUT * 3);

test('a format over locked contents reaches the open control in them, and the buttons show its text', async () => {
  const { opened, at } = await arm(LOCKED[0]!);
  const { story, paraId } = at('Beside words');
  const last = at('Behind words');
  const inside = { anchor: { story, paraId, offset: 0 }, focus: { story, paraId: last.paraId, offset: 3 } };
  for (const on of [true, false]) {
    const result = execute(opened, command(opened, 'toggleMark', { mark: { type: 'italic' }, selection: inside }));
    expect(result).toMatchObject({ status: 'applied', reason: 'locked-target', editState: { effectiveFormatting: { italic: on } } });
    expect(['Beside words', 'Locked cell', 'Field words', 'Field cell', 'Behind words'].map((text) => carries(opened, text, 'italic')))
      .toEqual([false, false, on, on, false]);
  }
  const centred = execute(opened, command(opened, 'setParagraphAttrs', { attrs: { alignment: 'center' }, selection: inside }));
  expect(centred).toMatchObject({ status: 'applied', reason: 'locked-target' });
  const alignment = (text: string) => opened.engine.paragraphs(at(text).story).find((entry) => entry.text === text)!.properties.alignment ?? null;
  expect(['Beside words', 'Field words', 'Behind words'].map(alignment)).toEqual([null, 'center', null]);
});

const cellOf = (content: string) => `<w:tc><w:tcPr/>${content}</w:tc>`;
const rowOf = (...cells: string[]) =>
  `<w:tbl><w:tblGrid>${'<w:gridCol w:w="4000"/>'.repeat(cells.length)}</w:tblGrid><w:tr>${cells.map(cellOf).join('')}</w:tr></w:tbl>`;
const plain = (text: string) => `<w:p>${text && `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`;
const FORMATS: [DocxCommandKind, object, string][] = [
  ['toggleMark', { mark: { type: 'italic' } }, 'italic'], ['toggleStrike', {}, 'strike'], ['formatSelection', { delta: { italic: true } }, 'italic'],
  ['toggleMark', { mark: { type: 'fontSize', value: 20 } }, 'fontSize'],
];

test('selected cells of which one holds only locked text take a format in the others, in a shared document too', async () => {
  for (const lock of LOCKED) for (const lockedFirst of [false, true]) for (const collaboration of [false, true]) for (const [kind, payload, key] of FORMATS) {
    const label = plain('Label'), value = control(`<w:id w:val="9"/>${lock}`, plain('Value')) + plain('');
    const opened = await openCommandEngine([], { bodyXml: plain('Before') + (lockedFirst ? rowOf(value, label) : rowOf(label, value)) + plain('After') });
    const reader = { storyIds: () => opened.engine.geometryReader.storyIds(), paragraphs: (at: string) => opened.engine.paragraphs(at) };
    const init = { session: 'd1-worker', incarnation: 1, epoch: 1, readOnly: false,
      fonts: [], layoutInput: '{}', layoutWithRegions: true, layoutRevision: 1, extras: '{}' };
    const host = createResidentCommandHost({ init, registry: { handlers: {}, policies: {} }, hooks: {
      ...createResidentDocxCommandHooks(opened.engine, init, { collaboration } as never),
      frame: ({ coversThroughSeq }) => ({ coversThroughSeq, revision: coversThroughSeq + 1, payload: {
        frame: new ArrayBuffer(0), caret: { frameEpoch: coversThroughSeq + 1, caretRect: null }, layoutRevision: 1,
      } }),
      snapshot: () => opened.engine.encodeState(),
    } });
    await host.initial();
    let version = 0;
    const send = async (seq: number, sent: DocxCommandKind, body: object) => {
      const intent = { session: 'd1-worker', incarnation: 1, seq, basis: { epoch: 1, version }, kind: sent, payload: body } as DocxCommandIntent;
      host.policy(intent);
      const reply = await host.handler(undefined, intent);
      const { status, reason } = (isTransferResult(reply) ? reply.value : reply).outcomes[0]!;
      if (status === 'applied') version += 1;
      return [kind, lockedFirst, status, reason];
    };
    const { story, paraId } = find(reader, 'Label');
    await send(1, 'select', { selection: selection(paraId, 5, 5, story) });
    opened.engine.setCellSelection({ anchor: { story: 'body', tableIndex: 0, row: 0, column: 0 }, head: { story: 'body', tableIndex: 0, row: 0, column: 1 } });
    expect(await send(2, kind, payload)).toEqual([kind, lockedFirst, 'applied', 'locked-target']);
    expect([carries(opened, 'Label', key), carries(opened, 'Value', key)]).toEqual([true, false]);
    opened.engine.clearCellSelection();
    expect(await send(3, 'insertText', { text: '!', selection: selection(paraId, 5, 5, story) })).toEqual([kind, lockedFirst, 'applied', undefined]);
    expect(opened.engine.paragraphs(story)[0]!.text).toBe('Label!');
    closeCommandEngines();
  }
}, TIMEOUT * 2);

test('a format between two lines over locked text keeps it, and never stops half way', async () => {
  for (const lock of LOCKED) for (const [before, after] of [['', ''], ['Before', 'After'], ['', 'After']] as const) for (const [kind, payload, key] of FORMATS) {
    const opened = await openCommandEngine([], { bodyXml: plain('Top') + plain(before) + control(`<w:id w:val="9"/>${lock}`, plain('Value')) + plain(after) });
    const spans = opened.engine.geometryReader.paragraphSpans('body');
    const over = { anchor: { story: 'body', paraId: spans[1]!.paraId, offset: spans[1]!.length }, focus: { story: 'body', paraId: spans[2]!.paraId, offset: 1 } };
    const result = execute(opened, command(opened, kind, { ...payload, selection: over } as never));
    expect([kind, before, after, result.reason]).toEqual([kind, before, after, 'locked-target']);
    expect(['applied', 'noop']).toContain(result.status);
    expect(carries(opened, 'Value', key)).toBe(false);
    expect(execute(opened, command(opened, 'insertText', { text: '!', selection: selection(spans[0]!.paraId, 3) })).status).toBe('applied');
    closeCommandEngines();
  }
}, TIMEOUT * 2);

test('an open control that holds only a table takes a format inside a locked one', async () => {
  for (const lock of LOCKED) for (const [kind, payload, key] of FORMATS) {
    const field = control('<w:id w:val="10"/>', rowOf(plain('Cell')));
    const opened = await openCommandEngine([], { bodyXml: plain('Before') + control(`<w:id w:val="9"/>${lock}`, plain('Locked') + field + plain('End')) + plain('After') });
    const reader = { storyIds: () => opened.engine.geometryReader.storyIds(), paragraphs: (at: string) => opened.engine.paragraphs(at) };
    const from = find(reader, 'Locked'), to = find(reader, 'End');
    const inside = { anchor: { ...from, offset: 0 }, focus: { ...to, offset: 3 } };
    expect(execute(opened, command(opened, kind, { ...payload, selection: inside } as never))).toMatchObject({ status: 'applied', reason: 'locked-target' });
    expect(['Locked', 'Cell', 'End'].map((text) => carries(opened, text, key))).toEqual([false, true, false]);
    closeCommandEngines();
  }
}, TIMEOUT);

test('the open cells of a locked table come in the order of its rows', async () => {
  const names = Array.from({ length: 12 }, (_, row) => `Row ${row}`);
  const rows = names.map((name, row) => `<w:tr>${cellOf(control(`<w:id w:val="${row + 20}"/>`, plain(name)) + plain(''))}</w:tr>`).join('');
  const opened = await openCommandEngine([], { bodyXml: plain('Before') + control(`<w:id w:val="9"/>${LOCKED[0]}`,
    plain('First') + `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>` + plain('Last')) + plain('After') });
  const reader = { storyIds: () => opened.engine.geometryReader.storyIds(), paragraphs: (at: string) => opened.engine.paragraphs(at) };
  const from = find(reader, 'First'), to = find(reader, 'Last');
  const parts = opened.engine.openParts({ story: from.story, start: { paraId: from.paraId, offset: 0 }, end: { paraId: to.paraId, offset: 4 } });
  expect(parts.map(({ story }) => opened.engine.paragraphs(story)[0]!.text)).toEqual(names);
}, TIMEOUT);

test('bullets over selected cells in locked contents reach the open control in one, and make no list when there is none', async () => {
  for (const lock of LOCKED) for (const field of [true, false]) {
    const first = `${field ? control('<w:id w:val="11"/>', paragraph('Field words')) : ''}${paragraph('Locked cell')}`;
    const opened = await openCommandEngine([], { bodyXml: paragraph('Before') + control(`<w:id w:val="9"/>${lock}`,
      rowOf(first, paragraph('Other cell'))) });
    const reader = { storyIds: () => opened.engine.geometryReader.storyIds(), paragraphs: (at: string) => opened.engine.paragraphs(at) };
    const caret = find(reader, field ? 'Field words' : 'Locked cell');
    execute(opened, command(opened, 'select', { selection: selection(caret.paraId, 2, 2, caret.story) }));
    const table = { story: find(reader, 'Other cell').story.replace(/:t0:r0c1$/, ''), tableIndex: 0 };
    opened.engine.setCellSelection({ anchor: { ...table, row: 0, column: 0 }, head: { ...table, row: 0, column: 1 } });
    const before = snapshot(opened);
    const listed = () => ['Field words', 'Locked cell', 'Other cell'].filter((text) => reader.storyIds().some((story) =>
      reader.paragraphs(story).some((entry) => entry.text === text && entry.properties.numPr != null)));
    const result = execute(opened, command(opened, 'toggleList', { kind: 'bullet' }));
    if (field) {
      expect(result).toMatchObject({ status: 'applied', reason: 'locked-target' });
      expect(listed()).toEqual(['Field words']);
    } else {
      expect(result).toMatchObject({ status: 'refused', reason: 'locked-target' });
      expect(snapshot(opened)).toEqual(before);
    }
    closeCommandEngines();
  }
}, TIMEOUT);

test('after a refused command the next letter stands where the caret was', async () => {
  for (const [kind, payload] of Object.entries(WRITES) as [DocxCommandKind, object][]) {
    const { opened, at } = await arm(LOCKED[0]!);
    const before = at('Before'), locked = at('Beside words');
    execute(opened, command(opened, 'select', { selection: selection(before.paraId, 2) }));
    const refused = execute(opened, command(opened, kind, { ...payload, selection: selection(locked.paraId, 1, 3, locked.story) } as never));
    expect([kind, refused.status]).toEqual([kind, 'refused']);
    expect([kind, execute(opened, command(opened, 'insertText', { text: '!' })).status]).toEqual([kind, 'applied']);
    expect([kind, opened.engine.paragraphs('body')[0]!.text]).toEqual([kind, 'Be!fore']);
    expect([kind, at('Beside words').paraId]).toEqual([kind, locked.paraId]);
    closeCommandEngines();
  }
}, TIMEOUT);

type AtALock = { payload: object; cell?: true; versioned?: true };
/**
 * Every command: one that is given at the caret and leaves it there, with how it is sent in locked contents, in a line or in a
 * cell; `elsewhere` for one that takes the caret to another place; `target` for one that names what it changes; or `free` for
 * one that changes no contents. Only the first lets what is behind it go on.
 */
const AT_A_LOCK: { [K in DocxCommandKind]: AtALock | 'elsewhere' | 'target' | 'free' } = {
  insertText: { payload: { text: 'x' } }, replaceSelection: { payload: { text: 'x' } }, deleteBackward: { payload: {} }, deleteForward: { payload: {} },
  paragraphBreak: { payload: {} }, lineBreak: { payload: {} }, insertPageBreak: { payload: {} }, insertSectionBreak: { payload: { type: 'nextPage' } },
  toggleMark: { payload: { mark: { type: 'bold' } } }, toggleStrike: { payload: {} }, clearFormatting: { payload: {} },
  formatSelection: { payload: { delta: { italic: true } } }, formatRange: { payload: { delta: { italic: true } } },
  setParagraphAttrs: { payload: { attrs: { alignment: 'center' } } }, applyParagraphStyle: { payload: { styleId: 'Heading1' } },
  toggleList: { payload: { kind: 'bullet' } }, changeIndent: { payload: { direction: 'increase' } },
  setTabStops: { payload: { tabs: [{ position: 720, alignment: 'left' }] }, versioned: true }, removeTabStop: { payload: { positionTwips: 720 }, versioned: true },
  insertImage: { payload: { image: { src: PICTURE, alt: 'picture', width: 40, height: 20 } } }, insertShape: { payload: { shape: { preset: 'rect', width: 914400, height: 457200 } } },
  insertEquation: { payload: { omml: '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>' } },
  pasteFragment: { payload: { fragment: { paragraphs: [{ text: 'pasted', runs: [{ text: 'pasted' }] }] } } },
  insertTableRow: { payload: { side: 'below' }, cell: true }, insertTableColumn: { payload: { side: 'right' }, cell: true },
  autoFitTable: { payload: {}, cell: true },
  setTableCellShading: { payload: { color: 'FF0000' }, cell: true }, setTableBorders: { payload: { borders: { top: { style: 'single', size: 4, color: { rgb: '000000' } } } }, cell: true },
  setTableHeaderRows: { payload: { count: 1 }, cell: true }, setTableProperties: { payload: { op: 'patch', patch: { justification: 'center' } }, cell: true },
  navigateCell: 'elsewhere', insertFootnote: 'elsewhere', insertTable: 'elsewhere', deleteTableRow: 'elsewhere', deleteTableColumn: 'elsewhere', deleteTable: 'elsewhere',
  mergeTableCells: 'elsewhere', splitTableCell: 'elsewhere', convertTableToText: 'elsewhere', convertTextToTable: 'elsewhere',
  moveEmbed: 'target', resizeObject: 'target', moveObject: 'target', setObjectProperties: 'target', setShape: 'target', setHyperlink: 'target',
  setContentControlValue: 'target', addRepeatingItem: 'target', removeRepeatingItem: 'target', deleteFootnote: 'target', replacePasteFragment: 'target',
  applyEdits: 'target', replaceMatches: 'target', propose: 'target', setProposalStates: 'target', withdrawProposals: 'target', acceptRevision: 'target', rejectRevision: 'target',
  undo: 'free', redo: 'free', refreshPageNumbers: 'free',
  navigate: 'free', select: 'free', selectPoint: 'free', extendSelection: 'free', selectTableCells: 'free',
  setSectionProperties: 'free', setNoteProperties: 'free', setWatermark: 'free', setSectionMargins: 'free', openPart: 'free', ensurePart: 'free', removePart: 'free',
  addComment: 'free', updateComment: 'free', setCommentRanges: 'free', removeComment: 'free',
  applyRemoteUpdate: 'free', applyRemoteUpdateChunks: 'free', collabPipe: 'free',
  setRenderEnvironment: 'free', setFontEnvironment: 'free', setReadOnly: 'free',
};

async function atALock(shared = false, behind = '') {
  const row = `<w:tr>${[paragraph('Locked cell'), control('<w:id w:val="11"/>', paragraph('Peer field')) + paragraph('Locked peer')].map(cellOf).join('')}</w:tr>`;
  const opened = await openCommandEngine([], { bodyXml: paragraph('Open words') + control(`<w:id w:val="9"/>${LOCKED[0]}`, paragraph('Beside words') +
    `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${row}</w:tbl>` + control('<w:id w:val="10"/>', paragraph('Field words')) + paragraph('Behind words')) + behind });
  const init = { session: 'd1-worker', incarnation: 1, epoch: 1, readOnly: false,
    fonts: [], layoutInput: '{}', layoutWithRegions: true, layoutRevision: 1, extras: '{}' };
  const environment = { collaboration: true, readSelectionLayout: () => { throw new Error('No layout'); } } as never;
  const host = createResidentCommandHost({ init, registry: { handlers: {}, policies: {} }, hooks: {
    ...(shared ? createResidentCollaboration(opened.engine).wrap(createResidentDocxCommandHooks(opened.engine, init, environment) as never)
      : createResidentDocxCommandHooks(opened.engine, init)),
    frame: ({ coversThroughSeq }) => ({ coversThroughSeq, revision: coversThroughSeq + 1, payload: {
      frame: new ArrayBuffer(0), caret: { frameEpoch: coversThroughSeq + 1, caretRect: null }, layoutRevision: 1,
    } }),
    snapshot: () => opened.engine.encodeState(),
  } });
  await host.initial();
  let seq = 0, version = 0;
  /** Sends a command that hangs on the one before it and knows its version, or on `after` and knows `seen`. */
  const send = async (kind: DocxCommandKind, payload: object, { after = seq, seen = version, time = undefined as number | undefined } = {}) => {
    const intent = { session: 'd1-worker', incarnation: 1, seq: ++seq, basis: { epoch: 1, version: seen }, kind, payload,
      ...(after > 0 ? { afterSeq: after } : {}), ...(time === undefined ? {} : { inputTime: time }) } as DocxCommandIntent;
    host.policy(intent);
    const reply = await host.handler(undefined, intent);
    const ack = isTransferResult(reply) ? reply.value : reply, { status, reason, declined } = ack.outcomes[0]!;
    version = ack.version;
    return [status, ...(reason ? [reason] : []), ...(declined ? ['declined'] : [])];
  };
  const reader = { storyIds: () => opened.engine.geometryReader.storyIds(), paragraphs: (story: string) => opened.engine.paragraphs(story) };
  const at = (text: string, from: number, to = from) => { const { story, paraId } = find(reader, text); return selection(paraId, from, to, story); };
  const words = () => reader.storyIds().flatMap((story) => opened.engine.paragraphs(story)).map(({ text }) => text).filter(Boolean).sort();
  return { opened, send, at, words };
}
const DECLINED = ['noop', 'locked-target', 'declined'], CANCELLED = ['cancelled', 'dependency-refused'];
const WORDS = ['Behind words', 'Beside words', 'Field words', 'Locked cell', 'Locked peer', 'Open words', 'Peer field'];

test('behind a command at the caret that a lock refuses everything goes on, and behind one at a place of its own nothing does', async () => {
  for (const [kind, entry] of Object.entries(AT_A_LOCK) as [DocxCommandKind, (typeof AT_A_LOCK)[DocxCommandKind]][]) {
    expect([kind, staysAtCaret(kind)]).toEqual([kind, typeof entry !== 'string']);
    if (typeof entry === 'string') continue;
    for (const own of [false, true]) {
      const { opened, send, at, words } = await atALock();
      const chosen = entry.cell ? at('Locked cell', 1) : at('Beside words', 1, 3);
      await send('select', { selection: own ? at('Open words', 2) : chosen });
      const sent = [
        await send(kind, { ...entry.payload, ...(own || kind === 'formatRange' ? { selection: chosen } : {}),
          ...(entry.versioned ? { expectVersion: opened.engine.proposalEngine.version() } : {}) }),
        await send('select', { selection: at('Field words', 2) }), await send('insertText', { text: 'n' }),
      ];
      expect([kind, own, ...sent]).toEqual([kind, own, ...(own ? [['refused', 'locked-target'], CANCELLED, CANCELLED] : [DECLINED, ['noop'], ['applied']])]);
      expect([kind, own, words()]).toEqual([kind, own, WORDS.map((text) => text === 'Field words' && !own ? 'Fineld words' : text).sort()]);
      closeCommandEngines();
    }
  }
}, TIMEOUT * 4);

test('behind a refused deletion over a control that cannot be deleted everything goes on', async () => {
  const kept = paragraph('Near words') + control('<w:id w:val="12"/><w:lock w:val="sdtLocked"/>', paragraph('Kept words')) + paragraph('Last words');
  for (const kind of ['deleteBackward', 'deleteForward', 'insertText', 'replaceSelection', 'paragraphBreak', 'pasteFragment', 'insertImage', 'insertShape', 'insertEquation', 'insertPageBreak'] as const) {
    const { send, at, words } = await atALock(false, kept);
    await send('select', { selection: { anchor: at('Near words', 2).anchor, focus: at('Last words', 3).focus } });
    const sent = [await send(kind, (AT_A_LOCK[kind] as AtALock).payload), await send('select', { selection: at('Field words', 2) }), await send('insertText', { text: 'n' })];
    expect([kind, ...sent]).toEqual([kind, DECLINED, ['noop'], ['applied']]);
    expect([kind, words()]).toEqual([kind, [...WORDS, 'Near words', 'Kept words', 'Last words'].map((text) => text === 'Field words' ? 'Fineld words' : text).sort()]);
    closeCommandEngines();
  }
}, TIMEOUT * 2);

test('a key beside a control that cannot be deleted leaves the caret there, and the next letter stands at it', async () => {
  const kept = paragraph('Above') + `<w:p><w:r><w:t>Before </w:t></w:r>${control('<w:id w:val="12"/><w:lock w:val="sdtLocked"/>', '<w:r><w:t>kept</w:t></w:r>')}<w:r><w:t> after</w:t></w:r></w:p>`;
  for (const kind of ['deleteBackward', 'deleteForward'] as const) for (const unit of [null, 'word', 'line'] as const) {
    const { opened, send, words } = await atALock(false, kept);
    const line = opened.engine.paragraphs('body').at(-1)!, backward = kind === 'deleteBackward', offset = backward ? 8 : 7;
    const text = () => opened.engine.storySegments('body').slice(-4).map((segment) => segment.kind === 'text' ? segment.text : segment.kind);
    expect([kind, unit, text()]).toEqual([kind, unit, ['Before ', 'embed', ' after', 'pilcrow']]);
    await send('select', { selection: selection(line.paraId, offset) });
    if (unit) await send('navigate', { unit, direction: backward ? 'backward' : 'forward', extend: true }, { time: 5 });
    expect([kind, unit, await send(kind, {}, { time: 5 })]).toEqual([kind, unit, DECLINED]);
    expect([kind, unit, await send('insertText', { text: 'n' }, { time: 6 })]).toEqual([kind, unit, ['applied']]);
    expect([kind, unit, text()]).toEqual([kind, unit, backward ? ['Before ', 'embed', 'n after', 'pilcrow'] : ['Before n', 'embed', ' after', 'pilcrow']]);
    expect(words()).toEqual(expect.arrayContaining(WORDS));
    closeCommandEngines();
  }
}, TIMEOUT * 2);

test('the caret that a refused key puts back has moved with what another person typed before it', async () => {
  const kept = paragraph('Above') + `<w:p><w:r><w:t>Before </w:t></w:r>${control('<w:id w:val="12"/><w:lock w:val="sdtLocked"/>', '<w:r><w:t>kept</w:t></w:r>')}<w:r><w:t> after</w:t></w:r></w:p>`;
  const { opened, send } = await atALock(true, kept);
  const { paraId } = opened.engine.paragraphs('body').at(-1)!;
  await send('select', { selection: selection(paraId, 8) });
  await send('navigate', { unit: 'word', direction: 'backward', extend: true }, { time: 5 });
  const peer = await createYrsSession({ clientId: 9103 });
  sessions.push(peer);
  peer.loadState(opened.engine.encodeState());
  peer.insertText({ story: 'body', paraId, offset: 0 }, 'AB');
  expect(await send('applyRemoteUpdate', { update: peer.encodeStateAsUpdate().slice().buffer }, { after: 0 })).toEqual(['applied']);
  expect(await send('deleteBackward', {}, { after: 2, time: 5 })).toEqual(DECLINED);
  expect(await send('insertText', { text: 'n' }, { time: 6 })).toEqual(['applied']);
  expect(opened.engine.storySegments('body').slice(-4).map((segment) => segment.kind === 'text' ? segment.text : segment.kind)).toEqual(['ABBefore ', 'embed', 'n after', 'pilcrow']);
  closeCommandEngines();
}, TIMEOUT);

test('a paste choice that cannot delete a control is refused before anything moves, and one that can is one undo step', async () => {
  const struck = `<w:del w:id="5" w:author="Bob" w:date="2026-01-01T00:00:00Z">${control('<w:id w:val="12"/><w:lock w:val="sdtLocked"/>', '<w:r><w:delText>gone</w:delText></w:r>')}</w:del>`;
  const suggesting = { name: 'Ada', date: '2026-01-02T00:00:00Z' }, fragment = (text: string) => ({ fragment: { paragraphs: [{ text, runs: [{ text }] }] } });
  for (const refused of [true, false]) {
    const { opened, send } = await atALock(true, paragraph('Above') + `<w:p><w:r><w:t>A</w:t></w:r>${struck}<w:r><w:t>XY</w:t></w:r></w:p>`);
    const { engine } = opened, [above, pasted] = engine.paragraphs('body').slice(-2).map(({ paraId }) => paraId) as [string, string];
    const marks = () => engine.storySegments('body').slice(-7).map(({ attributes, ...segment }) => [segment.kind === 'text' ? segment.text : segment.kind, attributes.ins ?? null, attributes.del ?? null]);
    const before = marks();
    await send('select', { selection: selection(pasted, 1, 3) });
    expect(await send('pasteFragment', { ...fragment('first'), suggesting })).toEqual(['applied']);
    const peer = await createYrsSession({ clientId: 9103 });
    sessions.push(peer);
    peer.loadState(engine.encodeState());
    const end = engine.paragraphs('body').at(-1)!.text.indexOf('first') + 5;
    if (!refused) {
      expect(await send('replacePasteFragment', { ...fragment('second'), suggesting })).toEqual(['applied']);
      expect(JSON.stringify(marks())).toContain('second');
      expect(await send('undo', {})).toEqual(['applied']);
      expect(marks()).toEqual(before);
      closeCommandEngines();
      continue;
    }
    // The caret waits with italic in another line; the refusal writes nothing, not even to the clock of this copy.
    await send('select', { selection: selection(above, 3) });
    expect(await send('toggleMark', { mark: { type: 'italic' } })).not.toContain('refused');
    const stood = [engine.encodeState(), engine.encodeStateVector()];
    expect(await send('replacePasteFragment', { ...fragment('second'), selection: selection(pasted, end) })).toEqual(['refused', 'locked-target']);
    expect([engine.encodeState(), engine.encodeStateVector()]).toEqual(stood);
    expect(await send('insertText', { text: 'n' }, { after: 0 })).toEqual(['applied']);
    const typed = engine.storySegments('body').find((segment) => segment.kind === 'text' && segment.text === 'n');
    expect([engine.paragraphs('body').at(-2)!.text, typed?.attributes.italic]).toEqual(['Abnove', true]);
    // Another person took a letter out of the first paste meanwhile.
    peer.deleteRange({ story: 'body', start: { paraId: pasted, offset: end - 1 }, end: { paraId: pasted, offset: end } });
    expect(await send('applyRemoteUpdate', { update: peer.encodeStateAsUpdate().slice().buffer }, { after: 0 })).toEqual(['applied']);
    expect(engine.paragraphs('body').at(-1)!.text).toContain('firs');
    expect(engine.paragraphs('body').at(-1)!.text).not.toContain('first');
    closeCommandEngines();
  }
}, TIMEOUT);

test('nothing goes on behind a refused command that a person did not give at the caret that stands', async () => {
  // A proposal for a locked word, while the caret stands in open text.
  const proposal = await atALock();
  await proposal.send('select', { selection: proposal.at('Open words', 2) });
  const { paragraphs } = proposal.opened.engine.paragraphIdentities();
  const { paraId } = proposal.at('Beside words', 0).focus;
  const proposed = await proposal.send('propose', { expectVersion: proposal.opened.engine.proposalEngine.version(), proposals: [{
    id: 'one', op: 'replaceText', paragraph: paragraphs.find(({ session }) => session?.paraId === paraId)!.session, search: 'Beside', replaceWith: 'Under', suggest: { author: 'Ada', date: '2026-01-01' },
  }] });
  expect(proposed).toEqual(['refused', 'locked-target']);
  expect(await proposal.send('deleteForward', {})).toEqual(CANCELLED);
  expect(proposal.words()).toEqual(WORDS);
  closeCommandEngines();
  // Tab in the last cell of a locked table would add a row and go there; the chosen words of the field stay.
  const tab = await atALock();
  await tab.send('select', { selection: tab.at('Peer field', 0, 4) });
  expect(await tab.send('navigateCell', { direction: 'forward', extend: false, createLastRow: true })).toEqual(['refused', 'locked-target']);
  expect(await tab.send('insertText', { text: 'x' })).toEqual(CANCELLED);
  expect(tab.words()).toEqual(WORDS);
  closeCommandEngines();
  // A format for where the first command left the caret, after the second one has moved it.
  const format = await atALock();
  await format.send('select', { selection: format.at('Beside words', 0, 6) });
  await format.send('select', { selection: format.at('Open words', 2) });
  expect(await format.send('toggleMark', { mark: { type: 'bold' } }, { after: 1 })).toEqual(['refused', 'locked-target']);
  expect(await format.send('deleteForward', {})).toEqual(CANCELLED);
  expect(format.words()).toEqual(WORDS);
  closeCommandEngines();
}, TIMEOUT);

test('behind every kind of key that a lock refuses the next ones go on', async () => {
  const keys: Record<string, (arm: Awaited<ReturnType<typeof atALock>>) => Promise<string[][]>> = {
    'a letter that replaces the ones before it': async ({ send }) => [await send('insertText', { text: 'x', replaceBefore: 'Be' })],
    'an input method': async ({ send, at }) => [await send('replaceSelection', { text: 'ㄱ', selection: at('Beside words', 2) }),
      await send('insertText', { text: '가', replaceBefore: 'ㄱ' }), await send('insertText', { text: '각', replaceBefore: '가' })],
    'a letter typed before the edit of another person arrived': async ({ opened, send, at }) => {
      const peer = await createYrsSession({ clientId: 9103 });
      sessions.push(peer);
      peer.loadState(opened.engine.encodeState());
      peer.applyRawOps(at('Beside words', 0).focus.story, [{ op: 'insert', index: 0, text: 'AB' }]);
      const update = peer.encodeStateAsUpdate().slice().buffer;
      expect(await send('applyRemoteUpdate', { update }, { after: 0 })).toEqual(['applied']);
      return [await send('insertText', { text: 'x' }, { after: 1, seen: 0 })];
    },
  };
  for (const [name, press] of Object.entries(keys)) {
    const arm = await atALock(true);
    await arm.send('select', { selection: arm.at('Beside words', 2) });
    const sent = await press(arm);
    expect([name, sent]).toEqual([name, sent.map(() => DECLINED)]);
    expect([name, await arm.send('select', { selection: arm.at('Field words', 2) }), await arm.send('insertText', { text: 'n' })]).toEqual([name, ['noop'], ['applied']]);
    expect([name, arm.words()]).toEqual([name, expect.arrayContaining(['Fineld words'])]);
    closeCommandEngines();
  }
}, TIMEOUT);

test('a paste choice behind a paste that a lock refuses leaves the paste before it alone', async () => {
  const { send, at, words } = await atALock();
  const fragment = (text: string) => ({ fragment: { paragraphs: [{ text, runs: [{ text }] }] } });
  await send('select', { selection: at('Field words', 2) });
  expect(await send('pasteFragment', fragment('first'))).toEqual(['applied']);
  const pasted = words();
  expect(pasted).toContain('Fifirsteld words');
  await send('select', { selection: at('Beside words', 2) });
  expect(await send('pasteFragment', fragment('second'))).toEqual(DECLINED);
  await send('select', { selection: at('Fifirsteld words', 7) });
  expect(await send('replacePasteFragment', fragment('second'))).toEqual(['refused', 'paste-changed']);
  expect(words()).toEqual(pasted);
  closeCommandEngines();
}, TIMEOUT);

test('a control that can only not be deleted takes every command', async () => {
  for (const [kind, payload] of Object.entries(WRITES) as [DocxCommandKind, object][]) {
    const { opened, at } = await arm('<w:lock w:val="sdtLocked"/>');
    const { story, paraId } = at('Beside words');
    const intent = command(opened, kind, { ...payload, selection: selection(paraId, 1, 3, story) } as never);
    expect([kind, execute(opened, intent).status]).toEqual([kind, 'applied']);
    closeCommandEngines();
  }
}, TIMEOUT);

test('locked contents take a comment', async () => {
  const { opened, at } = await arm(LOCKED[0]!);
  const { story, paraId } = at('Beside words');
  const result = execute(opened, command(opened, 'addComment', {
    ranges: [storyRange(selection(paraId, 0, 6, story))], author: 'Ada', date: ADA.date, body: 'Note',
    expectVersion: opened.engine.proposalEngine.version(),
  }));
  expect(result.status).toBe('applied');
});

test('the calls of a session refuse locked contents with one code and write nothing', async () => {
  const bold = { bold: true };
  const calls: Record<string, (session: YrsSession, range: YrsStoryRange, suggesting?: typeof ADA) => unknown> = {
    insertText: (session, { story, start }, author) => session.insertText({ story, ...start }, 'x', author),
    deleteRange: (session, range, author) => session.deleteRange(range, author),
    replaceRange: (session, range, author) => session.replaceRange(range, 'x', author),
    insertLineBreak: (session, { story, start }, author) => session.insertLineBreak({ story, ...start }, author),
    splitParagraph: (session, { story, start }, author) => session.splitParagraph({ story, ...start }, author),
    mergeParagraphs: (session, { story, start }, author) => session.mergeParagraphs(story, start.paraId, author),
    toggleMark: (session, range, author) => session.toggleMark(range, { type: 'bold' }, author),
    formatRange: (session, range, author) => session.formatRange(range, bold, author),
    clearFormatting: (session, range, author) => session.clearFormatting(range, author),
    setParagraphAttrs: (session, range, author) => session.setParagraphAttrs(range, { alignment: 'center' }, author),
    insertTable: (session, { story, start }, author) => session.insertTable({ story, ...start }, 1, 1, author),
    ensureListDefinition: (session, { story, start }) => session.ensureListDefinition(story, start.paraId, 'bullet'),
  };
  for (const lock of LOCKED) {
    const { opened } = await arm(lock);
    const session = await createYrsSession();
    sessions.push(session);
    session.openDocx(opened.bytes, true);
    const range = (text: string): YrsStoryRange => {
      const { story, paraId } = find(session, text);
      return { story, start: { paraId, offset: 1 }, end: { paraId, offset: 3 } };
    };
    for (const [name, call] of Object.entries(calls)) for (const author of [undefined, ADA]) {
      const before = session.encodeStateVector();
      let refusal: unknown;
      try { call(session, range('Beside words'), author); } catch (error) { refusal = error; }
      expect([lock, name, refusal]).toEqual([lock, name, expect.objectContaining({ name: 'LockedContentError', code: 'locked-target' })]);
      expect(session.encodeStateVector()).toEqual(before);
    }
    expect(session.insertText({ story: range('Field words').story, ...range('Field words').start }, 'x').range).toBeTruthy();
  }
}, TIMEOUT);
