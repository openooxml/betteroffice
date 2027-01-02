import { afterEach, expect, test } from 'bun:test';
import type { DocxCommandKind, DocxCommandPayloads, DocxCommandSelection } from './residentCommandProtocol';
import { TIMEOUT, closeCommandEngines, command, execute, openCommandEngine, selection, snapshot } from './residentCommandTestSupport';

afterEach(closeCommandEngines);

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const control = (lock: string, content: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const PLACES: Record<string, (lock: string) => string> = {
  line: (lock) => `<w:p><w:r><w:t>Beside </w:t></w:r>${control(lock, '<w:r><w:t>words</w:t></w:r>')}</w:p>`,
  block: (lock) => control(lock, paragraph('Inside')),
  cell: (lock) => '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>' +
    `${control(lock, paragraph('Inside'))}${paragraph('End')}</w:tc></w:tr></w:tbl>`,
};
const PICTURE = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const DELETING: { [K in DocxCommandKind]?: DocxCommandPayloads[K] } = {
  insertText: { text: 'x' }, replaceSelection: { text: 'x' }, deleteBackward: {}, deleteForward: {},
  paragraphBreak: {}, lineBreak: {}, insertTable: { rows: 1, columns: 1 }, insertPageBreak: {}, insertSectionBreak: { type: 'nextPage' },
  insertImage: { image: { src: PICTURE, alt: 'picture', width: 40, height: 20 } }, insertShape: { shape: { preset: 'rect', width: 914400, height: 457200 } },
  insertEquation: { omml: '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>' },
  pasteFragment: { fragment: { paragraphs: [{ text: 'pasted', runs: [{ text: 'pasted' }] }] } },
};

async function arm(place: string, lock: string) {
  const opened = await openCommandEngine([], { bodyXml: paragraph('Before') + PLACES[place]!(lock) + paragraph('Behind') });
  const at = (text: string) => opened.engine.paragraphs('body').find((entry) => entry.text === text)!.paraId;
  const across: DocxCommandSelection = {
    anchor: { story: 'body', paraId: at('Before'), offset: 2 }, focus: { story: 'body', paraId: at('Behind'), offset: 3 },
  };
  return { opened, at, across };
}

test('a selection over a control that cannot be deleted stays whole, and the next letter keeps its place and its formatting', async () => {
  for (const place of Object.keys(PLACES)) for (const lock of ['sdtLocked', 'sdtContentLocked']) {
    for (const [kind, payload] of Object.entries(DELETING) as [DocxCommandKind, object][]) {
      const { opened, at, across } = await arm(place, lock);
      execute(opened, command(opened, 'select', { selection: selection(at('Before'), 3) }));
      expect(execute(opened, command(opened, 'toggleMark', { mark: { type: 'bold' } })).status).not.toBe('refused');
      const before = snapshot(opened);
      const result = execute(opened, command(opened, kind, { ...payload, selection: across } as never));
      expect([place, lock, kind, result.status, result.reason]).toEqual([place, lock, kind, 'refused', 'locked-target']);
      expect(snapshot(opened)).toEqual(before);
      expect(execute(opened, command(opened, 'insertText', { text: '!' })).status).toBe('applied');
      expect([kind, opened.engine.paragraphs('body')[0]!.text]).toEqual([kind, 'Bef!ore']);
      const typed = opened.engine.storySegments('body').find((segment) => segment.kind === 'text' && segment.text === '!');
      expect([kind, typed?.attributes]).toEqual([kind, expect.objectContaining({ bold: true })]);
      closeCommandEngines();
    }
  }
}, TIMEOUT * 3);

test('the same selection over a control that can be deleted goes', async () => {
  for (const place of Object.keys(PLACES)) for (const [kind, payload] of Object.entries(DELETING) as [DocxCommandKind, object][]) {
    const { opened, across } = await arm(place, 'contentLocked');
    expect([place, kind, execute(opened, command(opened, kind, { ...payload, selection: across } as never)).status]).toEqual([place, kind, 'applied']);
    expect(JSON.stringify(opened.engine.storySegments('body'))).not.toContain('contentLocked');
    closeCommandEngines();
  }
}, TIMEOUT * 2);

test('a selection over a control that cannot be deleted takes a format', async () => {
  for (const place of Object.keys(PLACES)) {
    const { opened, across } = await arm(place, 'sdtLocked');
    expect(execute(opened, command(opened, 'toggleMark', { mark: { type: 'bold' }, selection: across })).status).toBe('applied');
    expect(execute(opened, command(opened, 'setParagraphAttrs', { attrs: { alignment: 'center' }, selection: across })).status).toBe('applied');
    closeCommandEngines();
  }
}, TIMEOUT);

test('a control that is struck already does not keep a suggestion from striking what follows it', async () => {
  const struck = `<w:del w:id="5" w:author="Bob" w:date="2026-01-01T00:00:00Z">${control('sdtLocked', '<w:r><w:delText>gone</w:delText></w:r>')}</w:del>`;
  const opened = await openCommandEngine([], { bodyXml: `<w:p><w:r><w:t>A</w:t></w:r>${struck}<w:r><w:t>XY</w:t></w:r></w:p>` });
  const paraId = opened.engine.paragraphs('body')[0]!.paraId;
  const marks = () => opened.engine.storySegments('body').filter((segment) => segment.kind !== 'pilcrow')
    .map((segment) => [segment.kind === 'text' ? segment.text : segment.kind, (segment.attributes.del as { author?: string } | undefined)?.author ?? null]);
  expect(marks()).toEqual([['A', null], ['embed', 'Bob'], ['XY', null]]);
  const suggesting = { name: 'Ada', date: '2026-01-02T00:00:00Z' };
  expect(execute(opened, command(opened, 'deleteForward', { selection: selection(paraId, 1), suggesting })).status).toBe('applied');
  expect(marks()).toEqual([['A', null], ['embed', 'Bob'], ['X', 'Ada'], ['Y', null]]);
  const before = snapshot(opened);
  expect(execute(opened, command(opened, 'deleteForward', { selection: selection(paraId, 1) }))).toMatchObject({ status: 'refused', reason: 'locked-target' });
  expect(snapshot(opened)).toEqual(before);
}, TIMEOUT);

test('a table command that is refused leaves the caret and its formatting where they were', async () => {
  for (const kind of ['deleteTableRow', 'deleteTableColumn', 'deleteTable'] as const) for (const suggesting of [undefined, { name: 'Ada', date: '2026-01-02T00:00:00Z' }]) {
    if (suggesting && kind === 'deleteTableColumn') continue;
    const { opened, at } = await arm('cell', 'sdtLocked');
    execute(opened, command(opened, 'select', { selection: selection(at('Before'), 3) }));
    execute(opened, command(opened, 'toggleMark', { mark: { type: 'bold' } }));
    const before = snapshot(opened), cells = opened.engine.cellSelection();
    const story = opened.engine.geometryReader.storyIds().find((id) => opened.engine.paragraphs(id)[0]?.text === 'End')!;
    const inCell = selection(opened.engine.paragraphs(story)[0]!.paraId, 1, 1, story);
    expect([kind, execute(opened, command(opened, kind, { selection: inCell, ...(suggesting ? { suggesting } : {}) } as never))])
      .toEqual([kind, expect.objectContaining({ status: 'refused', reason: 'locked-target' })]);
    expect(snapshot(opened)).toEqual(before);
    expect(opened.engine.cellSelection()).toEqual(cells);
    expect(execute(opened, command(opened, 'insertText', { text: '!' })).status).toBe('applied');
    const typed = opened.engine.storySegments('body').find((segment) => segment.kind === 'text' && segment.text === '!');
    expect([kind, typed?.attributes]).toEqual([kind, expect.objectContaining({ bold: true })]);
    closeCommandEngines();
  }
}, TIMEOUT * 2);
