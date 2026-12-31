import { afterEach, expect, test } from 'bun:test';
import { decodeFrameDelta } from '../layout/render/frameDelta';
import type { DocxCommandSelection } from './residentCommandProtocol';
import {
  closeCommandEngines, command, execute, openCommandEngine, selection, TIMEOUT,
} from './residentCommandTestSupport';

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (prefix: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${[1, 2].map(row => `<w:tr>${['A', 'B'].map(column => `<w:tc>${paragraph(`${prefix}-${column}${row}`)}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`;
const body = (between: boolean) => paragraph('Paragraph before the table.') + table('T1') +
  (between ? paragraph('') + table('T2') : '') + paragraph('Paragraph after the table.');
const layout = JSON.stringify({
  bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
  measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } }, renderEnv: {},
});

afterEach(closeCommandEngines);

for (const between of [false, true]) {
  test(`backspace ${between ? 'between tables' : 'after a table'} preserves the story and types in the last cell`, async () => {
    const arm = await openCommandEngine([], { bodyXml: body(between) });
    const paragraphs = arm.engine.paragraphs('body');
    const target = paragraphs[1]!;
    const before = arm.engine.storySegments('body');
    const cellStory = arm.engine.geometryReader.storyIds().find(story =>
      arm.engine.paragraphs(story).some(para => para.text === 'T1-B2'))!;
    const cell = arm.engine.paragraphs(cellStory)[0]!;
    const deleted = execute(arm, command(arm, 'deleteBackward', {
      selection: selection(target.paraId, 1),
    }));
    expect(arm.engine.storySegments('body')).toEqual(before);
    expect(deleted.status).toBe('noop');
    expect(arm.state.selection?.focus).toMatchObject({ story: cellStory, paraId: cell.paraId, offset: 5 });
    expect(execute(arm, command(arm, 'insertText', { text: 'Hello' })).status).toBe('applied');
    expect(arm.engine.paragraphs(cellStory)[0]!.text).toBe('T1-B2Hello');
    expect(() => arm.engine.layoutDocumentWithRegionsRetained(layout)).not.toThrow();
    expect(arm.engine.storySegments('body')).toEqual(before);
    expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
    expect(arm.engine.paragraphs(cellStory)[0]!.text).toBe('T1-B2');
    expect(execute(arm, command(arm, 'redo', {})).status).toBe('applied');
    expect(arm.engine.paragraphs(cellStory)[0]!.text).toBe('T1-B2Hello');
    expect(arm.engine.storySegments('body')).toEqual(before);
  }, TIMEOUT);
}

for (const [name, content, end] of [
  ['its text', paragraph('One') + paragraph('Two'), ['body:sdt0', 3]], ['a table alone', table('T1'), ['body', 1]],
  ['locked text', paragraph('One'), ['body', 1]],
] as const) for (const suggesting of [undefined, { name: 'Ada', date: '2026-01-01T00:00:00Z' }]) {
  test(`backspace${suggesting ? ' while suggesting' : ''} behind a control with ${name} deletes nothing`, async () => {
    const arm = await openCommandEngine([], { bodyXml: paragraph('Before') +
      `<w:sdt><w:sdtPr><w:alias w:val="Clause"/>${name === 'locked text' ? '<w:lock w:val="contentLocked"/>' : ''}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>` + paragraph('After') });
    const target = arm.engine.paragraphs('body')[1]!;
    const before = arm.engine.storySegments('body');
    const deleted = execute(arm, command(arm, 'deleteBackward', { selection: selection(target.paraId, 1), ...(suggesting ? { suggesting } : {}) }));
    expect(deleted.status).toBe('noop');
    expect(arm.engine.storySegments('body')).toEqual(before);
    expect(arm.state.selection?.focus).toMatchObject({ story: end[0], offset: end[1] });
    expect(execute(arm, command(arm, 'insertText', { text: '!' })).status).toBe('applied');
    if (end[0] !== 'body') expect(arm.engine.paragraphs(end[0]).map(({ text }) => text)).toEqual(['One', 'Two!']);
  }, TIMEOUT);
}

for (const suggesting of [undefined, { name: 'Ada', date: '2026-01-01T00:00:00Z' }]) {
  test(`control+backspace${suggesting ? ' while suggesting' : ''} at the text behind a table never reaches the table`, async () => {
    const blocks = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>' + paragraph('Cell') + '</w:tc></w:tr></w:tbl>';
    for (const between of ['nothing', 'a command that names the selection before', 'an edit by someone else', 'a split by someone else', 'another selection']) for (const from of [1, 4]) {
      const arm = await openCommandEngine([], { bodyXml: paragraph('Front one') + blocks + paragraph('Old words') });
      const [front, behind] = arm.engine.paragraphs('body');
      const press = (kind: 'navigate' | 'deleteBackward' | 'select', payload: object, inputTime: number, named?: DocxCommandSelection) =>
        execute(arm, command(arm, kind, payload as never, { inputTime, ...(named ? { afterSeq: 1 } : {}) }), named);
      const kept = () => arm.engine.storySegments('body').some((segment) => segment.kind === 'embed' && segment.embedKind === 'table' && !segment.attributes.del);
      press('select', { selection: selection(behind!.paraId, from, 1) }, 1);
      press('navigate', { unit: 'word', direction: 'backward', extend: true }, 2);
      expect(arm.state.selection!.focus).toMatchObject({ paraId: front!.paraId, offset: 9 });
      if (between === 'an edit by someone else') { arm.engine.insertText({ story: 'body', paraId: behind!.paraId, offset: 10 }, ' more'); arm.version += 1; }
      if (between === 'a split by someone else') { arm.engine.splitParagraph({ story: 'body', paraId: behind!.paraId, offset: 1 }); arm.version += 1; }
      if (between === 'another selection') press('select', { selection: selection(front!.paraId, 9, 6) }, 3);
      press('deleteBackward', suggesting ? { suggesting } : {}, 2, between.startsWith('a command') ? selection(behind!.paraId, from, 1) : undefined);
      expect([between, from, kept()]).toEqual([between, from, true]);
      if (between === 'a split by someone else') {
        expect(arm.engine.paragraphs('body').map(({ text }) => text).join('')).toBe(`Front one${from === 1 || suggesting ? 'Old' : ''} words`);
        continue;
      }
      const more = between === 'an edit by someone else' ? ' more' : '';
      const [one, two] = arm.engine.paragraphs('body').map(({ text }) => text);
      if (between === 'another selection') expect([one, two]).toEqual([suggesting ? 'Front one' : 'Front ', 'Old words']);
      else expect([one, two]).toEqual(['Front one', from === 1 || suggesting ? `Old words${more}` : ` words${more}`]);
      const struck = arm.engine.storySegments('body').flatMap((segment) => segment.kind === 'text' && segment.attributes.del ? [segment.text] : []);
      expect(struck).toEqual(!suggesting || (from === 1 && between !== 'another selection') ? []
        : [between === 'another selection' ? 'one' : 'Old']);
    }
  }, TIMEOUT);
}

test('backspace takes a selection made forwards at the same clock time', async () => {
  const arm = await openCommandEngine([], { bodyXml: table('T1') + paragraph('Old words') + paragraph('Last') });
  const [behind] = arm.engine.paragraphs('body');
  execute(arm, command(arm, 'select', { selection: selection(behind!.paraId, 10) }, { inputTime: 1 }));
  execute(arm, command(arm, 'navigate', { unit: 'character', direction: 'forward', extend: true }, { inputTime: 2 }));
  execute(arm, command(arm, 'deleteBackward', {}, { inputTime: 2 }));
  expect(arm.engine.paragraphs('body').map(({ text }) => text)).toEqual(['Old wordsLast']);
}, TIMEOUT);

test('delete before a control keeps the control, and takes an empty line away', async () => {
  for (const front of ['Before', '']) {
    const arm = await openCommandEngine([], { bodyXml: paragraph(front) + `<w:sdt><w:sdtContent>${paragraph('One')}</w:sdtContent></w:sdt>` + paragraph('After') });
    const [before, behind] = arm.engine.paragraphs('body');
    const whole = arm.engine.storySegments('body');
    execute(arm, command(arm, 'deleteForward', { selection: selection(behind!.paraId, 0) }));
    expect(arm.engine.storySegments('body')).toEqual(whole);
    execute(arm, command(arm, 'deleteForward', { selection: selection(before!.paraId, front.length) }));
    expect(arm.engine.paragraphs('body').map(({ text }) => text)).toEqual(front ? ['Before', 'After'] : ['After']);
    expect(arm.engine.storySegments('body').some((segment) => segment.kind === 'embed' && segment.embedKind === 'blockSdt')).toBe(true);
  }
}, TIMEOUT);

test('forward delete before a table preserves the boundary and subsequent typing', async () => {
  const arm = await openCommandEngine([], { bodyXml: body(false) });
  const first = arm.engine.paragraphs('body')[0]!;
  const before = arm.engine.storySegments('body');
  const deleted = execute(arm, command(arm, 'deleteForward', {
    selection: selection(first.paraId, first.text.length),
  }));
  expect(deleted.status).toBe('noop');
  expect(arm.engine.storySegments('body')).toEqual(before);
  expect(execute(arm, command(arm, 'insertText', { text: 'Hello' })).status).toBe('applied');
  expect(arm.engine.paragraphs('body')[0]!.text).toBe(first.text + 'Hello');
  expect(() => arm.engine.layoutDocumentWithRegionsRetained(layout)).not.toThrow();
}, TIMEOUT);

test('a selected range spanning a table deletes the selection and undo restores the table', async () => {
  const arm = await openCommandEngine([], { bodyXml: body(false) });
  const [first, last] = arm.engine.paragraphs('body');
  const before = arm.engine.storySegments('body');
  const deleted = execute(arm, command(arm, 'deleteBackward', {
    selection: {
      anchor: { story: 'body', paraId: first!.paraId, offset: 3 },
      focus: { story: 'body', paraId: last!.paraId, offset: 4 },
    },
  }));
  expect(deleted.status).toBe('applied');
  expect(arm.engine.storySegments('body').filter(segment => segment.kind === 'embed' && segment.embedKind === 'table')).toHaveLength(0);
  expect(() => arm.engine.layoutDocumentWithRegionsRetained(layout)).not.toThrow();
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(arm.engine.storySegments('body')).toEqual(before);
  expect(execute(arm, command(arm, 'redo', {})).status).toBe('applied');
  expect(arm.engine.storySegments('body').filter(segment => segment.kind === 'embed' && segment.embedKind === 'table')).toHaveLength(0);
}, TIMEOUT);

for (const backward of [true, false]) {
  test(`counted ${backward ? 'backward' : 'forward'} deletion stops at the table boundary`, async () => {
    const arm = await openCommandEngine([], { bodyXml: body(false) });
    const paragraphs = arm.engine.geometryReader.paragraphSpans('body');
    const target = paragraphs[backward ? 1 : 0]!;
    const removed = execute(arm, command(arm, backward ? 'deleteBackward' : 'deleteForward', {
      selection: selection(target.paraId, backward ? target.length : 0), count: 100,
    }));
    expect(removed.status).toBe('applied');
    expect(arm.engine.storySegments('body').filter(segment => segment.kind === 'embed' && segment.embedKind === 'table')).toHaveLength(1);
    expect(arm.engine.paragraphs('body')).toHaveLength(2);
    expect(() => arm.engine.layoutDocumentWithRegionsRetained(layout)).not.toThrow();
    expect(execute(arm, command(arm, 'insertText', { text: 'Hello' })).status).toBe('applied');
    expect(() => arm.engine.layoutDocumentWithRegionsRetained(layout)).not.toThrow();
  }, TIMEOUT);
}

test('resident counted backward deletion stops before a table embed', async () => {
  const arm = await openCommandEngine([], { bodyXml: body(false) });
  const target = arm.engine.geometryReader.paragraphSpans('body')[1]!;
  const at = { story: 'body', paraId: target.paraId, offset: target.length };
  arm.engine.setSelection(at, at);
  const frame = decodeFrameDelta(arm.engine.buildDisplayListFrame('{}', 0));
  arm.resident.applyDelete('backward', frame.frameEpoch, 100);
  expect(arm.engine.storySegments('body').filter(segment => segment.kind === 'embed' && segment.embedKind === 'table')).toHaveLength(1);
  expect(arm.engine.paragraphs('body')).toHaveLength(2);
  expect(arm.resident.residentDeletedUnits()).toBe(target.length - 1);
  expect(() => arm.engine.layoutDocumentWithRegionsRetained(layout)).not.toThrow();
}, TIMEOUT);

test('resident backspace at a table refuses before mutating the story', async () => {
  const arm = await openCommandEngine([], { bodyXml: body(false) });
  const target = arm.engine.geometryReader.paragraphSpans('body')[1]!;
  const at = { story: 'body', paraId: target.paraId, offset: 1 };
  arm.engine.setSelection(at, at);
  const frame = decodeFrameDelta(arm.engine.buildDisplayListFrame('{}', 0));
  const before = arm.engine.storySegments('body');
  expect(() => arm.resident.applyDelete('backward', frame.frameEpoch, 1)).toThrow('resident input state is not ready');
  expect(arm.engine.storySegments('body')).toEqual(before);
}, TIMEOUT);
