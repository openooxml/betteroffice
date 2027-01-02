import { afterEach, beforeAll, describe, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import {
  createYrsInputPositionMap,
  createYrsSession,
  type YrsLoc,
  type YrsSelectionContext,
  type YrsSession,
  type YrsStoryRange,
} from '@betteroffice/docx/yrs';
import { yrsCellStory } from './yrsCommands';
import {
  applyYrsToolbarFormatting,
  currentYrsToolbarSelection,
  removeYrsTabStop,
  storedYrsToolbarFormatting,
  withStoredYrsFormatting,
  type FormattingAction,
} from './yrsToolbar';

const sessions: YrsSession[] = [];

beforeAll(() =>
  preloadEditWasm(
    new Uint8Array(
      readFileSync(
        resolve(import.meta.dir, '../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm')
      )
    )
  ),
  30_000
);
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

async function selected(text: string, start: number, end: number) {
  const session = await createYrsSession();
  sessions.push(session);
  const { paraId } = session.createStory('body', text);
  session.setSelection(
    { story: 'body', paraId, offset: start },
    { story: 'body', paraId, offset: end }
  );
  const map = () =>
    createYrsInputPositionMap(
      'body',
      session.paragraphs('body').map((paragraph) => ({
        paraId: paragraph.paraId,
        length: paragraph.text.length,
      }))
    );
  return { session, map, selection: () => currentYrsToolbarSelection(session, map())! };
}

describe('toolbar formatting adapter', () => {
  test('a list and an indent over several lines are one write, and as a suggestion one for each line', async () => {
    for (const suggesting of [undefined, { name: 'Ada', date: '2027-01-01T00:00:00Z' }]) for (const action of ['bulletList', 'indent'] as const) {
      const { session, map } = await selected('Line', 0, 0);
      for (let line = 0; line < 3; line++) session.splitParagraph({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: line === 0 ? 4 : 0 });
      const { start, end } = wholeStory(session, 'body');
      session.setSelection({ story: 'body', ...start }, { story: 'body', ...end });
      const written = spyOn(session, 'setParagraphAttrs');
      expect(applyYrsToolbarFormatting(session, map(), action, suggesting)).toBe(true);
      expect([action, written.mock.calls.length]).toEqual([action, suggesting ? 4 : 1]);
    }
  });

  test('a line that somebody splits while a list or an indent is written keeps its second half as it was', async () => {
    for (const action of ['bulletList', 'indent'] as const) {
      const { session, map } = await selected('First', 0, 0);
      for (const text of ['AB', 'C']) {
        session.splitParagraph({ story: 'body', ...wholeStory(session, 'body').end });
        session.insertText({ story: 'body', ...wholeStory(session, 'body').end }, text);
      }
      const ids = session.paragraphs('body').map(({ paraId }) => paraId);
      // The first line goes by itself, and its write is what the other person's split comes in behind.
      session.setParagraphAttrs({ story: 'body', start: { paraId: ids[0]!, offset: 0 }, end: { paraId: ids[0]!, offset: 0 } }, { indentLeft: 1440 });
      const other = await createYrsSession();
      sessions.push(other);
      other.loadState(session.encodeState());
      const known = other.encodeStateVector();
      other.splitParagraph({ story: 'body', paraId: ids[1]!, offset: 1 });
      const split = other.encodeStateAsUpdate(known);
      const { start, end } = wholeStory(session, 'body');
      session.setSelection({ story: 'body', ...start }, { story: 'body', ...end });
      let arrived = false;
      session.onUpdate(() => {
        if (arrived) return;
        arrived = true;
        session.applyUpdate(split);
      });
      expect(applyYrsToolbarFormatting(session, map(), action)).toBe(true);
      expect(session.paragraphs('body').map(({ text, properties }) => [text, action === 'indent' ? properties.indentLeft ?? 0 : properties.numPr != null]))
        .toEqual(action === 'indent' ? [['First', 2160], ['A', 720], ['B', 0], ['C', 720]] : [['First', true], ['A', true], ['B', false], ['C', true]]);
    }
  });

  test('taking a tab stop out leaves each paragraph and each cell its others, as one undo step', async () => {
    const session = await createYrsSession();
    sessions.push(session);
    const { paraId } = session.createStory('body', 'First');
    const cell = insertTextCell(session, { story: 'body', paraId, offset: 5 }, 'Cell');
    const read = () => ['body', cell].flatMap((story) => session.paragraphs(story)).map(({ text, properties }) =>
      [text, ((properties.tabs ?? []) as { position: number }[]).map(({ position }) => position)]);
    const [first, ...others] = [...session.paragraphs('body').map(({ paraId }) => ['body', paraId]), [cell, session.paragraphs(cell)[0]!.paraId]] as [string, string][];
    const own = (at: [string, string], ...positions: number[]) => session.setParagraphAttrs(
      { story: at[0], start: { paraId: at[1], offset: 0 }, end: { paraId: at[1], offset: 0 } }, { tabs: positions.map((position) => ({ position, alignment: 'left' as const })) });
    own(first!, 720, 2160);
    for (const other of others) own(other, 720, 1440);
    const before = read();
    session.beginUndoCapture();
    session.addUndoBoundary();
    removeYrsTabStop(session, wholeStory(session, 'body'), 720);
    expect(read()).toEqual(before.map(([text, positions]) => [text, (positions as number[]).filter((position) => position !== 720)]));
    session.undo();
    expect(read()).toEqual(before);
  });

  test('sets paragraph spacing and clears competing spacing on only the supplied side', async () => {
    const { session, map, selection } = await selected('hello world', 0, 0);
    session.setParagraphAttrs(selection().range, { spaceAfter: 160, other: {
      spaceBeforeLines: 200, beforeAutospacing: true, spaceAfterLines: 100, afterAutospacing: true,
    } });
    expect(applyYrsToolbarFormatting(session, map(), { type: 'paragraphSpacing', before: 240 })).toBe(true);
    expect(selection().context.paragraphProperties).toMatchObject({
      spaceBefore: 240, beforeAutospacing: false, spaceAfter: 160, spaceAfterLines: 100, afterAutospacing: true,
    });
    expect(selection().context.paragraphProperties.spaceBeforeLines).toBe(0);
    expect(applyYrsToolbarFormatting(session, map(), { type: 'paragraphSpacing', after: 0 })).toBe(true);
    expect(selection().context.paragraphProperties).toMatchObject({ spaceBefore: 240, spaceAfter: 0, afterAutospacing: false });
    expect(selection().context.paragraphProperties.spaceAfterLines).toBe(0);
  });

  test('applies dialog line and paragraph spacing together in suggesting mode', async () => {
    const { session, map, selection } = await selected('hello world', 0, 0);
    expect(applyYrsToolbarFormatting(session, map(), { type: 'paragraphSpacing', before: 240, after: 120, lineSpacing: 360 },
      { name: 'Reviewer', date: '2026-10-31T10:00:00Z' })).toBe(true);
    expect(selection().context.paragraphProperties).toMatchObject({ spaceBefore: 240, spaceAfter: 120, lineSpacing: 360, lineSpacingRule: 'auto' });
  });

  test('toggles superscript and subscript exclusively over a range', async () => {
    const { session, map, selection } = await selected('hello world', 0, 5);
    expect(applyYrsToolbarFormatting(session, map(), 'superscript')).toBe(true);
    expect(selection().context.superscript).toBe(true);
    expect(selection().context.subscript).toBe(false);
    expect(applyYrsToolbarFormatting(session, map(), 'subscript')).toBe(true);
    expect(selection().context.superscript).toBe(false);
    expect(selection().context.subscript).toBe(true);
    session.setSelection(
      { story: 'body', paraId: selection().context.paraId, offset: 0 },
      { story: 'body', paraId: selection().context.paraId, offset: 11 }
    );
    expect(selection().context.subscript).toBe('mixed');
  });

  test('reads highlight from the authoritative selection', async () => {
    const { session, map, selection } = await selected('hello world', 0, 5);
    applyYrsToolbarFormatting(session, map(), { type: 'highlightColor', value: 'FFFF00' });
    expect(selection().context.highlight).toBe('yellow');
    applyYrsToolbarFormatting(session, map(), { type: 'highlightColor', value: 'none' });
    expect(selection().context.highlight).toBeNull();
  });

  test('choosing the paragraph default font size leaves the selected runs unsized', async () => {
    const { session, map, selection } = await selected('hello', 0, 5);
    session.setParagraphAttrs(selection().range, { defaultTextFormatting: { fontSize: 24 } });

    expect(applyYrsToolbarFormatting(session, map(), { type: 'fontSize', value: 12 })).toBe(false);
    expect(session.storySegments('body').filter((segment) => segment.kind === 'text')
      .map((segment) => segment.attributes.fontSize)).toEqual([undefined]);
  });

  test('a collapsed caret leaves formatting to the stored caret marks', async () => {
    const { session, map } = await selected('hello', 2, 2);
    expect(applyYrsToolbarFormatting(session, map(), 'bold')).toBe(false);
    expect(applyYrsToolbarFormatting(session, map(), { type: 'fontSize', value: 20 })).toBe(false);
    expect(session.storySegments('body').filter((segment) => segment.kind === 'text')
      .map((segment) => segment.attributes)).toEqual([{}]);
  });

  test('stores script and highlight for a collapsed caret and overlays them', async () => {
    const { selection } = await selected('hello', 5, 5);
    const context = selection().context;
    expect(storedYrsToolbarFormatting(context, 'superscript')).toEqual({
      type: 'toggle',
      mark: 'superscript',
      active: false,
    });
    const overlaid = withStoredYrsFormatting(selection(), {
      clear: false,
      delta: { highlight: 'green', other: { superscript: true, subscript: null } },
    });
    expect(overlaid.context.superscript).toBe(true);
    expect(overlaid.context.subscript).toBe(false);
    expect(overlaid.context.highlight).toBe('green');
    const cleared = withStoredYrsFormatting(selection(), { clear: true, delta: {} });
    expect(cleared.context.superscript).toBe(false);
    expect(cleared.context.highlight).toBeNull();
  });
});

function wholeStory(session: YrsSession, story: string): YrsStoryRange {
  const spans = session.paragraphSpans(story);
  const last = spans[spans.length - 1]!;
  return { story, start: { paraId: spans[0]!.paraId, offset: 0 }, end: { paraId: last.paraId, offset: last.length } };
}

function positionMap(session: YrsSession, story: string) {
  return createYrsInputPositionMap(story, session.paragraphSpans(story));
}

function insertTextCell(session: YrsSession, at: YrsLoc, text: string): string {
  const { createdStoryIds: [story] } = session.insertTable(at, 1, 1);
  session.insertText({ story: story!, paraId: session.paragraphs(story!)[0]!.paraId, offset: 0 }, text);
  return story!;
}

/** A body paragraph above a table of `texts`, the caret in the `anchor` cell and `anchor`..`head` selected. */
async function tableSelected(texts: string[][], anchor: [number, number], head: [number, number]) {
  const session = await createYrsSession();
  sessions.push(session);
  const { paraId } = session.createStory('body', 'Body text');
  const { table } = session.insertTable({ story: 'body', paraId, offset: 9 }, texts.length, texts[0]!.length);
  const stories = texts.map((row, rowIndex) => row.map((text, column) => {
    const story = yrsCellStory(session, { ...table, row: rowIndex, column })!;
    if (text) session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 }, text);
    return story;
  }));
  const cell = ([row, column]: [number, number]) => ({ ...table, row, column });
  const caret: YrsLoc = { story: stories[anchor[0]]![anchor[1]]!, paraId: '', offset: 0 };
  caret.paraId = session.paragraphs(caret.story)[0]!.paraId;
  session.setSelection(caret);
  session.setCellSelection({ anchor: cell(anchor), head: cell(head) });
  const body = session.paragraphs('body').find((paragraph) => paragraph.text === 'Body text')!.paraId;
  return {
    session,
    stories,
    body: { story: 'body', start: { paraId: body, offset: 0 }, end: { paraId: body, offset: 9 } } as YrsStoryRange,
    map: () => positionMap(session, caret.story),
    whole: (story: string) => wholeStory(session, story),
    context: (story: string) => session.selectionContext(wholeStory(session, story)),
  };
}

const TEXTS = [['Alpha', 'Beta', 'Gamma'], ['Delta', 'Epsilon', 'Zeta']];
const SELECTED: Array<[number, number]> = [[0, 0], [0, 1], [1, 0], [1, 1]];
const OUTSIDE: Array<[number, number]> = [[0, 2], [1, 2]];
const COVERED: Array<[string, FormattingAction, (context: YrsSelectionContext) => unknown, unknown]> = [
  ['fontSize', { type: 'fontSize', value: 15 }, (context) => context.fontSize, 30],
  ['fontFamily', { type: 'fontFamily', value: 'Arial' }, (context) => context.fontFamily, 'Arial'],
  ['bold', 'bold', (context) => context.bold, true],
  ['italic', 'italic', (context) => context.italic, true],
  ['underline', 'underline', (context) => context.underline, true],
  ['strikethrough', 'strikethrough', (context) => context.strike, true],
  ['superscript', 'superscript', (context) => context.superscript, true],
  ['subscript', 'subscript', (context) => context.subscript, true],
  ['textColor', { type: 'textColor', value: 'FF0000' }, (context) => context.color, 'FF0000'],
  ['highlightColor', { type: 'highlightColor', value: 'FFFF00' }, (context) => context.highlight, 'yellow'],
];

describe('toolbar formatting over a multi-cell selection', () => {
  for (const [name, action, read, expected] of COVERED) {
    test(`${name} formats the whole text of every selected cell and nothing else`, async () => {
      const { session, stories, body, map, context } = await tableSelected(TEXTS, [0, 0], [1, 1]);
      const outside = () => [...OUTSIDE.map(([row, column]) => context(stories[row]![column]!)), session.selectionContext(body)];
      const before = outside();
      expect(applyYrsToolbarFormatting(session, map(), action)).toBe(true);
      expect(SELECTED.map(([row, column]) => read(context(stories[row]![column]!))))
        .toEqual(SELECTED.map(() => expected));
      expect(outside()).toEqual(before);
    });
  }

  test('clearFormatting clears every selected cell and nothing else', async () => {
    const { session, stories, body, map, whole, context } = await tableSelected(TEXTS, [1, 1], [0, 0]);
    for (const range of [...stories.flat().map(whole), body]) session.formatRange(range, { bold: true, fontSize: 14 });
    expect(applyYrsToolbarFormatting(session, map(), 'clearFormatting')).toBe(true);
    expect(SELECTED.map(([row, column]) => context(stories[row]![column]!)))
      .toMatchObject(SELECTED.map(() => ({ bold: false, fontSize: null })));
    expect([...OUTSIDE.map(([row, column]) => context(stories[row]![column]!)), session.selectionContext(body)])
      .toMatchObject([0, 1, 2].map(() => ({ bold: true, fontSize: 28 })));
  });

  test('cells of different and mixed sizes all take the chosen size', async () => {
    const { session, stories, map, whole, context } = await tableSelected([['Alpha', 'Beta'], ['Delta', 'Epsilon']], [0, 0], [1, 1]);
    session.formatRange(whole(stories[0]![0]!), { fontSize: 12 });
    session.formatRange(whole(stories[0]![1]!), { fontSize: 14 });
    session.formatRange({ ...whole(stories[1]![0]!), end: { ...whole(stories[1]![0]!).end, offset: 3 } }, { fontSize: 10 });
    expect(applyYrsToolbarFormatting(session, map(), { type: 'fontSize', value: 12 })).toBe(true);
    expect(stories.flat().map((story) => context(story).fontSize)).toEqual([24, 24, 24, 24]);
  });

  test('a toggle turns on across the cells unless all their text has it, and then off', async () => {
    const { session, stories, map, whole, context } = await tableSelected([['Alpha', 'Beta'], ['', 'Epsilon']], [0, 0], [1, 1]);
    const blank = stories[1]![0]!;
    session.splitParagraph({ story: blank, paraId: session.paragraphs(blank)[0]!.paraId, offset: 0 });
    session.formatRange(whole(stories[0]![0]!), { bold: true });
    const withText = [stories[0]![0]!, stories[0]![1]!, stories[1]![1]!];
    expect(applyYrsToolbarFormatting(session, map(), 'bold')).toBe(true);
    expect(withText.map((story) => context(story).bold)).toEqual([true, true, true]);
    expect(applyYrsToolbarFormatting(session, map(), 'bold')).toBe(true);
    expect(withText.map((story) => context(story).bold)).toEqual([false, false, false]);
  });

  test('bold toggles direct and nested cell text in the same direction', async () => {
    const { session, stories, map, whole } = await tableSelected([['Alpha', 'Beta']], [0, 0], [0, 1]);
    const [first, second] = stories[0]!;
    session.formatRange(whole(first!), { bold: true });
    session.formatRange(whole(second!), { bold: true });
    const nested = insertTextCell(session, { story: first!, ...whole(first!).start }, 'Nested');
    session.setSelection({ story: first!, ...whole(first!).start, offset: 1 });
    const bold = () => [first!, nested, second!].flatMap((story) => session.storySegments(story)
      .filter((segment) => segment.kind === 'text')
      .map(({ text, attributes }) => [text, attributes.bold === true]));

    expect(bold()).toEqual([['Alpha', true], ['Nested', false], ['Beta', true]]);
    expect(applyYrsToolbarFormatting(session, map(), 'bold')).toBe(true);
    expect(bold()).toEqual([['Alpha', false], ['Nested', false], ['Beta', false]]);

    session.formatRange(whole(first!), { bold: true });
    session.formatRange(whole(nested), { bold: false });
    expect(bold()).toEqual([['Alpha', true], ['Nested', false], ['Beta', false]]);
    expect(applyYrsToolbarFormatting(session, map(), 'bold')).toBe(true);
    expect(bold()).toEqual([['Alpha', true], ['Nested', true], ['Beta', true]]);
  });

  test('choosing the current cell font size also sets nested cell text to that size', async () => {
    const { session, stories, map, whole, context } = await tableSelected([['Alpha', 'Beta']], [0, 0], [0, 1]);
    const [first, second] = stories[0]!;
    session.formatRange(whole(first!), { fontSize: 12 });
    session.formatRange(whole(second!), { fontSize: 12 });
    const nested = insertTextCell(session, { story: first!, ...whole(first!).start }, 'Nested');
    session.formatRange(whole(nested), { fontSize: 14 });
    session.setSelection({ story: first!, ...whole(first!).start, offset: 1 });
    const sizes = () => [first!, nested, second!].map((story) => context(story).fontSize);

    expect(sizes()).toEqual([24, 28, 24]);
    expect(applyYrsToolbarFormatting(session, map(), { type: 'fontSize', value: 12 })).toBe(true);
    expect(sizes()).toEqual([24, 24, 24]);
  });

  test('one toolbar action undoes in one step', async () => {
    const { session, stories, map, whole, context } = await tableSelected([['Alpha', 'Beta'], ['Delta', 'Epsilon']], [0, 0], [1, 1]);
    session.formatRange(whole(stories[0]![0]!), { fontSize: 10 });
    session.formatRange(whole(stories[0]![1]!), { fontSize: 14 });
    session.addUndoBoundary();
    expect(applyYrsToolbarFormatting(session, map(), { type: 'fontSize', value: 12 })).toBe(true);
    expect(stories.flat().map((story) => context(story).fontSize)).toEqual([24, 24, 24, 24]);
    expect(session.undo()).toBe(true);
    expect(stories.flat().map((story) => context(story).fontSize)).toEqual([20, 28, null, null]);
  });

  test('a text selection inside one cell formats only that text', async () => {
    const { session, stories, context } = await tableSelected([['Alpha', 'Beta']], [0, 0], [0, 0]);
    const story = stories[0]![0]!;
    const paraId = session.paragraphs(story)[0]!.paraId;
    session.setSelection({ story, paraId, offset: 0 }, { story, paraId, offset: 3 });
    expect(applyYrsToolbarFormatting(session, positionMap(session, story), 'bold')).toBe(true);
    const part = (start: number, end: number) =>
      session.selectionContext({ story, start: { paraId, offset: start }, end: { paraId, offset: end } }).bold;
    expect([part(0, 3), part(3, 5), context(stories[0]![1]!).bold]).toEqual([true, false, false]);
  });

  test('a text range in another table takes precedence over a multi-cell selection', async () => {
    const { session, stories, whole, context } = await tableSelected([['Alpha', 'Beta']], [0, 0], [0, 1]);
    const story = insertTextCell(session, { story: 'body', ...whole('body').end }, 'Gamma');
    const { start, end } = whole(story);
    session.setSelection({ story, ...start }, { story, ...end, offset: 3 });
    expect(session.cellSelection()).toMatchObject({ anchor: { column: 0 }, head: { column: 1 } });

    expect(applyYrsToolbarFormatting(session, positionMap(session, story), 'bold')).toBe(true);
    expect(session.selectionContext({ story, start, end: { ...end, offset: 3 } }).bold).toBe(true);
    expect(session.selectionContext({ story, start: { ...start, offset: 3 }, end }).bold).toBe(false);
    expect(stories.flat().map((cell) => context(cell).bold)).toEqual([false, false]);
  });

  test('a body text range beside a cell selection formats only that range', async () => {
    const { session, stories, body, context } = await tableSelected(TEXTS, [0, 0], [1, 1]);
    session.setSelection({ story: 'body', ...body.start }, { story: 'body', paraId: body.start.paraId, offset: 4 });
    expect(applyYrsToolbarFormatting(session, positionMap(session, 'body'), 'bold')).toBe(true);
    expect([
      session.selectionContext({ ...body, end: { ...body.end, offset: 4 } }).bold,
      session.selectionContext({ ...body, start: { ...body.start, offset: 4 } }).bold,
      ...stories.flat().map((story) => context(story).bold),
    ]).toEqual([true, false, false, false, false, false, false, false]);
  });
});

describe('a selection over locked contents in the in-page editor', () => {
  const line = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const control = (id: number, lock: string, content: string) =>
    `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${lock}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

  async function opened(body?: string) {
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
    const held = control(9, '<w:lock w:val="contentLocked"/>', line('Locked words') + control(10, '', line('Field words')) + line('Locked end'));
    zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body ?? line('Before') + held + line('After')}<w:sectPr/></w:body></w:document>`);
    const session = await createYrsSession();
    sessions.push(session);
    session.openDocx(await zip.generateAsync({ type: 'uint8array' }), true);
    session.beginUndoCapture();
    const at = (text: string) => {
      const story = session.storyIds().find((id) => session.paragraphs(id).some((entry) => entry.text === text))!;
      return { story, paraId: session.paragraphs(story).find((entry) => entry.text === text)!.paraId };
    };
    const select = (from: string, to: string) => {
      const { story } = at(from);
      session.setSelection({ ...at(from), offset: 0 }, { ...at(to), offset: session.paragraphSpans(story).find((span) => span.paraId === at(to).paraId)!.length });
    };
    const press = (action: FormattingAction) => {
      const { story } = session.selection()!.head;
      return applyYrsToolbarFormatting(session, createYrsInputPositionMap(story, session.paragraphSpans(story)), action);
    };
    const bold = () => ['Before', 'Locked words', 'Field words', 'Locked end', 'After'].filter((text) => session.storySegments(at(text).story)
      .some((segment) => segment.kind === 'text' && segment.text === text && segment.attributes.bold != null));
    return { session, at, select, press, bold };
  }

  test('bold reaches the open text, comes off again and is one undo', async () => {
    for (const [from, to, open] of [['Before', 'After', ['Before', 'Field words', 'After']], ['Locked words', 'Locked end', ['Field words']]] as const) {
      const { session, select, press, bold } = await opened();
      select(from, to);
      expect(press('bold')).toBe(true);
      expect(bold()).toEqual([...open]);
      session.addUndoBoundary();
      expect(press('bold')).toBe(true);
      expect(bold()).toEqual([]);
      expect(session.undo()).toBe(true);
      expect(bold()).toEqual([...open]);
    }
  });

  test('a cell beside one with only locked text takes the format, and a next one too', async () => {
    const cell = (content: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
    const value = control(9, '<w:lock w:val="contentLocked"/>', line('Value')) + '<w:p/>';
    for (const cells of [cell(line('Label')) + cell(value), cell(value) + cell(line('Label'))]) {
      const { session, at, press } = await opened(`${line('Before')}<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cells}</w:tr></w:tbl>${line('After')}`);
      session.setSelection({ ...at('Label'), offset: 2 });
      session.setCellSelection({ anchor: { story: 'body', tableIndex: 0, row: 0, column: 0 }, head: { story: 'body', tableIndex: 0, row: 0, column: 1 } });
      const has = (text: string, key: string) => session.storySegments(at(text).story).some((segment) => segment.kind === 'text' && segment.text === text && segment.attributes[key] != null);
      for (const [action, key] of [['bold', 'bold'], ['strikethrough', 'strike'], [{ type: 'fontSize', value: 20 }, 'fontSize']] as [FormattingAction, string][]) {
        expect(press(action)).toBe(true);
        expect([has('Label', key), has('Value', key)]).toEqual([true, false]);
      }
    }
  });

  test('a selection without open text stays as it is, and bullets and alignment reach the open control', async () => {
    const { session, at, select, press } = await opened();
    select('Locked words', 'Locked words');
    const before = session.encodeStateVector();
    for (const action of ['bold', 'strikethrough', 'clearFormatting', 'bulletList', { type: 'alignment', value: 'center' }, { type: 'fontSize', value: 20 }] as FormattingAction[]) {
      let changed = false;
      try { changed = press(action); } catch (error) { expect(error).toMatchObject({ code: 'locked-target' }); }
      expect([action, changed]).toEqual([action, false]);
    }
    expect(session.encodeStateVector()).toEqual(before);
    select('Locked words', 'Locked end');
    expect(press('bulletList')).toBe(true);
    expect(press({ type: 'alignment', value: 'center' })).toBe(true);
    const properties = (text: string) => session.paragraphs(at(text).story).find((entry) => entry.text === text)!.properties;
    expect(['Locked words', 'Field words', 'Locked end'].map((text) => [properties(text).numPr != null, properties(text).alignment ?? null]))
      .toEqual([[false, null], [true, 'center'], [false, null]]);
  });
});
