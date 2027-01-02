import { afterEach, expect, spyOn, test } from 'bun:test';
import type { YrsSession, YrsStorySegment } from './index';
import { applyListToggle } from './listCommands';
import type { DocxCommandKind } from './residentCommandProtocol';
import { planResidentListChanges } from './residentCommandLists';
import { closeCommandEngines, command, execute, openCommandEngine, TIMEOUT, type CommandArm } from './residentCommandTestSupport';

afterEach(closeCommandEngines);

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (text: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${paragraph(text)}</w:tc></w:tr></w:tbl>`;
const control = (id: number, text: string, lock = '') => `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${lock && `<w:lock w:val="${lock}"/>`}</w:sdtPr><w:sdtContent>${paragraph(text)}</w:sdtContent></w:sdt>`;
const lines = (count: number) => Array.from({ length: count }, (_, index) => paragraph(`Line ${index}`)).join('');

function selectAll(arm: CommandArm) {
  const body = arm.engine.paragraphs('body'), last = body.at(-1)!;
  execute(arm, command(arm, 'select', { selection: { anchor: { story: 'body', paraId: body[0]!.paraId, offset: 0 }, focus: { story: 'body', paraId: last.paraId, offset: last.text.length } } }));
}

/** Each paragraph with what lists and indents change, a list named by the order in which it is met. */
function formats({ engine }: CommandArm) {
  const names = new Map<unknown, number>();
  const named = (value: unknown) => value == null ? null : names.get(value) ?? names.set(value, names.size).get(value)!;
  return engine.geometryReader.storyIds().flatMap((story) => engine.paragraphs(story).map(({ text, properties }) => {
    const list = properties.numPr as { numId?: number; ilvl?: number } | null | undefined;
    return [story, text, named(list?.numId), list?.ilvl ?? null, named((properties.listDef as { key?: unknown } | null | undefined)?.key),
      properties.listIsBullet ?? null, properties.listNumFmt ?? null, properties.indentLeft ?? null, properties.indentFirstLine ?? null, properties.hangingIndent ?? null];
  }));
}

const ACTS: [name: string, kind: DocxCommandKind, payload: object][] = [
  ['bullets', 'toggleList', { kind: 'bullet' }], ['bullets off', 'toggleList', { kind: 'bullet' }], ['numbers', 'toggleList', { kind: 'numbered' }],
  ['deeper', 'changeIndent', { direction: 'increase' }], ['higher', 'changeIndent', { direction: 'decrease' }], ['off the list', 'changeIndent', { direction: 'decrease' }],
  ['indent', 'changeIndent', { direction: 'increase' }], ['outdent', 'changeIndent', { direction: 'decrease' }],
];

test('lists and indents write a text in one piece however long it is, and are one undo step', async () => {
  for (const count of [20, 40]) for (const [content, writes] of [
    [lines(count), 1],
    // In front of the table, right behind it, the rest, right behind the control, the rest, the cell and the control.
    [lines(count) + table('Cell') + lines(count) + control(7, 'Held') + lines(count), 7],
  ] as const) {
    const arm = await openCommandEngine([], { bodyXml: content });
    selectAll(arm);
    const written = spyOn(arm.engine, 'setParagraphAttrs');
    for (const [name, kind, payload] of ACTS) {
      const before = formats(arm);
      written.mockClear();
      expect([name, execute(arm, command(arm, kind, payload as never)).status]).toEqual([name, 'applied']);
      expect([name, count, written.mock.calls.length]).toEqual([name, count, writes]);
      const after = formats(arm);
      expect(after.filter((entry, index) => JSON.stringify(entry) === JSON.stringify(before[index]))).toEqual([]);
      execute(arm, command(arm, 'undo', {}));
      expect([name, formats(arm)]).toEqual([name, before]);
      execute(arm, command(arm, 'redo', {}));
      expect([name, formats(arm)]).toEqual([name, after]);
    }
    closeCommandEngines();
  }
}, TIMEOUT);

test('a suggestion of a list or an indent is one change for each paragraph', async () => {
  for (const [name, kind, payload] of [ACTS[0]!, ACTS[2]!, ACTS[6]!]) {
    const arm = await openCommandEngine([], { bodyXml: lines(12) });
    selectAll(arm);
    const written = spyOn(arm.engine, 'setParagraphAttrs');
    execute(arm, command(arm, kind, { ...payload, suggesting: { name: 'Ada', date: '2027-01-01T00:00:00Z' } } as never));
    expect([name, written.mock.calls.length]).toEqual([name, 12]);
    closeCommandEngines();
  }
}, TIMEOUT);

test('a locked line between the others keeps its form', async () => {
  const arm = await openCommandEngine([], { bodyXml: lines(5) + control(7, 'Locked', 'contentLocked') + lines(5) });
  selectAll(arm);
  const locked = () => formats(arm).find(([, text]) => text === 'Locked');
  const before = locked();
  for (const [name, kind, payload] of ACTS) {
    expect([name, execute(arm, command(arm, kind, payload as never)).status]).toEqual([name, 'applied']);
    expect([name, locked()]).toEqual([name, before]);
  }
}, TIMEOUT);

test('runs leave the same document as paragraph by paragraph, whatever the lines are', async () => {
  /** The engine as one in which a table stands in front of every paragraph, so that each is written by itself. */
  const apart = (engine: CommandArm['engine']) => Object.assign(Object.create(engine) as typeof engine, {
    storySegments: (story: string) => engine.paragraphs(story).flatMap(({ paraId }): YrsStorySegment[] => [
      { kind: 'embed', embedKind: 'table', payload: {}, attributes: {} }, { kind: 'pilcrow', paraId, properties: {}, attributes: {} }]),
  });
  for (let seed = 1; seed <= 12; seed++) {
    let state = seed;
    const next = (options: number) => (state = (state * 1103515245 + 12345) % 2147483648) % 65536 % options;
    const bodyXml = Array.from({ length: 24 }, (_, index) => [table(`Cell ${index}`), control(index + 1, `Held ${index}`), '', '', '', '', ''][next(7)]! + paragraph(`Line ${index}`)).join('');
    const arms = [await openCommandEngine([], { bodyXml }), await openCommandEngine([], { bodyXml })];
    const act = (arm: CommandArm, engine: CommandArm['engine'], ranges: ReturnType<YrsSession['paragraphParts']>['parts'], name: string) => {
      if (name === 'bullet' || name === 'numbered') return applyListToggle(engine as never, ranges, name);
      for (const range of ranges) for (const change of planResidentListChanges(engine, range, { direction: name as 'increase' })) arm.engine.setParagraphAttrs(change.range, change.attrs);
    };
    const first = Array.from({ length: 24 }, () => ['bullet', 'numbered', 'increase', null, null][next(5)]!);
    const from = next(8), to = 23 - next(8), acts = Array.from({ length: 8 }, () => ['bullet', 'numbered', 'increase', 'decrease'][next(4)]!);
    const counts = arms.map((arm, index) => {
      const body = arm.engine.paragraphs('body');
      first.forEach((name, line) => {
        const at = { paraId: body[line]!.paraId, offset: body[line]!.text.length };
        if (name) act(arm, arm.engine, [{ story: 'body', start: at, end: at }], name);
      });
      const written = spyOn(arm.engine, 'setParagraphAttrs');
      const seen = acts.map((name) => {
        const { parts } = arm.engine.paragraphParts({ story: 'body', start: { paraId: body[from]!.paraId, offset: 0 }, end: { paraId: body[to]!.paraId, offset: body[to]!.text.length } });
        act(arm, index === 0 ? arm.engine : apart(arm.engine), parts, name);
        return [name, formats(arm)];
      });
      return { seen, writes: written.mock.calls.length };
    });
    expect([seed, counts[0]!.seen]).toEqual([seed, counts[1]!.seen]);
    expect(counts[0]!.writes).toBeLessThan(counts[1]!.writes);
    closeCommandEngines();
  }
}, TIMEOUT);
