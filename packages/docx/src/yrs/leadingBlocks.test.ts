import { afterEach, expect, test } from 'bun:test';
import { applyFrameDelta, decodeFrameDelta } from '../layout/render/frameDelta';
import { loadRustDisplayListQueryEngine } from '../layout/render/rustDisplayList';
import type { YrsStoryRange, YrsTableRange } from './index';
import { commandSelectionRange } from './residentCommandAnchors';
import type { DocxCommandSelection, DocxNavigationIntent } from './residentCommandProtocol';
import { releaseResidentSelectionReads, resolveDocxSelectionIntent, type DocxSelectionCommandIntent } from './residentCommandSelection';
import { closeCommandEngines, command, context, execute, openCommandEngine, TIMEOUT, type CommandArm } from './residentCommandTestSupport';
import { readResidentRangeHighlights } from './residentRangeHighlights';

const p = (content: string) => `<w:p>${content}</w:p>`;
const t = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const table = (...cells: string[]) => `<w:tbl><w:tblPr/><w:tblGrid>${cells.map(() => '<w:gridCol w:w="2400"/>').join('')}</w:tblGrid><w:tr>${cells.map((cell) =>
  `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${cell.startsWith('<') ? cell : p(t(cell))}</w:tc>`).join('')}</w:tr></w:tbl>`;
const control = (content: string) => `<w:sdt><w:sdtPr><w:alias w:val="Clause"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const pageBreak = p('<w:r><w:br w:type="page"/></w:r>');
const documents: Record<string, string> = {
  'a table': p(t('Front one')) + table('Ada', 'Bob') + p(t('Old words')) + p(t('Last')),
  'two tables': p(t('Front one')) + table('Ada', 'Bob') + table('Cyd') + p(t('Old words')) + p(t('Last')),
  'a control': p(t('Front one')) + control(p(t('Dan')) + p(t('Eve'))) + p(t('Old words')) + p(t('Last')),
  'a column break': p(t('Front one')) + p('<w:r><w:br w:type="column"/></w:r>' + t('Old words')) + p(t('Last')),
  'a break and a table': p(t('Front one')) + pageBreak + table('Ada', 'Bob') + p(t('Old words')) + p(t('Last')),
  'a table at the start': table('Ada', 'Bob') + p(t('Old words')) + p(t('Last')),
  'a table and an empty line': p(t('Front one')) + table('Ada', 'Bob') + p('') + p(t('Last')),
  'a nested table in the second cell': p(t('Front one')) + table('Ada', table('Bob') + p(t('Old words'))) + p(t('Last')),
  'a control in the second cell': p(t('Front one')) + table('Ada', control(p(t('Dan'))) + p(t('Old words'))) + p(t('Last')),
};
const words = ['Ada', 'Bob', 'Cyd', 'Dan', 'Eve'];
const moves = ([
  ['character', 'backward'], ['character', 'forward'], ['word', 'backward'], ['word', 'forward'], ['line', 'backward'], ['line', 'forward'],
  ['line', 'up'], ['line', 'down'], ['paragraph', 'backward'], ['document-boundary', 'backward'], ['document-boundary', 'forward'],
] as const).flatMap(([unit, direction]) => [false, true].map((extend) => ({ unit, direction, extend, goalX: 100 }) as DocxNavigationIntent));
const arms: CommandArm[] = [];
afterEach(() => {
  for (const arm of arms.splice(0)) releaseResidentSelectionReads(arm.engine);
  closeCommandEngines();
});

type State = { selection: DocxCommandSelection; cells: YrsTableRange | null };
const plain = ({ story, paraId, offset }: DocxCommandSelection['anchor']) => ({ story, paraId, offset });
const keyOf = ({ selection, cells }: State) => JSON.stringify([plain(selection.anchor), plain(selection.focus), cells]);

for (const [name, bodyXml] of Object.entries(documents)) {
  test(`no two keys but the one to the start of the document put the caret in front of ${name}, and Enter at the start of the line leaves a line behind it`, async () => {
    await loadRustDisplayListQueryEngine();
    const open = async () => { const arm = await openCommandEngine([], { bodyXml }); arms.push(arm); return arm; };
    const linesOf = ({ engine }: CommandArm) => engine.geometryReader.storyIds().flatMap((story) => engine.paragraphs(story).map(({ paraId, text }, index) =>
      ({ story, paraId, text, index, lead: engine.paragraphSegments(story, [index])[0]!.findIndex(({ kind }) => kind !== 'embed') })));
    const arm = await open(), { engine } = arm;
    engine.layoutDocumentWithRegionsRetained(JSON.stringify({
      bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } }, renderEnv: {},
    }));
    const frame = applyFrameDelta(null, decodeFrameDelta(engine.buildDisplayListFrame('{}', 0)));
    const lines = linesOf(arm);
    expect(Math.max(...lines.map(({ lead }) => lead))).toBeGreaterThan(0);
    const seen = new Map<string, { at: DocxCommandSelection['anchor']; keys: string }>();
    let edge = lines.flatMap(({ story, paraId, text, lead }) => [lead, lead + text.length].map((offset) => ({ at: { story, paraId, offset }, keys: `${story} ${text} ${offset}` })));
    for (let step = 0; step < 2; step++) edge = edge.flatMap(({ at, keys }) => moves.filter(({ unit, direction, extend }) =>
      !extend && !(unit === 'document-boundary' && direction === 'backward')).flatMap((move) => {
      arm.state.selection = { anchor: at, focus: at };
      engine.clearCellSelection();
      const intent = command(arm, 'navigate', move) as DocxSelectionCommandIntent;
      const next = plain(resolveDocxSelectionIntent({ engine, state: arm.state, command: intent, context: context(arm, intent), readLayout: () => ({ frame, layoutRevision: 0 }) }).selection.focus);
      const key = JSON.stringify(next);
      if (seen.has(key)) return [];
      const reached = { at: next, keys: `${keys}, ${move.unit} ${move.direction}` };
      seen.set(key, reached);
      return [reached];
    }));
    const inFront = [...seen.values()].filter(({ at }) => at.offset < lines.find(({ story, paraId }) => story === at.story && paraId === at.paraId)!.lead);
    expect(inFront.map(({ keys }) => keys)).toEqual([]);

    for (const line of lines.filter(({ lead }) => lead > 0)) {
      const fresh = await open();
      const same = linesOf(fresh).find(({ story, index }) => story === line.story && index === line.index)!;
      const at = { story: same.story, paraId: same.paraId, offset: same.lead };
      fresh.state.selection = { anchor: at, focus: at };
      expect(execute(fresh, command(fresh, 'paragraphBreak', {})).status).toBe('applied');
      const [first, second] = linesOf(fresh).filter(({ story }) => story === line.story).slice(line.index);
      expect([first!.text, first!.lead, second!.text, second!.lead]).toEqual(['', line.lead, line.text, 0]);
    }
  }, TIMEOUT);
}

for (const [name, bodyXml] of Object.entries(documents)) {
  test(`no three keys behind ${name} delete what the page does not show as selected`, async () => {
    await loadRustDisplayListQueryEngine();
    const arm = await openCommandEngine([], { bodyXml });
    arms.push(arm);
    const { engine } = arm;
    engine.layoutDocumentWithRegionsRetained(JSON.stringify({
      bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } }, renderEnv: {},
    }));
    const frame = applyFrameDelta(null, decodeFrameDelta(engine.buildDisplayListFrame('{}', 0)));
    // The stories of a deleted table stay in the session, so only what the body still reaches counts.
    const reached = (story: string): string => engine.storySegments(story).map((segment) => {
      if (segment.kind !== 'embed') return segment.kind === 'text' ? segment.text : '|';
      if (segment.embedKind === 'blockSdt') return reached(segment.payload.story as string);
      const rows = (segment.payload.rows ?? []) as { cells: { story: string }[] }[];
      return segment.embedKind === 'table' ? rows.flatMap(({ cells }) => cells.map((cell) => reached(cell.story))).join('') : `[${segment.embedKind}]`;
    }).join('');
    const everything = () => reached('body');
    const put = ({ selection, cells }: State) => {
      arm.state.selection = selection;
      if (cells) engine.setCellSelection(cells); else engine.clearCellSelection();
    };
    const boxes = async (range: YrsStoryRange) => (await readResidentRangeHighlights(engine, frame, [range], 0)).rects[0]!;
    const drawn = new Map<string, Awaited<ReturnType<typeof boxes>>[number] & { story: string }>();
    for (const story of engine.geometryReader.storyIds()) for (const { paraId, text } of engine.paragraphs(story)) {
      if (words.includes(text)) drawn.set(text, { story, ...(await boxes({ story, start: { paraId, offset: 0 }, end: { paraId, offset: text.length } }))[0]! });
    }
    const leads = new Map<string, string>();
    const breaks: string[] = [];
    for (const segment of engine.storySegments('body')) {
      if (segment.kind === 'embed' && segment.embedKind.endsWith('Break')) breaks.push(`[${segment.embedKind}]`);
      if (segment.kind === 'pilcrow') for (const word of breaks.splice(0)) leads.set(word, segment.paraId);
    }
    const whole = everything();
    const held = [...words, '[pageBreak]', '[columnBreak]'].filter((word) => whole.includes(word));
    expect([...drawn.keys()].sort()).toEqual(held.filter((word) => words.includes(word)));

    const seen = new Map<string, { state: State; keys: string }>();
    let edge: { state: State; keys: string }[] = [];
    const visit = (state: State, keys: string) => {
      if (!seen.has(keyOf(state))) { seen.set(keyOf(state), { state, keys }); edge.push({ state, keys }); }
    };
    for (const story of engine.geometryReader.storyIds()) for (const { paraId, length } of engine.geometryReader.paragraphSpans(story)) {
      for (const offset of new Set([0, 1, 2, 4, length].filter((at) => at <= length))) {
        const at = { story, paraId, offset };
        visit({ selection: { anchor: at, focus: at }, cells: null }, `${story} ${offset}`);
      }
    }
    for (let step = 0; step < 3; step++) {
      const from = edge;
      edge = [];
      for (const { state, keys } of from) for (const move of moves) {
        put(state);
        const intent = command(arm, 'navigate', move) as DocxSelectionCommandIntent;
        const next = resolveDocxSelectionIntent({ engine, state: arm.state, command: intent, context: context(arm, intent), readLayout: () => ({ frame, layoutRevision: 0 }) });
        visit({ selection: { anchor: plain(next.selection.anchor), focus: plain(next.selection.focus) }, cells: next.cells ?? null },
          `${keys}, ${move.extend ? 'Shift+' : ''}${move.unit} ${move.direction}`);
      }
    }

    const wrong: string[] = [];
    const tried = new Set<string>();
    for (const { state, keys } of seen.values()) {
      put(state);
      const range = commandSelectionRange(engine, state.selection)!;
      const tag = JSON.stringify([range, state.cells]);
      if (tried.has(tag)) continue;
      tried.add(tag);
      const caret = range.start.paraId === range.end.paraId && range.start.offset === range.end.offset;
      const shown = caret ? [] : await boxes({ story: range.story, start: state.selection.anchor, end: state.selection.focus });
      // A break has no letters to draw: it counts as shown between two lines, and from the start of the document. A caret
      // may delete the one beside it.
      const visible = (word: string) => leads.has(word) ? leads.get(word) !== range.start.paraId : shown.some((box) => {
        const at = drawn.get(word)!;
        return box.pageIndex === at.pageIndex && box.x < at.x + at.width && at.x < box.x + box.width && box.y < at.y + at.height && at.y < box.y + box.height;
      });
      for (const [press, unit] of [['deleteForward', null], ['deleteBackward', null], ['deleteBackward', 'backward'], ['deleteForward', 'forward']] as const) {
        put(state);
        const inputTime = ++arm.seq;
        if (unit) {
          const intent = command(arm, 'navigate', { unit: 'word', direction: unit, extend: true }, { inputTime });
          expect(execute(arm, intent).status).not.toBe('refused');
        }
        const status = execute(arm, command(arm, press, {}, { inputTime })).status;
        if (status !== 'applied') continue;
        const left = everything();
        const lost = held.filter((word) => !left.includes(word) && !visible(word) && drawn.get(word)?.story !== range.story && (drawn.has(word) || (!caret && !unit && !keys.includes('document-boundary'))) && !(state.cells && !unit));
        if (lost.length) wrong.push(`${keys}, ${unit ? 'Control+' : ''}${press}: ${lost.join(' ')} gone`);
        expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
        expect(everything()).toBe(whole);
      }
    }
    expect(tried.size).toBeGreaterThan(100);
    expect(wrong.slice(0, 12)).toEqual([]);
  }, TIMEOUT * 4);
}
