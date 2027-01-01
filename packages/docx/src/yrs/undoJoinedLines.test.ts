import { afterEach, expect, test } from 'bun:test';
import { unzipContainer } from '../docx/wasm';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import type { DocxCommandKind } from './residentCommandProtocol';
import { closeCommandEngines, command, execute, openCommandEngine, selection, TIMEOUT, type OpenedCommandArm } from './residentCommandTestSupport';

const sessions: YrsSession[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
  closeCommandEngines();
});

type Key = [DocxCommandKind, Record<string, unknown>?];
const DELETE: Key = ['deleteForward'];
const BACKSPACE: Key = ['deleteBackward'];
const ENTER: Key = ['paragraphBreak'];
const times = (count: number, key: Key): Key[] => Array.from({ length: count }, () => key);

const line = (text: string, style: string, align: string, more = '') =>
  `<w:p><w:pPr><w:pStyle w:val="${style}"/>${more}<w:jc w:val="${align}"/></w:pPr>${text && `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`;
const LETTERS = line('Alpha', 'Heading1', 'center') + line('Be', 'Heading2', 'right', '<w:pageBreakBefore/>') + line('Gam', 'Title', 'both', '<w:ind w:left="720"/>') + line('Delta', 'Normal', 'center');
const EMPTY = line('Alpha', 'Heading1', 'center') + line('', 'Heading2', 'right') + line('', 'Title', 'both') + line('Delta', 'Normal', 'center');
const STYLES = `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${
  ['Normal', 'Heading1', 'Heading2', 'Title'].map((id) => `<w:style w:type="paragraph"${id === 'Normal' ? ' w:default="1"' : ''} w:styleId="${id}"><w:name w:val="${id}"/></w:style>`).join('')
}</w:styles>`;

const holds = (session: Pick<YrsSession, 'storySegments'>, story: string) => JSON.parse(JSON.stringify(session.storySegments(story)));
const written = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml'])
  .replace(/ xml:space="preserve"| w14:(?:paraId|textId)="\w*"/g, '').match(/<w:body>[\s\S]*<\/w:body>/)![0];
const saved = async (session: YrsSession) => written(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));

let client = 91_000;
/** Somebody who joins with the document `arm` holds now. */
async function joined(arm: OpenedCommandArm): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: client += 3 });
  sessions.push(session);
  const parts = session.openDocx(arm.bytes.slice(), false);
  const state = arm.engine.encodeState();
  session.bootstrapPeerWithProvenance(state, arm.engine.encodePeerMetadata!(), arm.bytes.slice(), parts, arm.native.encode_edit_provenance_for_transfer(state));
  return session;
}

/** Presses `keys` from the caret at `at`, each `pause` after the one before, and gives the undo steps they make. */
async function press(bodyXml: string, [index, offset]: [number, number | 'end'], keys: Key[], { pause = 33, story = 'body', extra = {} } = {}) {
  const arm = await openCommandEngine([], { bodyXml, stylesXml: STYLES, clientId: client += 3 });
  const second = await joined(arm);
  const file = await saved(second);
  const start = arm.engine.paragraphs(story)[index]!;
  const at = offset === 'end' ? start.text.length : offset;
  const states = [holds(arm.engine, story)];
  let now = 1_000;
  let placed: Record<string, unknown> = { selection: selection(start.paraId, at, at, story) };
  for (const [kind, payload] of keys) {
    const result = execute(arm, command(arm, kind, { ...payload, ...extra, ...placed } as never, { inputTime: now }));
    expect(result.status).toBe('applied');
    placed = {};
    now += pause;
    states.push(holds(arm.engine, story));
  }
  const everybody = async () => {
    second.applyUpdate(arm.engine.encodeStateAsUpdate(second.encodeStateVector()));
    const state = holds(arm.engine, story);
    expect(holds(second, story)).toEqual(state);
    expect(holds(await joined(arm), story)).toEqual(state);
    return state;
  };
  const history = async (kind: 'undo' | 'redo') => {
    const seen = [];
    for (;;) {
      const result = execute(arm, command(arm, kind, {}, { inputTime: now += 1_000 }));
      if (result.status !== 'applied') return seen;
      const { canUndo, canRedo } = result.editState!;
      seen.push({ state: await everybody(), canUndo, canRedo, caret: arm.state.selection!.focus });
    }
  };
  const undone = await history('undo');
  expect(undone.at(-1)!.state).toEqual(states[0]);
  expect(undone.map(({ canUndo }) => canUndo)).toEqual(undone.map((_, step) => step < undone.length - 1));
  expect(undone.every(({ canRedo }) => canRedo)).toBe(true);
  for (const { state } of undone) expect(states).toContainEqual(state);
  for (const { state, caret } of undone) expect(state.some((segment: { paraId?: string }) => segment.paraId === caret.paraId)).toBe(true);
  expect(await saved(second)).toBe(file);
  expect(await saved(await joined(arm))).toBe(file);
  const redone = await history('redo');
  expect(redone.map(({ state }) => state)).toEqual([...undone.slice(0, -1).reverse().map(({ state }) => state), states.at(-1)]);
  const again = await history('undo');
  expect(again.map(({ state }) => state)).toEqual(undone.map(({ state }) => state));
  expect(await saved(second)).toBe(file);
  return { steps: undone.length, undone };
}

for (const [name, body, keys] of [['letters between them', LETTERS, 8], ['empty lines', EMPTY, 3]] as const) {
  test(`Delete held over three line ends, ${name}: every Undo gives everybody the same lines`, async () => {
    expect((await press(body, [0, 'end'], times(keys, DELETE))).steps).toBe(3);
  }, TIMEOUT);

  test(`Backspace held over three line ends, ${name}: one Undo`, async () => {
    expect((await press(body, [3, 0], times(keys, BACKSPACE))).steps).toBe(1);
  }, TIMEOUT);

  test(`Delete pressed slowly, ${name}: one Undo each`, async () => {
    expect((await press(body, [0, 'end'], times(keys, DELETE), { pause: 700 })).steps).toBe(keys);
  }, TIMEOUT);
}

test('the caret stands after each Undo where it does when Delete was pressed slowly', async () => {
  const at = ({ caret, canUndo, canRedo }: { caret: { paraId: string; offset: number }; canUndo: boolean; canRedo: boolean }) =>
    [caret.paraId, caret.offset, canUndo, canRedo];
  const held = await press(EMPTY, [0, 'end'], times(3, DELETE));
  const slow = await press(EMPTY, [0, 'end'], times(3, DELETE), { pause: 700 });
  expect(held.undone.map(at)).toEqual(slow.undone.map(at));
}, TIMEOUT);

test('a style or an alignment set on a line and Delete at its end at once', async () => {
  expect((await press(LETTERS, [1, 'end'], [['applyParagraphStyle', { styleId: 'Title' }], DELETE])).steps).toBe(2);
  expect((await press(LETTERS, [1, 'end'], [['setParagraphAttrs', { attrs: { alignment: 'both' } }], DELETE])).steps).toBe(2);
}, TIMEOUT);

test('Enter and Delete at once give a suggested page break back to everybody', async () => {
  const who = 'w:author="Ada" w:date="2026-01-01T00:00:00Z"';
  const pageBreak = `<w:p><w:pPr><w:rPr><w:del w:id="7" ${who}/></w:rPr></w:pPr><w:del w:id="8" ${who}><w:r><w:br w:type="page"/></w:r></w:del></w:p>`;
  expect((await press(line('Alpha', 'Heading1', 'center') + pageBreak + line('Gam', 'Title', 'both'), [1, 'end'], [ENTER, DELETE])).steps).toBe(2);
}, TIMEOUT);

test('Enter, letters and selections keep their steps', async () => {
  expect((await press(LETTERS, [1, 0], [ENTER, ENTER])).steps).toBe(1);
  expect((await press(LETTERS, [0, 'end'], [DELETE, ['insertText', { text: 'x' }], ['insertText', { text: 'y' }]])).steps).toBe(1);
  expect((await press(LETTERS, [0, 'end'], [DELETE, BACKSPACE, BACKSPACE])).steps).toBe(1);
  expect((await press(EMPTY, [0, 'end'], [['deleteForward', { count: 3 }]])).steps).toBe(1);
}, TIMEOUT);

test('somebody else changes the document between two presses', async () => {
  for (const theirs of ['a letter in the joined line', 'an alignment of the joined line', 'a join of the joined line'] as const) {
    const arm = await openCommandEngine([], { bodyXml: EMPTY, stylesXml: STYLES, clientId: client += 3 });
    const second = await joined(arm);
    const first = arm.engine.paragraphs('body')[0]!;
    const exchange = () => {
      second.applyUpdate(arm.engine.encodeStateAsUpdate(second.encodeStateVector()));
      arm.engine.applyUpdate(second.encodeStateAsUpdate(arm.engine.encodeStateVector()));
    };
    expect(execute(arm, command(arm, 'deleteForward', { selection: selection(first.paraId, 5) }, { inputTime: 1_000 })).status).toBe('applied');
    exchange();
    const at = { story: 'body', paraId: second.paragraphs('body')[0]!.paraId, offset: 0 };
    if (theirs.startsWith('a letter')) second.insertText(at, 'z');
    else if (theirs.startsWith('an')) second.setParagraphAttrs({ story: 'body', start: at, end: at }, { alignment: 'both' });
    else second.mergeParagraphs('body', at.paraId);
    exchange();
    const line = arm.engine.paragraphs('body')[0]!;
    expect(execute(arm, command(arm, 'deleteForward', { selection: selection(line.paraId, line.text.length) }, { inputTime: 1_033 })).status).toBe('applied');
    const seen = [];
    for (let step = 0; step < 4; step += 1) {
      exchange();
      const state = holds(arm.engine, 'body');
      expect(holds(second, 'body')).toEqual(state);
      expect(holds(await joined(arm), 'body')).toEqual(state);
      seen.push(state);
      if (execute(arm, command(arm, 'undo', {}, { inputTime: 2_000 + step * 1_000 })).status !== 'applied') break;
    }
    // A line end that somebody else has taken does not part the two presses.
    expect({ theirs, undos: seen.length - 1 }).toEqual({ theirs, undos: theirs.startsWith('a join') ? 1 : 2 });
  }
}, TIMEOUT);

test('Delete held while suggesting is one Undo', async () => {
  const author = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
  for (const body of [LETTERS, EMPTY]) {
    expect((await press(body, [0, 'end'], times(3, DELETE), { extra: { suggesting: author } })).steps).toBe(1);
  }
}, TIMEOUT);

test('Delete held in a table cell', async () => {
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${EMPTY}</w:tc></w:tr></w:tbl>${line('After', 'Normal', 'center')}`;
  const arm = await openCommandEngine([], { bodyXml: table, stylesXml: STYLES });
  const { story } = (arm.engine.tablePayload('body', 0)!.rows as Array<{ cells: Array<{ story: string }> }>)[0]!.cells[0]!;
  closeCommandEngines();
  expect((await press(table, [0, 'end'], times(3, DELETE), { story })).steps).toBe(3);
}, TIMEOUT);
