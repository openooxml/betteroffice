import { afterEach, describe, expect, spyOn, test } from 'bun:test';
import { closeCommandEngines, command, execute, openCommandEngine, TIMEOUT, type OpenedCommandArm } from './residentCommandTestSupport';
import { rememberReviewCards, rememberReviewList } from './residentReviewLists';
import { readSidebar } from './sidebarReads';

afterEach(closeCommandEngines);

const info = (id: number) => `w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"`;
const run = (value: string, properties = '') => `<w:r>${properties}<w:t xml:space="preserve">${value}</w:t></w:r>`;
const added = (id: number, value: string) => `<w:ins ${info(id)}>${value}</w:ins>`;
const gone = (id: number, value: string) => `<w:del ${info(id)}><w:r><w:delText xml:space="preserve">${value}</w:delText></w:r></w:del>`;
const line = (value: string) => `<w:p>${value}</w:p>`;
const newLook = (id: number) => `<w:rPr><w:b/><w:rPrChange ${info(id)}><w:rPr/></w:rPrChange></w:rPr>`;
const row = (mark: string, value: string) => `<w:tr>${mark && `<w:trPr>${mark}</w:trPr>`}<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${line(run(value))}</w:tc></w:tr>`;
const table = (...rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const alone = (content: string) => `<w:sdt><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const letters = 'abcdefghij'.repeat(9);

/** Two people in one document, which A `opened` or `joined`; B's edits reach A, and A's reach B, only when they are sent. */
async function openBoth(way: 'opened' | 'joined', body: string[]) {
  const bodyXml = [line(run('Elsewhere')), ...body, line(run('Last'))].join('');
  const opener = await openCommandEngine([], { bodyXml });
  const guest = await openCommandEngine([], { bodyXml, clientId: 8102, checkpoint: opener.engine.encodeState() });
  const [a, b] = way === 'opened' ? [opener, guest] : [guest, opener];
  const send = (from: OpenedCommandArm, to: OpenedCommandArm) => {
    to.engine.applyUpdate(from.engine.encodeStateAsUpdate(to.engine.encodeStateVector()));
  };
  const version = () => a.engine.proposalEngine.version();
  return {
    a, b, version,
    toA: () => send(b, a),
    toB: () => send(a, b),
    /** A's page reads the changes, as its cards show them from then on. */
    list() {
      rememberReviewList(a.engine);
      rememberReviewCards(a.engine, readSidebar(a.engine.geometryReader, [], version())!.trackedChanges.entries);
      return version();
    },
    cards: () => readSidebar(a.engine.geometryReader, [], version())!.trackedChanges.entries.map(({ type, revisionId, insertionRevisionId }) => [type, revisionId, insertionRevisionId ?? null]),
    ids: () => [...new Set(a.engine.geometryReader.listRevisions().map(({ revisionId }) => revisionId))],
    decide: (revisionId: string, seen: string, kind: 'acceptRevision' | 'rejectRevision' = 'acceptRevision') =>
      execute(a, command(a, kind, { revisionId, expectVersion: seen })),
  };
}
type Person = OpenedCommandArm['engine'];
const at = (engine: Person, paragraph: number, offset: number, story = 'body') =>
  ({ story, paraId: engine.paragraphs(story)[paragraph]!.paraId, offset });
const span = (engine: Person, paragraph: number, from: number, to: number) => {
  const { story, paraId } = at(engine, paragraph, from);
  return { story, start: { paraId, offset: from }, end: { paraId, offset: to } };
};
/** The story units before `offset` of a paragraph. */
const index = (engine: Person, paragraph: number, offset: number) =>
  engine.geometryReader.paragraphSpans('body').slice(0, paragraph).reduce((before, { length }) => before + length + 1, offset);
const cellOf = (engine: Person, tableRow: number, story = 'body') => {
  const { rows } = engine.tablePayload(story, 0) as { rows: { cells: { story: string }[] }[] };
  return rows[tableRow]!.cells[0]!.story;
};
const picture = (engine: Person, paragraph: number, offset: number) => {
  const ins = engine.geometryReader.listRevisions()[0]!;
  engine.applyRawOps('body', [{ op: 'insertEmbed', index: index(engine, paragraph, offset), kind: 'image', payload: { width: 100, height: 50 },
    attrs: { ins: { id: ins.revisionId, author: ins.author, date: ins.date } } }]);
};

describe.each(['opened', 'joined'] as const)('whoever decides %s the document', (way) => {
  const openTwo = (...body: string[]) => openBoth(way, body);

  test.each<[string, string[], (b: Person) => void]>([
    ['types into it', [line(added(7, run('First')))], (b) => { b.insertText(at(b, 1, 2), 'x'); }],
    ['takes away a letter behind the 80th', [line(added(7, run(letters)))], (b) => { b.deleteRange(span(b, 1, 85, 86)); }],
    ['makes a part of it bold', [line(added(7, run('First')))], (b) => { b.formatRange(span(b, 1, 1, 3), { bold: true }); }],
    ['puts a link on it', [line(added(7, run('First')))], (b) => {
      b.applyRawOps('body', [{ op: 'format', index: index(b, 1, 0), len: 5, attrs: { hyperlink: { href: 'https://example.com/' } } }]);
    }],
    ['takes away text that is suggested to be deleted', [line(run('One ') + gone(7, 'gone'))], (b) => { b.deleteRange(span(b, 1, 5, 6)); }],
    ['writes into a cell of the suggested row', [table(row('', 'Old'), row(`<w:ins ${info(7)}/>`, 'New'))], (b) => {
      const story = cellOf(b, 1);
      b.insertText(at(b, 0, 0, story), 'x');
    }],
    ['writes into a cell of the suggested row of a table alone in a content control', [alone(table(row('', 'Old'), row(`<w:ins ${info(7)}/>`, 'New')))], (b) => {
      b.insertText(at(b, 0, 0, cellOf(b, 1, 'body:sdt0')), 'x');
    }],
  ])('a change is not decided on the list that was read before somebody else %s', async (_what, body, alter) => {
    for (const kind of ['acceptRevision', 'rejectRevision'] as const) {
      const { b, toA, list, decide, version } = await openTwo(...body);
      const seen = list();
      alter(b.engine);
      toA();
      const before = version();
      expect(decide('7', seen, kind)).toMatchObject({ status: 'refused', reason: 'changed-revision' });
      expect(version()).toBe(before);
      expect(decide('7', list(), kind)).toMatchObject({ status: 'applied' });
    }
  }, TIMEOUT);

  test('a change is not decided on a list that shows its picture in another size', async () => {
    const { a, b, toA, toB, list, decide } = await openTwo(line(added(7, run('First'))));
    picture(a.engine, 1, 2);
    toB();
    const seen = list();
    b.engine.applyRawOps('body', [{ op: 'setEmbedAttr', index: index(b.engine, 1, 2), key: 'width', value: 300 }]);
    toA();
    expect(decide('7', seen)).toMatchObject({ status: 'refused', reason: 'changed-revision' });
    expect(decide('7', list())).toMatchObject({ status: 'applied' });
  }, TIMEOUT);

  test.each(['fn', 'en'] as const)('a change is not decided on a list read before somebody else wrote into the note it adds (%s)', async (kind) => {
    const { a, b, toA, toB, list, decide } = await openTwo(line(added(7, run('First'))));
    const { revisionId: id, author, date } = a.engine.geometryReader.listRevisions()[0]!;
    a.native.create_story(`${kind}:99`, 'Note', 'Normal', 'left');
    a.engine.applyRawOps('body', [{ op: 'insertEmbed', index: index(a.engine, 1, 2), kind: 'noteRef',
      payload: { [kind === 'fn' ? 'footnoteRefId' : 'endnoteRefId']: 99 }, attrs: { ins: { id, author, date } } }]);
    toB();
    const seen = list();
    b.engine.insertText(at(b.engine, 0, 2, `${kind}:99`), 'x');
    toA();
    expect(decide('7', seen, 'rejectRevision')).toMatchObject({ status: 'refused', reason: 'changed-revision' });
    expect(decide('7', list(), 'rejectRevision')).toMatchObject({ status: 'applied' });
  }, TIMEOUT);

  test.each<[string, string[], (b: Person) => void]>([
    ['types in another paragraph', [line(added(7, run('First')))], (b) => { b.insertText(at(b, 0, 2), 'x'); }],
    ['types right in front of it', [line(run('Before ') + added(7, run('First')))], (b) => { b.insertText(at(b, 1, 3), 'x'); }],
    ['types right behind it', [line(added(7, run('First')) + run(' after'))], (b) => { b.insertText(at(b, 1, 8), 'x'); }],
    ['starts a new paragraph in front of it', [line(run('Before ') + added(7, run('First')))], (b) => { b.splitParagraph(at(b, 1, 4)); }],
    ['deletes the paragraph before it', [line(run('Extra')), line(added(7, run('First')))], (b) => { b.deleteRange(span(b, 1, 0, 5)); }],
    ['writes into the row beside the suggested one', [table(row('', 'Old'), row(`<w:ins ${info(7)}/>`, 'New'))], (b) => { b.insertText(at(b, 0, 0, cellOf(b, 0)), 'x'); }],
    ['writes into the row beside the suggested one of a table alone in a content control', [alone(table(row('', 'Old'), row(`<w:ins ${info(7)}/>`, 'New')))], (b) => { b.insertText(at(b, 0, 0, cellOf(b, 0, 'body:sdt0')), 'x'); }],
    ['accepts another change of the same words', [line(added(7, run('First', newLook(8))))], (b) => { b.acceptChange({ revisionId: '8' }); }],
    ['decides a change beside it', [line(added(7, run('First')) + run(' and ') + gone(9, 'gone'))], (b) => { b.rejectChange({ revisionId: '9' }); }],
  ])('a change is decided in one step although somebody else %s', async (_what, body, elsewhere) => {
    for (const kind of ['acceptRevision', 'rejectRevision'] as const) {
      const { b, toA, list, decide, ids, version } = await openTwo(...body);
      const seen = list();
      elsewhere(b.engine);
      toA();
      expect(version()).not.toBe(seen);
      expect(decide('7', seen, kind)).toMatchObject({ status: 'applied' });
      expect(ids()).not.toContain('7');
    }
  }, TIMEOUT);

  test.each<[string, (b: Person) => void, string[]]>([
    ['types into the new words', (b) => { b.insertText(at(b, 1, 10), 'x'); }, ['7', '8']],
    ['takes a letter from the old words', (b) => { b.deleteRange(span(b, 1, 5, 6)); }, ['7', '8']],
    ['accepts the new words', (b) => { b.acceptChange({ revisionId: '8' }); }, ['7']],
  ])('neither half of a replacement is decided on the list that was read before somebody else %s', async (_what, alter, left) => {
    const { b, toA, list, decide, ids, version } = await openTwo(line(run('Old ') + gone(7, 'gone') + added(8, run('new'))));
    const seen = list();
    alter(b.engine);
    toA();
    const before = version();
    for (const half of ['7', '8']) expect(decide(half, seen)).toMatchObject({ status: 'refused' });
    expect(version()).toBe(before);
    const now = list();
    for (const half of left) expect(decide(half, now)).toMatchObject({ status: 'applied' });
    expect(ids()).toEqual([]);
  }, TIMEOUT);

  test('the old words stay when somebody else rejects the new ones and another insertion stands behind them', async () => {
    const { b, toA, list, decide, ids, version } = await openTwo(line(run('Old ') + gone(7, 'gone') + added(8, run('new')) + added(9, run('more'))));
    const seen = list();
    b.engine.rejectChange({ revisionId: '8' });
    toA();
    const before = version();
    expect(decide('7', seen)).toMatchObject({ status: 'refused', reason: 'changed-revision' });
    expect(decide('8', seen)).toMatchObject({ status: 'refused' });
    expect(version()).toBe(before);
    const now = list();
    for (const half of ['7', '9']) expect(decide(half, now)).toMatchObject({ status: 'applied' });
    expect(ids()).toEqual([]);
  }, TIMEOUT);

  test('an insertion with a card of its own is decided although its neighbour\'s other half was rejected', async () => {
    const { b, toA, list, cards, decide } = await openTwo(line(run('Old ') + gone(7, 'gone') + added(8, run('new')) + added(9, run('more'))));
    const seen = list();
    expect(cards()).toEqual([['replacement', 7, 8], ['insertion', 9, null]]);
    b.engine.rejectChange({ revisionId: '8' });
    toA();
    expect(decide('9', seen)).toMatchObject({ status: 'applied' });
  }, TIMEOUT);

  test('only what the pressed list showed on one card counts together, not what an earlier one did', async () => {
    const { b, toA, list, cards, decide, ids } = await openTwo(line(run('Old ') + gone(7, 'go') + gone(8, 'ne') + added(9, run('new'))));
    list();
    b.engine.acceptChange({ revisionId: '8' });
    toA();
    list();
    expect(cards()).toEqual([['replacement', 7, 9]]);
    expect(execute(b, command(b, 'undo', {}))).toMatchObject({ status: 'applied' });
    toA();
    const seen = list();
    expect(cards()).toEqual([['deletion', 7, null], ['replacement', 8, 9]]);
    b.engine.acceptChange({ revisionId: '7' });
    toA();
    for (const half of ['8', '9']) expect(decide(half, seen)).toMatchObject({ status: 'applied' });
    expect(ids()).toEqual([]);
  }, TIMEOUT);

  test('old and new words that one card of a note shows together stay whole', async () => {
    const { a, b, toA, toB, list, cards, decide, ids, version } = await openTwo();
    const ada = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
    a.native.create_story('fn:99', 'Old mid ', 'Normal', 'left');
    const { story, paraId } = at(a.engine, 0, 0, 'fn:99');
    a.engine.deleteRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: 3 } }, ada);
    a.engine.insertText({ story, paraId, offset: 8 }, 'New', ada);
    toB();
    const seen = list();
    expect(cards().map(([type]) => type)).toEqual(['replacement']);
    expect(ids()).toHaveLength(2);
    b.engine.insertText(at(b.engine, 0, 9, story), 'x');
    toA();
    const before = version();
    for (const half of ids()) expect(decide(half, seen)).toMatchObject({ status: 'refused', reason: 'changed-revision' });
    expect(version()).toBe(before);
  }, TIMEOUT);

  test('a card counts as one for as long as its list does', async () => {
    const { a, b, toA, list, decide, version } = await openTwo(line(run('Old ') + gone(7, 'gone') + added(8, run('new'))));
    const seen = list();
    for (let later = 0; later < 40; later += 1) {
      b.engine.insertText(at(b.engine, 0, 0), 'x');
      toA();
      list();
    }
    b.engine.insertText(at(b.engine, 1, 10), 'x');
    toA();
    const before = version();
    for (const half of ['7', '8']) expect(decide(half, seen)).toMatchObject({ status: 'refused', reason: 'changed-revision' });
    expect(version()).toBe(before);
    expect(a.engine.geometryReader.listRevisions().map(({ kind }) => kind)).toContain('deletion');
  }, TIMEOUT);

  test('two halves that a letter keeps apart are two changes from the next list on', async () => {
    const { b, toA, list, cards, decide } = await openTwo(line(run('Old ') + gone(7, 'gone') + added(8, run('new'))));
    list();
    b.engine.insertText(at(b.engine, 1, 8), 'x');
    toA();
    const seen = list();
    expect(cards()).toHaveLength(2);
    b.engine.insertText(at(b.engine, 1, 10), 'x');
    toA();
    expect(decide('8', seen)).toMatchObject({ status: 'refused', reason: 'changed-revision' });
    expect(decide('7', seen)).toMatchObject({ status: 'applied' });
  }, TIMEOUT);

  test('the second half of a replacement is decided although somebody else types elsewhere behind the first', async () => {
    const { b, toA, list, decide, ids } = await openTwo(line(run('Old ') + gone(7, 'gone') + added(8, run('new'))));
    const seen = list();
    b.engine.insertText(at(b.engine, 0, 0), 'x');
    toA();
    expect(decide('7', seen)).toMatchObject({ status: 'applied' });
    b.engine.insertText(at(b.engine, 0, 0), 'x');
    toA();
    expect(decide('8', seen)).toMatchObject({ status: 'applied' });
    expect(ids()).toEqual([]);
  }, TIMEOUT);

  const control = (content: string) => `<w:sdt><w:sdtPr/><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
  const storyWith = (engine: Person, text: string) => engine.geometryReader.storyIds().find((story) => engine.paragraphs(story)[0]?.text === text)!;
  test.each([
    ['of a table that ends a control', control(line(run('In')) + table(row('', 'Old'), row(`<w:ins ${info(7)}/>`, 'Deep')))],
    ['whose cell holds a control that ends with a table', table(row('', 'Old'),
      `<w:tr><w:trPr><w:ins ${info(7)}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${control(line(run('In')) + table(row('', 'Deep')))}${line('')}</w:tc></w:tr>`)],
  ])('a suggested row %s is compared with what its cells hold', async (_where, body) => {
    for (const kind of ['acceptRevision', 'rejectRevision'] as const) {
      const { b, toA, list, decide, ids } = await openTwo(body);
      let seen = list();
      b.engine.insertText(at(b.engine, 0, 0, storyWith(b.engine, 'Deep')), 'x');
      toA();
      expect(decide('7', seen, kind)).toMatchObject({ status: 'refused', reason: 'changed-revision' });
      seen = list();
      b.engine.insertText(at(b.engine, 0, 0), 'x');
      toA();
      expect(decide('7', seen, kind)).toMatchObject({ status: 'applied' });
      expect(ids()).toEqual([]);
    }
  }, TIMEOUT);

  test('a suggested table is not decided on a list that shows it in another width', async () => {
    const { a, b, toA, toB, list, ids, decide } = await openTwo();
    a.engine.insertTable(at(a.engine, 0, 9), 2, 1, { name: 'Ada', date: '2026-01-01T00:00:00Z' });
    toB();
    const { revisionId, kind } = a.engine.geometryReader.listRevisions().find((revision) => revision.kind === 'tableIns')!;
    expect(kind).toBe('tableIns');
    let seen = list();
    b.engine.setTableProperties({ story: 'body', tableIndex: 0 }, { width: 3000, widthType: 'dxa', justification: 'center' });
    toA();
    expect(decide(revisionId, seen, 'rejectRevision')).toMatchObject({ status: 'refused', reason: 'changed-revision' });
    seen = list();
    b.engine.insertText(at(b.engine, 0, 0), 'x');
    toA();
    expect(decide(revisionId, seen, 'rejectRevision')).toMatchObject({ status: 'applied' });
    expect(ids()).not.toContain(revisionId);
  }, TIMEOUT);

  test('a row whose table cannot be read is not decided behind an edit of somebody else', async () => {
    const { a, b, toA, list, decide } = await openTwo(control(line(run('In')) + table(row('', 'Old'), row(`<w:ins ${info(7)}/>`, 'Deep'))));
    const unread = spyOn(a.engine.geometryReader, 'storySegments').mockImplementation(() => []);
    const seen = list();
    b.engine.insertText(at(b.engine, 0, 0), 'x');
    toA();
    expect(decide('7', seen)).toMatchObject({ status: 'refused', reason: 'changed-revision' });
    unread.mockRestore();
    expect(decide('7', list())).toMatchObject({ status: 'applied' });
  }, TIMEOUT);

  test('words that somebody else strikes in a suggestion keep a card of their own and do not hold up the press on it', async () => {
    for (const [kind, text, left] of [['acceptRevision', 'Hello', ['deletion']], ['rejectRevision', '', []]] as const) {
      const { a, b, toA, list, decide, ids } = await openTwo(line(added(7, run('Hello'))));
      const seen = list();
      b.engine.deleteRange(span(b.engine, 1, 2, 5), { name: 'Bob', date: '2026-01-02T00:00:00Z' });
      toA();
      expect(ids()).toHaveLength(2);
      expect(decide('7', seen, kind)).toMatchObject({ status: 'applied' });
      expect(a.engine.geometryReader.listRevisions().map((revision) => revision.kind)).toEqual([...left]);
      expect(a.engine.paragraphs('body')[1]!.text).toBe(text);
    }
  }, TIMEOUT);

  test('all listed changes are accepted one after the other while the other person only receives them', async () => {
    const { a, b, toA, toB, list, ids, decide, version } = await openTwo(
      line(added(1, run('One')) + run(' and ') + gone(2, 'two')), line(added(3, run('Three', newLook(4)))),
      table(row('', 'Old'), row(`<w:ins ${info(5)}/>`, 'New')), line(run('Last ') + added(6, run('six'))));
    const seen = list();
    let answers = 0;
    for (const revisionId of ids()) {
      expect(decide(revisionId, seen)).toMatchObject({ status: 'applied' });
      toB();
      const before = version();
      toA();
      if (version() !== before) answers += 1;
    }
    expect(answers).toBeGreaterThan(0);
    expect(ids()).toEqual([]);
    expect(a.engine.storySegments('body')).toEqual(b.engine.storySegments('body'));
  }, TIMEOUT);

  test('all listed changes are accepted while the other person types a letter before each', async () => {
    const { b, toA, toB, list, ids, decide } = await openTwo(...[1, 2, 3, 4].map((id) => line(run('Line ') + added(id, run('new')))));
    const seen = list();
    for (const revisionId of ids()) {
      b.engine.insertText(at(b.engine, 0, 0), 'x');
      toA();
      expect(decide(revisionId, seen)).toMatchObject({ status: 'applied' });
      list();
      toB();
    }
    expect(ids()).toEqual([]);
    expect(b.engine.paragraphs('body')[0]!.text).toBe('xxxxElsewhere');
  }, TIMEOUT);

  test('a change that somebody else decided is gone, and a list the engine does not know vouches for nothing', async () => {
    const { a, b, toA, list, decide } = await openTwo(line(added(7, run('First')) + run(' ') + added(8, run('second'))));
    const seen = list();
    b.engine.acceptChange({ revisionId: '7' });
    toA();
    expect(decide('7', seen)).toMatchObject({ status: 'refused', reason: 'unknown-revision' });
    expect(decide('8', 'another worker')).toMatchObject({ status: 'refused', reason: 'stale-version' });
    expect(a.engine.geometryReader.listRevisions()).toHaveLength(1);
  }, TIMEOUT);

  test("one's own edits never count as somebody else's", async () => {
    const { a, b, toA, list, decide } = await openTwo(line(added(7, run('First')) + run(' ') + added(8, run('second'))));
    const seen = list();
    a.engine.insertText(at(a.engine, 1, 2), 'x', { name: 'Ada', date: '2026-01-01T00:00:00Z' });
    expect(decide('8', seen)).toMatchObject({ status: 'applied' });
    b.engine.insertText(at(b.engine, 0, 0), 'y');
    toA();
    expect(decide('7', seen)).toMatchObject({ status: 'applied' });
  }, TIMEOUT);

  test('a change altered before its list was read is decided on that list after an edit of one\'s own', async () => {
    const { a, b, toA, list, decide } = await openTwo(line(added(7, run('First'))));
    list();
    b.engine.insertText(at(b.engine, 1, 2), 'x');
    toA();
    const seen = list();
    a.engine.insertText(at(a.engine, 0, 0), 'y');
    expect(decide('7', seen)).toMatchObject({ status: 'applied' });
  }, TIMEOUT);

  test('a change taken back by undo is decided again', async () => {
    const { a, b, toA, toB, list, decide, ids } = await openTwo(line(added(7, run('First'))));
    expect(decide('7', list())).toMatchObject({ status: 'applied' });
    toB();
    toA();
    expect(execute(a, command(a, 'undo', {}))).toMatchObject({ status: 'applied' });
    const seen = list();
    b.engine.insertText(at(b.engine, 0, 0), 'x');
    toA();
    expect(ids()).toEqual(['7']);
    expect(decide('7', seen, 'rejectRevision')).toMatchObject({ status: 'applied' });
  }, TIMEOUT);

  test('contents that cannot be read vouch for no older list', async () => {
    const { a, b, toA, list, decide, version } = await openTwo(line(added(7, run('First'))));
    const seen = list();
    b.engine.insertText(at(b.engine, 0, 0), 'x');
    toA();
    const unread = spyOn(a.engine, 'paragraphSegments').mockImplementationOnce(() => { throw new Error('unread'); });
    const before = version();
    expect(decide('7', seen)).toMatchObject({ status: 'refused', reason: 'stale-version' });
    expect(version()).toBe(before);
    unread.mockRestore();
    expect(decide('7', list())).toMatchObject({ status: 'applied' });
  }, TIMEOUT);

  test('a control that names the story it stands in does not hang the comparison', async () => {
    const { a, b, toA, toB, list, decide } = await openTwo(line(added(7, run('First'))));
    const { revisionId: id, author, date } = a.engine.geometryReader.listRevisions()[0]!;
    a.engine.applyRawOps('body', [{ op: 'insertEmbed', index: index(a.engine, 1, 2), kind: 'inlineBox', payload: { story: 'body' }, attrs: { ins: { id, author, date } } }]);
    toB();
    const seen = list();
    b.engine.formatRange(span(b.engine, 0, 0, 2), { bold: true });
    toA();
    expect(decide('7', seen)).toMatchObject({ status: 'refused', reason: 'changed-revision' });
  }, TIMEOUT);

  test('a list read before another state was loaded vouches for no change that is different there', async () => {
    const { a, b, list, decide } = await openTwo(line(added(7, run('First')) + run(' ') + added(8, run('second'))));
    const seen = list();
    b.engine.insertText(at(b.engine, 1, 2), 'x');
    a.engine.loadState(b.engine.encodeState());
    expect(decide('7', seen)).toMatchObject({ status: 'refused' });
    expect(decide('7', list())).toMatchObject({ status: 'applied' });
  }, TIMEOUT);
});
