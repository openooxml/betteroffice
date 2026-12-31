import { afterEach, expect, test } from 'bun:test';
import { closeCommandEngines, command, execute, openCommandEngine, snapshot, TIMEOUT } from './residentCommandTestSupport';
import { createProposalRegistry } from './proposals';
import { readResidentReviewSnapshot } from './residentReview';
import { projectDocxEditState } from './residentCommandEditState';
import { readAdjacentRevision } from './sidebarReads';
import { applyFrameDelta, decodeFrameDelta } from '../layout/render/frameDelta';

afterEach(closeCommandEngines);

test('review_refusals_leave_document_history_and_registry_unchanged', async () => {
  const arm = await openCommandEngine();
  arm.state.proposals = createProposalRegistry(arm.engine.proposalEngine);
  const range = { story: 'body', start: { paraId: arm.state.selection!.anchor.paraId, offset: 0 }, end: { paraId: arm.state.selection!.anchor.paraId, offset: 5 } };
  const version = arm.engine.proposalEngine.version();
  const before = snapshot(arm);
  expect(execute(arm, command(arm, 'addComment', { ranges: [range], author: 'Ada', date: '2026-01-01', body: 'Review', expectVersion: 'stale' }))).toMatchObject({ status: 'refused', reason: 'stale-version' });
  expect(snapshot(arm)).toEqual(before);
  expect(execute(arm, command(arm, 'addComment', { ranges: [{ ...range, end: { ...range.end, offset: 500 } }], author: 'Ada', date: '2026-01-01', body: 'Review', expectVersion: version }))).toMatchObject({ status: 'refused', reason: 'invalid-range' });
  expect(snapshot(arm)).toEqual(before);
  expect(execute(arm, command(arm, 'removeComment', { id: 'missing', expectVersion: version }))).toMatchObject({ status: 'refused', reason: 'unknown-comment' });
  expect(snapshot(arm)).toEqual(before);
  expect(execute(arm, command(arm, 'acceptRevision', { revisionId: 'missing', expectVersion: version }))).toMatchObject({ status: 'refused', reason: 'unknown-revision' });
  arm.state.readOnly = true;
  expect(execute(arm, command(arm, 'addComment', { ranges: [range], author: 'Ada', date: '2026-01-01', body: 'Review', expectVersion: version }))).toMatchObject({ status: 'refused', reason: 'read-only' });
  expect(arm.engine.listComments()).toEqual([]);
}, TIMEOUT);

test('review_commands_support_reanchoring_and_resolve_all_revision_sites', async () => {
  const arm = await openCommandEngine(['Alpha beta']);
  const paraId = arm.state.selection!.anchor.paraId;
  const range = { story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 5 } };
  const current = () => arm.engine.proposalEngine.version();
  expect(execute(arm, command(arm, 'addComment', { ranges: [range], author: 'Ada', date: '2026-01-01', body: 'Review', expectVersion: current() }))).toMatchObject({ status: 'applied' });
  const id = arm.engine.listComments()[0]!.id;
  expect(execute(arm, command(arm, 'setCommentRanges', { id, ranges: [{ ...range, start: { paraId, offset: 6 }, end: { paraId, offset: 10 } }], expectVersion: current() }))).toMatchObject({ status: 'applied' });
  expect(arm.engine.resolveComment(id)).toMatchObject([{ story: 'body', start: 6, end: 10 }]);
  execute(arm, command(arm, 'insertText', { text: '!', suggesting: { name: 'Ada', date: '2026-01-01' } }));
  const revisionId = arm.engine.geometryReader.listRevisions()[0]!.revisionId;
  expect(execute(arm, command(arm, 'acceptRevision', { revisionId, expectVersion: current() }))).toMatchObject({ status: 'applied' });
  expect(arm.engine.geometryReader.listRevisions()).toEqual([]);
}, TIMEOUT);

const info = (id: number) => `w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const gone = (id: number, value: string) => `<w:del ${info(id)}><w:r><w:delText xml:space="preserve">${value}</w:delText></w:r></w:del>`;
const mark = (id: number, tag = 'del') => `<w:rPr><w:${tag} ${info(id)}/></w:rPr>`;
const cell = (id: number) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:pPr>${mark(id)}</w:pPr>${gone(id + 1, 'cell')}</w:p></w:tc>`;
const row = (id: number) => `<w:tr><w:trPr><w:del ${info(id)}/></w:trPr>${cell(id + 1)}</w:tr>`;
for (const [name, bodyXml, takes] of [
  ['a deleted table', `<w:p>${text('Before')}</w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${row(10)}${row(20)}</w:tbl><w:p>${text('After ')}${gone(30, 'x')}</w:p>`, true],
  ['a joined paragraph', `<w:p><w:pPr><w:jc w:val="center"/>${mark(1)}<w:pPrChange ${info(2)}><w:pPr/></w:pPrChange></w:pPr>${gone(3, 'First')}</w:p><w:p>${text('Second ')}${gone(4, 'x')}</w:p>`, false],
  ['a move', `<w:p><w:moveFrom ${info(1)}>${text('moved ')}</w:moveFrom>${text('one')}</w:p><w:p>${text('two ')}<w:moveTo ${info(2)}>${text('moved ')}</w:moveTo>${gone(3, 'x')}</w:p>`, false],
] as const) test(`accepting the listed changes of ${name} one after the other leaves none, and only a change taken along is refused`, async () => {
  const arm = await openCommandEngine([], { bodyXml });
  const listed = [...new Set(arm.engine.geometryReader.listRevisions().map(revision => revision.revisionId))];
  const refused = listed.flatMap(revisionId => {
    const result = execute(arm, command(arm, 'acceptRevision', { revisionId, expectVersion: arm.engine.proposalEngine.version() }));
    return result.status === 'applied' ? [] : [result];
  });
  for (const result of refused) expect(result).toMatchObject({ status: 'refused', reason: 'unknown-revision' });
  if (takes) expect(refused.length).toBeGreaterThan(0);
  expect(arm.engine.geometryReader.listRevisions()).toEqual([]);
}, TIMEOUT);

test('a listed change that somebody else decided meanwhile is refused as one that is gone', async () => {
  const bodyXml = `<w:p>${text('One ')}${gone(1, 'a')}${text(' two ')}${gone(2, 'b')}</w:p>`;
  const arm = await openCommandEngine([], { bodyXml });
  const listed = arm.engine.geometryReader.listRevisions().map(revision => revision.revisionId);
  const other = await openCommandEngine([], { bodyXml, clientId: 8102, checkpoint: arm.engine.encodeState() });
  other.engine.acceptChange({ revisionId: listed[0]! });
  arm.engine.applyUpdate(other.engine.encodeState());
  const accept = (revisionId: string) => execute(arm, command(arm, 'acceptRevision', { revisionId, expectVersion: arm.engine.proposalEngine.version() }));
  expect(accept(listed[0]!)).toMatchObject({ status: 'refused', reason: 'unknown-revision' });
  expect(accept(listed[1]!)).toMatchObject({ status: 'applied' });
  expect(arm.engine.geometryReader.listRevisions()).toEqual([]);
}, TIMEOUT);

test('review snapshots of a preview succeed without a comment projection', async () => {
  const arm = await openCommandEngine(['Alpha beta', 'Second'], { preview: 1 });
  const frame = applyFrameDelta(null, decodeFrameDelta(arm.engine.buildDisplayListFrame('{}', 0)));
  const review = await readResidentReviewSnapshot(arm.resident, createProposalRegistry(arm.engine.proposalEngine), frame, 0);
  expect(review.comments).toEqual([]);
  expect(review).not.toHaveProperty('uiComments');
  expect(review).not.toHaveProperty('commentIds');
}, TIMEOUT);

test('a read-only state applies granted host proposals and refuses ungranted proposals and edits', async () => {
  const arm = await openCommandEngine(['Alpha beta', 'Second']);
  arm.state.proposals = createProposalRegistry(arm.engine.proposalEngine);
  arm.state.readOnly = true;
  const paragraph = arm.engine.paragraphIdentities().paragraphs[0]!.session!;
  const proposals = [{ id: 'one', paragraph, op: 'replaceText' as const, search: 'Alpha', replaceWith: 'Omega', suggest: { author: 'Ada', date: '2026-01-01' } }];
  const version = () => arm.engine.proposalEngine.version();
  const before = snapshot(arm);
  expect(execute(arm, command(arm, 'propose', { expectVersion: version(), proposals }))).toMatchObject({ status: 'refused', reason: 'read-only' });
  expect(execute(arm, command(arm, 'propose', { expectVersion: version(), proposals, hostProposal: false }))).toMatchObject({ status: 'refused', reason: 'read-only' });
  expect(execute(arm, command(arm, 'propose', { expectVersion: version(), proposals, hostProposal: 'yes' as never }))).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  expect(execute(arm, command(arm, 'insertText', { text: '!', hostProposal: true } as never))).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  expect(snapshot(arm)).toEqual(before);
  expect(arm.state.proposals.snapshot().proposals).toEqual([]);
  expect(execute(arm, command(arm, 'propose', { expectVersion: version(), proposals, hostProposal: true }))).toMatchObject({ status: 'applied' });
  const proposed = arm.state.proposals.snapshot();
  expect(proposed.proposals.map(({ id, state }) => ({ id, state }))).toEqual([{ id: 'one', state: 'proposed' }]);
  expect(execute(arm, command(arm, 'setProposalStates', { expectVersion: version(), expectPreviewVersion: proposed.previewVersion,
    changes: [{ id: 'one', state: 'accepted' }] }))).toMatchObject({ status: 'refused', reason: 'read-only' });
  expect(execute(arm, command(arm, 'setProposalStates', { expectVersion: version(), expectPreviewVersion: proposed.previewVersion,
    changes: [{ id: 'one', state: 'accepted' }], hostProposal: true }))).toMatchObject({ status: 'applied' });
  expect(arm.state.proposals.snapshot().proposals[0]!.state).toBe('accepted');
  expect(execute(arm, command(arm, 'insertText', { text: '!' }))).toMatchObject({ status: 'refused', reason: 'read-only' });
  expect(execute(arm, command(arm, 'undo', {}))).toMatchObject({ status: 'refused', reason: 'read-only' });
  expect(execute(arm, command(arm, 'withdrawProposals', { expectVersion: version(), ids: ['one'] }))).toMatchObject({ status: 'refused', reason: 'read-only' });
  expect(execute(arm, command(arm, 'withdrawProposals', { expectVersion: version(), ids: ['one'], hostProposal: true }))).toMatchObject({ status: 'applied' });
  expect(arm.state.proposals.snapshot().proposals).toEqual([]);
  expect(arm.state.readOnly).toBe(true);
}, TIMEOUT);

test('a paragraph-properties change on the last paragraph anchors its review card', async () => {
  const bodyXml = '<w:p w14:paraId="00000001"><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="5" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:pPr/></w:pPrChange></w:pPr>' +
    '<w:r><w:t>Centered</w:t></w:r></w:p>';
  const arm = await openCommandEngine([], { bodyXml, preview: 1 });
  const frame = applyFrameDelta(null, decodeFrameDelta(arm.engine.buildDisplayListFrame('{}', 0)));
  const review = await readResidentReviewSnapshot(arm.resident, createProposalRegistry(arm.engine.proposalEngine), frame, 0);
  const revision = review.revisions.find(candidate => candidate.kind === 'pPrChange')!;
  expect(revision.range.start).toEqual(revision.range.end);
  expect(review.revisionGeometry[revision.revisionId]!.length).toBeGreaterThan(0);
}, TIMEOUT);

test('the current change holds every paragraph of a multi-paragraph suggestion, host proposals aside', async () => {
  const arm = await openCommandEngine(['Alpha', 'Beta', 'Gamma', 'Delta']);
  const [first, middle, last, outside] = arm.engine.paragraphs('body').map(({ paraId }) => paraId);
  const at = (paraId: string, offset: number) => ({ story: 'body', paraId, offset });
  expect(execute(arm, command(arm, 'select', { selection: { anchor: at(first!, 2), focus: at(last!, 2) } })).status).toBe('noop');
  expect(execute(arm, command(arm, 'deleteBackward', { suggesting: { name: 'Ada', date: '2026-01-01' } })).status).toBe('applied');
  const deletion = arm.engine.geometryReader.listRevisions().find(({ kind }) => kind === 'deletion')!.revisionId;
  const current = (paraId: string, offset: number) => {
    execute(arm, command(arm, 'select', { selection: { anchor: at(paraId, offset), focus: at(paraId, offset) } }));
    return projectDocxEditState(arm.engine, arm.state).currentRevisionId;
  };
  expect(current(middle!, 1)).toBe(deletion);
  expect(current(first!, 2)).toBe(deletion);
  expect(current(last!, 2)).toBe(deletion);
  expect(current(first!, 1)).toBeUndefined();
  expect(current(outside!, 1)).toBeUndefined();
  arm.state.proposals = { snapshot: () => ({ proposals: [{ revisionIds: [deletion] }] }) } as never;
  expect(current(middle!, 1)).toBeUndefined();
}, TIMEOUT);

test('a host proposal at the start of a deleted row is not the current change, also in a table alone in a content control', async () => {
  const bodyXml = '<w:p/><w:sdt><w:sdtContent><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>' +
    '<w:trPr><w:del w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z"/></w:trPr><w:tc><w:tcPr/><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc>' +
    '</w:tr><w:tr><w:tc><w:tcPr/><w:p/></w:tc></w:tr></w:tbl></w:sdtContent></w:sdt><w:p/>';
  const arm = await openCommandEngine([], { bodyXml });
  const story = 'body:sdt0:t0:r0c0';
  const start = { story, paraId: arm.engine.paragraphs(story)[0]!.paraId, offset: 0 };
  const current = () => {
    execute(arm, command(arm, 'select', { selection: { anchor: start, focus: start } }));
    return projectDocxEditState(arm.engine, arm.state).currentRevisionId;
  };
  expect(current()).toBeUndefined();
  expect(execute(arm, command(arm, 'insertText', { text: 'New ', suggesting: { name: 'Host', date: '2026-01-02' } })).status).toBe('applied');
  const revisions = arm.engine.geometryReader.listRevisions();
  const proposed = revisions.find(({ kind }) => kind === 'insertion')!.revisionId;
  expect(revisions.map(({ kind, range }) => [kind, range.story]).sort()).toEqual([['insertion', story], ['trDel', story]]);
  expect(current()).toBe(proposed);
  arm.state.proposals = { snapshot: () => ({ proposals: [{ revisionIds: [proposed] }] }) } as never;
  expect(current()).toBeUndefined();
}, TIMEOUT);

test('review navigation steps from the selection in document order and wraps like the hybrid editor', async () => {
  const insertion = (id: number, author: string, text: string) =>
    `<w:ins w:id="${id}" w:author="${author}" w:date="2026-01-0${id}T00:00:00Z"><w:r><w:t>${text}</w:t></w:r></w:ins>`;
  const bodyXml = '<w:p w14:paraId="00000001"><w:r><w:t xml:space="preserve">Alpha </w:t></w:r>' + insertion(1, 'Ada', 'one') +
    '<w:r><w:t xml:space="preserve"> between </w:t></w:r>' + insertion(2, 'Bob', 'two') + '<w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>';
  const arm = await openCommandEngine([], { bodyXml });
  const reader = arm.resident.geometryReader;
  const [one, two] = reader.listRevisions().sort((a, b) => a.range.start.offset - b.range.start.offset).map(({ revisionId }) => revisionId);
  const paraId = arm.engine.paragraphs('body')[0]!.paraId;
  const caret = (offset: number) => ({ anchor: { story: 'body', paraId, offset }, focus: { story: 'body', paraId, offset } });
  const step = (selection: ReturnType<typeof caret> | null, direction: 'next' | 'previous', excluded: string[] = []) =>
    readAdjacentRevision(reader, selection, direction, new Set(excluded))?.revisionId;
  expect([step(caret(12), 'next'), step(caret(12), 'previous')]).toEqual([two, one]);
  expect([step(caret(7), 'next'), step(caret(7), 'previous')]).toEqual([two, one]);
  expect([step(caret(26), 'next'), step(caret(2), 'previous')]).toEqual([one, two]);
  expect([step(null, 'next'), step(null, 'previous')]).toEqual([one, two]);
  expect(step({ anchor: caret(6).anchor, focus: caret(9).focus }, 'next')).toBe(two);
  expect(step(caret(12), 'next', [two!])).toBe(one);
  expect(step(caret(12), 'next', [one!, two!])).toBeUndefined();
}, TIMEOUT);

const by = (id: number, author: string) => `w:id="${id}" w:author="${author}" w:date="2026-01-0${id}T00:00:00Z"`;
const added = (id: number, value: string, author = 'Ada') => `<w:ins ${by(id, author)}>${text(value)}</w:ins>`;
const struck = (id: number, value: string, author = 'Ada') => `<w:del ${by(id, author)}><w:r><w:delText xml:space="preserve">${value}</w:delText></w:r></w:del>`;
const line = (...parts: string[]) => `<w:p>${parts.join('')}</w:p>`;
test.each([
  ['one alone', [line(text('Plain '), added(1, 'one'), text(' end'))]],
  ['two insertions by two people', [line(text('Plain '), added(1, 'one'), added(2, 'two', 'Bob'), text(' end'))]],
  ['a word replaced by another', [line(text('Plain '), struck(1, 'old'), added(2, 'new'), text(' end'))]],
  ['an insertion before a deletion', [line(text('Plain '), added(1, 'new'), struck(2, 'old', 'Bob'), text(' end'))]],
  ['three in a row', [line(text('Plain '), added(1, 'one'), struck(2, 'two', 'Bob'), added(3, 'three'), text(' end'))]],
  ['letters in a row', [line(text('Plain '), added(1, 'a'), added(2, 'b', 'Bob'), added(3, 'c'), text(' end'))]],
  ['a whole line', [line(added(1, 'one'), added(2, 'two', 'Bob')), line(text('End'))]],
  ['across two lines', [line(text('Plain '), added(1, 'one')), line(added(2, 'two', 'Bob'), text(' end'))]],
  ['a new look inside an insertion', [line(text('Plain '), `<w:ins ${by(1, 'Ada')}>${text('He')}<w:r><w:rPr><w:b/><w:rPrChange ${by(2, 'Bob')}><w:rPr/></w:rPrChange></w:rPr><w:t>ll</w:t></w:r>${text('o')}</w:ins>`, text(' end'))]],
])('stepping stops at every change once, and a decision takes the one it stopped at (%s)', async (shape, lines) => {
  const bodyXml = [line(text('First')), ...lines, line(added(9, 'last'))].join('');
  for (const [direction, kind] of [['next', 'acceptRevision'], ['next', 'rejectRevision'], ['previous', 'acceptRevision']] as const) {
    const arm = await openCommandEngine([], { bodyXml });
    const reader = arm.resident.geometryReader;
    const ids = [...new Set(reader.listRevisions().map(({ revisionId }) => revisionId))].sort();
    const step = () => {
      const id = readAdjacentRevision(reader, arm.state.selection, direction, new Set())!.revisionId;
      const { story, range } = reader.listRevisions().find(({ revisionId }) => revisionId === id)!;
      execute(arm, command(arm, 'select', { selection: { anchor: { story, ...range.end }, focus: { story, ...range.start } } }));
      expect(projectDocxEditState(arm.engine, arm.state).currentRevisionId).toBe(id);
      return id;
    };
    const reached = ids.map(step);
    expect(reached).toEqual(direction === 'next' ? ids : [...ids].reverse());
    expect(step()).toBe(reached[0]!);
    const left = new Set(ids);
    while (left.size) {
      const revisionId = left.size === ids.length ? reached[0]! : step();
      expect(left.delete(revisionId)).toBe(true);
      // Text that is taken away takes along the look somebody suggested for it.
      if (shape === 'a new look inside an insertion' && kind === 'rejectRevision' && revisionId === '1') left.delete('2');
      expect(execute(arm, command(arm, kind, { revisionId, expectVersion: arm.engine.proposalEngine.version() })).status).toBe('applied');
      expect(new Set(reader.listRevisions().map((revision) => revision.revisionId))).toEqual(left);
    }
  }
}, TIMEOUT);

test('a selection by hand over two changes means the one at its focus, and a caret between them the first', async () => {
  const arm = await openCommandEngine([], { bodyXml: line(text('Plain '), added(1, 'one'), added(2, 'two', 'Bob'), text(' end')) });
  const { paraId } = arm.engine.paragraphs('body')[0]!;
  const current = (anchor: number, focus: number) => {
    execute(arm, command(arm, 'select', { selection: { anchor: { story: 'body', paraId, offset: anchor }, focus: { story: 'body', paraId, offset: focus } } }));
    return projectDocxEditState(arm.engine, arm.state).currentRevisionId;
  };
  expect([current(6, 12), current(12, 6), current(7, 11), current(9, 9), current(0, 5)]).toEqual(['2', '1', '2', '1', undefined]);
}, TIMEOUT);

test('stepping by place goes on from a change without a length', async () => {
  const arm = await openCommandEngine([], { bodyXml: [line(text('Plain '), added(1, 'one')), `<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange ${by(2, 'Bob')}><w:pPr/></w:pPrChange></w:pPr></w:p>`].join('') });
  const reader = arm.resident.geometryReader;
  const { story, range } = reader.listRevisions().find(({ revisionId }) => revisionId === '2')!;
  const at = { story, ...range.start };
  expect(range.end).toEqual(range.start);
  expect(readAdjacentRevision(reader, { anchor: at, focus: at }, 'next', new Set())?.revisionId).toBe('1');
}, TIMEOUT);

test('a selection by hand between two places of one change means the change it holds', async () => {
  const arm = await openCommandEngine([], { bodyXml: line(text('Plain '), added(1, 'a'), text('x'), added(2, 'b', 'Bob'), added(1, 'c'), text(' end')) });
  expect(arm.resident.geometryReader.listRevisions().filter(({ revisionId }) => revisionId === '1')).toHaveLength(2);
  const { paraId } = arm.engine.paragraphs('body')[0]!;
  execute(arm, command(arm, 'select', { selection: { anchor: { story: 'body', paraId, offset: 7 }, focus: { story: 'body', paraId, offset: 9 } } }));
  expect(projectDocxEditState(arm.engine, arm.state).currentRevisionId).toBe('2');
}, TIMEOUT);
