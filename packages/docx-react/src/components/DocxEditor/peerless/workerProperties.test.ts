import { expect, mock, test } from 'bun:test';
import { readWorkerSection, type WorkerShellController } from './workerProperties';

for (const [index, id, section] of [[0, undefined, '0'], [0, 'first', 'first'], [1, undefined, 'final']] as const) {
  test(`page setup selects section ${section} on page ${index + 1}`, async () => {
    const query = mock(async (request: { kind: string }) => request.kind === 'partSnapshot'
      ? { value: { metadata: { body: { sections: [{ id }, {}] } } } } : { value: request });
    const controller = { query, ref: { getCurrentPage: () => index + 1 }, getSnapshot: () => ({
      view: { geometry: { pages: [{ page: { pageIndex: index }, displayPage: { sectionIndex: index } }] } },
    }) } as unknown as WorkerShellController;
    await readWorkerSection(controller);
    expect(query).toHaveBeenLastCalledWith({ kind: 'properties', target: { kind: 'section', section } });
  });
}

const SECTIONS = [
  { section: 's0', properties: { marginLeft: 1 } },
  { section: 's1', properties: { marginLeft: 2 } },
  { section: 'final', properties: { marginLeft: 3 } },
];
type Point = { story: string; paraId: string; offset: number };
type Selection = { anchor: Point; focus: Point };
const at = (paraId: string, offset = 0, story = 'body'): Selection =>
  ({ anchor: { story, paraId, offset }, focus: { story, paraId, offset } });

const PLACE: Record<string, number> = { 'body:a': 0, 'body:s0': 1, 'body:b': 2, 'body:s1': 3, 'body:c': 4 };

function controllerOf(selection: Selection | null, { flushed = selection, sections = SECTIONS, versions = [], unknown }:
  { flushed?: Selection | null; sections?: typeof SECTIONS; versions?: string[]; unknown?: string } = {}) {
  const getCurrentPage = mock(() => 2);
  const query = mock(async (request: { kind: string; paragraphs?: { story: string; paraId: string }[]; target?: { kind: string; section?: string } }) => {
    if (request.kind === 'partSnapshot') {
      return { value: { metadata: { body: { sections: [{ id: 's0' }, { id: 's1' }, {}] } } } };
    }
    if (request.kind === 'sectionProperties') {
      const paragraphs = (request.paragraphs ?? []).filter(paragraph => paragraph.story !== 'body' || `body:${paragraph.paraId}` in PLACE)
        .map((paragraph, index) => ({ ...paragraph, index,
          place: paragraph.story === 'body' ? PLACE[`body:${paragraph.paraId}`]! : paragraph.story.startsWith('body:') ? 0 : 6 }));
      paragraphs.sort((left, right) => left.place - right.place || left.index - right.index);
      return { version: versions.shift() ?? 'v9', selection: flushed,
        value: { sections, paragraphs: paragraphs.map(({ story, paraId }) => ({ story, paraId, tabs: [] })) } };
    }
    return { version: versions.shift() ?? 'v9', value: request.target?.section === unknown ? null : { kind: 'section', section: request.target?.section, properties: { marginLeft: 720 } } };
  });
  const snapshot = { view: { workerSelection: selection,
    geometry: { pages: [{ page: { pageIndex: 0 }, displayPage: { sectionIndex: 0 } }, { page: { pageIndex: 1 }, displayPage: { sectionIndex: 1 } }] } } };
  const controller = { query, ref: { getCurrentPage }, getSnapshot: () => snapshot } as unknown as WorkerShellController;
  return { controller, query, getCurrentPage };
}

for (const [name, selection, section] of [
  ['first in the first section', at('a'), 's0'],
  ['last in the first section', at('a', 5), 's0'],
  ['first in the second section', at('b'), 's1'],
  ['last in the second section', at('b', 5), 's1'],
  ['in the middle of three sections', at('b', 2), 's1'],
  ['in the final section', at('c'), 'final'],
  ['in a table before a break', at('cell', 2, 'body:t0:r0c0'), 's0'],
  ['in a nested table', at('cell', 2, 'body:t0:r0c0:t0:r0c0'), 's0'],
  ['in a block content control', at('inside', 2, 'body:sdt0'), 's0'],
] as const) {
  test(`page setup reads the caret section, ${name}, while page two is in view`, async () => {
    const { controller, query, getCurrentPage } = controllerOf(selection);
    const result = await readWorkerSection(controller);
    expect(result.value).toMatchObject({ kind: 'section', section });
    expect(query).toHaveBeenCalledTimes(3);
    expect(query.mock.calls[0]![0]).toEqual({ kind: 'sectionProperties', paragraphs: [] });
    expect(query).toHaveBeenLastCalledWith({ kind: 'properties', target: { kind: 'section', section } });
    expect(getCurrentPage).not.toHaveBeenCalled();
  });
}

for (const [name, selection] of [
  ['in a header', at('h', 0, 'hf:rIdHeader')],
  ['in a footnote', at('n', 0, 'fn:1')],
  ['with no caret', null],
  ['spanning two sections', { anchor: { story: 'body', paraId: 'a', offset: 0 }, focus: { story: 'body', paraId: 'c', offset: 0 } }],
] as const) {
  test(`page setup keeps the page in view for a caret ${name}`, async () => {
    const { controller, query, getCurrentPage } = controllerOf(selection);
    const result = await readWorkerSection(controller);
    expect(result.value).toMatchObject({ kind: 'section', section: 's1' });
    expect(getCurrentPage).toHaveBeenCalledTimes(1);
    expect(query).toHaveBeenLastCalledWith({ kind: 'properties', target: { kind: 'section', section: 's1' } });
  });
}

test('page setup keeps the page in view when the caret end is missing from the ordered answer', async () => {
  const { controller, query, getCurrentPage } = controllerOf(at('missing'));
  const result = await readWorkerSection(controller);
  expect(result.value).toMatchObject({ kind: 'section', section: 's1' });
  expect(getCurrentPage).toHaveBeenCalledTimes(1);
  expect(query).toHaveBeenLastCalledWith({ kind: 'properties', target: { kind: 'section', section: 's1' } });
});

test('page setup reads the caret that stands once waiting input is through', async () => {
  const { controller, query } = controllerOf(at('a'), { flushed: at('c') });
  const result = await readWorkerSection(controller);
  expect(result.value).toMatchObject({ kind: 'section', section: 'final' });
  expect(query).toHaveBeenLastCalledWith({ kind: 'properties', target: { kind: 'section', section: 'final' } });
});

for (const [name, versions, reads] of [
  ['before the ordered read', ['v1', 'v2'], 5],
  ['before the section itself is read', ['v1', 'v1', 'v2'], 6],
] as const) {
  test(`page setup looks again when the document changes ${name}`, async () => {
    const { controller, query, getCurrentPage } = controllerOf(at('a'), { versions: [...versions] });
    const result = await readWorkerSection(controller);
    expect(result.value).toMatchObject({ kind: 'section', section: 's0' });
    expect(query).toHaveBeenCalledTimes(reads);
    expect(getCurrentPage).not.toHaveBeenCalled();
  });
}

for (const overtaken of [1, 2, 3]) {
  test(`page setup looks again when a change overtakes read ${overtaken}`, async () => {
    const { controller, query, getCurrentPage } = controllerOf(at('a'));
    const answer = query.getMockImplementation()!;
    let reads = 0;
    query.mockImplementation(async request => {
      reads += 1;
      if (reads === overtaken) throw new Error('Worker read was superseded');
      return answer(request);
    });
    const result = await readWorkerSection(controller);
    expect(result.value).toMatchObject({ kind: 'section', section: 's0' });
    expect(query).toHaveBeenCalledTimes(overtaken + 3);
    expect(getCurrentPage).not.toHaveBeenCalled();
  });
}

test('page setup does not open for a document that replaced the one it was asked for', async () => {
  const { controller, query } = controllerOf(at('a'));
  const { view } = controller.getSnapshot();
  let session = 'one';
  controller.getSnapshot = () => ({ view: { ...view, identity: { session, incarnation: 0, epoch: 0 } } }) as unknown as ReturnType<typeof controller.getSnapshot>;
  query.mockImplementation(async () => { session = 'two'; throw new Error('Document was replaced'); });
  await expect(readWorkerSection(controller)).rejects.toThrow('Document was replaced');
  expect(query).toHaveBeenCalledTimes(1);
});

test('page setup keeps the page in view when every caret read is overtaken', async () => {
  const { controller, query } = controllerOf(at('a'));
  const answer = query.getMockImplementation()!;
  query.mockImplementation(async request => {
    if (request.kind === 'sectionProperties') throw new Error('Worker read was superseded');
    return answer(request);
  });
  const result = await readWorkerSection(controller);
  expect(result.value).toMatchObject({ kind: 'section', section: 's1' });
  expect(query.mock.calls.map(([request]) => request.kind)).toEqual([...Array(3).fill('sectionProperties'), 'partSnapshot', 'properties']);
});

test('page setup keeps the page in view when the document never stands still', async () => {
  const { controller, getCurrentPage } = controllerOf(at('a'), { versions: ['v1', 'v2', 'v3', 'v4', 'v5', 'v6'] });
  const result = await readWorkerSection(controller);
  expect(result.value).toMatchObject({ kind: 'section', section: 's1' });
  expect(getCurrentPage).toHaveBeenCalledTimes(1);
});

test('page setup keeps the page in view when the caret section has no properties to read', async () => {
  const { controller, getCurrentPage } = controllerOf(at('a'), { unknown: 's0' });
  const result = await readWorkerSection(controller);
  expect(result.value).toMatchObject({ kind: 'section', section: 's1' });
  expect(getCurrentPage).toHaveBeenCalledTimes(1);
});

test('page setup reads the last section once the only section break is gone', async () => {
  const { controller, query, getCurrentPage } = controllerOf(at('a'), { sections: SECTIONS.slice(2) });
  const result = await readWorkerSection(controller);
  expect(result.value).toMatchObject({ kind: 'section', section: 'final' });
  expect(query.mock.calls.map(([request]) => request.kind)).toEqual(['sectionProperties', 'properties']);
  expect(getCurrentPage).not.toHaveBeenCalled();
});

test('note properties keep the page in view even with the caret in another section', async () => {
  const { controller, query } = controllerOf(at('a'));
  const result = await readWorkerSection(controller, { atCaret: false });
  expect(result.value).toMatchObject({ kind: 'section', section: 's1' });
  expect(query.mock.calls.map(([request]) => request.kind)).toEqual(['partSnapshot', 'properties']);
  expect(query).toHaveBeenLastCalledWith({ kind: 'properties', target: { kind: 'section', section: 's1' } });
});
