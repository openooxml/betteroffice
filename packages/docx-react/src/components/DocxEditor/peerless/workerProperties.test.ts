import { expect, mock, test } from 'bun:test';
import { readWorkerSection, type WorkerShellController } from './workerProperties';

const SECTIONS = [
  { section: 's0', properties: { marginLeft: 1 } },
  { section: 's1', properties: { marginLeft: 2 } },
  { section: 'final', properties: { marginLeft: 3 } },
];
type Point = { story: string; paraId: string; offset: number };
type Selection = { anchor: Point; focus: Point };
const at = (paraId: string, offset = 0, story = 'body'): Selection =>
  ({ anchor: { story, paraId, offset }, focus: { story, paraId, offset } });

function controllerOf(selection: Selection | null, byPoint: Record<string, string> = {}) {
  const getCurrentPage = mock(() => 2);
  const query = mock(async (request: { kind: string; target?: { kind: string; section?: string; selection?: Selection } }) => {
    if (request.kind === 'sectionProperties') return { value: { sections: SECTIONS, paragraphs: [] } };
    if (request.target?.kind === 'sectionAt') {
      const selected = request.target.selection!;
      const anchor = byPoint[`${selected.anchor.story}:${selected.anchor.paraId}`];
      const focus = byPoint[`${selected.focus.story}:${selected.focus.paraId}`];
      return { value: anchor && anchor === focus ? { kind: 'section', section: anchor, properties: { marginLeft: 720 } } : null };
    }
    return { value: { kind: 'section', section: request.target?.section, properties: { marginLeft: 720 } } };
  });
  const snapshot = { view: { workerSelection: selection,
    geometry: { pages: [{ page: { pageIndex: 0 }, displayPage: { sectionIndex: 0 } }, { page: { pageIndex: 1 }, displayPage: { sectionIndex: 1 } }] } } };
  const controller = { query, ref: { getCurrentPage }, getSnapshot: () => snapshot } as unknown as WorkerShellController;
  return { controller, query, getCurrentPage };
}

for (const [name, selection, byPoint, section] of [
  ['first in the first section', at('a'), { 'body:a': 's0' }, 's0'],
  ['last in the first section', at('a', 5), { 'body:a': 's0' }, 's0'],
  ['first in the second section', at('b'), { 'body:b': 's1' }, 's1'],
  ['last in the second section', at('b', 5), { 'body:b': 's1' }, 's1'],
  ['in the middle of three sections', at('b', 2), { 'body:b': 's1' }, 's1'],
  ['in the final section', at('c'), { 'body:c': 'final' }, 'final'],
  ['in a table before a break', at('cell', 2, 'body:t0:r0c0'), { 'body:t0:r0c0:cell': 's0' }, 's0'],
  ['in a nested table', at('cell', 2, 'body:t0:r0c0:t0:r0c0'), { 'body:t0:r0c0:t0:r0c0:cell': 's0' }, 's0'],
  ['in a block content control', at('inside', 2, 'body:sdt0'), { 'body:sdt0:inside': 's0' }, 's0'],
] as const) {
  test(`page setup reads the caret section, ${name}, while page two is in view`, async () => {
    const { controller, query, getCurrentPage } = controllerOf(selection, byPoint);
    const result = await readWorkerSection(controller);
    expect(result.value).toMatchObject({ kind: 'section', section });
    expect(query).toHaveBeenCalledTimes(1);
    expect(query).toHaveBeenLastCalledWith({ kind: 'properties', target: { kind: 'sectionAt', selection } });
    expect(getCurrentPage).not.toHaveBeenCalled();
  });
}

for (const [name, selection, byPoint] of [
  ['in a header', at('h', 0, 'hf:rIdHeader'), {}],
  ['in a footnote', at('n', 0, 'fn:1'), {}],
  ['with no caret', null, {}],
  ['spanning two sections', { anchor: { story: 'body', paraId: 'a', offset: 0 }, focus: { story: 'body', paraId: 'c', offset: 0 } },
    { 'body:a': 's0', 'body:c': 'final' }],
] as const) {
  test(`page setup keeps the page in view for a caret ${name}`, async () => {
    const { controller, query, getCurrentPage } = controllerOf(selection, byPoint);
    const result = await readWorkerSection(controller);
    expect(result.value).toMatchObject({ kind: 'section', section: 's1' });
    expect(getCurrentPage).toHaveBeenCalledTimes(1);
    expect(query).toHaveBeenLastCalledWith({ kind: 'properties', target: { kind: 'section', section: 's1' } });
  });
}

test('note properties keep the page in view even with the caret in another section', async () => {
  const { controller, query } = controllerOf(at('a'), { 'body:a': 's0' });
  const result = await readWorkerSection(controller, { atCaret: false });
  expect(result.value).toMatchObject({ kind: 'section', section: 's1' });
  expect(query.mock.calls.some(([request]) => request.target?.kind === 'sectionAt')).toBe(false);
  expect(query).toHaveBeenLastCalledWith({ kind: 'properties', target: { kind: 'section', section: 's1' } });
});
