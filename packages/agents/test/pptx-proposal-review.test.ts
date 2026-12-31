import { afterAll, beforeAll, expect, spyOn, test } from 'bun:test';
import { initWasm, openPresentation, type PresentationHandle } from '@betteroffice/pptx';
import { attachPptx, type PptxAgentPresentation, type SlideTextChange } from '../src/pptx';
import { blankDocument } from '../src/blank';
import { slideChanges } from '../src/pptx-changes';
import { pptxProposalEditSchema, type PptxProposalEdit } from '../src/pptx-schema';
import { initialize } from '../src/prototype';
import { presentationFixture, tableFixture } from './pptx-fixture';

const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
const EMU = 12700;
const rect = (x: number, y: number, width: number, height: number) => ({ x: x * EMU, y: y * EMU, width: width * EMU, height: height * EMU });
const points = (x: number, y: number, width: number, height: number) => ({ points: { x, y, width, height } });

let deck: PptxAgentPresentation, tables: PptxAgentPresentation;
const handles: PresentationHandle[] = [];
const slides: string[] = [], shapes: Record<string, string> = {}, table = { slideId: '', shapeId: '' };
let story = '', titleSlide = '', titleOnly = '', titlePlaceholder = '';

beforeAll(async () => {
  await initialize('pptx', initWasm);
  handles.push(openPresentation(await blankDocument('pptx')), openPresentation(await tableFixture()));
  deck = attachPptx(handles[0]!, { maxEdits: 100 });
  tables = attachPptx(handles[1]!);
  const blank = deck.outline(), one = blank.slides[0]!.id;
  const layout = (name: string) => blank.layouts.find(candidate => candidate.name === name)!;
  titleSlide = layout('Title Slide').id;
  titleOnly = layout('Title Only').id;
  titlePlaceholder = layout('Title Only').placeholders.find(placeholder => placeholder.type === 'title')!.id;
  deck.edit({ version: blank.version, edits: [
    { op: 'replace_text', shape: blank.slides[0]!.shapes[0]!.id, text: 'Welcome' },
    { op: 'set_notes', slide: one, text: 'Speaker notes' },
    { op: 'add_slide', layout: titleOnly }, { op: 'add_slide', layout: titleOnly },
    { op: 'add_text_box', slide: one, name: 'Box', rect: { x: 40, y: 40, width: 200, height: 40 }, text: 'Quarter results' },
    { op: 'add_shape', slide: one, name: 'Plate', rect: { x: 300, y: 40, width: 120, height: 60 }, geometry: 'roundRect', fill: '#336699' },
    { op: 'add_shape', slide: one, name: 'Dot', rect: { x: 320, y: 50, width: 30, height: 30 }, geometry: 'ellipse', fill: '#009900' },
    { op: 'add_shape', slide: one, name: 'Left', rect: { x: 40, y: 200, width: 40, height: 40 }, geometry: 'rect', fill: '#111111' },
    { op: 'add_shape', slide: one, name: 'Right', rect: { x: 100, y: 220, width: 40, height: 40 }, geometry: 'rect', fill: '#222222' },
    { op: 'add_image', slide: one, name: 'Logo', rect: { x: 500, y: 40, width: 50, height: 50 }, contentType: 'image/png', base64: png },
  ] });
  slides.push(...deck.outline().slides.map(slide => slide.id));
  deck.edit({ version: deck.outline().version, edits: [{ op: 'add_text_box', slide: slides[1]!, name: 'Heading', rect: { x: 40, y: 40, width: 200, height: 40 }, text: 'Budget' }] });
  const named = () => { for (const shape of deck.outline().slides[0]!.shapes) shapes[shape.name] = shape.id; };
  named();
  await deck.accept(deck.propose({ author: 'agent', edits: [
    { type: 'groupShapes', ref: 'pair', slideId: one, shapeIds: [shapes.Left!, shapes.Right!] },
    { type: 'setShapeStroke', slideId: one, shapeId: shapes.Dot!, stroke: { color: '#112233', widthPt: 1 } },
  ] }).id);
  shapes.Pair = deck.outline().slides[0]!.shapes.find(shape => shape.type === 'group')!.id;
  story = handles[0]!.snapshot().slides[0]!.shapes.find(shape => shape.id === shapes.Box)!.textStories[0]!.id;
  table.slideId = tables.outline().slides[0]!.id;
  table.shapeId = tables.outline().slides[0]!.shapes.find(shape => shape.table)!.id;
});
afterAll(() => { deck?.close(); tables?.close(); for (const handle of handles) handle.dispose(); });

/** Proposes, reviews and rejects: the open document stays as it is. */
function review(edits: PptxProposalEdit[], on = deck): SlideTextChange[] {
  const { id } = on.propose({ author: 'agent', edits }), { changes } = on.review(id);
  on.reject(id);
  return JSON.parse(JSON.stringify(changes));
}

const one = () => ({ slideId: slides[0]! });
const onShape = (name: string) => ({ ...one(), shapeId: shapes[name]! });
const bare = { oldText: '', newText: '' };

/** What the review of each kind of edit says. A new kind needs its own line here. */
const lines: Record<PptxProposalEdit['type'], () => [SlideTextChange[], object[]][]> = {
  insertSlide: () => [
    [review([{ type: 'insertSlide', afterSlideId: slides[1]!, layoutPartPath: titleOnly }]), [{ ...bare, kind: 'inserted', slide: 3, afterIndex: 2, after: { layoutId: titleOnly, layoutName: 'Title Only' } }]],
    [review([{ type: 'insertSlide', ref: 'new', afterSlideId: null, layoutPartPath: titleOnly }, { type: 'setSlideLayout', slideId: '@new', layoutPartPath: titleSlide }]), [{ kind: 'inserted', slide: 1, after: { layoutName: 'Title Slide' } }]],
  ],
  duplicateSlide: () => [[review([{ type: 'duplicateSlide', ...one() }]), [{ kind: 'inserted', slide: 2, oldText: '', newText: 'Speaker notes', after: { title: 'Welcome', layoutName: 'Title Slide' } }]]],
  deleteSlide: () => [[review([{ type: 'deleteSlide', slideId: slides[1]! }]), [{ ...bare, kind: 'deleted', slide: 2, before: { title: 'Budget', layoutName: 'Title Only' } }]]],
  moveSlide: () => [[review([{ type: 'moveSlide', ...one(), afterSlideId: slides[2]! }]), [{ ...bare, kind: 'moved', beforeIndex: 0, afterIndex: 2 }]]],
  setSlideLayout: () => [
    [review([{ type: 'setSlideLayout', ...one(), layoutPartPath: titleOnly }]), [{ ...bare, kind: 'layout', slide: 1, before: { layoutId: titleSlide, layoutName: 'Title Slide' }, after: { layoutId: titleOnly, layoutName: 'Title Only' } }]],
    [review([{ type: 'setSlideLayout', ...one(), layoutPartPath: titleOnly, mapping: [[shapes['Title 1']!, Number(titlePlaceholder)]] }]), [{ kind: 'layout', after: { layoutName: 'Title Only', placeholders: [{ shape: shapes['Title 1'], layoutPlaceholder: titlePlaceholder }] } }]],
  ],
  setSlideBackground: () => [[review([{ type: 'setSlideBackground', ...one(), background: { type: 'solid', color: { rgb: 'AABBCC' } } }]), [{ ...bare, kind: 'background', before: { background: null }, after: { background: { type: 'solid', color: { rgb: 'AABBCC' } } } }]]],
  setSlideTransition: () => [[review([{ type: 'setSlideTransition', ...one(), transition: { effect: { type: 'push', direction: 'up' }, advanceAfterMs: 4000 } }]), [{ ...bare, kind: 'changed', before: { transition: null }, after: { transition: { effect: { type: 'push', direction: 'up' }, advanceAfterMs: 4000 } } }]]],
  setSlideHidden: () => [[review([{ type: 'setSlideHidden', ...one(), hidden: true }]), [{ ...bare, kind: 'hidden' }]]],
  addTextBox: () => [[review([{ type: 'addTextBox', ...one(), draft: { name: 'New box', rect: rect(10, 10, 100, 30), text: 'Hello', style: {} } }]), [{ kind: 'inserted', oldText: '', newText: 'Hello', after: { name: 'New box', type: 'shape', position: points(10, 10, 100, 30) } }]]],
  addShape: () => [[review([{ type: 'addShape', ...one(), draft: { name: 'New shape', rect: rect(10, 10, 100, 30), geometry: 'ellipse', fill: '#FF0000' } }]), [{ ...bare, kind: 'inserted', after: { name: 'New shape', type: 'shape', geometry: 'ellipse', fill: '#FF0000', position: points(10, 10, 100, 30) } }]]],
  addPicture: () => [[review([{ type: 'addPicture', ...one(), draft: { name: 'New picture', rect: rect(10, 10, 30, 30), contentType: 'image/png', mediaBase64: png } }]), [{ ...bare, kind: 'inserted', after: { name: 'New picture', type: 'picture', position: points(10, 10, 30, 30) } }]]],
  addTable: () => [[review([{ type: 'addTable', ...one(), draft: { name: 'New table', rect: rect(10, 10, 200, 60), rows: 2, columns: 3, cells: [['Region', 'Q1']] } }]), [{ kind: 'inserted', oldText: '', newText: expect.stringContaining('Region'), after: { name: 'New table', type: 'graphicFrame', table: { rows: 2, columns: 3 }, position: { points: { x: 10, y: 10, width: 200 } } } }]]],
  removeShape: () => [
    [review([{ type: 'removeShape', ...onShape('Plate') }]), [{ ...bare, kind: 'deleted', before: { name: 'Plate', geometry: 'roundRect', fill: '#336699' } }]],
    [review([{ type: 'removeShape', ...onShape('Logo') }]), [{ ...bare, kind: 'deleted', before: { name: 'Logo', type: 'picture', position: points(500, 40, 50, 50) } }]],
  ],
  groupShapes: () => [[review([{ type: 'groupShapes', ...one(), shapeIds: [shapes.Plate!, shapes.Dot!] }]), [
    { ...bare, kind: 'inserted', after: { type: 'group', childCount: 2 } },
    { ...bare, kind: 'changed', ref: shapes.Plate, before: { parentId: null }, after: { parentId: expect.any(String) } },
    { ...bare, kind: 'changed', ref: shapes.Dot, before: { parentId: null }, after: { parentId: expect.any(String) } },
  ]]],
  ungroupShapes: () => [[review([{ type: 'ungroupShapes', ...onShape('Pair') }]), [
    { ...bare, kind: 'deleted', before: { type: 'group', childCount: 2 } },
    { ...bare, kind: 'changed', ref: shapes.Left, before: { parentId: shapes.Pair }, after: { parentId: null } },
    { ...bare, kind: 'changed', ref: shapes.Right, before: { parentId: shapes.Pair }, after: { parentId: null } },
  ]]],
  reorderShape: () => [[review([{ type: 'reorderShape', ...onShape('Plate'), to: 'back' }]), [{ ...bare, kind: 'reordered', beforeIndex: 3, afterIndex: 0 }]]],
  insertTableRow: () => [
    [review([{ type: 'insertTableRow', ...table, index: 0, position: 'after', cells: ['New'] }], tables), [{ kind: 'content', newText: expect.stringContaining('New'), before: { table: { rows: 3 } }, after: { table: { rows: 4 } } }]],
    [review([{ type: 'insertTableRow', ...table, index: 0, position: 'after' }], tables), [{ kind: 'content', before: { table: { rows: 3 } }, after: { table: { rows: 4 } } }]],
  ],
  deleteTableRow: () => [[review([{ type: 'deleteTableRow', ...table, index: 1 }], tables), [{ kind: 'content', before: { table: { rows: 3 } }, after: { table: { rows: 2 } } }]]],
  insertTableColumn: () => [[review([{ type: 'insertTableColumn', ...table, index: 0, position: 'after' }], tables), [{ kind: 'content', before: { table: { columns: 3 } }, after: { table: { columns: 4 } } }]]],
  deleteTableColumn: () => [[review([{ type: 'deleteTableColumn', ...table, index: 1 }], tables), [{ kind: 'content', before: { table: { columns: 3 } }, after: { table: { columns: 2 } } }]]],
  replaceText: () => [[review([{ type: 'replaceText', storyId: story, start: 0, end: 7, text: 'Annual' }]), [{ kind: 'content', oldText: 'Quarter results', newText: 'Annual results' }]]],
  formatText: () => [
    [review([{ type: 'formatText', storyId: story, start: 0, end: 15, patch: { bold: true } }]), [{ ...bare, kind: 'changed', after: { paragraphs: [{ runs: [{ text: 'Quarter results', formatting: { bold: true } }] }] } }]],
    [review([{ type: 'formatText', storyId: story, start: 0, end: 7, patch: { italic: true } }]), [{ ...bare, kind: 'changed', after: { paragraphs: [{ runs: [{ text: 'Quarter', formatting: { italic: true } }, { text: ' results' }] }] } }]],
  ],
  setParagraphBullet: () => [[review([{ type: 'setParagraphBullet', storyId: story, start: 0, end: 1, bullet: { type: 'character', value: '•' } }]), [{ ...bare, kind: 'changed', before: { paragraphs: [{ bullet: null }] }, after: { paragraphs: [{ bullet: expect.stringContaining('•') }] } }]]],
  setParagraphAlignment: () => [[review([{ type: 'setParagraphAlignment', storyId: story, start: 0, end: 1, alignment: 'ctr' }]), [{ ...bare, kind: 'changed', before: { paragraphs: [{ alignment: null }] }, after: { paragraphs: [{ alignment: 'ctr' }] } }]]],
  setStoryParagraphs: () => [[review([{ type: 'setStoryParagraphs', storyId: story, paragraphs: [{ bullet: true, runs: [{ text: 'Quarter results' }] }] }]), [{ ...bare, kind: 'changed', before: { paragraphs: [{ bullet: null }] }, after: { paragraphs: [{ bullet: expect.stringContaining('•') }] } }]]],
  setShapeRect: () => [
    [review([{ type: 'setShapeRect', ...onShape('Plate'), rect: rect(310, 140, 120, 60) }]), [{ ...bare, kind: 'moved', before: { position: { points: { x: 300, y: 40 } } }, after: { position: { points: { x: 310, y: 140 } } } }]],
    [review([{ type: 'setShapeRect', ...onShape('Box'), rect: rect(40, 40, 250, 40) }]), [{ ...bare, kind: 'resized', before: { position: { points: { width: 200 } } }, after: { position: { points: { width: 250 } } } }]],
  ],
  setShapeFill: () => [[review([{ type: 'setShapeFill', ...onShape('Plate'), color: '#CC0000' }]), [{ ...bare, kind: 'changed', before: { fill: '#336699' }, after: { fill: '#CC0000' } }]]],
  setShapeStroke: () => [
    [review([{ type: 'setShapeStroke', ...onShape('Plate'), stroke: { color: '#112233', widthPt: 3 } }]), [{ ...bare, kind: 'changed', before: { outline: null }, after: { outline: { color: '#112233', widthPt: 3 } } }]],
    [review([{ type: 'setShapeStroke', ...onShape('Dot'), stroke: { widthPt: 3 } }]), [{ ...bare, kind: 'changed', before: { outline: { widthPt: 1 } }, after: { outline: { widthPt: 3 } } }]],
  ],
  setShapeAdjust: () => [[review([{ type: 'setShapeAdjust', ...onShape('Plate'), adjustments: { adj: 0.3 } }]), [{ ...bare, kind: 'changed', after: { adjustments: { adj: 0.3 } } }]]],
  setShapeRotation: () => [[review([{ type: 'setShapeRotation', ...onShape('Plate'), degrees: 45 }]), [{ ...bare, kind: 'changed', before: { rotationDeg: 0 }, after: { rotationDeg: 45 } }]]],
};
/** A change tells a text, a place, or a before and after that are not the same. */
const speaks = (change: SlideTextChange) => change.oldText !== change.newText || change.beforeIndex !== change.afterIndex
  || change.kind === 'hidden' || change.kind === 'shown'
  || JSON.stringify(change.before ?? {}) !== JSON.stringify(change.after ?? {});
const kinds = pptxProposalEditSchema.options.map(option => option.shape.type.value);

test('the review has a line for every kind of slide proposal', () => {
  expect(Object.keys(lines).sort()).toEqual([...kinds].sort());
});

for (const kind of kinds) test(`the review says what ${kind} does`, () => {
  const reviews = lines[kind]();
  expect(reviews.length).toBeGreaterThan(0);
  for (const [changes, says] of reviews) {
    expect(changes).toMatchObject(says);
    for (const change of changes) {
      expect(change.kind).toBeString();
      expect(change.oldText === change.newText && change.oldText !== '').toBe(false);
      expect(speaks(change), JSON.stringify(change)).toBe(true);
    }
  }
});

test('before and after hold only what differs', () => {
  const [moved] = review([{ type: 'setShapeRect', ...onShape('Plate'), rect: rect(310, 40, 120, 60) }]);
  expect(moved!.before).toEqual({ position: { points: { x: 300 } } });
  expect(moved!.after).toEqual({ position: { points: { x: 310 } } });
  const [both] = review([{ type: 'setShapeFill', ...onShape('Plate'), color: '#CC0000' }, { type: 'setShapeRotation', ...onShape('Plate'), degrees: 45 }]);
  expect(both).toMatchObject({ kind: 'changed', before: { fill: '#336699', rotationDeg: 0 }, after: { fill: '#CC0000', rotationDeg: 45 } });
  const [text] = review([{ type: 'replaceText', storyId: story, start: 0, end: 7, text: 'Annual' }]);
  expect(text!.before).toBeUndefined();
  expect(text!.after).toBeUndefined();
});

test('shapes made and grouped in one proposal are new members of the group', () => {
  const changes = review([
    { type: 'addTextBox', ref: 'box', ...one(), draft: { name: 'New box', rect: rect(10, 10, 100, 30), text: 'Hello', style: {} } },
    { type: 'setShapeFill', ...onShape('Plate'), color: '#CC0000' },
    { type: 'groupShapes', ref: 'both', ...one(), shapeIds: ['@box', shapes.Plate!] },
  ]);
  const group = changes.find(change => change.after?.type === 'group')!;
  expect(group).toMatchObject({ kind: 'inserted', after: { childCount: 2 } });
  expect(changes.filter(change => change !== group)).toHaveLength(2);
  expect(changes.find(change => change.newText === 'Hello')).toMatchObject({ kind: 'inserted', after: { name: 'New box', parentId: group.ref } });
  expect(changes.find(change => change.ref === shapes.Plate)).toMatchObject({ kind: 'changed', before: { fill: '#336699', parentId: null }, after: { fill: '#CC0000', parentId: group.ref } });
});

test('a shape that goes from one group into another is told once', () => {
  const left = handles[0]!.snapshot().slides[0]!.shapes.find(shape => shape.id === shapes.Pair)!.children[0]!;
  const changes = review([
    { type: 'ungroupShapes', ...onShape('Pair') },
    { type: 'setShapeFill', ...onShape('Left'), color: '#CC0000' },
    { type: 'groupShapes', ref: 'both', ...one(), shapeIds: [shapes.Left!, shapes.Plate!] },
  ]);
  expect(changes.map(change => change.ref)).toEqual([...new Set(changes.map(change => change.ref))]);
  const group = changes.find(change => change.kind === 'inserted')!;
  expect(changes.find(change => change.ref === left.id)).toMatchObject({ kind: 'changed', before: { fill: '#111111', parentId: shapes.Pair }, after: { fill: '#CC0000', parentId: group.ref } });
  expect(changes.find(change => change.ref === shapes.Right)).toMatchObject({ before: { parentId: shapes.Pair }, after: { parentId: null } });
  expect(changes.find(change => change.ref === shapes.Plate)).toMatchObject({ before: { parentId: null }, after: { parentId: group.ref } });
});

test('a new line leaves the formatting of the others alone', () => {
  const lines = (first: object[], bold: boolean) => review([{ type: 'setStoryParagraphs', storyId: story, paragraphs: [...first, { runs: [{ text: 'Quarter results', ...bold && { style: { bold: true } } }] }] as never }]);
  const [added] = lines([{ runs: [{ text: 'New' }] }], false);
  expect(added).toMatchObject({ kind: 'content', oldText: 'Quarter results', newText: 'New\nQuarter results' });
  expect(added!.after?.paragraphs).toBeUndefined();
  const [both] = lines([{ runs: [{ text: 'New', style: { italic: true } }] }], true);
  expect(both!.after?.paragraphs).toMatchObject([{ runs: [{ text: 'Quarter results', formatting: { bold: true } }] }]);
});

/** A deck of its own, with a text box that holds `paragraphs`. */
function withText(paragraphs: object[], run: (agent: PptxAgentPresentation, storyId: string, slideId: string) => void) {
  const copy = openPresentation(handles[0]!.save());
  try {
    const agent = attachPptx(copy), slide = copy.snapshot().slides[0]!, box = slide.shapes.find(shape => shape.name === 'Box')!;
    if (paragraphs.length) agent.edit({ version: agent.outline().version, edits: [{ op: 'set_paragraphs', shape: box.id, paragraphs: paragraphs as never }] });
    run(agent, copy.snapshot().slides[0]!.shapes.find(shape => shape.name === 'Box')!.textStories[0]!.id, slide.id);
    agent.close();
  } finally { copy.dispose(); }
}

test('a removed line leaves the formatting of the others alone', () => withText([{ alignment: 'ctr', runs: [{ text: 'Heading', bold: true }] }, { runs: [{ text: 'Body' }] }], (agent, storyId) => {
  const [first, second] = [{ alignment: 'ctr', runs: [{ text: 'Heading', style: { bold: true } }] }, { runs: [{ text: 'Body' }] }];
  for (const [kept, newText] of [[first, 'Heading'], [second, 'Body']]) {
    const [change] = review([{ type: 'setStoryParagraphs', storyId, paragraphs: [kept] as never }], agent);
    expect(change).toMatchObject({ kind: 'content', oldText: 'Heading\nBody', newText });
    expect(change!.after?.paragraphs).toBeUndefined();
  }
}));

test('plain text typed into an empty box or cleared from a plain one has no formatting to tell', () => {
  const empty = handles[0]!.snapshot().slides[0]!.shapes.find(shape => shape.name === 'Subtitle 2')!.textStories[0]!.id;
  const [typed] = review([{ type: 'replaceText', storyId: empty, start: 0, end: 0, text: 'Q3 Update' }]);
  expect(typed).toMatchObject({ kind: 'content', oldText: '', newText: 'Q3 Update' });
  expect(typed!.after).toBeUndefined();
  const [cleared] = review([{ type: 'replaceText', storyId: story, start: 0, end: 15, text: '' }]);
  expect(cleared).toMatchObject({ kind: 'content', oldText: 'Quarter results', newText: '' });
  expect(cleared!.after).toBeUndefined();
  const [bold] = review([{ type: 'replaceText', storyId: empty, start: 0, end: 0, text: 'Q3 Update', style: { bold: true } }]);
  expect(bold!.after?.paragraphs).toMatchObject([{ runs: [{ text: 'Q3 Update', formatting: { bold: true } }] }]);
});

test('plain text in front of a bold line is told with its formatting', () => withText([{ runs: [{ text: 'results', bold: true }] }], (agent, storyId) => {
  const [plain] = review([{ type: 'replaceText', storyId, start: 0, end: 0, text: 'Our ', style: { bold: false } }], agent);
  expect(plain).toMatchObject({ kind: 'content', newText: 'Our results', after: { paragraphs: [{ runs: [{ text: 'Our ' }, { text: 'results', formatting: { bold: true } }] }] } });
}));

test('the shapes of a duplicated slide are new, in groups too', () => {
  const changes = review([
    { type: 'duplicateSlide', ref: 'copy', ...one() },
    { type: 'addTextBox', slideId: '@copy', draft: { name: 'Note', rect: rect(10, 10, 100, 30), text: 'Draft', style: {} } },
  ]);
  const group = changes.find(change => change.after?.type === 'group')!;
  const inside = changes.filter(change => change.after?.parentId === group.ref);
  expect(inside.map(change => [change.kind, change.after!.name])).toEqual([['inserted', 'Left'], ['inserted', 'Right']]);
  expect(changes.every(change => change.kind === 'inserted' && !change.before)).toBe(true);
});

test('a background is told as the deck holds it', async () => {
  const copy = openPresentation(handles[0]!.save());
  try {
    const agent = attachPptx(copy), slideId = copy.snapshot().slides[0]!.id, fill = (rgb: string) => ({ type: 'solid' as const, color: { rgb } });
    await agent.accept(agent.propose({ author: 'agent', edits: [{ type: 'setSlideBackground', slideId, background: fill('AABBCC') }] }).id);
    expect(review([{ type: 'setSlideBackground', slideId, background: fill('aabbcc') }], agent)).toMatchObject([{ ...bare, kind: 'changed' }]);
    expect(review([{ type: 'setSlideBackground', slideId, background: fill('ddeeff') }], agent)).toMatchObject([{ kind: 'background', before: { background: fill('AABBCC') }, after: { background: fill('DDEEFF') } }]);
    agent.close();
    const slide = handles[0]!.snapshot().slides[0]!;
    const [cleared] = slideChanges({
      id: 'p', agentId: 'agent', note: null, staleTargets: [], edits: [{ type: 'setSlideBackground', slideId: slide.id, background: null }],
      changes: [{ kind: 'content', slideId: slide.id, shapeId: null, before: null, after: null, oldText: '', newText: '' }],
    }, { number: () => 1, before: () => slide, after: () => ({ ...slide, backgroundEdited: true }), state: () => ({}), layout: () => ({}) });
    expect(cleared).toMatchObject({ ...bare, kind: 'background' });
  } finally { copy.dispose(); }
});

test('a transition that is replaced, removed or copied is told', async () => {
  const handle = openPresentation(await presentationFixture()), agent = attachPptx(handle);
  const slide = handle.snapshot().slides[0]!, before = { transition: slide.transition }, slideId = slide.id;
  expect(before).toMatchObject({ transition: { effect: { type: 'fade' }, speed: 'slow' } });
  const told = (transition: Extract<PptxProposalEdit, { type: 'setSlideTransition' }>['transition']) =>
    review([{ type: 'setSlideTransition', slideId, transition }], agent).map(change => ({ kind: change.kind, before: change.before, after: change.after }));
  expect(told(null)).toEqual([{ kind: 'changed', before, after: { transition: null } }]);
  expect(told({ effect: { type: 'cut' } })).toMatchObject([{ kind: 'changed', before, after: { transition: { effect: { type: 'cut' } } } }]);
  const copy = review([{ type: 'duplicateSlide', slideId }], agent);
  expect(copy).toMatchObject([{ kind: 'inserted', after: before }]);
  agent.close();
  handle.dispose();
});

test('formatting that moves with a new text is told', () => withText([{ runs: [{ text: 'Quarter ', bold: true }, { text: 'results' }] }], (agent, storyId) => {
  const [change] = review([{ type: 'replaceText', storyId, start: 0, end: 7, text: 'Annual' }, { type: 'formatText', storyId, start: 7, end: 12, patch: { bold: true } }], agent);
  expect(change).toMatchObject({ kind: 'content', oldText: 'Quarter results', newText: 'Annual results', after: { paragraphs: [{ runs: [{ text: 'Annual resul', formatting: { bold: true } }, { text: 'ts' }] }] } });
  const [plain] = review([{ type: 'replaceText', storyId, start: 0, end: 7, text: 'Annual' }], agent);
  expect(plain!.after).toBeUndefined();
}));

test('long formatting is shown in part, with a count', () => withText(Array.from({ length: 6 }, (_, index) => ({ runs: [{ text: `Paragraph ${index}` }] })), (agent, storyId) => {
  const [lines] = review([{ type: 'formatText', storyId, start: 0, end: 71, patch: { bold: true } }], agent);
  expect(lines!.after!.paragraphs).toHaveLength(4);
  expect(lines!.after!.paragraphCount).toBe(6);
  const [runs] = review(Array.from({ length: 6 }, (_, index): PptxProposalEdit => ({ type: 'formatText', storyId, start: index * 2, end: index * 2 + 1, patch: { bold: true } })), agent);
  expect(runs!.after!.paragraphs).toHaveLength(1);
  expect(runs!.after!.paragraphs![0]!.runs).toHaveLength(8);
  expect(runs!.after!.paragraphs![0]!.runCount).toBe(11);
}));

test('groups in groups are told down to the last member', () => {
  const changes = review([
    { type: 'addTextBox', ref: 't', ...one(), draft: { name: 'Label', rect: rect(10, 10, 100, 30), text: 'Hello', style: {} } },
    { type: 'setShapeFill', ...onShape('Plate'), color: '#CC0000' },
    { type: 'groupShapes', ref: 'inner', ...one(), shapeIds: ['@t', shapes.Plate!] },
    { type: 'groupShapes', ref: 'outer', ...one(), shapeIds: ['@inner', shapes.Dot!] },
  ]);
  const [outer, inner] = changes.filter(change => change.after?.type === 'group');
  expect(outer).toMatchObject({ kind: 'inserted', after: { childCount: 2 } });
  expect(inner).toMatchObject({ kind: 'inserted', after: { childCount: 2, parentId: outer!.ref } });
  expect(changes.find(change => change.newText === 'Hello')).toMatchObject({ kind: 'inserted', after: { name: 'Label', parentId: inner!.ref } });
  expect(changes.find(change => change.ref === shapes.Plate)).toMatchObject({ after: { fill: '#CC0000', parentId: inner!.ref } });
  expect(changes.find(change => change.ref === shapes.Dot)).toMatchObject({ before: { parentId: null }, after: { parentId: outer!.ref } });
  expect(changes).toHaveLength(5);
  const removed = review([{ type: 'ungroupShapes', ...onShape('Pair') }, { type: 'removeShape', ...onShape('Left') }]);
  expect(removed.find(change => change.ref === shapes.Left)).toMatchObject({ kind: 'deleted', before: { name: 'Left', parentId: shapes.Pair } });
});

test('a change without a difference to name is told as changed', () => {
  const title = shapes['Title 1']!, mapping: [string, number][] = [[title, Number(titlePlaceholder)]], changed = { ...bare, kind: 'changed' as const };
  const plain = (changes: SlideTextChange[]) => {
    expect(changes).toMatchObject([changed]);
    expect(changes[0]).not.toContainAnyKeys(['before', 'after']);
  };
  plain(review([{ type: 'setSlideLayout', ...one(), layoutPartPath: titleSlide }]));
  plain(review([{ type: 'setSlideBackground', ...one(), background: null }]));
  plain(review([{ type: 'setShapeFill', ...onShape('Plate'), color: '#336699' }]));
  expect(review([{ type: 'setSlideLayout', ...one(), layoutPartPath: titleSlide }, { type: 'setSlideHidden', ...one(), hidden: true }]).map(change => change.kind)).toEqual(['changed', 'hidden']);
  expect(review([{ type: 'insertSlide', ref: 'x', afterSlideId: null, layoutPartPath: titleSlide }, { type: 'setSlideLayout', slideId: '@x', layoutPartPath: titleOnly }, { type: 'deleteSlide', slideId: '@x' }])).toEqual([]);
  const placeholders = [{ shape: title, layoutPlaceholder: titlePlaceholder }];
  expect(review([{ type: 'setSlideLayout', ...one(), layoutPartPath: titleOnly, mapping }, { type: 'setSlideLayout', ...one(), layoutPartPath: titleOnly }])).toMatchObject([{ kind: 'layout', after: { layoutName: 'Title Only', placeholders } }]);
  const [back] = review([{ type: 'setSlideLayout', ...one(), layoutPartPath: titleOnly, mapping }, { type: 'setSlideLayout', ...one(), layoutPartPath: titleSlide }]);
  expect(back).toMatchObject({ ...bare, kind: 'layout', after: { placeholders } });
  expect(back!.before).toBeUndefined();
});

/** The review of a change of `Plate` that the engine would report like this. */
function toldOfPlate(before: object, after: object, more: object = {}) {
  const shape = handles[0]!.snapshot().slides[0]!.shapes.find(candidate => candidate.id === shapes.Plate)!;
  return slideChanges({
    id: 'p', agentId: 'agent', note: null, edits: [], staleTargets: [],
    changes: [{ slideId: slides[0]!, shapeId: shape.id, oldText: '', newText: '', before: { ...shape, ...before }, after: { ...shape, ...after }, ...more }],
  }, { number: () => 1, before: () => undefined, after: () => undefined, state: () => ({}), layout: () => ({}) });
}

test('a transparency that goes and a font a snapshot leaves out are told', () => {
  const solid = (alpha?: number) => ({ type: 'solid', color: { rgb: '336699', ...alpha !== undefined && { alpha } } });
  expect(toldOfPlate({ fill: solid(0.5) }, { fill: solid() })).toMatchObject([{ kind: 'changed', before: { fill: solid(0.5) }, after: { fill: solid() } }]);
  expect(toldOfPlate({ fill: null, resolvedFillColor: null }, { fill: { type: 'none' }, resolvedFillColor: null })).toMatchObject([{ kind: 'changed', before: { fill: null }, after: { fill: { type: 'none' } } }]);
  expect(toldOfPlate({}, {}, { kind: 'content', beforeIndex: 3, afterIndex: 3 })).toMatchObject([{ kind: 'changed' }]);
});

test('equal lines are told by place, and a removed one leaves the others alone', async () => {
  const copy = openPresentation(handles[0]!.save());
  try {
    const agent = attachPptx(copy), storyId = copy.snapshot().slides[0]!.shapes.find(shape => shape.name === 'Box')!.textStories[0]!.id;
    type Line = ['l' | 'r' | 'ctr', boolean];
    const lines = (...all: Line[]): PptxProposalEdit[] => [{ type: 'setStoryParagraphs', storyId, paragraphs: all.map(([alignment, bold]) => ({ alignment, runs: [{ text: 'X', style: { bold } }] })) }];
    await agent.accept(agent.propose({ author: 'agent', edits: lines(['ctr', false], ['l', false], ['r', false], ['ctr', false]) }).id);
    const [swapped] = review(lines(['ctr', false], ['r', false], ['l', false], ['ctr', false]), agent);
    expect(swapped).toMatchObject({ ...bare, kind: 'changed', before: { paragraphs: [{ alignment: 'l' }, { alignment: 'r' }] }, after: { paragraphs: [{ alignment: 'r' }, { alignment: 'l' }] } });
    await agent.accept(agent.propose({ author: 'agent', edits: lines(['l', true], ['l', false], ['l', true]) }).id);
    for (const left of [[['l', false], ['l', true]], [['l', true], ['l', true]], [['l', true], ['l', false]]] satisfies Line[][]) {
      const [removed] = review(lines(...left), agent);
      expect(removed).toMatchObject({ kind: 'content', oldText: 'X\nX\nX', newText: 'X\nX' });
      expect(removed!.after).toBeUndefined();
    }
    agent.close();
  } finally { copy.dispose(); }
});

test('a review reads the deck only where a change needs it', () => {
  const live = spyOn(handles[0]!, 'snapshot'), proposed = spyOn(handles[0]!, 'previewProposal');
  const reads = (edit: PptxProposalEdit) => { live.mockClear(); proposed.mockClear(); review([edit]); return [live.mock.calls.length, proposed.mock.calls.length]; };
  try {
    expect(reads({ type: 'moveSlide', ...one(), afterSlideId: slides[2]! })).toEqual([0, 0]);
    expect(reads({ type: 'setSlideHidden', ...one(), hidden: true })).toEqual([0, 0]);
    expect(reads({ type: 'setShapeFill', ...onShape('Plate'), color: '#CC0000' })).toEqual([0, 0]);
    expect(reads({ type: 'deleteSlide', slideId: slides[1]! })).toEqual([1, 0]);
    expect(reads({ type: 'setSlideLayout', ...one(), layoutPartPath: titleOnly })).toEqual([1, 0]);
    expect(reads({ type: 'insertSlide', afterSlideId: null })).toEqual([0, 1]);
  } finally { live.mockRestore(); proposed.mockRestore(); }
});

test('a rotation the layout gives counts as the rotation of the shape', () => {
  const at = { x: 0, y: 0, width: EMU, height: EMU, rotationDeg: 45, flipH: false, flipV: false };
  expect(toldOfPlate({ inherited: at }, { ...at, inherited: null, rotationDeg: 0 })).toMatchObject([{ kind: 'changed', before: { rotationDeg: 45 }, after: { rotationDeg: 0 } }]);
  const [moved] = toldOfPlate({ inherited: at }, { ...at, inherited: null, x: 100 * EMU });
  expect(moved!.kind).toBe('moved');
  expect(moved!.before).toEqual({ position: { points: { x: 0 } } });
});

test('a receipt counts slides, not shapes', async () => {
  const copy = openPresentation(handles[0]!.save());
  try {
    const agent = attachPptx(copy), [first, second] = copy.snapshot().slides, id = (name: string) => first!.shapes.find(shape => shape.name === name)!.id;
    const grouped = agent.propose({ author: 'agent', edits: [{ type: 'groupShapes', slideId: first!.id, shapeIds: [id('Plate'), id('Dot')] }] });
    expect((await agent.accept(grouped.id)).receipt).toMatchObject({ changedSlides: 1 });
    const both = agent.propose({ author: 'agent', edits: [{ type: 'setSlideHidden', slideId: second!.id, hidden: true }, { type: 'removeShape', slideId: first!.id, shapeId: id('Logo') }] });
    expect((await agent.accept(both.id)).receipt).toMatchObject({ changedSlides: 2 });
    agent.close();
  } finally { copy.dispose(); }
});

test('several changes of one slide are told one by one', () => {
  const background = { type: 'solid' as const, color: { rgb: 'AABBCC' } };
  expect(review([
    { type: 'setSlideHidden', ...one(), hidden: true }, { type: 'setSlideBackground', ...one(), background },
    { type: 'setSlideLayout', ...one(), layoutPartPath: titleOnly }, { type: 'moveSlide', ...one(), afterSlideId: slides[1]! },
  ]).map(change => [change.kind, change.slide])).toEqual([['moved', 2], ['layout', 2], ['background', 2], ['hidden', 2]]);
});

test('a review names pictures and stays short', () => {
  const picture = JSON.stringify(review([{ type: 'addPicture', ...one(), draft: { name: 'New picture', rect: rect(10, 10, 30, 30), contentType: 'image/png', mediaBase64: png } }]));
  expect(picture).not.toContain(png.slice(0, 20));
  expect(picture.length).toBeLessThan(400);
  const long = 'word '.repeat(2000).trim();
  const boxes = review([
    { type: 'addTextBox', ref: 'long', ...one(), draft: { name: 'Long', rect: rect(0, 0, 100, 100), text: 'x', style: {} } },
    ...Array.from({ length: 99 }, (_, index): PptxProposalEdit => ({ type: 'setShapeRect', ...onShape(['Plate', 'Dot', 'Box'][index % 3]!), rect: rect(index, index, 100, 100) })),
  ]);
  expect(boxes).toHaveLength(4);
  const accepted = openPresentation(handles[0]!.save());
  try {
    const wide = attachPptx(accepted), slide = accepted.snapshot().slides[0]!, box = slide.shapes.find(shape => shape.name === 'Box')!.textStories[0]!;
    wide.edit({ version: wide.outline().version, edits: [{ op: 'replace_text', shape: slide.shapes.find(shape => shape.name === 'Box')!.id, text: long }] });
    const bold = JSON.stringify(review([{ type: 'formatText', storyId: box.id, start: 0, end: long.length, patch: { bold: true } }], wide));
    expect(bold.length).toBeLessThan(1200);
    wide.close();
  } finally { accepted.dispose(); }
});
