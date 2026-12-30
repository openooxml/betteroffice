import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, expect, test } from 'bun:test';
import type { DisplayPage, DisplayPrimitive } from './displayList';
import { buildMirrorPage, updateMirrorPage } from './mirrorDom';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

const options = { labels: { page: 'Page 1', header: 'Header', footer: 'Footer', noteBacklink: 'Back' } };
const ADVANCE = 8;

/** One glyph run per character, as the shaper emits for an exactly positioned line. */
function clusters(blockKey: string, start: number, text: string, x: number, baseline: number,
  extra: (index: number) => Partial<DisplayPrimitive> = () => ({}), rtl = false): DisplayPrimitive[] {
  return [...text].map((ch, index) => ({
    kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text: ch,
    glyphs: [{ id: 1, x: rtl ? x - (index + 1) * ADVANCE : x + index * ADVANCE, y: baseline, cluster: 0, advance: ADVANCE }],
    blockKey, docStart: start + index, docEnd: start + index + 1, logicalOrder: start + index, bidiLevel: rtl ? 1 : 0,
    ...extra(index),
  }) as DisplayPrimitive);
}

const page = (primitives: DisplayPrimitive[]): DisplayPage => ({ pageIndex: 0, width: 600, height: 800, primitives });
const runs = (mirror: HTMLElement) => Array.from(mirror.querySelectorAll<HTMLElement>('.layout-run-text'));

test('a line shaped cluster by cluster mirrors as one text run with its spaces', () => {
  const mirror = buildMirrorPage(page(clusters('p1', 10, 'Marker01 line 1 keeps', 96, 140)), options);
  const [run, ...rest] = runs(mirror);
  expect(rest).toHaveLength(0);
  expect(run.textContent).toBe('Marker01 line 1 keeps');
  expect(run.dataset.docStart).toBe('10');
  expect(run.dataset.docEnd).toBe('31');
  expect(run.style.left).toBe('96px');
  expect(parseFloat(run.style.width)).toBeCloseTo(21 * ADVANCE, 6);
  expect(mirror.querySelector('.layout-paragraph')!.textContent).toBe('Marker01 line 1 keeps');
});

test('wrapped lines, gaps and differing runs stay apart', () => {
  const mirror = buildMirrorPage(page([
    ...clusters('p1', 10, 'one', 96, 140),
    ...clusters('p1', 13, 'two', 96, 160),
    ...clusters('p1', 16, 'far', 300, 160),
    ...clusters('p1', 19, 'de', 324, 160, () => ({ lang: 'de-DE' })),
  ]), options);
  expect(runs(mirror).map((run) => run.textContent)).toEqual(['one', 'two', 'far', 'de']);
});

test('runs that show more text than their document range stay apart', () => {
  const field = (start: number, x: number): DisplayPrimitive => ({
    kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text: '2026',
    glyphs: [{ id: 1, x, y: 140, cluster: 0, advance: 4 * ADVANCE }],
    blockKey: 'p1', docStart: start, docEnd: start + 1, logicalOrder: start, bidiLevel: 0,
  }) as DisplayPrimitive;
  const mirror = buildMirrorPage(page([field(20, 100), field(21, 100 + 4 * ADVANCE)]), options);
  expect(runs(mirror).map((run) => [run.textContent, run.dataset.docStart, run.dataset.docEnd]))
    .toEqual([['2026', '20', '21'], ['2026', '21', '22']]);
});

test('touching pieces with one position mirror as one text run, a repeated table header does not', () => {
  const at20 = (index: number) => ({ docStart: 20, docEnd: 21, logicalOrder: 20 + index / 10 });
  const number = clusters('p1', 20, '104', 96 + 2 * ADVANCE, 140, at20);
  const line = buildMirrorPage(page([
    ...clusters('p1', 18, 'p.', 96, 140), ...number, ...clusters('p1', 21, ' ff', 96 + 5 * ADVANCE, 140),
  ]), options);
  expect(runs(line).map((run) => [run.textContent, run.dataset.docStart, run.dataset.docEnd]))
    .toEqual([['p.104', '18', '21'], [' ff', '21', '24']]);
  const image = { kind: 'image', relId: 'rId1', x: 96, y: 126, w: ADVANCE, h: 16, blockKey: 'p1' } as DisplayPrimitive;
  const split = buildMirrorPage(page([number[0]!, image, ...number.slice(1)]), options);
  expect(runs(split).map((run) => run.textContent)).toEqual(['1', '04']);
  const hebrew = clusters('p1', 20, 'קד', 200, 140, at20, true).reverse();
  expect(runs(buildMirrorPage(page(hebrew), options)).map((run) => run.textContent)).toEqual(['קד']);

  const header = (x: number) => ({ kind: 'text', text: 'Name', x, baselineY: 140, width: 4 * ADVANCE, font: '16px Arial',
    color: '#000000', blockKey: 'p1', docStart: 3, docEnd: 7 }) as DisplayPrimitive;
  const columns = buildMirrorPage(page([header(80), header(300)]), options);
  expect(runs(columns).map((run) => run.textContent)).toEqual(['Name', 'Name']);
});

test('a link shaped cluster by cluster mirrors as one link', () => {
  const mirror = buildMirrorPage(page(clusters('p1', 10, 'Chapter 1', 96, 140, () => ({ href: '#ch1' }))), options);
  const links = Array.from(mirror.querySelectorAll('a'));
  expect(links.map((link) => [link.textContent, link.getAttribute('href')])).toEqual([['Chapter 1', '#ch1']]);
});

test('different links stay apart', () => {
  const mirror = buildMirrorPage(page([
    ...clusters('p1', 10, 'one', 96, 140, () => ({ href: '#a' })),
    ...clusters('p1', 13, 'two', 96 + 3 * ADVANCE, 140, () => ({ href: '#b' })),
  ]), options);
  expect(Array.from(mirror.querySelectorAll('a'), (link) => link.textContent)).toEqual(['one', 'two']);
});

test('paint-only primitives between clusters do not split the text, an image does', () => {
  const [a, b, c] = clusters('p1', 10, 'abc', 96, 140);
  const deco = { kind: 'decoration', deco: 'underline', x: 96, y: 142, w: ADVANCE, h: 1, blockKey: 'p1' } as DisplayPrimitive;
  const rect = { kind: 'rect', x: 96, y: 126, w: ADVANCE, h: 16, fill: '#ffff00', blockKey: 'p1' } as DisplayPrimitive;
  const painted = buildMirrorPage(page([a, deco, b, rect, c]), options);
  expect(runs(painted).map((run) => run.textContent)).toEqual(['abc']);
  expect(painted.querySelectorAll('.layout-decoration, .layout-mirror-rect')).toHaveLength(2);
  const image = { kind: 'image', relId: 'rId1', x: 96, y: 126, w: ADVANCE, h: 16, blockKey: 'p1' } as DisplayPrimitive;
  const split = buildMirrorPage(page([a, b, image, c]), options);
  expect(runs(split).map((run) => run.textContent)).toEqual(['ab', 'c']);
});

test('browser-shaped runs split by cluster join too, and a differing font stays apart', () => {
  const run = (start: number, text: string, x: number, font = '16px Arial') => ({
    kind: 'text', text, x, baselineY: 140, width: ADVANCE, font, color: '#000000',
    blockKey: 'p1', docStart: start, docEnd: start + text.length, logicalOrder: start,
  }) as DisplayPrimitive;
  const mirror = buildMirrorPage(page([
    run(10, 'a', 96), run(11, 'b', 96 + ADVANCE), run(12, 'c', 96 + 2 * ADVANCE, '16px Georgia'),
  ]), options);
  expect(runs(mirror).map((item) => item.textContent)).toEqual(['ab', 'c']);
});

test('right-to-left clusters join in logical order', () => {
  const mirror = buildMirrorPage(page(clusters('p1', 10, 'שלום', 200, 140, undefined, true)), options);
  const [run, ...rest] = runs(mirror);
  expect(rest).toHaveLength(0);
  expect(run.textContent).toBe('שלום');
  expect(run.dir).toBe('rtl');
  expect(run.style.left).toBe(`${200 - 4 * ADVANCE}px`);
  expect(parseFloat(run.style.width)).toBeCloseTo(4 * ADVANCE, 6);
});

test('an updated page matches a fresh build after an edit inside a joined line', () => {
  const mirror = buildMirrorPage(page([...clusters('p1', 10, 'alpha', 96, 140), ...clusters('p2', 20, 'beta', 96, 160)]), options);
  const next = page([...clusters('p1', 10, 'alphax', 96, 140), ...clusters('p2', 21, 'beta', 96, 160)]);
  expect(updateMirrorPage(mirror, next, options)).toBe(true);
  expect(mirror.innerHTML).toBe(buildMirrorPage(next, options).innerHTML);
  expect(runs(mirror).map((run) => [run.textContent, run.dataset.docStart, run.dataset.docEnd]))
    .toEqual([['alphax', '10', '16'], ['beta', '21', '25']]);
});

test('a list marker shaped as glyph runs mirrors as a hidden marker, apart from the item text', () => {
  const marker = (index: number): DisplayPrimitive => ({
    kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text: index === 0 ? '1' : '.',
    glyphs: [{ id: 1, x: 72 + index * ADVANCE, y: 140, cluster: 0, advance: ADVANCE }],
    blockKey: 'p1', listMarker: true, listMarkerRevision: index === 0 ? 'ins' : undefined,
  }) as DisplayPrimitive;
  const mirror = buildMirrorPage(page([marker(0), marker(1), ...clusters('p1', 10, 'Item', 96, 140)]), options);
  const markers = Array.from(mirror.querySelectorAll<HTMLElement>('.layout-list-marker'));
  expect(markers.map((element) => element.textContent)).toEqual(['1', '.']);
  expect(markers.every((element) => element.getAttribute('aria-hidden') === 'true')).toBe(true);
  expect(markers[0]!.style.color).toBe('rgb(46, 125, 50)');
  expect(runs(mirror).filter((run) => !run.classList.contains('layout-list-marker')).map((run) => run.textContent))
    .toEqual(['Item']);
});

test('a run painted with ligature glyphs mirrors its characters, joined with the clusters around it', () => {
  const ligature: DisplayPrimitive = {
    kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text: 'office',
    glyphs: [
      { id: 1, x: 96, y: 140, cluster: 0, advance: ADVANCE },
      { id: 2, x: 96 + ADVANCE, y: 140, cluster: 1, advance: 2 * ADVANCE },
      { id: 3, x: 96 + 3 * ADVANCE, y: 140, cluster: 4, advance: ADVANCE },
      { id: 4, x: 96 + 4 * ADVANCE, y: 140, cluster: 5, advance: ADVANCE },
    ],
    blockKey: 'p1', docStart: 10, docEnd: 16, logicalOrder: 10, bidiLevel: 0,
  } as DisplayPrimitive;
  const mirror = buildMirrorPage(page([ligature, ...clusters('p1', 16, ' fifty', 96 + 5 * ADVANCE, 140)]), options);
  expect(runs(mirror).map((run) => [run.textContent, run.dataset.docStart, run.dataset.docEnd]))
    .toEqual([['office fifty', '10', '22']]);
  expect(mirror.querySelector('.layout-paragraph')!.textContent).toBe('office fifty');
});
