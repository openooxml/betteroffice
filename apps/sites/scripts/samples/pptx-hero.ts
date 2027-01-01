import { initWasm, openPresentation } from '@betteroffice/pptx';
import { strFromU8, strToU8, unzipSync } from 'fflate';
import { installed } from './compare.ts';
import { pack, write } from './package.ts';
import { buildDeck, inch, shape, type Box } from './pptx-parts.ts';

const ink = '100D0B';
const paper = 'FFF5EF';
const orange = 'FF5A1F';
const white = 'FFFFFF';

function headline(id: number, words: string, box: Box, size: number, color = ink) {
  const paragraphs = `<a:p><a:pPr><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="${size * 100}" b="1" spc="${-5 * size}" kern="0"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:latin typeface="Inter"/></a:rPr><a:t>${words}</a:t></a:r></a:p>`;
  return shape({ id, name: words, box, inset: 0, paragraphs, anchor: 'ctr' })
    .replace('<p:cNvSpPr/>', '<p:cNvSpPr txBox="1"/>')
    .replace('wrap="square"', 'wrap="none"')
    .replace('<a:normAutofit/>', '<a:noAutofit/>');
}

function poster(narrow: boolean) {
  function title(first: string, last: string, color = ink, size = 312, small = 210) {
    return narrow
      ? headline(2, `${first} ${last}`, [0.65, 0.3, 12.9, 3.8], small, color)
      : headline(2, first, [0.72, 0.3, 10.7, 4], size, color) +
        headline(3, last, [0.68, 3.95, last === 'me.' ? 8.3 : 10.7, 4.2], size, color);
  }
  const box = (x: number, y: number, w: number, h: number): Box =>
    [x + (narrow ? 0 : 10), y + (narrow ? 5 : 0), w, h];
  const mark = (id: number, name: string, geometry: string, bounds: Box, color: string) =>
    shape({ id, name, geometry, box: bounds, fill: 'accent1' })
      .replace('<a:schemeClr val="accent1"/>', `<a:srgbClr val="${color}"/>`);

  const slide = title('Slide', 'me.') +
    mark(4, 'Arrow', 'rightArrow', box(1, 0.55, 12.35, 7.9), orange);
  const color = title('Color', 'me.', white, 307, 196) +
    mark(4, 'Star', 'star12', box(3.2, 0.15, 8.7, 8.7), orange) +
    mark(5, 'Left eye', 'ellipse', box(6.18, 2.85, 0.85, 2.15), ink) +
    mark(6, 'Right eye', 'ellipse', box(8.07, 2.85, 0.85, 2.15), ink) +
    mark(7, 'Mouth', 'rect', box(6.18, 5.69, 2.74, 0.58), ink);
  const type = title('Type', 'here.', ink, 302, 171) +
    headline(4, 'Aa', box(1.6, 0.2, 8.5, 8.4), 450, white) +
    mark(5, 'Cursor', 'rect', box(10.98, 0.9, 0.6, 7.2), ink) +
    mark(6, 'Cursor top', 'rect', box(9.92, 0.9, 2.72, 0.55), ink) +
    mark(7, 'Cursor base', 'rect', box(9.92, 7.55, 2.72, 0.55), ink);
  const plot = title('Plot', 'me.') +
    [2, 5, 3, 6].map((height, i) =>
      mark(4 + i, `Bar ${i + 1}`, 'rect', box(1 + i * 2.05, 8 - height, 1.78, height), i === 3 ? orange : ink)
    ).join('') +
    mark(8, 'Baseline', 'rect', box(1, 8, 12.03, 0.14), ink);
  const parts = unzipSync(buildDeck({
    title: 'Slide me.', footer: '', layouts: ['title'],
    slides: [slide, color, type, plot].map((shapes) => ({ layout: 'title', shapes })),
  }));
  const change = (path: string, pattern: RegExp, replacement: string) => {
    const xml = strFromU8(parts[path]);
    if (!pattern.test(xml)) throw new Error(`Unexpected template in ${path}`);
    parts[path] = strToU8(xml.replace(pattern, replacement));
  };
  change('ppt/presentation.xml', /<p:sldSz [^>]+\/>/,
    `<p:sldSz cx="${inch(narrow ? 14 : 24)}" cy="${inch(narrow ? 14 : 9)}"/>`);
  const layout = 'ppt/slideLayouts/slideLayout1.xml';
  change(layout, /<p:sp>.*<\/p:sp>/, '');
  change(layout, /<a:schemeClr val="accent1"\/>/, `<a:srgbClr val="${paper}"/>`);
  for (const [index, background] of [[2, ink], [3, orange]] as const) {
    change(`ppt/slides/slide${index}.xml`, /<p:cSld>/,
      `<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="${background}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`);
  }
  return pack(parts);
}

const root = new URL('../../public/samples/pptx/', import.meta.url).pathname;
const file = poster(false);
await initWasm(installed('pptx', 'dist/generated/pptx_wasm_bg.wasm') as Uint8Array<ArrayBuffer>);
const deck = openPresentation(file, { clientId: 1 });
try {
  const seed = deck.encodeStateAsUpdate();
  const peer = openPresentation(file, { clientId: 2, initialUpdate: seed });
  try {
    if (peer.snapshot().slides.length !== 4 || !Buffer.from(peer.encodeStateVector()).equals(deck.encodeStateVector())) {
      throw new Error('The shared deck did not round-trip.');
    }
    write(root + 'hero.bin', seed);
  } finally {
    peer.dispose();
  }
} finally {
  deck.dispose();
}
write(root + 'hero.pptx', file);
write(root + 'hero-narrow.pptx', poster(true));
