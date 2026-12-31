import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { beforeAll, expect, test } from 'bun:test';
import JSZip from 'jszip';
import { initWasm, openPresentation } from '@betteroffice/pptx-native';
import type { PptxPdfOptions } from '../native-extras-types';

const raw = require('./index.js') as typeof import('./index.js');
const font = readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
let bytes: Uint8Array;

beforeAll(async () => {
  await initWasm();
  const zip = await JSZip.loadAsync(readFileSync(new URL('../../apps/demo/public/betteroffice-demo.pptx', import.meta.url)));
  zip.file('ppt/slides/slide2.xml', readFileSync(new URL('../pptx-pdf-slide.xml', import.meta.url)));
  bytes = await zip.generateAsync({ type: 'uint8array' });
});

function pages(bytes: Uint8Array): number {
  const pdf = Buffer.from(bytes).toString('latin1');
  expect(pdf.startsWith('%PDF-')).toBe(true);
  expect(pdf.trimEnd().endsWith('%%EOF')).toBe(true);
  return (pdf.match(/\/Type \/Page(?!s)/g) ?? []).length;
}

function singleFontText(pdf: string): string {
  const codes = new Map<string, string>();
  for (const [, code, unicode] of pdf.matchAll(/<([0-9a-f]{4})>\s*<([0-9a-f]{4})>/gi)) {
    codes.set(code.toUpperCase(), String.fromCharCode(parseInt(unicode, 16)));
  }
  const id = /\/Contents (\d+) 0 R/.exec(pdf)![1];
  const stream = pdf.split('\n' + id + ' 0 obj\n')[1].split('\nstream\n')[1].split('\nendstream')[0];
  const operators = inflateSync(Buffer.from(stream, 'latin1')).toString('ascii');
  return [...operators.matchAll(/<([0-9A-F]{4})>/g)].map(([, code]) => codes.get(code)).join('');
}

test('native PPTX exports registered text, metadata and the missing jump on slide 1', async () => {
  const deck = openPresentation(bytes);
  try {
    deck.registerFont({ family: 'PDF Test', bytes: font });
    const options: PptxPdfOptions = { slides: [1], includeHidden: true, title: 'Review', author: 'Ada' };
    const result = await deck.exportPdf!(JSON.stringify(options));
    expect(Buffer.isBuffer(result.bytes)).toBe(true);
    expect(pages(result.bytes)).toBe(1);
    const pdf = Buffer.from(result.bytes).toString('latin1');
    expect(pdf).toContain('Review');
    expect(pdf).toContain('Ada');
    expect(pdf).toContain('/FontFile');
    expect(pdf).toContain('LiberationSans');
    expect(singleFontText(pdf)).toContain('Zebraquill');
    expect(result.warnings).toContainEqual({ page: 1, kind: 'destination_missing', name: 'next' });
  } finally {
    deck.dispose();
  }
});

test('native PPTX follows hidden slides after a move and keeps the packaged picture', async () => {
  const deck = openPresentation(bytes);
  try {
    deck.moveSlide(deck.snapshot().slides[1].id, 0);
    const pdf = (options: PptxPdfOptions) => deck.exportPdf!(JSON.stringify(options));
    expect(pages((await pdf({})).bytes)).toBe(2);
    await expect(pdf({ slides: [0] })).rejects.toThrow('pdf-invalid:');
    const visible = await pdf({ slides: [1, 0, 1] });
    expect(pages(visible.bytes)).toBe(1);
    const page = Buffer.from(visible.bytes).toString('latin1');
    expect(page).toContain('/Subtype /Image');
    expect(page).toContain('/FontFile');
    expect(page).toContain('(slide-1)');
    const both = await pdf({ slides: [1, 0, 1], includeHidden: true });
    expect(pages(both.bytes)).toBe(2);
    expect(Buffer.from(both.bytes).toString('latin1')).toContain('/D (slide-1)');
    expect(both.warnings.some(w => w.kind === 'destination_missing')).toBe(false);
  } finally {
    deck.dispose();
  }
  await expect(deck.exportPdf!('{}')).rejects.toThrow('disposed');
});

test('native PPTX embeds a picture before the deck is saved', async () => {
  const deck = openPresentation(bytes);
  try {
    deck.addPicture(deck.snapshot().slides[1].id, {
      name: 'Pending', rect: { x: 100000, y: 100000, width: 400000, height: 400000 },
      contentType: 'image/png', mediaBase64: Buffer.from(deck.mediaBytes('ppt/media/betteroffice-mark.png')).toString('base64'),
    });
    const result = await deck.exportPdf!('{"slides":[1],"includeHidden":true}');
    expect(Buffer.from(result.bytes).toString('latin1')).toContain('/Subtype /Image');
    expect(result.warnings.some(w => w.kind === 'image_undecodable')).toBe(false);
  } finally {
    deck.dispose();
  }
});

test('PPTX PDF warning kinds match the Python stub', () => {
  const stub = readFileSync(new URL('../python-pptx/python/betteroffice_pptx/_betteroffice_pptx.pyi', import.meta.url), 'utf8');
  const warning = stub.split('class PdfWarning:')[1].split('@final')[0];
  const names = [...warning.matchAll(/"([^"]+)"/g)].map(([, name]) => name);
  for (const [file, marker] of [
    ['../native-extras-types.ts', 'interface PptxPdfWarning'],
    ['../../packages/pptx/src/wasm/loader.ts', 'exportPdf?('],
  ]) {
    const source = readFileSync(new URL(file, import.meta.url), 'utf8');
    const kind = source.split(marker)[1].split('kind:')[1].split(';')[0];
    expect([...kind.matchAll(/'([^']+)'/g)].map(([, name]) => name)).toEqual(names);
  }
});

test('native PPTX rejects invalid PDF options and excessive output without losing the session', () => {
  const document = raw.PptxDocument.openCollaborative(bytes, 701);
  const renderer = new raw.PptxRenderer();
  try {
    const pdf = (json: string) => renderer.exportPdf(document, json);
    for (const json of ['{', 'null', '[]', '{"slides":null}', '{"includeHidden":1}', '{"title":false}',
      '{"author":null}', '{"maxBytes":-1}', '{"maxBytes":null}', '{"extra":true}']) {
      expect(() => pdf(json)).toThrow('pdf-invalid:');
    }
    for (const slides of [[], [1], [3], [-1], [true], ['0'], [0.5], [2 ** 32]]) {
      expect(() => pdf(JSON.stringify({ slides }))).toThrow('pdf-invalid:');
    }
    expect(() => pdf('{"slides":[0],"maxBytes":64}')).toThrow('pdf-resource-limit:');
    expect(pages(pdf('{"slides":[0],"maxBytes":10000000}').bytes)).toBe(1);
  } finally {
    renderer.free();
    document.free();
  }
});

test('native PPTX checks document lifetime before PDF options', () => {
  const document = raw.PptxDocument.openCollaborative(bytes, 703);
  const renderer = new raw.PptxRenderer();
  document.free();
  try {
    expect(() => renderer.exportPdf(document, '{')).toThrow('PptxDocument was freed');
  } finally {
    renderer.free();
  }
});

test('native PPTX preserves resource limits during PDF font selection', async () => {
  const zip = await JSZip.loadAsync(bytes);
  const path = 'ppt/slides/slide2.xml';
  const slide = await zip.file(path)!.async('string');
  zip.file(path, slide.replace('</p:txBody>', '<a:p/>'.repeat(20_001) + '</p:txBody>'));
  const document = raw.PptxDocument.openCollaborative(await zip.generateAsync({ type: 'uint8array' }), 704);
  const renderer = new raw.PptxRenderer();
  try {
    expect(() => renderer.exportPdf(document, '{"slides":[1],"includeHidden":true}'))
      .toThrow(/pdf-resource-limit:.*text paragraphs/);
  } finally {
    renderer.free();
    document.free();
  }
});

test('native PPTX reports unknown visibility with a null warning name', () => {
  const update = readFileSync(new URL('../../crates/pptx-edit/tests/fixtures/deck-schema-v2-connectors.update.bin', import.meta.url));
  const document = raw.PptxDocument.openCollaborativeFromUpdate(update, 702);
  const renderer = new raw.PptxRenderer();
  try {
    renderer.registerFont('Arial', false, false, font);
    const result = renderer.exportPdf(document, '{"slides":[0]}');
    expect(result.warnings).toContainEqual({ page: 0, kind: 'visibility_unknown', name: null });
  } finally {
    renderer.free();
    document.free();
  }
});
