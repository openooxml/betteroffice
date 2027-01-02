import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { crc32, deflateSync } from 'node:zlib';
import { expect, test } from 'bun:test';
import JSZip from 'jszip';
import type { SlideDisplayList } from '../../packages/pptx/src/types';
import { expectPngRule, expectPngTracking, pngPixels } from '../raster-pixels';
import { deckSnapshot } from '../engine-parity/pptxDeck';
import { runCommand } from '../engine-parity/pptxEdits';

const raw = require('./index.js') as typeof import('./index.js');
const fixture = readFileSync(new URL('../../apps/demo/public/betteroffice-demo.pptx', import.meta.url));
const bytes = () => new Uint8Array(fixture);

/** Raw `renderPngTarget` with the scale written as-is, so NaN and Infinity reach the binding as bad JSON. */
function slidePng(renderer: { renderPngTarget(document: unknown, target: string, options: string): Uint8Array }, document: unknown, slide: number, scale: number): Uint8Array {
  return renderer.renderPngTarget(document, `{"slide":${slide}}`, `{"scale":${scale}}`);
}

function expectPlainBytes(value: Uint8Array) {
  expect(value).toBeInstanceOf(Uint8Array);
  expect(Buffer.isBuffer(value)).toBe(false);
  expect(Object.getPrototypeOf(value)).toBe(Uint8Array.prototype);
  expect(value.byteOffset).toBe(0);
  expect(value.buffer.byteLength).toBe(value.byteLength);
}

function caughtValue(call: () => unknown): unknown {
  try {
    call();
  } catch (error) {
    return error;
  }
  throw new Error('Expected the engine call to throw');
}

test('native pptx rasterizes a scoped slide at two scales', () => {
  const document = raw.PptxDocument.openCollaborative(bytes(), 401);
  const renderer = new raw.PptxRenderer();
  try {
    const font = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
    renderer.registerFont('Arial', false, false, font);
    const first = slidePng(renderer, document, 0, 1);
    const second = slidePng(renderer, document, 0, 2);
    for (const png of [first, second]) {
      expectPlainBytes(png);
      expect([...png.subarray(0, 8)]).toEqual([137, 80, 78, 71, 13, 10, 26, 10]);
    }
    const one = Buffer.from(first);
    const two = Buffer.from(second);
    expect(two.readUInt32BE(16)).toBe(one.readUInt32BE(16) * 2);
    expect(two.readUInt32BE(20)).toBe(one.readUInt32BE(20) * 2);
    for (const call of [
      () => slidePng(renderer, document, 9999, 1),
      () => slidePng(renderer, document, 0, 0),
      () => slidePng(renderer, document, 0, NaN),
      () => slidePng(renderer, document, 0, -1),
      () => slidePng(renderer, document, 0, Infinity),
    ]) {
      const error = caughtValue(call);
      expect(error).toBeInstanceOf(Error);
      expect((error as Error).message).toStartWith('png-invalid:');
      expect(error).not.toHaveProperty('code');
    }
    for (const scale of [10, 1e9, Number.MAX_VALUE]) {
      expect(() => slidePng(renderer, document, 0, scale)).toThrow('png-too-large:');
    }
    expect(slidePng(renderer, document, 0, 1).length).toBeGreaterThan(8);
  } finally {
    renderer.free();
    document.free();
  }
});

test('native pptx PNG rejects a slide with a picture it cannot draw', async () => {
  const zip = await JSZip.loadAsync(bytes());
  zip.file('ppt/media/betteroffice-mark.png', new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]));
  const document = raw.PptxDocument.openCollaborative(await zip.generateAsync({ type: 'uint8array' }), 411);
  const renderer = new raw.PptxRenderer();
  try {
    const font = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
    renderer.registerFont('Arial', false, false, font);
    expect(() => slidePng(renderer, document, 0, 1)).toThrow('png-picture-unavailable: 1 picture(s) on this slide could not be drawn');
    expect(slidePng(renderer, document, 1, 1).length).toBeGreaterThan(8);
  } finally {
    renderer.free();
    document.free();
  }
});

/** A PNG of one color. */
function solidPng(width: number, height: number, color: number[]): Uint8Array {
  const chunk = (kind: string, data: Uint8Array) => {
    const body = Buffer.concat([Buffer.from(kind), data]);
    const [length, checksum] = [Buffer.alloc(4), Buffer.alloc(4)];
    length.writeUInt32BE(data.length);
    checksum.writeUInt32BE(crc32(body));
    return Buffer.concat([length, body, checksum]);
  };
  const header = Buffer.alloc(13);
  header.writeUInt32BE(width, 0);
  header.writeUInt32BE(height, 4);
  header.set([1, 3], 8);
  return new Uint8Array(Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', header),
    chunk('PLTE', Buffer.from(color)), chunk('IDAT', deflateSync(Buffer.alloc((1 + Math.ceil(width / 8)) * height))), chunk('IEND', Buffer.alloc(0))]));
}

test('native pptx PNG draws every one of eight photos of 12 megapixels', async () => {
  const colors = Array.from({ length: 8 }, (_, index) => [index * 30, 200 - index * 20, 90 + index * 10]);
  const zip = await JSZip.loadAsync(bytes());
  const [path, links] = ['ppt/slides/slide1.xml', 'ppt/slides/_rels/slide1.xml.rels'];
  const slide = await zip.file(path)!.async('string');
  const picture = (index: number) => `<p:pic><p:nvPicPr><p:cNvPr id="${index + 2}" name="Photo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="photo${index}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${index * 952_500}" y="0"/>` +
    '<a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
  zip.file(path, slide.replace(/(<\/p:grpSpPr>)[\s\S]*(<\/p:spTree>)/, `$1${colors.map((_, index) => picture(index)).join('')}$2`));
  const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
  zip.file(links, (await zip.file(links)!.async('string')).replace('</Relationships>',
    `${colors.map((_, index) => `<Relationship Id="photo${index}" Type="${type}" Target="../media/photo${index}.png"/>`).join('')}</Relationships>`));
  for (const [index, color] of colors.entries()) zip.file(`ppt/media/photo${index}.png`, solidPng(4000, 3000, color));
  const document = raw.PptxDocument.openCollaborative(await zip.generateAsync({ type: 'uint8array' }), 413);
  const renderer = new raw.PptxRenderer();
  try {
    const font = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
    renderer.registerFont('Arial', false, false, font);
    const png = slidePng(renderer, document, 0, 1);
    const width = Buffer.from(png).readUInt32BE(16);
    const pixels = pngPixels(png);
    expect(colors.map((_, index) => [...pixels.subarray((50 * width + index * 100 + 50) * 4).subarray(0, 3)])).toEqual(colors);
  } finally {
    renderer.free();
    document.free();
  }
});

test('native pptx PNG draws a slide whose picture has no image to draw', async () => {
  const zip = await JSZip.loadAsync(bytes());
  const slide = await zip.file('ppt/slides/slide1.xml')!.async('string');
  const emptied = slide.replace('<a:blip r:embed="rId2"/>', '<a:blip/>');
  expect(emptied).not.toBe(slide);
  zip.file('ppt/slides/slide1.xml', emptied);
  const document = raw.PptxDocument.openCollaborative(await zip.generateAsync({ type: 'uint8array' }), 412);
  const renderer = new raw.PptxRenderer();
  try {
    const font = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
    renderer.registerFont('Arial', false, false, font);
    expect(slidePng(renderer, document, 0, 1).length).toBeGreaterThan(8);
  } finally {
    renderer.free();
    document.free();
  }
});

test('native pptx PNG requires registered fonts for slide text', () => {
  const document = raw.PptxDocument.openCollaborative(bytes(), 402);
  const renderer = new raw.PptxRenderer();
  try {
    const slideId = (JSON.parse(deckSnapshot(document)) as { slides: { id: string }[] }).slides[0].id;
    runCommand(document, 'addTextBox', { slideId, draft: {
      name: 'PNG text', rect: { x: 100000, y: 100000, width: 3000000, height: 1000000 },
      text: 'Registered face required', style: { fontFamily: 'Arial', fontSizePt: 18, color: '#000000' },
    } });
    const error = caughtValue(() => slidePng(renderer, document, 0, 1));
    expect(error).toBeInstanceOf(Error);
    expect((error as Error).message).toStartWith('png-font-unavailable:');
    expect(error).not.toHaveProperty('code');
  } finally {
    renderer.free();
    document.free();
  }
});

async function pptxTextRaster(family: string, properties = '') {
  const zip = new JSZip();
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="3048000" cy="1524000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/slide" Target="slides/slide1.xml"/></Relationships>`);
  zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Raster text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="190500" y="190500"/><a:ext cx="2667000" cy="1143000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="l" marL="0" indent="0"/><a:r><a:rPr sz="1200" ${properties}><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="${family}"/></a:rPr><a:t>TTTT</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`);
  const document = raw.PptxDocument.openCollaborative(await zip.generateAsync({ type: 'uint8array' }), 410);
  const renderer = new raw.PptxRenderer();
  try {
    const font = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
    const face = renderer.registerFont('Liberation Sans', false, false, font);
    const list = JSON.parse(renderer.layoutSlideJson(document, 0)) as SlideDisplayList;
    const boxes = list.primitives.filter((primitive) => primitive.kind === 'textBox');
    expect(boxes.length).toBe(1);
    const lines = boxes.flatMap((box) => box.kind === 'textBox' ? box.lines : []);
    expect(lines.length).toBe(1);
    expect(lines[0].runs.length).toBe(1);
    const run = lines[0].runs[0];
    expect(run.text).toBe('TTTT');
    expect(run.fontId).toBe(face);
    expect(run.fontSizePx).toBe(16);
    expect(run.glyphs.length).toBe(4);
    return { document, renderer, run, line: lines[0] };
  } catch (error) {
    renderer.free();
    document.free();
    throw error;
  }
}

test.each([1, 2])('native pptx PNG preserves the layout fallback face at scale %s', async (scale) => {
  const fallback = await pptxTextRaster('Unregistered Raster Face');
  const direct = await pptxTextRaster('Liberation Sans');
  try {
    expect(fallback.run.fontId).toBe(direct.run.fontId);
    expect(fallback.run.glyphs).toEqual(direct.run.glyphs);
    expect(fallback.run.fontSizePx).toBe(direct.run.fontSizePx);
    const actual = slidePng(fallback.renderer, fallback.document, 0, scale);
    const expected = slidePng(direct.renderer, direct.document, 0, scale);
    expect(pngPixels(actual)).toEqual(pngPixels(expected));
    expect(pngPixels(actual).some((value, index) => index % 4 < 3 && value < 200)).toBe(true);
  } finally {
    fallback.renderer.free();
    fallback.document.free();
    direct.renderer.free();
    direct.document.free();
  }
});

test.each([1, 2])('native pptx PNG preserves positioned letter spacing at scale %s', async (scale) => {
  const spaced = await pptxTextRaster('Liberation Sans', 'spc="1000"');
  const plain = await pptxTextRaster('Liberation Sans');
  try {
    expect(spaced.run.letterSpacingPx).toBeCloseTo(1000 / 75, 4);
    expectPngTracking(
      slidePng(spaced.renderer, spaced.document, 0, scale),
      slidePng(plain.renderer, plain.document, 0, scale),
      spaced.run.glyphs, plain.run.glyphs, 1000 / 75, scale,
    );
  } finally {
    spaced.renderer.free();
    spaced.document.free();
    plain.renderer.free();
    plain.document.free();
  }
});

for (const [decoration, properties] of [
  ['underline', 'u="sng"'],
  ['strike', 'strike="sngStrike"'],
] as const) {
  test.each([1, 2])(`native pptx PNG paints display list ${decoration} at scale %s`, async (scale) => {
    const decorated = await pptxTextRaster('Liberation Sans', properties);
    const plain = await pptxTextRaster('Liberation Sans');
    try {
      const { run, line } = decorated;
      expect(run.glyphs).toEqual(plain.run.glyphs);
      expect(plain.run.underline).toBe(false);
      expect(plain.run.strike ?? 'noStrike').toBe('noStrike');
      if (decoration === 'underline') expect(run.underline).toBe(true);
      else expect(run.strike).toBe('sngStrike');
      const first = run.glyphs[0];
      const last = run.glyphs[run.glyphs.length - 1];
      expect(Math.abs(run.x - first.x)).toBeLessThan(0.02);
      expect(Math.abs(run.width - (last.x + last.advance - first.x))).toBeLessThan(0.02);
      const baseline = line.baseline - (run.baselineOffsetPx ?? 0);
      const rule = {
        x: run.x,
        y: baseline + run.fontSizePx * (decoration === 'underline' ? 0.08 : -0.3),
        w: run.width,
        h: Math.max(1, run.fontSizePx * 0.05),
      };
      expectPngRule(
        slidePng(decorated.renderer, decorated.document, 0, scale),
        slidePng(plain.renderer, plain.document, 0, scale),
        rule, scale,
      );
    } finally {
      decorated.renderer.free();
      decorated.document.free();
      plain.renderer.free();
      plain.document.free();
    }
  });
}

test('default fonts leave the other styles of a registered family to that family', async () => {
  const assets = fileURLToPath(new URL('../../packages/fonts-latin/assets', import.meta.url));
  raw.configureFontPacks(assets, undefined, undefined);
  const { document, renderer } = await pptxTextRaster('Liberation Sans', 'b="1"');
  try {
    const before = slidePng(renderer, document, 0, 1);
    renderer.registerDefaultFonts(document, 0);
    expect(slidePng(renderer, document, 0, 1)).toEqual(before);
  } finally {
    renderer.free();
    document.free();
  }
});

test('native export rejects with font-unavailable naming a pack face that cannot load', () => {
  const fs = require('node:fs') as typeof import('node:fs');
  const path = require('node:path') as typeof import('node:path');
  const assets = fileURLToPath(new URL('../../packages/fonts-latin/assets', import.meta.url));
  const broken = fs.mkdtempSync(path.join(require('node:os').tmpdir(), 'pptx-broken-pack-'));
  for (const name of fs.readdirSync(assets)) {
    if (name === 'manifest.json') fs.copyFileSync(path.join(assets, name), path.join(broken, name));
    else if (fs.statSync(path.join(assets, name)).isFile()) fs.writeFileSync(path.join(broken, name), 'not a font');
  }
  const script = `
    const raw = require('./index.js');
    raw.configureFontPacks(${JSON.stringify(broken)}, undefined, undefined);
    const { renderPng } = await import('./js/enginePng.ts');
    const bytes = new Uint8Array(require('node:fs').readFileSync('../../apps/demo/public/betteroffice-demo.pptx'));
    const doc = raw.PptxDocument.openCollaborative(bytes, 1);
    const shown = new raw.PptxRenderer();
    const engine = { doc, renderer: shown, displayList: (index) => JSON.parse(shown.exportSlideJson(doc, index)), media: () => undefined, fonts: () => [] };
    try { await renderPng(engine, { slide: 0 }, {}); console.log('RESULT ' + JSON.stringify({ ok: true })); }
    catch (error) { console.log('RESULT ' + JSON.stringify({ name: error?.name, code: error?.code, message: String(error?.message ?? error) })); }
  `;
  const child = Bun.spawnSync([process.execPath, '-e', script], { cwd: fileURLToPath(new URL('.', import.meta.url)) });
  fs.rmSync(broken, { recursive: true, force: true });
  const line = child.stdout.toString().split('\n').find((text) => text.startsWith('RESULT '));
  expect(line, child.stderr.toString()).toBeDefined();
  const result = JSON.parse(line!.slice(7));
  expect(result).toMatchObject({ name: 'PngExportError', code: 'font-unavailable' });
  expect(result.message).toContain(' could not load: ');
});
