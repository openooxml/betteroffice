import { expect } from 'bun:test';
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { inspectPresentation, openPresentation } from '../loader';

const demo = readFileSync(new URL('../../../../../apps/demo/public/betteroffice-demo.pptx', import.meta.url));

/** The demo with a shape inside `depth` groups, each in the one before. */
async function nested(depth: number): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(demo);
  const frame = (child: string) => `<a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/>${child}</a:xfrm>`;
  const group = Array.from({ length: depth }, (_, level) =>
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${9000 + level}" name="Group ${level}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${frame('<a:chOff x="0" y="0"/><a:chExt cx="900000" cy="900000"/>')}</p:grpSpPr>`).join('');
  const shape = `<p:sp><p:nvSpPr><p:cNvPr id="8999" name="Inmost"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${frame('')}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>`;
  const slide = 'ppt/slides/slide1.xml';
  const xml = await zip.file(slide)!.async('string');
  zip.file(slide, xml.replace('</p:spTree>', `${group}${shape}${'</p:grpSp>'.repeat(depth)}</p:spTree>`));
  return zip.generateAsync({ type: 'uint8array' });
}

/** Groups nest as deep as the editor allows, and a deeper deck leaves the engine as it was. */
export async function expectNestedGroups(): Promise<void> {
  const deepest = openPresentation(await nested(127));
  try {
    expect(JSON.stringify(deepest.layoutSlide(0))).toContain('"name":"Inmost"');
  } finally {
    deepest.dispose();
  }

  const deeper = await nested(200);
  expect(JSON.stringify(inspectPresentation(deeper, { includeMedia: false }))).toContain('"name":"Inmost"');
  expect(() => openPresentation(deeper)).toThrow('shape nesting exceeds 128 levels');

  const next = openPresentation(demo);
  try {
    expect(next.snapshot().slides.length).toBeGreaterThan(0);
  } finally {
    next.dispose();
  }
}
