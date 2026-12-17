import { readFile } from 'node:fs/promises';
import { expect, test } from 'playwright/test';
import JSZip from 'jszip';
import type { AppFaceInput, FontLoading } from './pptx-png-export-probe';

async function syntheticDeck(): Promise<Buffer> {
  const zip = new JSZip();
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/slide" Target="slides/slide1.xml"/></Relationships>`);
  zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="8229600" cy="2743200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="7200"><a:latin typeface="Synthetic"/></a:rPr><a:t>AB AB</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

test('PptxEditor exports the same PNG from WOFF2 data and src as from TrueType', async ({ page }) => {
  const fixture = (extension: string) => readFile(new URL(
    `../../../crates/betteroffice-fonts/tests/fixtures/Synthetic-Regular.${extension}`, import.meta.url,
  ));
  const [deck, ttf, woff2] = await Promise.all([syntheticDeck(), fixture('ttf'), fixture('woff2')]);
  const src = '/__pptx_app_face.woff2';
  let fetched = 0;
  await page.route('**/__app_face_deck', (route) => route.fulfill({ body: deck }));
  await page.route(`**${src}`, (route) => {
    fetched++;
    return route.fulfill({ body: woff2, contentType: 'font/woff2' });
  });
  await page.goto('/pptx-png-export.html');
  await page.waitForFunction(() => !!window.pptxPngProbe);
  const png = (face: AppFaceInput, fontLoading: FontLoading) =>
    page.evaluate(({ face, fontLoading }) => window.pptxPngProbe.appFacePng(face, fontLoading), { face, fontLoading });
  const fallback = await png('control', 'on-demand');
  for (const fontLoading of ['on-demand', 'preload'] as const) {
    const reference = await png({ data: [...ttf] }, fontLoading);
    expect(reference !== fallback, `TrueType app face changes the ${fontLoading} PNG`).toBe(true);
    const cases: [string, AppFaceInput][] = [['data', { data: [...woff2] }], ['src', { src }]];
    for (const [label, face] of cases) {
      expect(await png(face, fontLoading) === reference, `WOFF2 ${label} with ${fontLoading} matches TrueType`).toBe(true);
    }
  }
  expect(fetched).toBeGreaterThan(0);
});
