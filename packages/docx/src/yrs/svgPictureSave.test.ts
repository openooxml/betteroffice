import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import { preloadEditWasm } from '../wasm/edit';
import { createYrsSession, saveYrsDocx } from './index';

const WASM = resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm');
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006';
const PNG = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='),
  (char) => char.charCodeAt(0)
);
const SVG = toBytes(
  '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="8"><rect width="16" height="8" fill="#336699"/></svg>'
);
const EXTENSION =
  '<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">' +
  '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdSvg"/></a:ext></a:extLst>';
const PAIR = `<a:blip r:embed="rIdPng">${EXTENSION}</a:blip>`;
const SVG_ONLY = `<a:blip>${EXTENSION}</a:blip>`;

function pictureDocx(blip: string): Uint8Array<ArrayBuffer> {
  const picture =
    '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/>' +
    `<wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="${DRAWING}/picture">` +
    '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>' +
    `<pic:blipFill>${blip}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';
  const parts = new Map<string, Uint8Array>([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="svg" ContentType="image/svg+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdPng" Type="${OFFICE}/image" Target="media/image1.png"/><Relationship Id="rIdSvg" Type="${OFFICE}/image" Target="media/image2.svg"/></Relationships>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${OFFICE}" xmlns:wp="${DRAWING}/wordprocessingDrawing" xmlns:a="${DRAWING}/main" xmlns:pic="${DRAWING}/picture"><w:body><w:p><w:r>${picture}</w:r></w:p><w:sectPr/></w:body></w:document>`)],
    ['word/media/image1.png', PNG],
    ['word/media/image2.svg', SVG],
  ]);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

describe('pictures stored with an SVG', () => {
  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

  it.each([
    ['beside a PNG copy', PAIR, 'rIdPng'],
    ['without a PNG copy', SVG_ONLY, 'rIdSvg'],
  ])('a resized picture keeps its SVG %s', async (_name, blip, rId) => {
    const session = await createYrsSession({ clientId: 47201 });
    try {
      session.openDocx(pictureDocx(blip), true);
      const [picture] = session
        .storySegments('body')
        .flatMap((segment) => (segment.kind === 'embed' && segment.embedKind === 'image' ? [segment.payload] : []));
      expect(picture).toMatchObject({ rId, src: expect.stringMatching(/^(media:\d+$|data:image\/)/) });
      const paraId = session.paragraphs('body')[0].paraId;
      session.setImageGeometryAt(
        { story: 'body', paraId, offset: 0 },
        { widthEmu: 1828800, heightEmu: 914400, other: { width: 192, height: 96 } }
      );
      const parts = unzipContainer((await saveYrsDocx(session)).bytes);
      const xml = new TextDecoder().decode(parts['word/document.xml']);
      expect(xml).toContain('<wp:extent cx="1828800" cy="914400"/>');
      expect(xml).toContain(blip);
      const relationships = new TextDecoder().decode(parts['word/_rels/document.xml.rels']);
      expect(relationships).toMatch(/Id="rIdPng"[^>]*Target="media\/image1\.png"/);
      expect(relationships).toMatch(/Id="rIdSvg"[^>]*Target="media\/image2\.svg"/);
      expect(parts['word/media/image1.png']).toEqual(PNG);
      expect(parts['word/media/image2.svg']).toEqual(SVG);
    } finally {
      session.destroy();
    }
  });
});
