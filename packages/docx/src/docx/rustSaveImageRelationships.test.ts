import { beforeAll, describe, expect, it } from 'bun:test';
import type { Document } from '../types/document';
import type { Image } from '../types/content/image';
import { rezipPartsToArrayBuffer, toBytes } from './rezip/parts';
import {
  applyRustSaveMutations,
  assignNewImageRelationships,
  savedPictureRelationships,
} from './rustSaveWriter';
import { preloadOpcWasm } from './wasm';

const SVG = 'data:image/svg+xml;base64,PHN2Zy8+';
const PNG = 'data:image/png;base64,AQID';

function modelImage(src: string): Image {
  return { type: 'image', rId: '', src, size: { width: 1, height: 1 }, wrap: { type: 'inline' } };
}

function picture(blip: string, svgBlip?: string): string {
  const extension = svgBlip
    ? `<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="${svgBlip}"/></a:ext></a:extLst>`
    : '';
  return (
    '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture 1"/></pic:nvPicPr>' +
    `<pic:blipFill><a:blip${blip ? ` r:embed="${blip}"` : ''}>${extension}</a:blip></pic:blipFill>` +
    '<pic:spPr/></pic:pic>'
  );
}

describe('savedPictureRelationships', () => {
  it('reads the fallback and svgBlip embeds from each picture instead of rels order', () => {
    const xml = `<w:document><w:body><w:p><w:r><w:drawing>${picture('rId5', 'rId6')}</w:drawing></w:r></w:p><w:p><w:r><w:drawing>${picture('rId7')}</w:drawing></w:r></w:p></w:body></w:document>`;

    expect(savedPictureRelationships(xml)).toEqual([
      { primary: 'rId5', svg: 'rId6' },
      { primary: 'rId7' },
    ]);
  });

  it('takes the svgBlip embed as the primary of an SVG-only picture', () => {
    const xml = `<w:document><w:body>${picture('', 'rId9')}</w:body></w:document>`;

    expect(savedPictureRelationships(xml)).toEqual([{ primary: 'rId9', svg: 'rId9' }]);
  });

  it('treats an empty blip embed as absent and keeps the svgBlip relationship', () => {
    const xml =
      '<w:document><w:body><pic:pic><pic:blipFill>' +
      '<a:blip r:embed=""><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">' +
      '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId4"/>' +
      '</a:ext></a:extLst></a:blip></pic:blipFill></pic:pic></w:body></w:document>';

    expect(savedPictureRelationships(xml)).toEqual([{ primary: 'rId4', svg: 'rId4' }]);
  });

  it('does not match across self-closing pic tags', () => {
    const xml =
      '<w:document><w:body>' +
      '<pic:pic/><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"/>' +
      `${picture('rId5', 'rId6')}` +
      '<pic><blipFill><blip embed="rId7"/></blipFill></pic>' +
      '</w:body></w:document>';

    expect(savedPictureRelationships(xml)).toEqual([
      { primary: 'rId5', svg: 'rId6' },
      { primary: 'rId7' },
    ]);
  });

  it('requires the SVG blip extension URI (case-insensitive) around svgBlip', () => {
    const wrongUri =
      '<pic:pic><pic:blipFill><a:blip r:embed="rId1"><a:extLst>' +
      '<a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}">' +
      '<asvg:svgBlip r:embed="rIdWrong"/></a:ext>' +
      '</a:extLst></a:blip></pic:blipFill></pic:pic>';
    const unwrapped =
      '<pic:pic><pic:blipFill><a:blip r:embed="rId2">' +
      '<asvg:svgBlip r:embed="rIdUnwrapped"/></a:blip></pic:blipFill></pic:pic>';
    const lowercaseUri =
      '<pic:pic><pic:blipFill><a:blip><a:extLst>' +
      '<a:ext uri="{96dac541-7b7a-43d3-8b79-37d633b846f1}">' +
      '<asvg:svgBlip r:embed="rIdLower"/></a:ext>' +
      '</a:extLst></a:blip></pic:blipFill></pic:pic>';

    expect(savedPictureRelationships(`<w:body>${wrongUri}${unwrapped}${lowercaseUri}</w:body>`)).toEqual([
      { primary: 'rId1' },
      { primary: 'rId2' },
      { primary: 'rIdLower', svg: 'rIdLower' },
    ]);
  });

  it('ignores hyphenated attributes like foo-embed', () => {
    const xml =
      '<w:body>' +
      '<pic:pic><pic:blipFill><a:blip foo-embed="rIdFake"/></pic:blipFill></pic:pic>' +
      '<pic:pic><pic:blipFill><a:blip foo-embed="rIdFake" r:embed="rIdReal">' +
      '<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">' +
      '<asvg:svgBlip foo-embed="rIdFakeSvg" r:embed="rIdRealSvg"/>' +
      '</a:ext></a:extLst></a:blip></pic:blipFill></pic:pic>' +
      '</w:body>';

    expect(savedPictureRelationships(xml)).toEqual([{ primary: 'rIdReal', svg: 'rIdRealSvg' }]);
  });
});

describe('assignNewImageRelationships', () => {
  it('maps a raster fallback and its svgBlip extension without shifting a later image', () => {
    const fallback = modelImage(SVG);
    const raster = modelImage(PNG);
    raster.svgRelationshipId = 'rIdStale';

    assignNewImageRelationships(
      [fallback, raster],
      [
        { primary: 'rId5', svg: 'rId6' },
        { primary: 'rId7' },
      ],
      'word/_rels/document.xml.rels'
    );

    expect(fallback.rId).toBe('rId5');
    expect(fallback.svgRelationshipId).toBe('rId6');
    expect(raster.rId).toBe('rId7');
    expect(raster.svgRelationshipId).toBeUndefined();
  });

  it('keeps an SVG-only picture relationship as both its rId and its svgRelationshipId', () => {
    const first = modelImage(SVG);
    const second = modelImage(SVG);

    assignNewImageRelationships(
      [first, second],
      [
        { primary: 'rId2', svg: 'rId2' },
        { primary: 'rId3', svg: 'rId3' },
      ],
      'word/_rels/document.xml.rels'
    );

    expect(first.rId).toBe('rId2');
    expect(first.svgRelationshipId).toBe('rId2');
    expect(second.rId).toBe('rId3');
    expect(second.svgRelationshipId).toBe('rId3');
  });

  it('throws when the save wrote fewer pictures than the model holds', () => {
    expect(() =>
      assignNewImageRelationships([modelImage(PNG)], [], 'word/_rels/document.xml.rels')
    ).toThrow('Rust save image mutation mismatch');
  });
});

describe('applyRustSaveMutations', () => {
  beforeAll(() => preloadOpcWasm());

  it('pairs a raster fallback and svgBlip on the saved document without shifting later images', () => {
    const svgImage = modelImage(SVG);
    const pngImage = modelImage(PNG);
    pngImage.svgRelationshipId = 'rIdStale';
    const doc = {
      package: {
        document: {
          content: [
            {
              type: 'paragraph',
              content: [
                { type: 'run', content: [{ type: 'drawing', image: svgImage }] },
                { type: 'run', content: [{ type: 'drawing', image: pngImage }] },
              ],
            },
          ],
        },
      },
    } as unknown as Document;

    const imageType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
    const originalRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${imageType}" Target="media/image1.png"/>` +
      '</Relationships>';
    const savedRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${imageType}" Target="media/image1.png"/>` +
      `<Relationship Id="rId5" Type="${imageType}" Target="media/image2.png"/>` +
      `<Relationship Id="rId6" Type="${imageType}" Target="media/image2.svg"/>` +
      `<Relationship Id="rId7" Type="${imageType}" Target="media/image3.png"/>` +
      '</Relationships>';
    const savedDocumentXml =
      `<w:document><w:body><w:p><w:r><w:drawing>${picture('rId1')}</w:drawing></w:r>` +
      `<w:r><w:drawing>${picture('rId5', 'rId6')}</w:drawing></w:r>` +
      `<w:r><w:drawing>${picture('rId7')}</w:drawing></w:r></w:p></w:body></w:document>`;

    const originalBuffer = rezipPartsToArrayBuffer(
      new Map([['word/_rels/document.xml.rels', toBytes(originalRels)]])
    );
    const savedBuffer = rezipPartsToArrayBuffer(
      new Map([
        ['word/_rels/document.xml.rels', toBytes(savedRels)],
        ['word/document.xml', toBytes(savedDocumentXml)],
      ])
    );

    applyRustSaveMutations(doc, originalBuffer, savedBuffer);

    expect(svgImage.rId).toBe('rId5');
    expect(svgImage.svgRelationshipId).toBe('rId6');
    expect(pngImage.rId).toBe('rId7');
    expect(pngImage.svgRelationshipId).toBeUndefined();
  });

  it('resolves custom main document paths and skips patched parts and verbatim notes', () => {
    const svgImage = modelImage(SVG);
    const verbatimNoteImage = modelImage(PNG);
    const doc = {
      package: {
        document: {
          content: [
            {
              type: 'paragraph',
              content: [{ type: 'run', content: [{ type: 'drawing', image: svgImage }] }],
            },
          ],
        },
        footnotes: [
          {
            type: 'footnote',
            id: 1,
            noteType: 'normal',
            verbatimXml: '<w:footnote w:id="1"><w:p/></w:footnote>',
            content: [
              {
                type: 'paragraph',
                content: [{ type: 'run', content: [{ type: 'drawing', image: verbatimNoteImage }] }],
              },
            ],
          },
        ],
      },
    } as unknown as Document;

    const officeDocumentType =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
    const imageType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
    const rootRels =
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rIdDoc" Type="${officeDocumentType}" Target="word/document2.xml"/>` +
      '</Relationships>';
    const originalRels =
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>';
    const savedRels =
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId2" Type="${imageType}" Target="media/image1.svg"/>` +
      '</Relationships>';
    const savedDocumentXml = `<w:document><w:body><w:p><w:r><w:drawing>${picture('', 'rId2')}</w:drawing></w:r></w:p></w:body></w:document>`;

    const originalBuffer = rezipPartsToArrayBuffer(
      new Map([
        ['_rels/.rels', toBytes(rootRels)],
        ['word/_rels/document2.xml.rels', toBytes(originalRels)],
      ])
    );
    const savedBuffer = rezipPartsToArrayBuffer(
      new Map([
        ['_rels/.rels', toBytes(rootRels)],
        ['word/_rels/document2.xml.rels', toBytes(savedRels)],
        ['word/document2.xml', toBytes(savedDocumentXml)],
      ])
    );

    applyRustSaveMutations(doc, originalBuffer, savedBuffer);

    expect(svgImage.rId).toBe('rId2');
    expect(svgImage.svgRelationshipId).toBe('rId2');
    expect(verbatimNoteImage.rId).toBe('');

    const patchedImage = modelImage(PNG);
    const patchedDoc = {
      package: {
        document: {
          content: [
            {
              type: 'paragraph',
              content: [{ type: 'run', content: [{ type: 'drawing', image: patchedImage }] }],
            },
          ],
        },
      },
    } as unknown as Document;

    applyRustSaveMutations(patchedDoc, originalBuffer, savedBuffer, {
      assignments: [],
      patchedParts: [{ part: 'word/document.xml', paraIds: [] }],
    });

    expect(patchedImage.rId).toBe('');
  });
});
