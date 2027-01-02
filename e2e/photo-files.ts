import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import JSZip from 'jszip';

const root = resolve(import.meta.dirname, '..');
const EMU = 9525;
/** How far the middles of the photos in a file are apart. */
export const STEP = 110;
export const LYING = [100, 50] as const;
export const STANDING = [50, 100] as const;

/**
 * A photo's camera tag, its box, the box's rotation, and the quarters seen, row by row, of a photo stored red and green
 * over blue and yellow.
 */
export type Photo = readonly [orientation: number, box: readonly [number, number], rotation: number, quarters: string];

/**
 * Word and Excel never follow the tag; a box that stands where the stored photo lies shows it upright, and its own
 * rotation turns it from there.
 */
export const PHOTOS: readonly Photo[] = [
  [1, LYING, 0, 'RGBY'],
  [6, LYING, 90, 'BRYG'],
  [6, LYING, 0, 'RGBY'],
  [6, STANDING, 0, 'BRYG'],
  [8, STANDING, 0, 'GYRB'],
  [3, LYING, 180, 'YBGR'],
  [6, STANDING, 90, 'YBGR'],
];

const photo = async (orientation: number) => {
  const bytes = await readFile(resolve(root, 'crates/ooxml-raster/tests/fixtures/quarters.jpg'));
  bytes[30] = orientation;
  return bytes;
};

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packaged = 'http://schemas.openxmlformats.org/package/2006';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006';
const relationships = (...entries: [id: string, type: string, target: string][]) =>
  `<Relationships xmlns="${packaged}/relationships">${entries.map(([id, type, target]) =>
    `<Relationship Id="${id}" Type="${office}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
const types = (overrides: Record<string, string>) =>
  `<Types xmlns="${packaged}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/>${Object.entries(overrides).map(([part, type]) =>
    `<Override PartName="${part}" ContentType="application/vnd.openxmlformats-officedocument.${type}+xml"/>`).join('')}</Types>`;

/** A `pic:pic`, or the same element of another format, whose box is centred in its step of the row. */
const picture = (prefix: string, index: number, [, [w, h], rotation]: Photo, y: number, step = STEP) => {
  const x = (index + 0.5) * step + 20 - w / 2;
  return `<${prefix}:pic><${prefix}:nvPicPr><${prefix}:cNvPr id="${index + 10}" name="photo"/><${prefix}:cNvPicPr/>${prefix === 'p' ? '<p:nvPr/>' : ''}</${prefix}:nvPicPr>
  <${prefix}:blipFill><a:blip r:embed="rIdPhoto${index}"/><a:stretch><a:fillRect/></a:stretch></${prefix}:blipFill>
  <${prefix}:spPr><a:xfrm${rotation ? ` rot="${rotation * 60_000}"` : ''}><a:off x="${prefix === 'p' ? x * EMU : 0}" y="${prefix === 'p' ? (y - h / 2) * EMU : 0}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></${prefix}:spPr></${prefix}:pic>`;
};
const photoParts = (photos: readonly Photo[]) => photos.map((_, index) =>
  [`rIdPhoto${index}`, 'image', `../media/photo${index}.jpeg`] as [string, string, string]);

const FILES = {
  async docx(photos: readonly Photo[], step: number) {
    const zip = new JSZip();
    zip.file('[Content_Types].xml', types({ '/word/document.xml': 'wordprocessingml.document.main' }));
    zip.file('_rels/.rels', relationships(['rId1', 'officeDocument', 'word/document.xml']));
    zip.file('word/_rels/document.xml.rels', relationships(...photoParts(photos).map(([id, type, target]) =>
      [id, type, target.slice(3)] as [string, string, string])));
    const anchors = photos.map((entry, index) => {
      const [, [w, h]] = entry;
      return `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${index + 1}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
      <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${((index + 0.5) * step + 20 - w / 2) * EMU}</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="page"><wp:posOffset>${(200 - h / 2) * EMU}</wp:posOffset></wp:positionV><wp:extent cx="${w * EMU}" cy="${h * EMU}"/><wp:wrapNone/>
      <wp:docPr id="${index + 10}" name="photo"/><a:graphic><a:graphicData uri="${drawing}/picture">${picture('pic', index, entry, 0)}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    }).join('');
    zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${office}"
      xmlns:wp="${drawing}/wordprocessingDrawing" xmlns:a="${drawing}/main" xmlns:pic="${drawing}/picture"><w:body><w:p>${anchors}</w:p>
      <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>`);
    return zip;
  },
  async pptx(photos: readonly Photo[], step: number) {
    const zip = await JSZip.loadAsync(await readFile(resolve(root, 'apps/demo/public/betteroffice-demo.pptx')));
    const contentTypes = await zip.file('[Content_Types].xml')!.async('string');
    if (!contentTypes.includes('Extension="jpeg"')) {
      zip.file('[Content_Types].xml', contentTypes.replace('<Default ', '<Default Extension="jpeg" ContentType="image/jpeg"/><Default '));
    }
    const rels = 'ppt/slides/_rels/slide1.xml.rels';
    const layout = /Target="([^"]*slideLayout\d+\.xml)"/.exec(await zip.file(rels)!.async('string'))![1]!;
    zip.file(rels, relationships(['rIdLayout', 'slideLayout', layout], ...photoParts(photos)));
    zip.file('ppt/slides/slide1.xml', `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="${drawing}/main" xmlns:r="${office}">
      <p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
      ${photos.map((entry, index) => picture('p', index, entry, 300, step)).join('')}</p:spTree></p:cSld></p:sld>`);
    return zip;
  },
  async xlsx(photos: readonly Photo[]) {
    const zip = new JSZip();
    const sheets = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    zip.file('[Content_Types].xml', types({ '/xl/workbook.xml': 'spreadsheetml.sheet.main',
      '/xl/worksheets/sheet1.xml': 'spreadsheetml.worksheet', '/xl/drawings/drawing1.xml': 'drawing' }));
    zip.file('_rels/.rels', relationships(['rId1', 'officeDocument', 'xl/workbook.xml']));
    zip.file('xl/_rels/workbook.xml.rels', relationships(['rId1', 'worksheet', 'worksheets/sheet1.xml']));
    zip.file('xl/workbook.xml', `<workbook xmlns="${sheets}" xmlns:r="${office}"><sheets><sheet name="Photos" sheetId="1" r:id="rId1"/></sheets></workbook>`);
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', relationships(['rIdDrawing', 'drawing', '../drawings/drawing1.xml']));
    zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="${sheets}" xmlns:r="${office}"><sheetData/><drawing r:id="rIdDrawing"/></worksheet>`);
    zip.file('xl/drawings/_rels/drawing1.xml.rels', relationships(...photoParts(photos)));
    // An anchor has the sides of the turned picture.
    zip.file('xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="${drawing}/spreadsheetDrawing" xmlns:a="${drawing}/main" xmlns:r="${office}">${photos.map((entry, index) => {
      const [, box, rotation] = entry;
      const [w, h] = rotation % 180 ? [box[1], box[0]] : box;
      return `<xdr:oneCellAnchor><xdr:from><xdr:col>${index * 2 + 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
      <xdr:ext cx="${w * EMU}" cy="${h * EMU}"/>${picture('xdr', index, entry, 0)}<xdr:clientData/></xdr:oneCellAnchor>`;
    }).join('')}</xdr:wsDr>`);
    return zip;
  },
};

/** A file with these photos side by side. */
export async function photoFile(editor: keyof typeof FILES, photos: readonly Photo[], step = STEP): Promise<Buffer> {
  const zip = await FILES[editor](photos, step);
  const media = { docx: 'word/media', pptx: 'ppt/media', xlsx: 'xl/media' }[editor];
  for (const [index, [orientation]] of photos.entries()) zip.file(`${media}/photo${index}.jpeg`, await photo(orientation));
  return zip.generateAsync({ type: 'nodebuffer' });
}
