import { beforeAll, expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import * as wasm from '../wasm/loader';
import { createTestWorkbookSession } from './testHelpers';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MEDIA = 'xl/media/image1.png';
const PNG = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='),
  (char) => char.charCodeAt(0),
);

const relationships = (entries: [id: string, kind: string, target: string][]) =>
  `<Relationships xmlns="${RELS}">${entries.map(([id, kind, target]) =>
    `<Relationship Id="${id}" Type="${DOC_RELS}/${kind}" Target="${target}"/>`).join('')}</Relationships>`;

let bytes: Uint8Array;

beforeAll(async () => {
  await wasm.initWasm(await readFile(new URL('../wasm/generated/xlsx_wasm_bg.wasm', import.meta.url)));
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>');
  zip.file('_rels/.rels', relationships([['rId1', 'officeDocument', 'xl/workbook.xml']]));
  zip.file('xl/workbook.xml', `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', relationships([['rId1', 'worksheet', 'worksheets/sheet1.xml']]));
  zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rIdDrawing"/></worksheet>`);
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', relationships([['rIdDrawing', 'drawing', '../drawings/drawing1.xml']]));
  zip.file('xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${DOC_RELS}"><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdImage"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`);
  zip.file('xl/drawings/_rels/drawing1.xml.rels', relationships([['rIdImage', 'image', '../media/image1.png']]));
  zip.file(MEDIA, PNG);
  bytes = await zip.generateAsync({ type: 'uint8array' });
});

for (const kind of ['movePicture', 'resizePicture'] as const) {
  test(`${kind} refuses a ${kind === 'movePicture' ? 'pinned' : 'rotated'} picture without ending the session`, async () => {
    const zip = await JSZip.loadAsync(bytes);
    const path = 'xl/drawings/drawing1.xml';
    const drawing = await zip.file(path)!.async('string');
    zip.file(path, kind === 'movePicture'
      ? drawing.replace(/<xdr:twoCellAnchor>[\s\S]*?<\/xdr:to>/,
        '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="914400" cy="457200"/>')
        .replace('</xdr:twoCellAnchor>', '</xdr:absoluteAnchor>')
      : drawing.replace('<xdr:spPr/>', '<xdr:spPr><a:xfrm rot="5400000"/></xdr:spPr>'));
    const session = await createTestWorkbookSession(await zip.generateAsync({ type: 'uint8array' }));
    try {
      const saved = await session.save();
      const id = `${path}#0`;
      const envelope = { ...session.commandIdentity, seq: 1, basis: session.confirmedBasis };
      const status = await session.submit(kind === 'movePicture'
        ? { ...envelope, kind, payload: { args: [0, id, 10, 10] } }
        : { ...envelope, kind, payload: { args: [0, id, { left: 0, top: 0, right: 20, bottom: 10 }] } });
      expect(status).toMatchObject({ status: 'refused', reason: 'invalid-step', committed: false });
      expect(await session.save()).toEqual(saved);
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });
}

test('a picture edit following a row shift in one raw batch refuses the whole batch', async () => {
  const session = await createTestWorkbookSession(bytes);
  try {
    const saved = await session.save();
    const from = { kind: 'twoCell', edit_as: 'twoCell', from: { col: 1, colOff: 0, row: 2, rowOff: 0 },
      to: { col: 3, colOff: 0, row: 5, rowOff: 0 } };
    const ops = [{ type: 'insertRows', sheet: 0, at: 0, count: 1 },
      { type: 'removePicture', sheet: 0, picture: 'xl/drawings/drawing1.xml#0', part: MEDIA, from }];
    expect(await session.submit({ ...session.commandIdentity, seq: 1, basis: session.confirmedBasis,
      kind: 'applyOps', payload: { args: [ops] } })).toMatchObject({ status: 'refused', reason: 'invalid-step', committed: false });
    expect(await session.save()).toEqual(saved);
    expect(session.failure).toBeUndefined();
  } finally { await session.dispose(); }
});

test('a session serves the image part a picture on the frame names', async () => {
  const session = await createTestWorkbookSession(bytes);
  try {
    const frame = await session.call.frame({ x: 0, y: 0, width: 640, height: 400 });
    expect(frame.displayList.commands.flatMap((command) => command.op === 'image' ? [command.assetId] : []))
      .toEqual([MEDIA]);
    expect(new Uint8Array(await session.call.mediaBytes(MEDIA))).toEqual(PNG);
    await expect(session.call.mediaBytes('xl/workbook.xml')).rejects.toThrow();
  } finally {
    await session.dispose();
  }
});
