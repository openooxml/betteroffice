import { beforeAll, expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { initWasm, openWorkbook } from '../wasm/loader';
import { createWorkbookCommandState, projectEditState } from './commandHandlers';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SHEETS = [['Visible', ''], ['Hidden', ' state="hidden"'], ['VeryHidden', ' state="veryHidden"']] as const;

let bytes: Uint8Array;

beforeAll(async () => {
  await initWasm(await readFile(new URL('../wasm/generated/xlsx_wasm_bg.wasm', import.meta.url)));
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${SHEETS.map((_, index) => `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file('xl/workbook.xml', `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets>${SHEETS.map(([name, state], index) =>
    `<sheet name="${name}" sheetId="${index + 1}"${state} r:id="rId${index + 1}"/>`).join('')}</sheets></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="${RELS}">${SHEETS.map((_, index) =>
    `<Relationship Id="rId${index + 1}" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`).join('')}</Relationships>`);
  SHEETS.forEach((_, index) => zip.file(`xl/worksheets/sheet${index + 1}.xml`, `<worksheet xmlns="${MAIN}"><sheetData/></worksheet>`));
  bytes = await zip.generateAsync({ type: 'uint8array' });
});

test('the edit state marks hidden and very hidden sheets', () => {
  const handle = openWorkbook(bytes);
  const { sheetIds } = handle.sheetInfo();
  const state = createWorkbookCommandState({ session: 'book', incarnation: 'worker' },
    { epoch: 1, version: handle.version() }, { sheetId: sheetIds[0]!, range: { kind: 'a1', a1: 'A1' } }, sheetIds);
  expect(projectEditState(handle, state)?.sheets).toEqual([
    { id: sheetIds[0]!, index: 0, name: 'Visible' },
    { id: sheetIds[1]!, index: 1, name: 'Hidden', hidden: true },
    { id: sheetIds[2]!, index: 2, name: 'VeryHidden', hidden: true },
  ]);
});
