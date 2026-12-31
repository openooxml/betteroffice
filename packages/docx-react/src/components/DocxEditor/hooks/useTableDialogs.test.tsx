import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '@betteroffice/docx/docx';
import { repackDocx } from '@betteroffice/docx/docx/rezip';
import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';
import { unzipContainer } from '@betteroffice/docx/docx/wasm';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import { createYrsSession, yrsToDocument } from '@betteroffice/docx/yrs';
import { useTableDialogs } from './useTableDialogs';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, renderHook } = await import('@testing-library/react');

beforeAll(async () => {
  await preloadEditWasm(
    new Uint8Array(
      readFileSync(
        resolve(import.meta.dir, '../../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm')
      )
    )
  );
}, 30_000);
afterEach(cleanup);
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

/** A 1x2 table whose style draws both diagonals; the first cell also draws one itself. */
function crossedTable(): ArrayBuffer {
  const w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const office = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const line = 'w:val="single" w:sz="8" w:space="0" w:color="FF0000"';
  const cell = (text: string, borders = '') =>
    `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${borders}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  return rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${office}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${office}.styles+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${relationships}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${relationships}/styles" Target="styles.xml"/></Relationships>`)],
    ['word/styles.xml', toBytes(`<w:styles ${w}><w:style w:type="table" w:styleId="Crossed"><w:name w:val="Crossed"/><w:tcPr><w:tcBorders><w:tl2br ${line}/><w:tr2bl ${line}/></w:tcBorders></w:tcPr></w:style></w:styles>`)],
    ['word/document.xml', toBytes(`<w:document ${w}><w:body><w:tbl><w:tblPr><w:tblStyle w:val="Crossed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('First', `<w:tcBorders><w:tl2br ${line}/></w:tcBorders>`)}${cell('Second')}</w:tr></w:tbl><w:p/><w:sectPr/></w:body></w:document>`)],
  ]));
}

test('"No borders" still overrides the diagonals of the table style after a save and reopen', async () => {
  const source = crossedTable();
  const session = await createYrsSession({ clientId: 53001 });
  let saved: ArrayBuffer;
  try {
    session.seedFromDocx(new Uint8Array(source));
    const first = { story: 'body', tableIndex: 0, row: 0, column: 0 };
    const { result } = renderHook(() => useTableDialogs({
      pagedEditorRef: { current: null },
      borderSpecRef: { current: { style: 'single', size: 4, color: { rgb: '000000' } } },
      apply: (command) => {
        if (command.type !== 'tableSetBorders') return false;
        session.setCellBorders({ anchor: first, head: first }, command.borders);
        return true;
      },
      complete: () => {},
    }));
    expect(result.current.handleTableAction('borderNone')).toBe(true);
    saved = await repackDocx(yrsToDocument(session, await parseDocx(source, { preloadFonts: false })));
  } finally {
    session.destroy();
  }

  const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
  const [firstXml, secondXml] = xml.match(/<w:tc>.*?<\/w:tc>/gs)!;
  expect(firstXml).toContain('<w:tl2br w:val="none"/><w:tr2bl w:val="none"/></w:tcBorders>');
  expect(secondXml).not.toMatch(/tl2br|tr2bl/);

  const reopened = await parseDocx(saved, { preloadFonts: false });
  const table = reopened.package.document.content.find((block) => block.type === 'table');
  const borders = table?.type === 'table' ? table.rows[0]!.cells[0]!.formatting?.borders : undefined;
  for (const side of ['top', 'left', 'bottom', 'right', 'tl2br', 'tr2bl'] as const) {
    expect(borders?.[side]).toMatchObject({ style: 'none' });
  }
});
