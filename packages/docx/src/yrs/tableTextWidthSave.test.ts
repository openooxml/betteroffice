import { describe, expect, it } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { SAVE_PATHS, W, W14, setupStructuralSaves } from './structuralSaveTestSupport';

const save = setupStructuralSaves();
/** Letter with 1.25" side margins: 8640 twips of text. */
const TEXT_WIDTH = 8640;
const SECTION = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const CELL = '<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc>';
const WIDE_TABLE = '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr>' +
  `<w:tblGrid>${'<w:gridCol w:w="3120"/>'.repeat(3)}</w:tblGrid><w:tr>${CELL.repeat(3)}</w:tr></w:tbl>`;

function fixture(body: string): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>${body}${SECTION}</w:body></w:document>`)],
  ])));
}

function widths(xml: string, element: string): number[] {
  return [...xml.matchAll(new RegExp(`<w:${element}\\b[^>]*\\bw:w="(\\d+)"`, 'g'))].map(match => Number(match[1]));
}

function expectWithinText(xml: string, columns: number): void {
  const grid = widths(xml, 'gridCol');
  const [table] = widths(xml, 'tblW');
  expect(grid).toHaveLength(columns);
  expect(grid.reduce((sum, width) => sum + width, 0)).toBe(table!);
  expect(table!).toBeLessThanOrEqual(TEXT_WIDTH);
  for (const cell of widths(xml, 'tcW')) expect(cell).toBeLessThanOrEqual(Math.ceil(TEXT_WIDTH / columns));
}

describe.each([...SAVE_PATHS])('%s saves tables within the text width', (path) => {
  it('saves a new table at the text width of its section', async () => {
    const xml = await save(path, fixture('<w:p><w:r><w:t>before</w:t></w:r></w:p>'), (engine) => {
      engine.insertTable({ story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 }, 2, 3);
    });
    expectWithinText(xml, 3);
    expect(widths(xml, 'tblW')).toEqual([TEXT_WIDTH]);
  });

  it('saves an inserted column with the grid summing to a table within the text', async () => {
    const xml = await save(path, fixture(`${WIDE_TABLE}<w:p><w:r><w:t>after</w:t></w:r></w:p>`), (engine) => {
      engine.insertColumn({ story: 'body', tableIndex: 0, row: 0, column: 2 }, 'right');
    });
    expectWithinText(xml, 4);
  });
});
