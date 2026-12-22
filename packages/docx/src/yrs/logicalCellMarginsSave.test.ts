import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument';

const MARGINS =
  '<w:top w:w="80" w:type="dxa"/><w:start w:w="120" w:type="dxa"/>' +
  '<w:bottom w:w="80" w:type="dxa"/><w:end w:w="240" w:type="dxa"/>';

const TABLE_MARGINS = '<w:start w:w="60" w:type="dxa"/><w:end w:w="90" w:type="dxa"/>';

const cell = (text: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/><w:tcMar>${MARGINS}</w:tcMar><w:vAlign w:val="center"/></w:tcPr>` +
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc>`;

const table = (bidi: boolean, label: string) =>
  `<w:tbl><w:tblPr>${bidi ? '<w:bidiVisual/>' : ''}<w:tblW w:w="7200" w:type="dxa"/>` +
  `<w:tblCellMar><w:start w:w="60" w:type="dxa"/><w:end w:w="90" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
  '<w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="3600"/></w:tblGrid>' +
  `<w:tr>${cell(`${label} one`)}${cell(`${label} two`)}</w:tr></w:tbl>`;

const BODY =
  '<w:p><w:r><w:t xml:space="preserve">The annual fee covers support.</w:t></w:r></w:p>' +
  table(false, 'Left to right') +
  '<w:p/>' +
  table(true, 'Right to left') +
  '<w:p><w:r><w:t xml:space="preserve">Closing line.</w:t></w:r></w:p>' +
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>';

function fixture(rewrite = false): Uint8Array {
  const body = rewrite ? BODY.replace('</w:p>', '</w:p><!-- note -->') : BODY;
  const parts: PartsMap = new Map();
  parts.set('[Content_Types].xml', toBytes(
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="/word/document.xml" ContentType="${OFFICE}.wordprocessingml.document.main+xml"/></Types>`
  ));
  parts.set('_rels/.rels', toBytes(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rIdDoc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
  ));
  parts.set('word/document.xml', toBytes(
    `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`
  ));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

const owned: YrsSession[] = [];
afterEach(() => {
  for (const session of owned.splice(0)) session.destroy();
});

beforeAll(async () => {
  await preloadEditWasm(
    new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm')))
  );
  await preloadOpcWasm(
    new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm')))
  );
}, 30_000);

function documentXml(bytes: Uint8Array): string {
  return new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
}

async function saveAfterReplace(bytes: Uint8Array, text: string, replacement: string): Promise<Uint8Array> {
  const session = await createYrsSession();
  owned.push(session);
  session.openDocx(bytes.slice(), true);
  const found = session.listStories().stories
    .map(({ story }) => session.findText({ text, within: { kind: 'story', story }, view: 'accepted' }))
    .find((result) => result.ok && result.matches.length > 0);
  if (!found?.ok) throw new Error(`no match for ${text}`);
  const result = session.applyEdits({
    expectVersion: found.version,
    steps: [{ op: 'replaceText', target: { kind: 'range', ...found.matches[0]!.range }, text: replacement }],
  });
  if (!result.ok) throw new Error(`edit refused: ${JSON.stringify(result)}`);
  return (await saveYrsDocx(session)).bytes;
}

const tables = (xml: string) => xml.match(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/g) ?? [];
const margins = (xml: string, element: string) =>
  [...xml.matchAll(new RegExp(`<w:${element}>([\\s\\S]*?)</w:${element}>`, 'g'))].map((match) => match[1]);

const EDITS = {
  'a body paragraph edit': ['The annual fee covers support.', 'The annual fee covers support and hosting.'],
  'a body paragraph edit that rewrites the body': ['The annual fee covers support.', 'The annual fee covers support and hosting.'],
  'a cell text edit': ['Right to left one', 'Right to left first'],
} as const;

describe('logical cell margins survive a save after an edit', () => {
  describe.each(Object.keys(EDITS) as (keyof typeof EDITS)[])('after %s', (name) => {
    it('keeps w:start and w:end in cell and table margins, unswapped in a right-to-left table', async () => {
      const [text, replacement] = EDITS[name];
      const rewritesBody = name === 'a body paragraph edit that rewrites the body';
      const saved = await saveAfterReplace(fixture(rewritesBody), text, replacement);
      const xml = documentXml(saved);
      expect(xml).toContain(replacement);
      if (rewritesBody) expect(xml).not.toContain('<!-- note -->');
      const written = tables(xml);
      expect(written).toHaveLength(2);
      for (const tbl of written) {
        expect(margins(tbl, 'tcMar')).toEqual([MARGINS, MARGINS]);
        expect(margins(tbl, 'tblCellMar')).toEqual([TABLE_MARGINS]);
      }
      const reopened = documentXml(await saveAfterReplace(saved, replacement, text));
      const reopenedTables = tables(reopened);
      expect(reopenedTables).toHaveLength(2);
      for (const tbl of reopenedTables) {
        expect(margins(tbl, 'tcMar')).toEqual([MARGINS, MARGINS]);
        expect(margins(tbl, 'tblCellMar')).toEqual([TABLE_MARGINS]);
      }
    });
  });
});

const rowCell = (text: string, ownLeft: boolean) =>
  `<w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/>${ownLeft ? '<w:tcMar><w:left w:w="60" w:type="dxa"/></w:tcMar>' : ''}</w:tcPr>` +
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc>`;

const ROW_BODY =
  '<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/>' +
  '<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="50" w:type="dxa"/><w:right w:w="110" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="3600"/></w:tblGrid>' +
  '<w:tr><w:tblPrEx><w:tblCellMar><w:top w:w="200" w:type="dxa"/><w:left w:w="180" w:type="dxa"/></w:tblCellMar></w:tblPrEx>' +
  `${rowCell('First one', true)}${rowCell('First two', false)}</w:tr>` +
  `<w:tr>${rowCell('Second one', false)}${rowCell('Second two', false)}</w:tr></w:tbl><w:sectPr/>`;

function rowMarginFixture(): Uint8Array {
  const parts: PartsMap = new Map();
  parts.set('[Content_Types].xml', toBytes(
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="/word/document.xml" ContentType="${OFFICE}.wordprocessingml.document.main+xml"/></Types>`
  ));
  parts.set('_rels/.rels', toBytes(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rIdDoc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
  ));
  parts.set('word/document.xml', toBytes(
    `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${ROW_BODY}</w:body></w:document>`
  ));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

describe('row cell margin exceptions', () => {
  it('uses a row side where the cell sets none, and sides neither sets stay unset for the table', async () => {
    const session = await createYrsSession();
    owned.push(session);
    session.openDocx(rowMarginFixture().slice(), true);
    const payload = session.tablePayload('body', 0) as {
      rows: Array<{ cells: Array<{ tcPr: { margins?: Record<string, number | null | undefined> } }> }>;
    } | null;
    const sides = payload?.rows.map((row) =>
      row.cells.map((cell) => [
        cell.tcPr.margins?.top ?? null,
        cell.tcPr.margins?.right ?? null,
        cell.tcPr.margins?.bottom ?? null,
        cell.tcPr.margins?.left ?? null,
      ])
    );
    expect(sides).toEqual([
      [
        [200, null, null, 60],
        [200, null, null, 180],
      ],
      [
        [40, 110, 50, 100],
        [40, 110, 50, 100],
      ],
    ]);
  });

  it('returns word/document.xml unchanged on an untouched save', async () => {
    const bytes = rowMarginFixture();
    const session = await createYrsSession();
    owned.push(session);
    session.openDocx(bytes.slice(), true);
    expect(documentXml((await saveYrsDocx(session)).bytes)).toBe(documentXml(bytes));
  });

  it('keeps the row margin exception and adds no cell margins on a save after an edit', async () => {
    const xml = documentXml(await saveAfterReplace(rowMarginFixture(), 'First one', 'First edited'));
    expect(xml).toContain('First edited');
    const rows = xml.match(/<w:tr>[\s\S]*?<\/w:tr>/g) ?? [];
    expect(rows).toHaveLength(2);
    expect(rows[0]).toContain(
      '<w:tblPrEx><w:tblCellMar><w:top w:w="200" w:type="dxa"/><w:left w:w="180" w:type="dxa"/></w:tblCellMar></w:tblPrEx>'
    );
    const firstRowCells = rows[0]!.match(/<w:tc>[\s\S]*?<\/w:tc>/g) ?? [];
    expect(firstRowCells).toHaveLength(2);
    expect(firstRowCells[0]).toContain('<w:tcMar><w:left w:w="60" w:type="dxa"/></w:tcMar>');
    expect(firstRowCells[1]).not.toContain('<w:tcMar');
  });
});
