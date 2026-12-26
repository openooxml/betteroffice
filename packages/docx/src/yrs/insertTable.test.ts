import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { parseDocx } from '../docx';
import { createEmptyDocx, repackDocx } from '../docx/rezip';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import type { Document, Table } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { readTableFragment } from './clipboardFragment';
import { createYrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

const WASM = resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm');

const OFFICE_DOC = 'application/vnd.openxmlformats-officedocument';

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="${OFFICE_DOC}.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="${OFFICE_DOC}.wordprocessingml.styles+xml"/>
</Types>`;

const PACKAGE_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdPkg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

const DOCUMENT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Anchor</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>`;

/** No table style at all — the blank document the bug report starts from. */
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
</w:styles>`;

function blankDocx(styles = STYLES): Uint8Array {
  const parts: PartsMap = new Map();
  parts.set('[Content_Types].xml', toBytes(CONTENT_TYPES));
  parts.set('_rels/.rels', toBytes(PACKAGE_RELS));
  parts.set('word/document.xml', toBytes(DOCUMENT));
  parts.set('word/styles.xml', toBytes(styles));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

function onlyTable(document: Document): Table {
  const table = document.package.document.content.find((block) => block.type === 'table');
  if (!table) throw new Error('no table in document body');
  return table as Table;
}

const GRID_EDGE = { style: 'single', size: 4, color: { rgb: '000000' } };

describe('a table inserted into a document without a bordered table style', () => {
  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

  it('saves and reopens with Word default grid borders', async () => {
    const bytes = blankDocx();
    const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
    const session = await createYrsSession({ clientId: 51001 });

    let saved: Document;
    try {
      session.seedFromDocx(bytes);
      const anchor = session.paragraphs('body')[0];
      session.insertTable({ story: 'body', paraId: anchor.paraId, offset: 0 }, 2, 2);
      saved = yrsToDocument(session, parsed);
    } finally {
      session.destroy();
    }

    const table = onlyTable(saved);
    for (const side of ['top', 'bottom', 'left', 'right', 'insideH', 'insideV'] as const) {
      expect(table.formatting?.borders?.[side], `tblBorders.${side}`).toMatchObject(GRID_EDGE);
    }

    const reopenedBytes = await repackDocx(saved);
    const reopened = await parseDocx(reopenedBytes, { preloadFonts: false });
    const reopenedTable = onlyTable(reopened);
    for (const side of ['top', 'bottom', 'left', 'right', 'insideH', 'insideV'] as const) {
      expect(reopenedTable.formatting?.borders?.[side], `reopened tblBorders.${side}`).toMatchObject(
        GRID_EDGE
      );
    }

    const reseeded = await createYrsSession({ clientId: 51002 });
    try {
      reseeded.seedFromDocx(new Uint8Array(reopenedBytes));
      const blocks = reseeded.yrsBlocksForStory('body') as Array<{ kind: string }>;
      const block = blocks.find((entry) => entry.kind === 'table');
      expect(block, 'reseeded body still carries a table').toBeDefined();
      const { rows } = block as unknown as {
        rows: Array<{ cells: Array<{ borders?: Record<string, unknown> }> }>;
      };
      expect(rows).toHaveLength(2);
      for (const row of rows) {
        for (const cell of row.cells) {
          for (const side of ['top', 'bottom', 'left', 'right'] as const) {
            expect(cell.borders?.[side], `reseeded rendered ${side} rule`).toEqual({
              width: 2 / 3,
              color: '#000000',
              style: 'solid',
              ooxmlStyle: 'single',
            });
          }
        }
      }
    } finally {
      reseeded.destroy();
    }
  });

  it('saves with the Table Grid style of the document, looks the same once reopened and undoes at once', async () => {
    const styles = STYLES.replace('</w:styles>', `
  <w:style w:type="table" w:default="1" w:styleId="Standardowy"><w:name w:val="Normal Table"/><w:tblPr><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
  <w:style w:type="table" w:styleId="Tabela-Siatka"><w:name w:val="Table Grid"/><w:basedOn w:val="Standardowy"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
    <w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/></w:tblBorders></w:tblPr></w:style>
</w:styles>`).replace('</w:docDefaults>', '<w:pPrDefault><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>');
    const bytes = blankDocx(styles);
    type Cell = { padding: { left: number }; borders?: unknown; blocks: { attrs: { spacing?: unknown } }[] };
    const cells = (session: Awaited<ReturnType<typeof createYrsSession>>) =>
      (session.yrsBlocksForStory('body') as { kind: string; rows: { cells: Cell[] }[] }[])
        .filter(({ kind }) => kind === 'table')
        .flatMap(({ rows }) => rows.flatMap((row) => row.cells))
        .map(({ padding, borders, blocks }) => ({ padding, borders, spacing: blocks.map(({ attrs }) => attrs.spacing) }));
    const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
    const session = await createYrsSession({ clientId: 51003 });
    const reopened = await createYrsSession({ clientId: 51004 });
    try {
      session.seedFromDocx(bytes);
      session.beginUndoCapture();
      session.insertTable({ story: 'body', paraId: session.paragraphs('body')[0].paraId, offset: 0 }, 2, 2);
      const shown = cells(session);
      expect(shown).toHaveLength(4);
      for (const cell of shown) {
        expect(cell.padding.left).toBeCloseTo(7.2);
        expect(cell.spacing).toEqual([expect.objectContaining({ after: 0, line: 1 })]);
      }
      const saved = yrsToDocument(session, parsed);
      expect(onlyTable(saved).formatting).toMatchObject({ styleId: 'Tabela-Siatka' });
      expect(onlyTable(saved).formatting?.borders).toBeUndefined();
      reopened.seedFromDocx(new Uint8Array(await repackDocx(saved)));
      expect(cells(reopened)).toEqual(shown);
      session.undo();
      expect(cells(session)).toEqual([]);
    } finally {
      session.destroy();
      reopened.destroy();
    }
  });

  it('draws a Table Grid with other outer than inner borders right after edits at its edges, on screen and saved', async () => {
    const line = (side: string, color: string) => `<w:${side} w:val="single" w:sz="4" w:color="${color}"/>`;
    const styles = STYLES.replace('</w:styles>', `<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>${
      ['top', 'left', 'bottom', 'right'].map((side) => line(side, 'C00000')).join('')
    }${line('insideH', '0000C0')}${line('insideV', '0000C0')}</w:tblBorders></w:tblPr></w:style></w:styles>`);
    const bytes = blankDocx(styles);
    const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
    const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
    type Edges = Record<'top' | 'right' | 'bottom' | 'left', { color: string }>;
    for (const edit of ['deleteRow', 'insertRow', 'insertColumn'] as const) {
      const session = await createYrsSession({ clientId: 51008 });
      const reopened = await createYrsSession({ clientId: 51009 });
      try {
        session.seedFromDocx(bytes);
        session.insertTable({ story: 'body', paraId: session.paragraphs('body')[0].paraId, offset: 0 }, 3, 3);
        if (edit === 'deleteRow') session.deleteRow({ anchor: at, head: at });
        else if (edit === 'insertRow') session.insertRow(at, 'above');
        else session.insertColumn(at, 'left');
        reopened.seedFromDocx(new Uint8Array(await repackDocx(yrsToDocument(session, parsed))));
        for (const [where, shown] of [['on screen', session], ['saved', reopened]] as const) {
          const blocks = shown.yrsBlocksForStory('body') as { kind: string; rows: { cells: { borders: Edges }[] }[] }[];
          const { rows } = blocks.find(({ kind }) => kind === 'table')!;
          const colors = rows.map(({ cells }) => cells.map(({ borders: { top, right, bottom, left } }) =>
            [top, right, bottom, left].map(({ color }) => color)));
          const edge = (outer: boolean) => (outer ? '#C00000' : '#0000C0');
          expect(colors, `${edit} ${where}`).toEqual(rows.map(({ cells }, row) => cells.map((_, column) =>
            [row === 0, column === cells.length - 1, row === rows.length - 1, column === 0].map(edge))));
        }
      } finally {
        session.destroy();
        reopened.destroy();
      }
    }
  });

  it('keeps its borders in a copy, on screen and saved, where the document has no Table Grid', async () => {
    const source = await createYrsSession({ clientId: 51005 });
    const target = await createYrsSession({ clientId: 51006 });
    const reopened = await createYrsSession({ clientId: 51007 });
    try {
      source.seedFromDocx(new Uint8Array(await createEmptyDocx()));
      source.insertTable({ story: 'body', paraId: source.paragraphs('body')[0].paraId, offset: 0 }, 2, 2);
      const fragment = readTableFragment(source, { story: 'body', tableIndex: 0 });
      const bytes = blankDocx();
      const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
      target.seedFromDocx(bytes);
      target.insertTableFragment({ story: 'body', paraId: target.paragraphs('body')[0].paraId, offset: 0 }, fragment);
      reopened.seedFromDocx(new Uint8Array(await repackDocx(yrsToDocument(target, parsed))));
      const line = expect.objectContaining({ width: 2 / 3, style: 'solid' });
      for (const session of [target, reopened]) {
        const blocks = session.yrsBlocksForStory('body') as { kind: string; rows: { cells: { borders?: unknown }[] }[] }[];
        const cells = blocks.find(({ kind }) => kind === 'table')!.rows.flatMap((row) => row.cells);
        expect(cells.map(({ borders }) => borders)).toEqual(
          Array(4).fill(expect.objectContaining({ top: line, right: line, bottom: line, left: line }))
        );
      }
    } finally {
      source.destroy();
      target.destroy();
      reopened.destroy();
    }
  });
});
