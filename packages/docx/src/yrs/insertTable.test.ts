import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { parseDocx } from '../docx';
import { createEmptyDocx, repackDocx } from '../docx/rezip';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import type { Document, Table } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { applyClipboardFragment, readClipboardSlice, readTableFragment } from './clipboardFragment';
import { createYrsSession, type YrsSession } from './index';
import { closeCommandEngines, openCommandEngine } from './residentCommandTestSupport';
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

function blankDocx(styles = STYLES, document = DOCUMENT): Uint8Array {
  const parts: PartsMap = new Map();
  parts.set('[Content_Types].xml', toBytes(CONTENT_TYPES));
  parts.set('_rels/.rels', toBytes(PACKAGE_RELS));
  parts.set('word/document.xml', toBytes(document));
  parts.set('word/styles.xml', toBytes(styles));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

function onlyTable(document: Document): Table {
  const table = document.package.document.content.find((block) => block.type === 'table');
  if (!table) throw new Error('no table in document body');
  return table as Table;
}

const GRID_EDGE = { style: 'single', size: 4, color: { rgb: '000000' } } as const;

const GRID_STYLES = STYLES.replace('</w:styles>', `
  <w:style w:type="table" w:default="1" w:styleId="Standardowy"><w:name w:val="Normal Table"/><w:tblPr><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
  <w:style w:type="table" w:styleId="Tabela-Siatka"><w:name w:val="Table Grid"/><w:basedOn w:val="Standardowy"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
    <w:tblPr><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="4"/>`).join('')}</w:tblBorders></w:tblPr></w:style>
</w:styles>`).replace('</w:docDefaults>', '<w:pPrDefault><w:pPr><w:spacing w:after="140" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>');

/** The colors of the lines each cell of the first table shows: top, bottom, left, right. */
function lineColors(session: YrsSession): (string | undefined)[][] {
  const blocks = session.yrsBlocksForStory('body') as {
    kind: string;
    rows: { cells: { borders?: Record<string, { color?: string; style?: string }> }[] }[];
  }[];
  return blocks.find(({ kind }) => kind === 'table')!.rows.flatMap(({ cells }) => cells.map(({ borders }) =>
    ['top', 'bottom', 'left', 'right'].map((side) => borders?.[side]?.style === 'solid' ? borders[side].color : undefined)));
}

const BLACK_LINES = ['#000000', '#000000', '#000000', '#000000'];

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

  it('drops a selection of its cells and leaves the caret', async () => {
    const session = await createYrsSession({ clientId: 51010 });
    try {
      session.seedFromDocx(blankDocx());
      const { paraId } = session.paragraphs('body')[0]!;
      const { table } = session.insertTable({ story: 'body', paraId, offset: 0 }, 2, 2);
      const caret = { story: 'body', paraId, offset: 0 };
      session.setSelection(caret);
      expect(session.clearCellSelection()).toBeNull();
      session.setCellSelection({ anchor: { ...table, row: 0, column: 0 }, head: { ...table, row: 1, column: 1 } });
      expect(session.cellSelection()).not.toBeNull();
      expect(session.clearCellSelection()).toMatchObject({ story: 'body' });
      expect(session.cellSelection()).toBeNull();
      expect(session.selection()?.head).toMatchObject(caret);
    } finally { session.destroy(); }
  });

  it('saves with the Table Grid style of the document, looks the same once reopened and undoes at once', async () => {
    const bytes = blankDocx(GRID_STYLES);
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
        const drawn = { width: 2 / 3, color: '#000000', style: 'solid', ooxmlStyle: 'single' };
        expect(cell.borders).toEqual({ top: drawn, bottom: drawn, left: drawn, right: drawn });
      }
      const saved = yrsToDocument(session, parsed);
      expect(onlyTable(saved).formatting).toMatchObject({ styleId: 'Tabela-Siatka' });
      expect(onlyTable(saved).formatting?.borders).toEqual({
        top: GRID_EDGE, left: GRID_EDGE, bottom: GRID_EDGE, right: GRID_EDGE, insideH: GRID_EDGE, insideV: GRID_EDGE,
      });
      const stored = { top: GRID_EDGE, bottom: GRID_EDGE, left: GRID_EDGE, right: GRID_EDGE };
      expect(onlyTable(saved).rows.flatMap(({ cells: row }) => row.map(({ formatting }) => formatting?.borders)))
        .toEqual([stored, stored, stored, stored]);
      reopened.seedFromDocx(new Uint8Array(await repackDocx(saved)));
      expect(cells(reopened)).toEqual(shown);
      session.undo();
      expect(cells(session)).toEqual([]);
    } finally {
      session.destroy();
      reopened.destroy();
    }
  });

  it('draws black lines after edits at its edges, on screen and saved, where the Table Grid has other outer than inner borders', async () => {
    const line = (side: string, color: string) => `<w:${side} w:val="single" w:sz="4" w:color="${color}"/>`;
    const styles = STYLES.replace('</w:styles>', `<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>${
      ['top', 'left', 'bottom', 'right'].map((side) => line(side, 'C00000')).join('')
    }${line('insideH', '0000C0')}${line('insideV', '0000C0')}</w:tblBorders></w:tblPr></w:style></w:styles>`);
    const bytes = blankDocx(styles);
    const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
    const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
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
          const size = { deleteRow: 6, insertRow: 12, insertColumn: 12 }[edit];
          expect(lineColors(shown), `${edit} ${where}`).toEqual(Array.from({ length: size }, () => BLACK_LINES));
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

  it.each([[140, 276], [0, 240], [200, 360]])('saves %d twips after and lines of %d in a cell, though the document or the style has the same', async (spaceAfter, lineSpacing) => {
    const bytes = blankDocx(GRID_STYLES);
    const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
    const session = await createYrsSession({ clientId: 51020 });
    const reopened = await createYrsSession({ clientId: 51021 });
    const spacing = (from: YrsSession) => {
      const blocks = from.yrsBlocksForStory('body') as {
        kind: string;
        rows: { cells: { blocks: { attrs: { spacing?: { after?: number; line?: number } } }[] }[] }[];
      }[];
      const { after, line } = blocks.find(({ kind }) => kind === 'table')!.rows[0].cells[0].blocks[0].attrs.spacing!;
      return [Math.round(after! * 15), Math.round(line! * 240)];
    };
    try {
      session.seedFromDocx(bytes);
      const { createdStoryIds: [story] } = session.insertTable({ story: 'body', paraId: session.paragraphs('body')[0].paraId, offset: 0 }, 2, 2);
      const at = { paraId: session.paragraphs(story)[0].paraId, offset: 0 };
      session.setParagraphAttrs({ story, start: at, end: at }, { spaceAfter, lineSpacing, lineSpacingRule: 'auto' });
      expect(spacing(session)).toEqual([spaceAfter, lineSpacing]);
      reopened.seedFromDocx(new Uint8Array(await repackDocx(yrsToDocument(session, parsed))));
      expect(spacing(reopened)).toEqual([spaceAfter, lineSpacing]);
    } finally {
      session.destroy();
      reopened.destroy();
    }
  });

  describe('keeps the spacing of its cells and a dropped line when it is', () => {
    type Copy = { session: YrsSession; bytes: Uint8Array };
    type Open = (bytes: Uint8Array, seedStories?: boolean) => Promise<YrsSession>;
    const GRID = blankDocx(GRID_STYLES);
    /** The style formats its first row differently. */
    const OTHER_GRID = blankDocx(GRID_STYLES.replace('</w:tblBorders></w:tblPr></w:style>', '</w:tblBorders></w:tblPr><w:tblStylePr w:type="firstRow"><w:pPr><w:spacing w:after="90"/></w:pPr></w:tblStylePr></w:style>'));
    const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
    const ITEM = `<w:sdt><w:sdtPr><w:id w:val="8"/><w15:repeatingSection ${W15}/></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="9"/><w15:repeatingSectionItem ${W15}/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Item</w:t></w:r></w:p></w:sdtContent></w:sdt></w:sdtContent></w:sdt>`;
    const start = (session: YrsSession, story = 'body') => ({ story, paraId: session.paragraphs(story)[0].paraId, offset: 0 });
    const cell = (row: number, column: number) => ({ story: 'body', tableIndex: 0, row, column });
    const inserted = async (open: Open, bytes = GRID) => {
      const session = await open(bytes);
      session.insertTable(start(session), 2, 2);
      return session;
    };
    const pastedInto = (bytes: Uint8Array) => async (open: Open): Promise<Copy> => {
      const { fragment } = readClipboardSlice(await inserted(open), { cells: { anchor: cell(0, 0), head: cell(1, 1) } });
      const session = await open(bytes);
      applyClipboardFragment(session, { story: 'body', start: start(session), end: start(session) }, fragment!);
      return { session, bytes };
    };
    const WAYS: [string, (open: Open) => Promise<Copy>][] = [
      ['inserted', async (open) => ({ session: await inserted(open), bytes: GRID })],
      ['suggested', async (open) => {
        const session = await open(GRID);
        session.insertTable(start(session), 2, 2, { name: 'Ada', date: '2026-12-26T00:00:00Z' });
        return { session, bytes: GRID };
      }],
      ['deleted and brought back by undo', async (open) => {
        const session = await inserted(open);
        session.addUndoBoundary();
        session.deleteTable({ story: 'body', tableIndex: 0 });
        expect(session.undo()).toBe(true);
        return { session, bytes: GRID };
      }],
      ['edited by a second person', async (open) => {
        const author = await inserted(open);
        const session = await open(GRID, false);
        session.applyUpdate(author.encodeStateAsUpdate());
        return { session, bytes: GRID };
      }],
      ['pasted into a document with the style', pastedInto(GRID)],
      ['pasted into a document without the style', pastedInto(blankDocx())],
      ['pasted into a document with another style of that id', pastedInto(OTHER_GRID)],
      ['copied with the item of a repeating control', async (open) => {
        const bytes = blankDocx(GRID_STYLES, DOCUMENT.replace('<w:body>', `<w:body>${ITEM}`));
        const { resident: engine } = await openCommandEngine([], { bytes });
        const item = engine.controlTargets().find(({ control }) => control.controlType === 'repeatingSectionItem')!;
        const story = engine.geometryReader.storyIds().find((id) => id !== 'body' && engine.paragraphs(id).some(({ text }) => text === 'Item'))!;
        engine.insertTable({ story, paraId: engine.paragraphs(story)[0].paraId, offset: 0 }, 2, 2);
        expect(engine.repeatControlAt(item.at, false)).toBe(true);
        const session = await open(bytes, false);
        session.applyUpdate(engine.encodeStateAsUpdate());
        return { session, bytes };
      }],
      ['inserted by a program with a style and no look', async (open) => {
        const session = await open(OTHER_GRID);
        const cells = [0, 1].map(() => ({ tcPr: { rowspan: 1, colspan: 1 }, content: [{ kind: 'pilcrow' as const }] }));
        session.insertTableFragment(start(session), {
          tblPr: { styleId: 'Tabela-Siatka' }, grid: [4680, 4680], rows: [{ trPr: {}, cells }, { trPr: {}, cells }],
        });
        return { session, bytes: OTHER_GRID };
      }],
    ];
    interface ShownTable { kind: 'table'; rows: { cells: { borders?: Record<string, { style?: string }>; blocks: { attrs: { spacing?: { after?: number; line?: number } } }[] }[] }[] }
    const tablesIn = (value: unknown): ShownTable[] => {
      if (typeof value !== 'object' || value === null) return [];
      if ((value as ShownTable).kind === 'table') return [value as ShownTable];
      return Object.values(value).flatMap(tablesIn);
    };
    /** In each table, spacing after and line of the first cells of both rows, and whether the first cell has a top line. */
    const shown = (session: YrsSession) => tablesIn(session.yrsBlocksForStory('body')).map(({ rows }) => [
      ...rows.flatMap(({ cells: [first] }) => {
        const { after, line } = first.blocks[0].attrs.spacing ?? {};
        return [Math.round(after! * 15), Math.round(line! * 240)];
      }),
      rows[0].cells[0].borders?.top?.style === 'solid',
    ]);

    it.each(WAYS)('%s', async (name, make) => {
      const sessions: YrsSession[] = [];
      const open: Open = async (bytes, seedStories = true) => {
        const session = await createYrsSession({ clientId: 51100 + sessions.length });
        sessions.push(session);
        session.openDocx(bytes, seedStories);
        return session;
      };
      try {
        const { session, bytes } = await make(open);
        for (const parent of session.storyIds()) {
          const rows = session.tablePayload(parent, 0)?.rows as { cells: { story: string }[] }[] | undefined;
          for (const [row, { cells: [{ story }] }] of (rows ?? []).entries()) {
            const at = { paraId: session.paragraphs(story)[0].paraId, offset: 0 };
            session.setParagraphAttrs({ story, start: at, end: at }, { spaceAfter: row ? 90 : 140, lineSpacing: 276, lineSpacingRule: 'auto' });
          }
          const corner = { story: parent, tableIndex: 0, row: 0, column: 0 };
          if (rows) session.setCellBorders({ anchor: corner, head: corner }, { top: null });
        }
        const expected = Array.from({ length: name.includes('repeating') ? 2 : 1 }, () => [140, 276, 90, 276, false]);
        expect(shown(session)).toEqual(expected);
        const parsed = await parseDocx(bytes.slice().buffer as ArrayBuffer, { preloadFonts: false });
        const reopened = await open(new Uint8Array(await repackDocx(yrsToDocument(session, parsed))));
        expect(shown(reopened)).toEqual(expected);
      } finally {
        for (const session of sessions) session.destroy();
        closeCommandEngines();
      }
    });
  });

  it('shows a dropped line to nobody: the author, a second person and the reopened file agree', async () => {
    const bytes = blankDocx(GRID_STYLES);
    const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
    const cell = (row: number, column: number) => ({ story: 'body', tableIndex: 0, row, column });
    const dropped = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
    const none = [undefined, undefined, undefined, undefined];
    const cases = [
      { head: cell(0, 0), borders: { top: null }, first: [undefined, ...BLACK_LINES.slice(1)], last: BLACK_LINES },
      { head: cell(1, 1), borders: dropped, first: none, last: none },
    ];
    for (const [index, { head, borders, first, last }] of cases.entries()) {
      const author = await createYrsSession({ clientId: 51010 + index * 3 });
      const peer = await createYrsSession({ clientId: 51011 + index * 3 });
      const reopened = await createYrsSession({ clientId: 51012 + index * 3 });
      try {
        author.seedFromDocx(bytes);
        author.insertTable({ story: 'body', paraId: author.paragraphs('body')[0].paraId, offset: 0 }, 2, 2);
        author.setCellBorders({ anchor: cell(0, 0), head }, borders);
        peer.applyUpdate(author.encodeStateAsUpdate());
        reopened.seedFromDocx(new Uint8Array(await repackDocx(yrsToDocument(author, parsed))));
        const shown = lineColors(author);
        expect([shown[0], shown[3]]).toEqual([first, last]);
        expect(lineColors(peer)).toEqual(shown);
        expect(lineColors(reopened)).toEqual(shown);
      } finally {
        author.destroy();
        peer.destroy();
        reopened.destroy();
      }
    }
  });
});
