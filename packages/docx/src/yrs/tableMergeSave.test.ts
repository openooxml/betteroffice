import { beforeAll, describe, expect, it, spyOn } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { parseDocx } from '../docx';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession, type YrsTableRange } from './index';
import { documentToYrs } from './documentToYrs';
import { captureSessionSave, writeSessionSave } from './saveYrsDocx';
import { yrsToDocument } from './yrsToDocument';

const WASM = resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm');

const OFFICE_DOC = 'application/vnd.openxmlformats-officedocument';

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="${OFFICE_DOC}.wordprocessingml.document.main+xml"/>
</Types>`;

const PACKAGE_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdPkg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (content: string) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const table = (...cells: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${cells
    .map(() => '<w:gridCol w:w="4680"/>')
    .join('')}</w:tblGrid><w:tr>${cells.map(cell).join('')}</w:tr></w:tbl>`;

function docx(body: string, namespaces = ''): Uint8Array {
  const parts: PartsMap = new Map();
  parts.set('[Content_Types].xml', toBytes(CONTENT_TYPES));
  parts.set('_rels/.rels', toBytes(PACKAGE_RELS));
  parts.set(
    'word/document.xml',
    toBytes(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"${namespaces}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`
    )
  );
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

const FIRST_ROW: YrsTableRange = {
  anchor: { story: 'body', tableIndex: 0, row: 0, column: 0 },
  head: { story: 'body', tableIndex: 0, row: 0, column: 1 },
};

async function opened(bytes: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession();
  session.seedFromDocx(bytes);
  return session;
}

async function saveLegacyTable(session: YrsSession, fallback = true) {
  const diagnostic = spyOn(console, 'debug').mockImplementation(() => {});
  try {
    expect(session.paragraphSavePlan().splicedParts?.flatMap(
      ({ tablePatches }) => tablePatches ?? []
    ) ?? []).toHaveLength(0);
    let baseline: (() => Promise<Uint8Array>) | undefined;
    if (fallback) {
      const base = session.materializeDocx()!;
      expect(session.paragraphSavePlan().splicedParts?.find(
        ({ part }) => part === 'word/document.xml'
      )).toBeUndefined();
      const capture = captureSessionSave(session);
      const document = yrsToDocument(session, base);
      baseline = async () => (await writeSessionSave(
        session, document, capture, base.originalBuffer!, { updateModifiedDate: false },
        () => false, true
      )).bytes;
    }
    const saved = await saveYrsDocx(session, { updateModifiedDate: false });
    if (baseline) {
      const expected = await baseline();
      expect(unzipContainer(saved.bytes)['word/document.xml']).toEqual(
        unzipContainer(expected)['word/document.xml']
      );
    }
    expect(diagnostic.mock.calls.filter(([warning]) =>
      typeof warning === 'string' && warning.startsWith('DOCX_MINIMAL_PATCH replace counts')
    )).toEqual([]);
    return saved;
  } finally {
    diagnostic.mockRestore();
  }
}

async function reopenedStoryTexts(bytes: Uint8Array): Promise<Record<string, string[]>> {
  const session = await opened(bytes);
  try {
    return Object.fromEntries(
      session
        .storyIds()
        .filter((story) => story !== 'body' && story.startsWith('body'))
        .map((story) => [story, session.paragraphs(story).map((p) => p.text)])
    );
  } finally {
    session.destroy();
  }
}

describe('saving merged table cells after an earlier save', () => {
  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

  const documentXml = (bytes: Uint8Array) =>
    new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  const numbers = (xml: string, pattern: RegExp) => Array.from(xml.matchAll(pattern), (match) => Number(match[1]));
  const cellWidths = (xml: string) => numbers(xml, /<w:tcW\b[^>]*w:w="(\d+)"/g);
  const gridWidths = (xml: string) => numbers(xml, /<w:gridCol\b[^>]*w:w="(\d+)"/g);

  for (const [left, right, expected] of [
    ['', '', ['']], ['', 'B', ['B']], ['A', '', ['A']], ['A', 'B', ['A', 'B']],
  ] as const) {
    it(`merges "${left}" and "${right}" without a blank line for an empty cell`, async () => {
      const session = await opened(docx(table(paragraph(left), paragraph(right))));
      try {
        session.mergeCells(FIRST_ROW);
        const saved = await saveYrsDocx(session);
        expect(await reopenedStoryTexts(saved.bytes)).toEqual({ 'body:t0:r0c0': [...expected] });
      } finally {
        session.destroy();
      }
    });
  }

  for (const props of [
    '<w:spacing w:after="0"/>', '<w:pStyle w:val="Normal"/>', '<w:rPr><w:lang w:val="en-GB"/></w:rPr>',
    '<w:jc w:val="center"/>', '<w:keepNext/>',
  ]) {
    it(`merges empty cells formatted with ${props} into one paragraph that keeps it`, async () => {
      const blank = `<w:p><w:pPr>${props}</w:pPr></w:p>`;
      const session = await opened(docx(table(blank, blank)));
      try {
        session.mergeCells(FIRST_ROW);
        const xml = documentXml((await saveYrsDocx(session)).bytes);
        expect(xml.match(/<w:p(?=[\s/>])/g)).toHaveLength(1);
        expect(xml).toContain(props);
      } finally {
        session.destroy();
      }
    });
  }

  for (const [label, content, marker] of [
    ['numbering', '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>', '<w:numId w:val="1"'],
    ['a bookmark', '<w:bookmarkStart w:id="7" w:name="Here"/><w:bookmarkEnd w:id="7"/>', 'w:name="Here"'],
    ['a permission range', '<w:permStart w:id="7" w:edGrp="everyone"/><w:permEnd w:id="7"/>', '<w:permStart w:id="7" w:edGrp="everyone"/><w:permEnd w:id="7"/></w:p></w:tc>'],
    ['a tracked change of its mark', '<w:pPr><w:rPr><w:b/><w:rPrChange w:id="8" w:author="Ada"><w:rPr/></w:rPrChange></w:rPr></w:pPr>', '<w:rPrChange w:id="8" w:author="Ada">'],
  ] as const) {
    it(`keeps an empty paragraph with ${label} in a merge`, async () => {
      const session = await opened(docx(table(paragraph('First'), `<w:p>${content}</w:p>`)));
      try {
        session.mergeCells(FIRST_ROW);
        const xml = documentXml((await saveYrsDocx(session)).bytes);
        expect(xml.match(/<w:p(?=[\s/>])/g)).toHaveLength(2);
        expect(xml).toContain(marker);
      } finally {
        session.destroy();
      }
    });
  }

  it('keeps an empty paragraph with a comment in a merge', async () => {
    const session = await opened(docx(table(paragraph('First'), '<w:p/>')));
    try {
      const story = 'body:t0:r0c1';
      const at = { paraId: session.paragraphs(story)[0]!.paraId, offset: 0 };
      session.addComment([{ story, start: at, end: at }], 'Ada', '2026-01-02', 'Fill in');
      session.mergeCells(FIRST_ROW);
      expect(session.paragraphs('body:t0:r0c0')).toHaveLength(2);
    } finally {
      session.destroy();
    }
  });

  for (const row of [0, 1]) {
    it(`gives a merged cell in row ${row} the width of its columns and restores unequal ones on split`, async () => {
      const widths = [1800, 3000, 4200];
      const cells = widths.map((width) => cell('<w:p/>').replace('4680', String(width))).join('');
      const body = '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' +
        widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('') + '</w:tblGrid>' + `<w:tr>${cells}</w:tr>`.repeat(3) + '</w:tbl>';
      const session = await opened(docx(body));
      const anchor = { ...FIRST_ROW.anchor, row };
      let merged: Uint8Array;
      try {
        session.mergeCells({ anchor, head: { ...FIRST_ROW.head, row } });
        merged = (await saveYrsDocx(session)).bytes;
      } finally {
        session.destroy();
      }
      expect(cellWidths(documentXml(merged)).slice(row * 3, row * 3 + 2)).toEqual([4800, 4200]);
      const again = await opened(merged);
      try {
        again.splitCell(anchor, 1, 2);
        const xml = documentXml((await saveYrsDocx(again)).bytes);
        expect(gridWidths(xml)).toEqual(widths);
        expect(cellWidths(xml)).toEqual([...widths, ...widths, ...widths]);
      } finally {
        again.destroy();
      }
    });
  }

  it('saves all three columns when splitting a merged cell whose last column is one twip wide', async () => {
    const body = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2999"/><w:gridCol w:w="1"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>';
    const session = await opened(docx(body));
    try {
      session.splitCell(FIRST_ROW.anchor, 1, 3);
      const xml = documentXml((await saveYrsDocx(session)).bytes);
      expect(gridWidths(xml)).toEqual([1000, 1000, 1000]);
      expect(cellWidths(xml)).toEqual([1000, 1000, 1000]);
    } finally {
      session.destroy();
    }
  });

  it('keeps the preferred width of a cell that is split into rows only', async () => {
    const session = await opened(docx(table(paragraph('A'), paragraph('B')).replace('w:w="4680" w:type', 'w:w="4000" w:type')));
    try {
      session.splitCell(FIRST_ROW.anchor, 2, 1);
      expect(cellWidths(documentXml((await saveYrsDocx(session)).bytes))).toEqual([4000, 4680, 4000, 4680]);
    } finally {
      session.destroy();
    }
  });

  for (const [type, merged, pieces] of [['dxa', 5000, [2500, 2500]], ['pct', 1667, [1667, 1667]]] as const) {
    it(`merges and splits written ${type} widths of a table whose grid has other ones`, async () => {
      const cells = [1667, 3333].map((width) => cell('<w:p/>').replace('w:w="4680" w:type="dxa"', `w:w="${width}" w:type="${type}"`));
      const body = `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="100"/>'.repeat(2)}</w:tblGrid><w:tr>${cells.join('')}</w:tr></w:tbl>`;
      const session = await opened(docx(body));
      try {
        session.mergeCells(FIRST_ROW);
        expect(cellWidths(documentXml((await saveYrsDocx(session)).bytes))).toEqual([merged]);
        session.splitCell(FIRST_ROW.anchor, 1, 2);
        expect(cellWidths(documentXml((await saveYrsDocx(session)).bytes))).toEqual([...pieces]);
      } finally {
        session.destroy();
      }
    });
  }

  for (const [width, columns] of [[201, [201, 201]], [2500, [50, 2450]]] as const) {
    it(`keeps a width of ${width} in percent when its cell is split and merged back`, async () => {
      const merged = cell('<w:p/>').replace('w:w="4680" w:type="dxa"/>', `w:w="${width}" w:type="pct"/><w:gridSpan w:val="2"/>`);
      const grid = columns.map((column) => `<w:gridCol w:w="${column}"/>`).join('');
      const session = await opened(docx(`<w:tbl><w:tblPr/><w:tblGrid>${grid}</w:tblGrid><w:tr>${merged}</w:tr></w:tbl>`));
      try {
        session.splitCell(FIRST_ROW.anchor, 1, 2);
        session.mergeCells(FIRST_ROW);
        expect(cellWidths(documentXml((await saveYrsDocx(session)).bytes))).toEqual([width]);
      } finally {
        session.destroy();
      }
    });
  }

  for (const rows of [2, 3]) {
    for (const second of ['', 'A2']) {
      it(`saves a table of ${rows} rows without the row deleted after "${second}" was merged up from it`, async () => {
        const row = (left: string, right: string) => `<w:tr>${cell(paragraph(left))}${cell(paragraph(right))}</w:tr>`;
        const body = table(paragraph('A1'), paragraph('B1')).replace(
          '</w:tbl>', row(second, 'B2') + (rows > 2 ? row('A3', 'B3') : '') + '</w:tbl>');
        const session = await opened(docx(body));
        try {
          session.mergeCells({ anchor: FIRST_ROW.anchor, head: { ...FIRST_ROW.anchor, row: 1 } });
          const deleted = { ...FIRST_ROW.head, row: 1 };
          session.deleteRow({ anchor: deleted, head: deleted });
          const { bytes } = await saveYrsDocx(session);
          expect(documentXml(bytes).match(/<w:tr[ >]/g)).toHaveLength(rows - 1);
          expect(await reopenedStoryTexts(bytes)).toEqual({
            'body:t0:r0c0': second ? ['A1', second] : ['A1'],
            'body:t0:r0c1': ['B1'],
            ...(rows > 2 ? { 'body:t0:r1c0': ['A3'], 'body:t0:r1c1': ['B3'] } : {}),
          });
        } finally {
          session.destroy();
        }
      });
    }
  }

  it('keeps the merged-in cell text', async () => {
    const session = await opened(
      docx(paragraph('Before') + table(paragraph('CellA'), paragraph('CellB')) + paragraph('After'))
    );
    try {
      await saveYrsDocx(session);
      session.mergeCells(FIRST_ROW);
      const part = session.paragraphSavePlan().splicedParts?.find(
        ({ part }) => part === 'word/document.xml'
      );
      expect(part?.tablePatches ?? []).toHaveLength(1);
      const saved = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
      expect(xml).toContain('<w:gridSpan w:val="2"/>');
      expect(xml).toContain(paragraph('Before'));
      expect(xml).toContain(paragraph('After'));
      expect(await reopenedStoryTexts(saved.bytes)).toEqual({ 'body:t0:r0c0': ['CellA', 'CellB'] });
    } finally {
      session.destroy();
    }
  });

  it('keeps edits to a nested table the merge moved into the surviving cell', async () => {
    const session = await opened(
      docx(table(paragraph('CellA'), table(paragraph('Inner')) + paragraph('')))
    );
    try {
      const nested = 'body:t0:r0c1:t0:r0c0';
      expect(session.paragraphs(nested).map((p) => p.text)).toEqual(['Inner']);
      await saveYrsDocx(session);
      session.mergeCells(FIRST_ROW);
      expect(session.paragraphSavePlan().splicedParts?.find(
        ({ part }) => part === 'word/document.xml'
      )?.tablePatches ?? []).toHaveLength(0);
      await saveLegacyTable(session);
      const [inner] = session.paragraphs(nested);
      session.insertText({ story: nested, paraId: inner!.paraId, offset: 5 }, ' edited');
      const saved = await saveYrsDocx(session);
      expect(await reopenedStoryTexts(saved.bytes)).toEqual({
        'body:t0:r0c0': ['CellA', ''],
        'body:t0:r0c0:t0:r0c0': ['Inner edited'],
      });
    } finally {
      session.destroy();
    }
  });
});

describe('saving untouched vertical merges after reseeding', () => {
  beforeAll(async () => {
    await preloadEditWasm(new Uint8Array(readFileSync(WASM)));
    await preloadOpcWasm(new Uint8Array(readFileSync(
      resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm')
    )));
  }, 30_000);

  it('keeps grid offsets when merging the middle columns across rows', async () => {
    const offsets = '<w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/></w:trPr>';
    const left = cell(paragraph('Left'));
    const right = cell(paragraph('Right'));
    const grid = '<w:gridCol w:w="4680"/>'.repeat(4);
    const body = `<w:tbl><w:tblPr/><w:tblGrid>${grid}</w:tblGrid>` +
      `<w:tr>${left}${cell(paragraph('A'))}${cell(paragraph('B'))}${right}</w:tr>` +
      `<w:tr>${offsets}${cell(paragraph('C'))}${cell(paragraph('D'))}</w:tr></w:tbl>`;
    const unrelated = table(paragraph('Unrelated')).replace(
      '<w:tblPr>',
      '<w:tblPr><w:tblCaption w:val="caption"/><w:tblDescription w:val="description"/>'
    );
    const tail = paragraph('Tail');
    const session = await opened(docx(body + unrelated + tail));
    try {
      session.mergeCells({
        anchor: { story: 'body', tableIndex: 0, row: 0, column: 1 },
        head: { story: 'body', tableIndex: 0, row: 1, column: 2 },
      });
      const saved = await saveLegacyTable(session);
      const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
      expect(xml).toContain('<w:tblCaption w:val="caption"/>');
      expect(xml).toContain('<w:tblDescription w:val="description"/>');
      const rows = xml.match(/<w:tr\b[\s\S]*?<\/w:tr>/g)!;
      expect(rows[0]).toMatch(/<w:gridSpan w:val="2"\/><w:vMerge w:val="restart"\/>/);
      expect(rows[1]).toContain(offsets);
      expect(rows[1].match(/<w:tc>/g)).toHaveLength(1);
      expect(rows[1]).toMatch(/<w:gridSpan w:val="2"\/><w:vMerge(?: w:val="continue")?\/>/);
      expect(xml).toContain('Unrelated');
      expect(xml).toContain('Tail');
      expect(Object.values(await reopenedStoryTexts(saved.bytes)).flat().filter(Boolean)).toEqual([
        'Left', 'A', 'B', 'C', 'D', 'Right', 'Unrelated',
      ]);
    } finally {
      session.destroy();
    }
  });

  it('uses the base fallback for vertical cell merges', async () => {
    const owner = (text: string) => '<w:tc><w:tcPr><w:vMerge w:val="restart"/>' +
      `</w:tcPr>${paragraph(text)}</w:tc>`;
    const hidden = '<w:tc><w:tcPr><w:vMerge/><w:shd w:fill="778899"/></w:tcPr>' +
      '<w:p w14:paraId="00000006"><w:r><w:rPr><w:noProof/></w:rPr>' +
      '<w:t>Hidden one</w:t></w:r></w:p><w:p w14:paraId="00000007">' +
      '<w:r><w:rPr><w:noProof/></w:rPr><w:t>Hidden two</w:t></w:r></w:p></w:tc>';
    const empty = '<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>';
    const grid = '<w:gridCol w:w="4680"/>'.repeat(3);
    const body = `<w:tbl><w:tblPr/><w:tblGrid>${grid}</w:tblGrid>` +
      `<w:tr>${owner('A')}${owner('B')}${owner('Keep')}</w:tr>` +
      `<w:tr>${empty}${empty}${hidden}</w:tr></w:tbl>`;
    const unrelated = table(paragraph('Unrelated'));
    const tail = paragraph('Tail');
    const session = await opened(docx(
      body + unrelated + tail,
      ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
    ));
    try {
      session.mergeCells({
        anchor: { story: 'body', tableIndex: 0, row: 0, column: 0 },
        head: { story: 'body', tableIndex: 0, row: 1, column: 1 },
      });
      const saved = await saveLegacyTable(session);
      const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
      expect(xml).toContain('Unrelated');
      expect(xml).toContain('Tail');
      expect(Object.values(await reopenedStoryTexts(saved.bytes)).flat().filter(Boolean)).toEqual([
        'A', 'B', 'Keep', 'Hidden one', 'Hidden two', 'Unrelated',
      ]);
    } finally {
      session.destroy();
    }
  });

  it('uses the base row splice when appending beside continuations', async () => {
    const hidden = '<w:tc><w:tcPr><w:vMerge/></w:tcPr>' +
      '<w:p w14:paraId="00000002"><w:bookmarkStart w:id="7" w:name="Kept"/>' +
      '<w:r><w:t>Hidden one</w:t></w:r></w:p><w:p w14:paraId="00000003">' +
      '<w:r><w:t>Hidden two</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p></w:tc>';
    const ordinary = `<w:tr>${cell(paragraph('Ordinary'))}</w:tr>`;
    const prefix = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4680"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>' +
      `${paragraph('Owner')}</w:tc></w:tr><w:tr>${hidden}</w:tr>${ordinary}`;
    const unrelated = table(paragraph('Unrelated'));
    const tail = paragraph('Tail');
    const session = await opened(docx(
      `${prefix}</w:tbl>${unrelated}${tail}`,
      ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
    ));
    try {
      session.insertRow({ story: 'body', tableIndex: 0, row: 2, column: 0 }, 'below');
      const saved = await saveLegacyTable(session, false);
      const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
      expect(xml).toContain(hidden);
      expect(xml).toContain('Unrelated');
      expect(xml).toContain('Tail');
      expect(xml).toContain('Ordinary');
    } finally {
      session.destroy();
    }
  });

  it('seeds the same row provenance through native and model loading', async () => {
    const bytes = docx(table(paragraph('Cell')) + paragraph('Tail'));
    const parsed = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
    const native = await createYrsSession({ clientId: 74290 });
    const projected = await createYrsSession({ clientId: 74290 });
    try {
      native.seedFromDocx(bytes);
      documentToYrs(projected, parsed);
      expect(projected.yrsBlocksForStory('body')).toEqual(native.yrsBlocksForStory('body'));
    } finally {
      native.destroy();
      projected.destroy();
    }
  });

  it('retains both continuation paragraphs and unrelated table bytes across reopen', async () => {
    const p = (id: number, text: string) =>
      `<w:p w14:paraId="${id.toString(16).padStart(8, '0').toUpperCase()}"><w:r><w:rPr><w:noProof/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
    const merged = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4680"/></w:tblGrid>' +
      `<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>${p(1, 'Owner')}</w:tc></w:tr>` +
      '<w:tr w:rsidR="11223344"><w:trPr><w:trHeight w:val="720"/></w:trPr>' +
      `<w:tc><w:tcPr><w:vMerge/><w:shd w:fill="ABCDEF"/></w:tcPr>${p(2, 'Hidden one')}${p(3, 'Hidden two')}</w:tc></w:tr></w:tbl>`;
    const unrelated = '<w:tbl><w:tblPr><w:tblCaption w:val="caption"/>' +
      '<w:tblDescription w:val="description"/></w:tblPr>' +
      `<w:tr><w:tc>${p(4, 'Unrelated')}</w:tc></w:tr></w:tbl>`;
    let bytes = docx(
      merged + unrelated + p(5, 'Tail'),
      ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
    );
    for (let cycle = 0; cycle < 2; cycle += 1) {
      const session = await opened(bytes);
      try {
        const tail = session.paragraphs('body').find(({ text }) => text === 'Tail')!;
        expect(session.applyEdits({
          expectVersion: session.version(),
          steps: [{
            op: 'insertParagraphs', target: { story: 'body', paraId: tail.paraId },
            at: 'end', paragraphs: [{ text: `Inserted ${cycle}` }],
          }],
        }).ok).toBe(true);
        bytes = (await saveYrsDocx(session)).bytes;
        const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
        expect(xml).toContain(merged);
        expect(xml).toContain('Unrelated');
      } finally {
        session.destroy();
      }
    }
  });

  it.todo('retains continuation bookmarks through unrelated insertions and reopen (requires reverted continuation reseeding)', async () => {
    const merged = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4680"/>' +
      '<w:gridCol w:w="4680"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>' +
      '<w:p w14:paraId="00000001"><w:r><w:t>Owner</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:p w14:paraId="00000005"><w:r><w:t>Top side</w:t></w:r></w:p></w:tc></w:tr>' +
      '<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p w14:paraId="00000002">' +
      '<w:bookmarkStart w:id="7" w:name="Retained"/>' +
      '<w:r><w:t>Hidden one</w:t></w:r></w:p><w:p w14:paraId="00000003">' +
      '<w:r><w:t>Hidden two</w:t></w:r><w:bookmarkEnd w:id="7"/>' +
      '</w:p></w:tc><w:tc>' +
      '<w:p w14:paraId="00000006"><w:r><w:t>Bottom side</w:t></w:r></w:p>' +
      '</w:tc></w:tr></w:tbl>';
    let bytes = docx(
      merged + '<w:p w14:paraId="00000004"><w:r><w:t>Tail</w:t></w:r></w:p>',
      ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
    );
    for (let cycle = 0; cycle < 2; cycle += 1) {
      const session = await opened(bytes);
      try {
        const tail = session.paragraphs('body').find(({ text }) => text === 'Tail')!;
        expect(session.applyEdits({
          expectVersion: session.version(),
          steps: [{
            op: 'insertParagraphs', target: { story: 'body', paraId: tail.paraId },
            at: 'end', paragraphs: [{ text: `Inserted ${cycle}` }],
          }],
        }).ok).toBe(true);
        bytes = (await saveYrsDocx(session)).bytes;
        const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
        expect(xml).toContain(merged);
      } finally {
        session.destroy();
      }
    }
  });

  it('seeds vertical merges after a grid offset on the native grid', async () => {
    const restart = (text: string) =>
      `<w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>${paragraph(text)}</w:tc>`;
    const grid = '<w:gridCol w:w="4680"/>'.repeat(4);
    const body = `<w:tbl><w:tblPr/><w:tblGrid>${grid}</w:tblGrid>` +
      '<w:tr><w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/></w:trPr>' +
      `${restart('A')}${restart('B')}</w:tr>` +
      `<w:tr>${cell(paragraph('X'))}<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>` +
      `<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>${paragraph('D')}</w:tc></w:tr></w:tbl>`;
    const session = await opened(docx(body + table(paragraph('Unrelated')) + paragraph('Tail')));
    try {
      session.setCellShading({
        anchor: { story: 'body', tableIndex: 0, row: 1, column: 2 },
        head: { story: 'body', tableIndex: 0, row: 1, column: 3 },
      }, '112233');
      const saved = await saveLegacyTable(session);
      const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
      const rows = xml.match(/<w:tr\b[\s\S]*?<\/w:tr>/g)!;
      expect(rows[0]).toContain('<w:gridBefore w:val="1"/>');
      expect(rows[0].match(/<w:tc>/g)).toHaveLength(2);
      expect(rows[1].match(/<w:tc>/g)).toHaveLength(3);
      expect(rows[1]).toMatch(
        /X[\s\S]*<w:vMerge(?: w:val="continue")?\/>[\s\S]*<w:gridSpan w:val="2"\/>[\s\S]*112233[\s\S]*D/
      );
      const reopened = Object.entries(await reopenedStoryTexts(saved.bytes))
        .map(([story, texts]) => [story, texts.filter(Boolean)]);
      expect(Object.fromEntries(reopened)).toEqual({
        'body:t0:r0c0': ['A'],
        'body:t0:r0c1': ['B'],
        'body:t0:r1c0': ['X'],
        'body:t0:r1c1': ['D'],
        'body:t1:r0c0': ['Unrelated'],
      });
    } finally {
      session.destroy();
    }
  });
});

describe('saving deleted table cells', () => {
  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

  it('retains deleted cells through a save until a fresh seed replaces the session', async () => {
    const session = await opened(docx(table(paragraph('CellA')) + paragraph('After')));
    try {
      session.deleteTable({ story: 'body', tableIndex: 0 });
      const saved = await saveYrsDocx(session);
      expect(new TextDecoder().decode(session.encodeState())).toContain('CellA');
      expect(session.storyIds()).toEqual(['body']);
      const reseeded = await opened(saved.bytes);
      try {
        expect(new TextDecoder().decode(reseeded.encodeState())).not.toContain('CellA');
        expect(reseeded.storyIds()).toEqual(['body']);
      } finally {
        reseeded.destroy();
      }
    } finally {
      session.destroy();
    }
  });

  for (const removal of ['table', 'row', 'column'] as const) {
    it(`excludes deleted cells after deleting a ${removal}, undoing and redoing`, async () => {
      const secondRow = `<w:tr>${cell(paragraph('CellC'))}${cell(paragraph('CellD'))}</w:tr>`;
      const content = table(paragraph('CellA'), paragraph('CellB')).replace(
        '</w:tbl>',
        `${secondRow}</w:tbl>`
      );
      const session = await opened(docx(paragraph('Before') + content + paragraph('After')));
      try {
        await saveYrsDocx(session);
        const first = { story: 'body', tableIndex: 0, row: 0, column: 0 };
        if (removal === 'table') session.deleteTable(first);
        else if (removal === 'row') session.deleteRow({ anchor: first, head: first });
        else session.deleteColumn({ anchor: first, head: first });
        const expected = {
          table: [],
          row: [['CellC'], ['CellD']],
          column: [['CellB'], ['CellD']],
        }[removal];
        for (let cycle = 0; cycle < 2; cycle += 1) {
          const saved = await saveYrsDocx(session);
          expect(Object.values(await reopenedStoryTexts(saved.bytes))).toEqual(expected);
          expect(session.undo()).toBe(true);
          const restored = await saveYrsDocx(session);
          expect(Object.values(await reopenedStoryTexts(restored.bytes))).toEqual([
            ['CellA'],
            ['CellB'],
            ['CellC'],
            ['CellD'],
          ]);
          expect(session.redo()).toBe(true);
        }
      } finally {
        session.destroy();
      }
    });
  }
});

describe('saving table rows with grid offsets', () => {
  beforeAll(async () => {
    await preloadEditWasm(new Uint8Array(readFileSync(WASM)));
    await preloadOpcWasm(new Uint8Array(readFileSync(
      resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm')
    )));
  }, 30_000);

  it('saves the skipped columns after inserting a row, splitting a cell and deleting a column', async () => {
    const grid = '<w:gridCol w:w="4680"/>'.repeat(4);
    const body = `<w:tbl><w:tblPr/><w:tblGrid>${grid}</w:tblGrid>` +
      `<w:tr>${['A', 'B', 'C', 'D'].map((text) => cell(paragraph(text))).join('')}</w:tr>` +
      '<w:tr><w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/>' +
      '<w:wBefore w:w="4680" w:type="dxa"/><w:wAfter w:w="4680" w:type="dxa"/></w:trPr>' +
      `${cell(paragraph('E'))}${cell(paragraph('F'))}</w:tr></w:tbl>${paragraph('Tail')}`;
    const session = await opened(docx(body));
    try {
      session.insertRow({ ...FIRST_ROW.head, row: 1 }, 'below');
      session.splitCell(FIRST_ROW.anchor, 1, 2);
      const last = { ...FIRST_ROW.anchor, column: 4 };
      session.deleteColumn({ anchor: last, head: last });
      const saved = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
      const rows = xml.match(/<w:tr\b[\s\S]*?<\/w:tr>/g)!;
      expect(rows).toHaveLength(3);
      for (const row of rows.slice(1)) {
        expect(row.match(/<w:tc>/g)).toHaveLength(2);
        expect(row).toContain('<w:gridBefore w:val="2"/>');
        expect(row).toContain('<w:wBefore w:w="4680" w:type="dxa"/>');
        expect(row).not.toContain('gridAfter');
        expect(row).not.toContain('wAfter');
      }
    } finally {
      session.destroy();
    }
  });

  it('keeps row grid offsets and their widths when another row is rewritten', async () => {
    const offsets = '<w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/>' +
      '<w:wBefore w:w="4680" w:type="dxa"/><w:wAfter w:w="4680" w:type="dxa"/></w:trPr>';
    const grid = '<w:gridCol w:w="4680"/>'.repeat(4);
    const body = `<w:tbl><w:tblPr/><w:tblGrid>${grid}</w:tblGrid>` +
      `<w:tr>${['Left', 'A', 'B', 'Right'].map((text) => cell(paragraph(text))).join('')}</w:tr>` +
      `<w:tr>${offsets}${cell(paragraph('C'))}${cell(paragraph('D'))}</w:tr></w:tbl>${paragraph('Tail')}`;
    const session = await opened(docx(body));
    try {
      session.mergeCells({
        anchor: { story: 'body', tableIndex: 0, row: 0, column: 1 },
        head: { story: 'body', tableIndex: 0, row: 0, column: 2 },
      });
      const saved = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
      const rows = xml.match(/<w:tr\b[\s\S]*?<\/w:tr>/g)!;
      expect(rows).toHaveLength(2);
      expect(rows[0].match(/<w:tc>/g)).toHaveLength(3);
      expect(rows[0]).toContain('<w:gridSpan w:val="2"/>');
      expect(rows[1]).toContain(offsets);
      expect(rows[1].match(/<w:tc>/g)).toHaveLength(2);
      expect(rows[1]).toMatch(/>C<[\s\S]*>D</);
      expect(Object.values(await reopenedStoryTexts(saved.bytes)).flat().filter(Boolean).sort()).toEqual(
        ['A', 'B', 'C', 'D', 'Left', 'Right']
      );
    } finally {
      session.destroy();
    }
  });
});

describe('saving table row header and cant-split flags', () => {
  beforeAll(async () => {
    await preloadEditWasm(new Uint8Array(readFileSync(WASM)));
    await preloadOpcWasm(new Uint8Array(readFileSync(
      resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm')
    )));
  }, 30_000);

  const row = (properties: string, text: string) => `<w:tr>${properties}${cell(paragraph(text))}</w:tr>`;
  const flagTable = (rows: string[]) =>
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4680"/></w:tblGrid>${rows.join('')}</w:tbl>`;

  async function savedFlags(bytes: Uint8Array) {
    const parsed = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
    const table = parsed.package.document.content.find((block) => block.type === 'table');
    if (table?.type !== 'table') throw new Error('table missing');
    return table.rows.map(({ formatting }) => [formatting?.header, formatting?.cantSplit]);
  }

  it('keeps untouched rows with the flags on, off and absent', async () => {
    const rows = [
      row('<w:trPr><w:tblHeader/></w:trPr>', 'Header on'),
      row('<w:trPr><w:tblHeader w:val="0"/></w:trPr>', 'Header off'),
      row('', 'Absent'),
      row('<w:trPr><w:cantSplit/></w:trPr>', 'Cant split on'),
      row('<w:trPr><w:cantSplit w:val="0"/></w:trPr>', 'Cant split off'),
    ];
    const session = await opened(docx(flagTable(rows) + paragraph('Tail')));
    try {
      const saved = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
      for (const source of rows) expect(xml).toContain(source);
      expect(await savedFlags(saved.bytes)).toEqual([
        [true, undefined],
        [false, undefined],
        [undefined, undefined],
        [undefined, true],
        [undefined, false],
      ]);
    } finally {
      session.destroy();
    }
  });

  it('keeps the flags off on a row whose height changes', async () => {
    const off = '<w:trPr><w:cantSplit w:val="0"/><w:tblHeader w:val="0"/></w:trPr>';
    const rows = [
      row(off, 'Changed'),
      row('<w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>', 'On'),
      row('', 'Absent'),
      row(off, 'Untouched off'),
    ];
    const session = await opened(docx(flagTable(rows) + paragraph('Tail')));
    try {
      session.setRowHeight({ story: 'body', tableIndex: 0, row: 0, column: 0 }, 720, 'exact');
      const saved = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
      const savedRows = xml.match(/<w:tr\b[\s\S]*?<\/w:tr>/g)!;
      expect(savedRows).toHaveLength(4);
      expect(savedRows[0]).toContain('<w:trHeight w:val="720" w:hRule="exact"/>');
      expect(savedRows[0]).toContain('<w:cantSplit w:val="0"/>');
      expect(savedRows[0]).toContain('<w:tblHeader w:val="0"/>');
      expect(savedRows.slice(1)).toEqual(rows.slice(1));
      expect(await savedFlags(saved.bytes)).toEqual([
        [false, false],
        [true, true],
        [undefined, undefined],
        [false, false],
      ]);
    } finally {
      session.destroy();
    }
  });

  for (const [name, total, grid, heading] of [
    ['added', 8000, [2000, 2000, 2000, 2000], 6000], ['deleted', 4000, [2000, 2000], 2000]] as const) {
    it(`saves the widths of a table with a column ${name} under a heading`, async () => {
      const wide = (width: number, span = '') => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${span}</w:tcPr><w:p/></w:tc>`;
      const session = await opened(docx('<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>' +
        `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid><w:tr>${wide(4000, '<w:gridSpan w:val="2"/>')}${wide(2000)}</w:tr>` +
        `<w:tr>${wide(2000).repeat(3)}</w:tr></w:tbl>${paragraph('Tail')}`));
      try {
        const at = { story: 'body', tableIndex: 0, row: 1, column: 0 };
        if (name === 'added') session.insertColumn(at, 'right');
        else session.deleteColumn({ anchor: at, head: at });
        const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
        const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
        const widths = (pattern: RegExp) => [...xml.matchAll(pattern)].map((match) => Number(match[1]));
        expect([widths(/<w:tblW [^>]*w:w="(\d+)"/g), widths(/<w:gridCol w:w="(\d+)"/g), widths(/<w:tcW [^>]*w:w="(\d+)"/g).slice(0, 2)])
          .toEqual([[total], [...grid], [heading, 2000]]);
      } finally {
        session.destroy();
      }
    });
  }

  it('saves and reopens turned cell text', async () => {
    const rows = [row('', 'Turned'), row('', 'Untouched')];
    const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
    const session = await opened(docx(flagTable(rows) + paragraph('Tail')));
    let bytes: Uint8Array;
    try {
      session.setCellTextFormat({ anchor: at, head: at }, { textDirection: 'btLr' });
      bytes = (await saveYrsDocx(session, { updateModifiedDate: false })).bytes;
      const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
      const savedRows = xml.match(/<w:tr\b[\s\S]*?<\/w:tr>/g)!;
      expect(savedRows[0]).toContain('<w:textDirection w:val="btLr"/>');
      expect(savedRows[1]).toBe(rows[1]);
    } finally {
      session.destroy();
    }
    const reopened = await opened(bytes);
    try {
      reopened.setCellTextFormat({ anchor: at, head: at }, { textDirection: null });
      const cleared = await saveYrsDocx(reopened, { updateModifiedDate: false });
      expect(new TextDecoder().decode(unzipContainer(cleared.bytes)['word/document.xml'])).not.toContain('w:textDirection');
    } finally {
      reopened.destroy();
    }
  });

  it('saves and reopens the rows set to repeat', async () => {
    const rows = [
      row('', 'First'),
      row('<w:trPr><w:cantSplit/></w:trPr>', 'Second'),
      row('<w:trPr><w:tblHeader/></w:trPr>', 'Third'),
      row('', 'Untouched'),
    ];
    const session = await opened(docx(flagTable(rows) + paragraph('Tail')));
    const table = { story: 'body', tableIndex: 0 };
    let bytes: Uint8Array;
    try {
      session.setTableHeaderRows(table, 2);
      bytes = (await saveYrsDocx(session, { updateModifiedDate: false })).bytes;
      const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
      const savedRows = xml.match(/<w:tr\b[\s\S]*?<\/w:tr>/g)!;
      expect(savedRows[0]).toContain('<w:trPr><w:tblHeader/></w:trPr>');
      expect(savedRows[1]).toContain('<w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>');
      expect(savedRows[2]).not.toContain('w:tblHeader');
      expect(savedRows[3]).toBe(rows[3]);
    } finally {
      session.destroy();
    }
    const reopened = await opened(bytes);
    try {
      expect((await savedFlags(bytes)).map(([header]) => header)).toEqual([true, true, undefined, undefined]);
      reopened.setTableHeaderRows(table, 0);
      const cleared = await saveYrsDocx(reopened, { updateModifiedDate: false });
      expect((await savedFlags(cleared.bytes)).some(([header]) => header)).toBe(false);
    } finally {
      reopened.destroy();
    }
  });
});
