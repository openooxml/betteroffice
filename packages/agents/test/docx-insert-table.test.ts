import { afterEach, expect, test } from 'bun:test';
import JSZip from 'jszip';
import { openDocx, type DocumentOptions, type DocumentToolError, type DocxAgentDocument } from '../src';
import { renderDocxPage } from '../src/render';
import { editFixture, tableCell } from './fixture';

const GRID_ACCENT = '<w:style w:type="table" w:styleId="GridAccent"><w:name w:val="Grid Accent"/><w:tblPr><w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(side => `<w:${side} w:val="single" w:sz="8" w:space="0" w:color="4472C4"/>`).join('') +
  '</w:tblBorders></w:tblPr><w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr>' +
  '<w:rPr><w:b/><w:color w:val="FFEEAA"/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="4472C4"/></w:tcPr></w:tblStylePr></w:style>';

async function styledFixture() {
  const zip = await JSZip.loadAsync(await editFixture());
  zip.file('word/styles.xml', (await zip.file('word/styles.xml')!.async('string')).replace('</w:styles>', `${GRID_ACCENT}</w:styles>`));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const section = (width: number) => `<w:sectPr><w:pgSz w:w="${width}" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>`;

async function bodyFixture(body: string) {
  const zip = await JSZip.loadAsync(await editFixture());
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace(/<w:body>[\s\S]*?<\/w:body>/, `<w:body>${body}${section(12240)}</w:body>`));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const opened: DocxAgentDocument[] = [];
async function open(bytes: Uint8Array, options?: DocumentOptions) {
  const doc = await openDocx(bytes, options);
  opened.push(doc);
  return doc;
}
afterEach(() => { opened.splice(0).forEach(doc => doc.close()); });

const item = (doc: DocxAgentDocument, text: string) => doc.list({ limit: 100 }).items.find(entry => entry.text === text)!;
const documentXml = async (bytes: Uint8Array) => (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
const blocks = (xml: string) => xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>|<w:p\b[^>]*\/>|<w:p\b[^>]*>[\s\S]*?<\/w:p>/g) ?? [];
const textOf = (block: string) => [...block.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map(match => match[1]).join('|');
const tables = (xml: string) => xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) ?? [];

async function refusal(promise: Promise<unknown>): Promise<DocumentToolError> {
  try { await promise; } catch (error) { return error as DocumentToolError; }
  throw new Error('Expected the edit to be refused.');
}

test('rows and cells of a table in a locked content control are refused by the name of the lock', async () => {
  const row = (...texts: string[]) => `<w:tr>${texts.map(text => tableCell(text)).join('')}</w:tr>`;
  const held = (lock: string) => bodyFixture('<w:p><w:r><w:t>Before</w:t></w:r></w:p>' +
    `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>` +
    `${row('A', 'B')}${row('C', 'D')}</w:tbl></w:sdtContent></w:sdt><w:p><w:r><w:t>After</w:t></w:r></w:p>`);
  for (const lock of ['contentLocked', 'sdtContentLocked', 'sdtLocked']) {
    for (const op of ['insert_table_row', 'delete_table_row', 'merge_cells'] as const) {
      const doc = await open(await held(lock));
      const [first, second] = ['A', 'B'].map(text => item(doc, text).ref);
      const change = doc.edit({ version: doc.list().version, edits: [
        op === 'insert_table_row' ? { op, row: first, position: 'after', cells: ['x', 'y'] }
          : op === 'delete_table_row' ? { op, row: first } : { op, from: first, to: second },
      ] });
      if (lock === 'sdtLocked') await change;
      else expect(await refusal(change)).toMatchObject({ code: 'PROTECTED_CONTENT', message: 'This table is in a content control whose content is locked. No batch edits were applied.' });
      const [saved] = tables(await documentXml(await doc.export()));
      const [text, cells] = lock !== 'sdtLocked' ? ['A|B|C|D', 4]
        : op === 'insert_table_row' ? ['A|B|x|y|C|D', 6] : op === 'delete_table_row' ? ['C|D', 2] : ['A|B|C|D', 3];
      expect([lock, op, textOf(saved!), saved!.match(/<w:tc[ >]/g)!.length]).toEqual([lock, op, text, cells]);
    }
  }
});

test('insert_table adds a bordered full-width table after a paragraph and returns its cell refs', async () => {
  const doc = await open(await editFixture());
  const receipt = await doc.edit({
    version: doc.list().version,
    edits: [{ op: 'insert_table', after: item(doc, 'Revenue grew strongly in the third quarter.').ref, rows: [['Region', 'Q1', 'Q2'], ['North', '1.2M'], ['South', '', '0.8M']] }],
  });
  const refs = receipt.results[0].refs!;
  expect(refs.map(ref => doc.read(ref!).text)).toEqual(['Region', 'Q1', 'Q2', 'North', '1.2M', '', 'South', '', '0.8M']);
  expect(item(doc, 'North').table).toMatchObject({ row: 2, column: 1, rows: 3, columns: 3 });

  const bytes = await doc.export();
  const xml = await documentXml(bytes);
  expect(blocks(xml).map(textOf)).toEqual([
    'Quarterly report', 'Revenue grew strongly in the third quarter.', 'Region|Q1|Q2|North|1.2M|South|0.8M',
    'Obsolete remark.', 'Quarter|Revenue|Q1|1.0M', 'Closing note.',
  ]);
  const table = tables(xml)[0]!;
  expect(table).toContain('<w:tblW w:w="9360" w:type="dxa"/>');
  expect(table).toContain('<w:tblGrid><w:gridCol w:w="3120"/><w:gridCol w:w="3120"/><w:gridCol w:w="3120"/></w:tblGrid>');
  expect(table).not.toContain('<w:tblStyle');
  expect(table.match(/<w:tc>/g)).toHaveLength(9);
  expect(table.match(/<w:tcBorders>/g)).toHaveLength(9);
  expect(table).toContain('<w:top w:val="single" w:sz="4"');

  const verified = await doc.verify();
  expect(verified).toMatchObject({ reopened: true, checks: ['save', 'reopen', 'structure'] });
  const reopened = await open(bytes);
  expect(item(reopened, '0.8M').table).toMatchObject({ row: 3, column: 3, rows: 3, columns: 3 });
}, 30_000);

test('insert_table before a following table keeps a paragraph between the two tables', async () => {
  const doc = await open(await editFixture());
  await doc.edit({ version: doc.list().version, edits: [{ op: 'insert_table', after: item(doc, 'Obsolete remark.').ref, rows: [['New']] }] });
  const bytes = await doc.export();
  expect(blocks(await documentXml(bytes)).map(textOf)).toEqual([
    'Quarterly report', 'Revenue grew strongly in the third quarter.', 'Obsolete remark.', 'New', '', 'Quarter|Revenue|Q1|1.0M', 'Closing note.',
  ]);
  const reopened = await open(bytes);
  expect(item(reopened, 'New').table).toMatchObject({ rows: 1, columns: 1 });
  expect(item(reopened, 'Q1').table).toMatchObject({ index: 2 });
}, 30_000);

test('insert_table applies a table style by name with its header row look', async () => {
  const doc = await open(await styledFixture());
  await doc.edit({
    version: doc.list().version,
    edits: [{ op: 'insert_table', after: item(doc, 'Revenue grew strongly in the third quarter.').ref, rows: [['Name', 'Role'], ['Ada', 'Engineer']], style: 'Grid Accent' }],
  });
  const bytes = await doc.export();
  const table = tables(await documentXml(bytes))[0]!;
  expect(table).toContain('<w:tblStyle w:val="GridAccent"/>');
  expect(table).toContain('<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>');
  expect(table).not.toContain('<w:tcBorders>');
  expect((await doc.verify()).reopened).toBe(true);

  const reopened = await open(bytes);
  const header = reopened.session.storySegments(item(reopened, 'Name').story!)
    .find(segment => segment.kind === 'text' && segment.text === 'Name')!;
  expect(header.attributes).toMatchObject({ bold: true });
}, 30_000);

test('insert_table renders its styled header the same before and after reopening', async () => {
  const options = { renderer: renderDocxPage };
  const doc = await open(await styledFixture(), options);
  await doc.edit({
    version: doc.list().version,
    edits: [{ op: 'insert_table', after: item(doc, 'Revenue grew strongly in the third quarter.').ref, rows: [['Name', 'Role'], ['Ada', 'Engineer']], style: 'Grid Accent' }],
  });
  const live = await doc.render(1);
  const bytes = await doc.export();
  const table = tables(await documentXml(bytes))[0]!;
  expect(table).not.toMatch(/<w:(?:b|color|jc)\b/);

  const reopened = await open(bytes, options);
  const header = reopened.session.storySegments(item(reopened, 'Name').story!)
    .find(segment => segment.kind === 'text' && segment.text === 'Name')!;
  expect(header.attributes).toMatchObject({ bold: true, textColor: { rgb: 'FFEEAA' } });
  const saved = await reopened.render(1);
  expect(Buffer.from(live.png).equals(Buffer.from(saved.png))).toBe(true);
}, 30_000);

const BANDED_COLOR = '<w:style w:type="table" w:styleId="BandedColor"><w:name w:val="Banded Color"/>' +
  '<w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="C00000"/></w:rPr></w:tblStylePr>' +
  '<w:tblStylePr w:type="band1Horz"><w:rPr><w:color w:val="2E75B6"/></w:rPr></w:tblStylePr></w:style>';

test('insert_table under a bold Normal style renders the same before and after reopening', async () => {
  const zip = await JSZip.loadAsync(await editFixture());
  const styles = (await zip.file('word/styles.xml')!.async('string'))
    .replace('<w:name w:val="Normal"/></w:style>', '<w:name w:val="Normal"/><w:rPr><w:b/></w:rPr></w:style>')
    .replace('</w:styles>', `${BANDED_COLOR}</w:styles>`);
  expect(styles).toContain('<w:name w:val="Normal"/><w:rPr><w:b/></w:rPr></w:style>');
  zip.file('word/styles.xml', styles);
  const options = { renderer: renderDocxPage };
  const doc = await open(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), options);
  await doc.edit({
    version: doc.list().version,
    edits: [{ op: 'insert_table', after: item(doc, 'Revenue grew strongly in the third quarter.').ref, rows: [['Name', 'Role'], ['Ada', 'Engineer'], ['Grace', 'Admiral']], style: 'Banded Color' }],
  });
  const live = await doc.render(1);
  const reopened = await open(await doc.export(), options);
  const saved = await reopened.render(1);
  expect(Buffer.from(live.png).equals(Buffer.from(saved.png))).toBe(true);
}, 30_000);

test('insert_table refuses a table style the document does not define and leaves the document unchanged', async () => {
  const doc = await open(await styledFixture());
  const version = doc.list().version;
  const error = await refusal(doc.edit({
    version,
    edits: [{ op: 'insert_table', after: item(doc, 'Revenue grew strongly in the third quarter.').ref, rows: [['x']], style: 'Missing Grid' }],
  }));
  expect(error.code).toBe('UNKNOWN_STYLE');
  expect(error.message).toContain('Table style "Missing Grid" is not defined');
  expect(error.details).toMatchObject({ validStyles: expect.arrayContaining(['GridAccent']) });
  expect(doc.list().version).toBe(version);
  expect(tables(await documentXml(await doc.export()))).toHaveLength(1);
}, 30_000);

test('insert_table refs can be targeted by a following insert_table_row', async () => {
  const doc = await open(await editFixture());
  const receipt = await doc.edit({
    version: doc.list().version,
    edits: [{ op: 'insert_table', after: item(doc, 'Quarterly report').ref, rows: [['A', 'B'], ['1', '2']] }],
  });
  const last = receipt.results[0].refs!.at(-1)!;
  await doc.edit({ version: receipt.version, edits: [{ op: 'insert_table_row', row: last, position: 'after', cells: ['3', '4'] }] });
  const bytes = await doc.export();
  expect(textOf(tables(await documentXml(bytes))[0]!)).toBe('A|B|1|2|3|4');
  const reopened = await open(bytes);
  expect(item(reopened, '4').table).toMatchObject({ row: 3, column: 2, rows: 3, columns: 2 });
}, 30_000);

test('insert_table refuses an anchor inside a table cell', async () => {
  const doc = await open(await editFixture());
  const error = await refusal(doc.edit({ version: doc.list().version, edits: [{ op: 'insert_table', after: item(doc, 'Q1').ref, rows: [['x']] }] }));
  expect(error.code).toBe('UNSUPPORTED_TARGET');
}, 30_000);

test('insert_table after a paragraph that follows a table keeps that paragraph whole', async () => {
  const doc = await open(await editFixture());
  const closing = doc.list({ limit: 100 }).items.find(entry => entry.text.endsWith('Closing note.'))!;
  const receipt = await doc.edit({ version: doc.list().version, edits: [{ op: 'insert_table', after: closing.ref, rows: [['Last']] }] });
  expect(doc.read(closing.ref).text.endsWith('Closing note.')).toBe(true);
  expect(doc.read(receipt.results[0].refs![0]!).text).toBe('Last');
  const bytes = await doc.export();
  expect(blocks(await documentXml(bytes)).map(textOf).slice(-4)).toEqual(['Quarter|Revenue|Q1|1.0M', 'Closing note.', 'Last', '']);
  expect((await doc.verify()).reopened).toBe(true);
}, 30_000);

test('insert_table refuses trailing page and column breaks and leaves the document unchanged', async () => {
  for (const kind of ['page', 'column']) {
    const br = `<w:br w:type="${kind}"/>`;
    const anchor = `<w:p><w:r><w:t>Anchor</w:t>${br}</w:r></w:p>`;
    for (const following of ['', '<w:p><w:r><w:t>Following</w:t></w:r></w:p>']) {
      const doc = await open(await bodyFixture(anchor + following));
      const before = await documentXml(await doc.export());
      const version = doc.list().version;
      const error = await refusal(doc.edit({
        version,
        edits: [{ op: 'insert_table', after: item(doc, 'Anchor').ref, rows: [['New']] }],
      }));

      expect(error.code).toBe('UNSUPPORTED_TARGET');
      expect(error.message).toContain('page or column break');
      expect(doc.list().version).toBe(version);
      expect(await documentXml(await doc.export())).toBe(before);
    }
  }
}, 30_000);

test('insert_table reuses a following paragraph that starts with an inline field', async () => {
  const doc = await open(await bodyFixture(
    '<w:p><w:r><w:t>Anchor</w:t></w:r></w:p>' +
    '<w:p><w:fldSimple w:instr="DATE"><w:r><w:t>2026</w:t></w:r></w:fldSimple></w:p>',
  ));
  await doc.edit({ version: doc.list().version, edits: [{ op: 'insert_table', after: item(doc, 'Anchor').ref, rows: [['New']] }] });

  const saved = blocks(await documentXml(await doc.export()));
  expect(saved.map(textOf)).toEqual(['Anchor', 'New', '2026']);
  expect(saved[2]).toContain('<w:fldSimple w:instr="DATE"');
}, 30_000);

test('insert_table takes the text width a set_section earlier in the batch leaves', async () => {
  const doc = await open(await editFixture());
  await doc.edit({
    version: doc.list().version,
    edits: [
      { op: 'set_section', section: 1, margins: { left: 720, right: 720 } },
      { op: 'insert_table', after: item(doc, 'Quarterly report').ref, rows: [['a', 'b']] },
    ],
  });
  const table = tables(await documentXml(await doc.export()))[0]!;
  expect(table).toContain('<w:tblW w:w="10800" w:type="dxa"/>');
  expect(table).toContain('<w:gridCol w:w="5400"/><w:gridCol w:w="5400"/>');
}, 30_000);

test('insert_table saves the table after an empty body anchor', async () => {
  const anchor = '<w:p><w:pPr><w:jc w:val="center"/></w:pPr></w:p>';
  const existing = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${tableCell('Existing')}</w:tr></w:tbl><w:p><w:r><w:t>After</w:t></w:r></w:p>`;
  for (const following of ['', existing]) {
    const doc = await open(await bodyFixture(anchor + following));
    const { version, items: [first] } = doc.list({ story: 'body' });
    await doc.edit({ version, edits: [{ op: 'insert_table', after: first!.ref, rows: [['New']] }] });

    const saved = blocks(await documentXml(await doc.export()));
    expect(saved.map(textOf)).toEqual(following ? ['', 'New', '', 'Existing', 'After'] : ['', 'New', '']);
    expect(saved[0]).toContain('<w:jc w:val="center"');
  }
}, 30_000);

test('insert_table saves the middle section width at its start and within it', async () => {
  const doc = await open(await bodyFixture(
    `<w:p><w:pPr>${section(8640)}</w:pPr><w:r><w:t>Section end</w:t></w:r></w:p>` +
    '<w:p><w:r><w:t>Middle anchor</w:t></w:r></w:p>' +
    `<w:p><w:pPr>${section(13680)}</w:pPr><w:r><w:t>Middle end</w:t></w:r></w:p>` +
    '<w:p><w:r><w:t>Final section</w:t></w:r></w:p>',
  ));
  await doc.edit({ version: doc.list().version, edits: [
    { op: 'insert_table', after: item(doc, 'Section end').ref, rows: [['A', 'B']] },
    { op: 'insert_table', after: item(doc, 'Middle anchor').ref, rows: [['C', 'D']] },
  ] });

  const saved = blocks(await documentXml(await doc.export()));
  expect(saved.map(textOf)).toEqual(['Section end', 'A|B', 'Middle anchor', 'C|D', 'Middle end', 'Final section']);
  expect(saved[0]).toContain('<w:sectPr>');
  for (const table of [saved[1], saved[3]]) {
    expect(table).toContain('<w:tblW w:w="10800" w:type="dxa"/>');
    expect(table).toContain('<w:gridCol w:w="5400"/><w:gridCol w:w="5400"/>');
  }
}, 30_000);

test('insert_table rejects Unicode line and paragraph separators before applying the batch', async () => {
  const doc = await open(await bodyFixture('<w:p><w:r><w:t>Anchor</w:t></w:r></w:p>'));
  const before = await documentXml(await doc.export());
  const version = doc.list().version;
  const after = item(doc, 'Anchor').ref;
  for (const separator of ['\u2028', '\u2029']) {
    const error = await refusal(doc.edit({ version, edits: [
      { op: 'insert_table', after, rows: [['Valid first edit']] },
      { op: 'insert_table', after, rows: [[`a${separator}b`]] },
    ] }));
    expect(error.code).toBe('INVALID_ARGUMENT');
    expect(error.message).toContain('one line of plain text');
    expect(error.details).toMatchObject({ failedIndex: 1 });
  }
  expect(await documentXml(await doc.export())).toBe(before);
}, 30_000);

test('insert_table refuses XML-invalid cell text and leaves the saved batch unchanged', async () => {
  const doc = await open(await editFixture());
  const before = await documentXml(await doc.export());
  const version = doc.list().version;
  const after = item(doc, 'Quarterly report').ref;
  const errors: DocumentToolError[] = [];
  for (const invalid of ['\u0000', '\u0008', '\u001f', '\ufffe', '\uffff', '\ud800']) {
    errors.push(await refusal(doc.edit({ version, edits: [
      { op: 'insert_table', after, rows: [['Valid first edit']] },
      { op: 'insert_table', after, rows: [['Valid cell', `Invalid ${invalid}`]] },
    ] })));
  }
  errors.push(await refusal(doc.edit({ version, edits: [
    { op: 'insert_table', after, rows: [['Valid first edit']] },
    { op: 'insert_table_row', row: item(doc, 'Q1').ref, position: 'after', cells: ['Valid cell', '\uffff'] },
  ] })));

  expect(await documentXml(await doc.export())).toBe(before);
  expect(doc.list().version).toBe(version);
  for (const error of errors) {
    expect(error.code).toBe('INVALID_ARGUMENT');
    expect(error.message).toContain('valid XML 1.0 characters');
    expect(error.details).toMatchObject({ failedIndex: 1 });
  }
}, 30_000);
