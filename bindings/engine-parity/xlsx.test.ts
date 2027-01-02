import { beforeAll, describe, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import JSZip from 'jszip';
import { testPicture } from '../../packages/xlsx/src/testPicture';
import initWasm, * as wasmXlsx from '../../packages/xlsx/src/wasm/generated/xlsx_wasm.js';
import initPreflight, { font_preflight as wasmFontPreflight } from '../../packages/xlsx/src/wasm/generated/preflight/xlsx_preflight.js';
import { FORMATS, parseSurface } from '../../scripts/check-engine-surface';
import {
  coverageProblems,
  defineRow,
  generatedTokens,
  oneEngineExports,
  oneEngineProblems,
  printParityCounts,
  rowName,
  runKnownDifference,
  runRow,
  surfaceMethods,
  ZipReturn,
  type EngineHandle,
  type Exclusion,
  type KnownDifference,
  type OneEngineOnly,
  type Row,
} from './harness';

type XlsxEngine = typeof wasmXlsx & { font_preflight: typeof wasmFontPreflight };
type Doc = wasmXlsx.XlsxDocument;
type Builder = wasmXlsx.XlsxSnapshotBuilder;

interface Xlsx {
  engine: XlsxEngine;
  doc: Doc;
}

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument';
const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006';
const MAIN_PART = 'xl/workbook.xml';
const CONTEXT = JSON.stringify({ nowSerial: 45000.75, randSeed: 42 });
const CLIENT = 4321;
const VIEWPORT = JSON.stringify({ x: 0, y: 0, width: 800, height: 400 });
const METRICS = { dpi: 96, maxDigitWidth: 7, defaultRowHeightPt: 15, fontSizePt: 11, fontFamily: 'Calibri', fontAscent: 9, fontDescent: 3 };
const at = (a1: string, sheetId = 'sheet:0') => ({ sheetId, range: { kind: 'a1', a1 } });

const rels = (entries: [string, string, string][]) =>
  `<Relationships xmlns="${PKG_REL}">${entries.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
const text = (ref: string, value: string, style = '') => `<c r="${ref}" t="inlineStr"${style}><is><t>${value}</t></is></c>`;

const DATA_SHEET = `<worksheet xmlns="${MAIN}" xmlns:r="${REL}">` +
  '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
  '<sheetData>' +
  `<row r="1">${text('A1', 'Item', ' s="1"')}${text('B1', 'Qty', ' s="1"')}${text('C1', 'Total', ' s="1"')}</row>` +
  `<row r="2">${text('A2', 'Apples')}<c r="B2"><v>3</v></c><c r="C2"><f>B2*2</f><v>6</v></c></row>` +
  `<row r="3">${text('A3', 'Pears')}<c r="B3"><v>4</v></c><c r="C3"><f>SUM(Quantities)</f><v>7</v></c></row>` +
  `<row r="5">${text('A5', 'Merged heading')}</row>` +
  '</sheetData><mergeCells count="1"><mergeCell ref="A5:C5"/></mergeCells><drawing r:id="rIdDrawing"/></worksheet>';

const CHART = `<c:chartSpace xmlns:c="${DRAWING}/chart" xmlns:a="${DRAWING}/main" xmlns:r="${REL}"><c:chart>` +
  '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Quantities</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>' +
  '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
  '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Data!$B$1</c:f></c:strRef></c:tx>' +
  '<c:cat><c:strRef><c:f>Data!$A$2:$A$3</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$2:$B$3</c:f></c:numRef></c:val></c:ser>' +
  '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
  '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>' +
  '</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>';

const ANCHOR = `<xdr:wsDr xmlns:xdr="${DRAWING}/spreadsheetDrawing" xmlns:a="${DRAWING}/main" xmlns:c="${DRAWING}/chart" xmlns:r="${REL}"><xdr:twoCellAnchor>` +
  '<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
  '<xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
  '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
  '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
  `<a:graphic><a:graphicData uri="${DRAWING}/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;

const STYLES = `<styleSheet xmlns="${MAIN}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>` +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>';

async function buildFixture(replaced: Record<string, string> = {}): Promise<Uint8Array> {
  const zip = new JSZip();
  const date = new Date('2024-01-01T00:00:00Z');
  const override = (part: string, type: string) => `<Override PartName="/${part}" ContentType="${OFFICE}.${type}"/>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      override(MAIN_PART, 'spreadsheetml.sheet.main+xml') + override('xl/worksheets/sheet1.xml', 'spreadsheetml.worksheet+xml') +
      override('xl/worksheets/sheet2.xml', 'spreadsheetml.worksheet+xml') + override('xl/styles.xml', 'spreadsheetml.styles+xml') +
      override('xl/comments1.xml', 'spreadsheetml.comments+xml') + override('xl/drawings/drawing1.xml', 'drawing+xml') +
      override('xl/charts/chart1.xml', 'drawingml.chart+xml') + '</Types>',
    '_rels/.rels': rels([['rId1', 'officeDocument', MAIN_PART]]),
    [MAIN_PART]: `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Notes" sheetId="2" r:id="rId2"/></sheets>` +
      '<definedNames><definedName name="Quantities">Data!$B$2:$B$3</definedName></definedNames></workbook>',
    'xl/_rels/workbook.xml.rels': rels([['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'worksheet', 'worksheets/sheet2.xml'], ['rId3', 'styles', 'styles.xml']]),
    'xl/styles.xml': STYLES,
    'xl/worksheets/sheet1.xml': DATA_SHEET,
    'xl/worksheets/_rels/sheet1.xml.rels': rels([['rIdDrawing', 'drawing', '../drawings/drawing1.xml'], ['rIdComments', 'comments', '../comments1.xml']]),
    'xl/worksheets/sheet2.xml': `<worksheet xmlns="${MAIN}"><sheetData><row r="1">${text('A1', 'Second sheet')}</row></sheetData></worksheet>`,
    'xl/comments1.xml': `<comments xmlns="${MAIN}"><authors><author>Parity</author></authors><commentList><comment ref="B2" authorId="0"><text><r><t>Seeded comment</t></r></text></comment></commentList></comments>`,
    'xl/drawings/drawing1.xml': ANCHOR,
    'xl/drawings/_rels/drawing1.xml.rels': rels([['rIdChart', 'chart', '../charts/chart1.xml']]),
    'xl/charts/chart1.xml': CHART,
  };
  for (const [name, content] of Object.entries({ ...parts, ...replaced })) zip.file(name, content, { date });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

async function buildConditionalFixture(): Promise<Uint8Array> {
  const zip = new JSZip();
  const date = new Date('2024-01-01T00:00:00Z');
  const rows = Array.from({ length: 2000 }, (_, index) => {
    const row = index + 1;
    return `<row r="${row}">${[...'ABCDEFGHIJ'].map((col) => `<c r="${col}${row}"><v>${row}</v></c>`).join('')}</row>`;
  }).join('');
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/${MAIN_PART}" ContentType="${OFFICE}.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${OFFICE}.spreadsheetml.worksheet+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="${OFFICE}.spreadsheetml.styles+xml"/></Types>`,
    '_rels/.rels': rels([['rId1', 'officeDocument', MAIN_PART]]),
    [MAIN_PART]: `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': rels([['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'styles', 'styles.xml']]),
    'xl/styles.xml': `<styleSheet xmlns="${MAIN}"><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><sheetData>${rows}</sheetData><conditionalFormatting sqref="A1:J2000">` +
      '<cfRule type="expression" dxfId="0" priority="1"><formula>AND(MOD(A1,3)=0,SUM(A$1:A$2000)&gt;0)</formula></cfRule></conditionalFormatting></worksheet>',
  };
  for (const [name, content] of Object.entries(parts)) zip.file(name, content, { date });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const ACCOUNTING ='_-* #,##0_-;\\-* #,##0_-;_-* &quot;-&quot;_-;_-@_-';
const EAST_ASIAN_DATE = 'yyyy&quot;年&quot;m&quot;月&quot;d&quot;日&quot;';

// The fixture with `code` declared under `id`, and the Notes sheet's A1 down holding `values` in an xf that points at it.
const declaredFormat = (id: number, code: string, values: number[]) => buildFixture({
  'xl/styles.xml': STYLES.replace('<fonts', `<numFmts count="1"><numFmt numFmtId="${id}" formatCode="${code}"/></numFmts><fonts`)
    .replace('<cellXfs count="2">', '<cellXfs count="3">')
    .replace('</cellXfs>', `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>`),
  'xl/worksheets/sheet2.xml': `<worksheet xmlns="${MAIN}"><sheetData>${values.map((value, row) => `<row r="${row + 1}"><c r="A${row + 1}" s="2"><v>${value}</v></c></row>`).join('')}</sheetData></worksheet>`,
});
const notesCells = (doc: Doc, rows: number) =>
  (JSON.parse(doc.readCellsJson(json({ ranges: [at(`A1:A${rows}`, 'sheet:1')] }))) as { ranges: { cells: { displayText: string }[][] }[] })
    .ranges[0]!.cells.map((row) => row[0]!.displayText);
const notesText = (engine: XlsxEngine, bytes: Uint8Array, rows: number) => scoped(engine.XlsxDocument.open(bytes), (doc) => notesCells(doc, rows));
// The Notes sheet's A1 down as `engine` shows it once it has restored the peer snapshot `chunks`.
const restoredNotesText = (engine: XlsxEngine, chunks: Uint8Array[], rows: number) => {
  const builder = new engine.XlsxSnapshotBuilder();
  let consumed = false;
  try {
    for (const chunk of chunks) builder.push(chunk);
    advanceUntilReady(builder);
    consumed = true;
    return scoped(builder.finish(), (doc) => notesCells(doc, rows));
  } finally {
    if (!consumed) builder.free();
  }
};

async function buildProtectedFixture(source: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(source);
  const date = new Date('2024-01-01T00:00:00Z');
  const unlocked = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>';
  zip.file('xl/styles.xml', STYLES.replace('<cellXfs count="2">', '<cellXfs count="3">').replace('</cellXfs>', `${unlocked}</cellXfs>`), { date });
  const sheet = DATA_SHEET.replace('<row r="5">', '<row r="4"><c r="B4" s="2"><v>1</v></c></row><row r="5">').replace('</sheetData>', '</sheetData><sheetProtection sheet="1"/>');
  zip.file('xl/worksheets/sheet1.xml', sheet, { date });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const RICH_SHEET = `<worksheet xmlns="${MAIN}"><sheetData>` +
  '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="inlineStr"><is><r><rPr><b/><color rgb="FFFF0000"/></rPr><t>Inline</t></r>' +
  '<r><t xml:space="preserve"> text</t></r></is></c></row>' +
  '<row r="2" ht="150" customHeight="1"><c r="A2" s="2" t="s"><v>1</v></c></row></sheetData></worksheet>';
const RICH_STRINGS = `<sst xmlns="${MAIN}" count="2" uniqueCount="2">` +
  '<si><r><rPr><b/><i/><sz val="14"/><rFont val="Cambria"/></rPr><t>Ab</t></r>' +
  '<r><rPr><u val="double"/><color rgb="FF0000FF"/></rPr><t xml:space="preserve"> 中</t></r>' +
  '<r><rPr><vertAlign val="superscript"/></rPr><t>😀</t></r></si>' +
  '<si><r><rPr><b/></rPr><t xml:space="preserve">Wrapped </t></r><r><rPr><sz val="20"/></rPr><t>text in a narrow cell</t></r></si></sst>';

async function buildRichFixture(source: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(source);
  const date = new Date('2024-01-01T00:00:00Z');
  const wrapped = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf>';
  zip.file('xl/styles.xml', STYLES.replace('<cellXfs count="2">', '<cellXfs count="3">').replace('</cellXfs>', `${wrapped}</cellXfs>`), { date });
  zip.file('xl/worksheets/sheet1.xml', RICH_SHEET, { date });
  zip.file('xl/sharedStrings.xml', RICH_STRINGS, { date });
  const types = await zip.file('[Content_Types].xml')!.async('string');
  const strings = `<Override PartName="/xl/sharedStrings.xml" ContentType="${OFFICE}.spreadsheetml.sharedStrings+xml"/>`;
  zip.file('[Content_Types].xml', types.replace('</Types>', `${strings}</Types>`), { date });
  const workbookRels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
  const relationship = `<Relationship Id="rId4" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`;
  zip.file('xl/_rels/workbook.xml.rels', workbookRels.replace('</Relationships>', `${relationship}</Relationships>`), { date });
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const wasmEngine: XlsxEngine = { ...wasmXlsx, font_preflight: wasmFontPreflight };
const nativeEngine = createRequire(import.meta.url)('../xlsx-native/index.js') as XlsxEngine;
const ENGINES = [['wasm', wasmEngine], ['native', nativeEngine]] as const;
let fixture: Uint8Array;
let conditionalFixture: Uint8Array;
let protectedFixture: Uint8Array;
let richFixture: Uint8Array;

beforeAll(async () => {
  await initWasm({ module_or_path: readFileSync(new URL('../../packages/xlsx/src/wasm/generated/xlsx_wasm_bg.wasm', import.meta.url)) });
  await initPreflight({ module_or_path: readFileSync(new URL('../../packages/xlsx/src/wasm/generated/preflight/xlsx_preflight_bg.wasm', import.meta.url)) });
  fixture = await buildFixture();
  conditionalFixture = await buildConditionalFixture();
  protectedFixture = await buildProtectedFixture(fixture);
  richFixture = await buildRichFixture(fixture);
});

// documentVersion() is "{nonce:32 hex}-{epoch}"; the nonce is minted per open.
function versionNonce(doc: Doc): string {
  const version = doc.documentVersion();
  if (!/^[0-9a-f]{32}-\d+$/.test(version)) throw new Error(`documentVersion ${JSON.stringify(version)} is not {nonce:32 hex}-{epoch}`);
  return version.slice(0, version.lastIndexOf('-'));
}

function engineFor(engine: XlsxEngine) {
  return async (): Promise<EngineHandle<Xlsx>> => {
    const doc = engine.XlsxDocument.openWithCalculationJson(fixture, CONTEXT);
    return {
      target: { engine, doc },
      generated: () => [versionNonce(doc)],
      save: async () => doc.saveBytes(),
      free: () => doc.free(),
    };
  };
}

const makeWasm = engineFor(wasmEngine);
const makeNative = engineFor(nativeEngine);

function scoped<R>(doc: Doc, read: (doc: Doc) => R): R {
  try {
    return read(doc);
  } finally {
    doc.free();
  }
}

const json = (value: unknown) => JSON.stringify(value);
const picture = { sheet: 0, picture: 'parity-picture' };
function addPicture(doc: Doc) {
  const { bytes, ...draft } = testPicture();
  return doc.addPictureJson(json({ ...picture, at: 'B2', ...draft }), bytes);
}
const editCell = (doc: Doc, row: number, col: number, input: string) => doc.editCellJson(json({ sheet: 0, row, col, input }));
const propose = (doc: Doc) => (JSON.parse(doc.proposeJson(json({ agentId: 'parity-agent', note: 'parity', edits: [{ sheet: 0, row: 3, col: 1, input: '5' }] }))) as { id: string }).id;
const editRequest = (doc: Doc) => json({
  expectVersion: doc.documentVersion(),
  steps: [{ op: 'setFormulas', target: at('D2'), formulas: [['C2+B3']] }, { op: 'setCellInputs', target: at('A4'), inputs: [['Plums']] }],
});
const withoutNonce = (doc: Doc, values: unknown[]) => values.map((value) => generatedTokens(value, [versionNonce(doc)]));
const collab = (engine: XlsxEngine, client = CLIENT) => engine.XlsxDocument.openCollaborative(fixture, client);
const editedCollab = (engine: XlsxEngine) => {
  const doc = collab(engine);
  editCell(doc, 1, 1, '12');
  return doc;
};
const ADOPTED = '0123456789abcdef0123456789abcdef-7';
const otherEngine = (engine: XlsxEngine) => (engine === wasmEngine ? nativeEngine : wasmEngine);
const hydratedReads = (doc: Doc) => [doc.sheetInfoJson(), doc.readCellsJson(json({ ranges: [at('A1:C5')] })), doc.documentVersion()];
const hydrationNonce = (doc: Doc) => (JSON.parse(doc.peerHydrationJson()) as { workbook: { version_nonce: string } }).workbook.version_nonce;
const hydratedState = (doc: Doc) => [...hydratedReads(doc), doc.peerHydrationJson()];
const fontFixture = (name: string) => new Uint8Array(readFileSync(new URL(`../../crates/betteroffice-fonts/tests/fixtures/${name}`, import.meta.url)));
const drainAll = (doc: Doc) => {
  const events: Uint8Array[] = [];
  for (let event = doc.drainUpdateEvent(); event.byteLength > 0; event = doc.drainUpdateEvent()) events.push(event);
  return events;
};

const SNAPSHOT_BUDGET = [256, 16 * 1024] as const;
const ADVANCE_BUDGET = [256, 64 * 1024 * 1024] as const;
const SNAPSHOT_KINDS = ['', 'Header', 'AuthorityBase', 'Yrs', 'Model', 'Cells', 'Preserved', 'Facts', 'Source', 'End'];
// snapshot/assembly.rs:248 mints a snapshot id per begin and frames it into every chunk; snapshot/header.rs
// writes the open's version nonce and its yrs client id and guid; the End chunk is a digest over all of them.
const SNAPSHOT_RANDOM_FIELDS: Record<string, readonly string[]> = {
  Header: ['client id', 'guid', 'header snapshot id', 'snapshot id', 'version nonce'],
  End: ['digest', 'snapshot id'],
};
const snapshotRandomFields = (kind: string) => SNAPSHOT_RANDOM_FIELDS[kind] ?? ['snapshot id'];
const chunkKind = (chunk: Uint8Array) => SNAPSHOT_KINDS[chunk[1]!] ?? `kind ${chunk[1]}`;

interface WireField {
  name: string;
  start: number;
  end: number;
  value: number;
}

type WireValue = Uint8Array | number | string;

function snapshotFields(chunk: Uint8Array): WireField[] {
  const fields: WireField[] = [];
  let cursor = 0;
  const raw = (name: string, length: number) => {
    if (length < 0 || cursor + length > chunk.length) throw new Error(`${name} runs past the ${chunk.length} byte chunk`);
    fields.push({ name, start: cursor, end: cursor + length, value: length });
    cursor += length;
  };
  const varint = (name: string) => {
    const start = cursor;
    let value = 0;
    for (let scale = 1; ; scale *= 128) {
      const byte = chunk[cursor++];
      if (byte === undefined) throw new Error(`${name} runs past the ${chunk.length} byte chunk`);
      value += (byte & 0x7f) * scale;
      if (byte < 0x80) break;
    }
    if (cursor - start > 1 && chunk[cursor - 1] === 0) throw new Error(`${name} at ${start} is not a canonical varint`);
    fields.push({ name, start, end: cursor, value });
    return value;
  };
  raw('transport frame', 2);
  varint('transport ordinal');
  varint('snapshot id');
  const logicalOrdinal = varint('logical ordinal');
  varint('logical length');
  const offset = varint('fragment offset');
  const kind = chunkKind(chunk);
  if (kind === 'Header' && logicalOrdinal === 0 && offset === 0) {
    raw('logical frame', 2);
    varint('logical frame ordinal');
    varint('header length');
    varint('header snapshot id');
    raw('header flags', 4);
    varint('active sheet');
    const seeded = chunk[cursor] === 1;
    raw('rand seed tag', 1);
    if (seeded) varint('rand seed');
    varint('model epoch');
    raw('version nonce', varint('version nonce length'));
    varint('committed changes');
    for (const list of ['changed', 'cycle', 'limited']) {
      if (varint(`${list} cells`) !== 0) throw new Error(`the snapshot header carries ${list} cells`);
    }
    const context = chunk[cursor] === 1;
    raw('calculation context tag', 1);
    if (context) {
      const serial = chunk[cursor] === 1;
      raw('now serial tag', 1);
      if (serial) raw('now serial', 8);
    }
    varint('client id');
    raw('guid', varint('guid length'));
  } else if (kind === 'End' && offset === 0) {
    raw('logical frame', chunk.length - cursor - 32);
    raw('digest', 32);
  }
  raw('rest', chunk.length - cursor);
  return fields;
}

function snapshotValues(chunk: Uint8Array, fields: WireField[], mask: boolean): WireValue[] {
  const random = snapshotRandomFields(chunkKind(chunk));
  const width = (name: string) => fields.filter((field) => field.name === name).reduce((total, field) => total + field.end - field.start, 0);
  const counted = width('header snapshot id') + width('client id');
  const counts = new Map<string, number>(counted === 0 ? [] : [['header length', counted], ['logical length', counted + width('header length')]]);
  return fields.map(({ name, start, end, value }) => {
    if (mask && random.includes(name)) return `<random ${name}>`;
    const count = counts.get(name);
    return count === undefined ? Uint8Array.from(chunk.subarray(start, end)) : value - count;
  });
}

const sameWireValue = (left: WireValue, right: WireValue) =>
  left instanceof Uint8Array && right instanceof Uint8Array ? Buffer.from(left).equals(Buffer.from(right)) : left === right;
const maskedSnapshot = (chunks: Uint8Array[]) => chunks.map((chunk) => {
  const fields = snapshotFields(chunk);
  const values = snapshotValues(chunk, fields, true);
  return fields.map((field, position) => [field.name, values[position]]);
});
const drainSnapshot = (doc: Doc) => {
  const chunks: Uint8Array[] = [];
  for (let chunk = doc.nextPeerSnapshotChunk(); chunk !== undefined; chunk = doc.nextPeerSnapshotChunk()) {
    if (chunks.length === 10_000) throw new Error('the peer snapshot did not end within 10000 chunks');
    chunks.push(Uint8Array.from(chunk));
  }
  return chunks;
};
const snapshotChain = (doc: Doc) => {
  doc.beginPeerSnapshot(...SNAPSHOT_BUDGET);
  return drainSnapshot(doc);
};
const advanceUntilReady = (builder: Builder) => {
  const results: boolean[] = [];
  while (results.at(-1) !== true) {
    if (results.length === 1_000) throw new Error('the snapshot builder was not ready after 1000 advances');
    results.push(builder.advance(...ADVANCE_BUDGET));
  }
  return results;
};
const withBuilder = <R>(engine: XlsxEngine, use: (builder: Builder) => R): R => {
  const builder = new engine.XlsxSnapshotBuilder();
  try {
    return use(builder);
  } finally {
    builder.free();
  }
};
const rebuild = (engine: XlsxEngine, chunks: Uint8Array[]) => {
  const builder = new engine.XlsxSnapshotBuilder();
  let consumed = false;
  try {
    const pushed = chunks.map((chunk) => builder.push(chunk));
    const advanced = advanceUntilReady(builder);
    consumed = true;
    return { pushed, advanced, reads: scoped(builder.finish(), hydratedState) };
  } finally {
    if (!consumed) builder.free();
  }
};

const CHECKPOINT_SEQ = 3;
// authority.rs:1220-1231 restores a checkpoint under a fresh Doc::new() client, never the checkpoint's own.
const recoveredClientShape = (client: number) => ({ type: typeof client, safeInteger: Number.isSafeInteger(client), sourceClient: client === CLIENT });
// workbook/recovery.rs:716-740 writes the 8 byte magic and the codec byte, then a digest over everything after it.
const RECOVERY_DIGEST = { name: 'digest', offset: 9, length: 32 };
/** A checkpoint holds the clock of the last calculation, so those that are compared are opened at one time. */
const atOneTime = <T>(open: () => T): T => {
  const clock = spyOn(Date, 'now').mockReturnValue(Date.UTC(2026, 0, 2, 12));
  try { return open(); } finally { clock.mockRestore(); }
};
const recoveryRandomRanges = (bytes: Uint8Array, nonce: string) => {
  const buffer = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const offset = buffer.indexOf(nonce);
  if (offset < 0 || buffer.indexOf(nonce, offset + 1) >= 0) throw new Error(`version nonce ${nonce} is not in the checkpoint exactly once`);
  return [RECOVERY_DIGEST, { name: 'version nonce', offset, length: nonce.length }];
};
const maskedBytes = (bytes: Uint8Array, ranges: { name: string; offset: number; length: number }[]) => {
  const parts: (Uint8Array | string)[] = [];
  let cursor = 0;
  for (const { name, offset, length } of [...ranges].sort((left, right) => left.offset - right.offset)) {
    parts.push(Uint8Array.from(bytes.subarray(cursor, offset)), `<random ${name}>`);
    cursor = offset + length;
  }
  parts.push(Uint8Array.from(bytes.subarray(cursor)));
  return parts;
};
const differingRanges = (left: Uint8Array, right: Uint8Array) => {
  const ranges: { offset: number; length: number }[] = [];
  left.forEach((byte, offset) => {
    if (byte === right[offset]) return;
    const last = ranges.at(-1);
    if (last && last.offset + last.length === offset) last.length += 1;
    else ranges.push({ offset, length: 1 });
  });
  return ranges;
};

const rows: Row<Xlsx>[] = [
  { method: 'XlsxDocument.open', call: ({ engine }) => scoped(engine.XlsxDocument.open(fixture), (d) => [d.sheetInfoJson(), d.saveWarningsJson()]) },
  {
    method: 'XlsxDocument.openWithCalculationJson',
    call: ({ engine }) => scoped(engine.XlsxDocument.openWithCalculationJson(fixture, CONTEXT), (d) => [d.sheetInfoJson(), d.calculationStatusJson()]),
  },
  {
    method: 'XlsxDocument.openRecalculatingStale',
    call: ({ engine }) => scoped(engine.XlsxDocument.openRecalculatingStale(fixture, CONTEXT), (d) => [d.sheetInfoJson(), d.calculationStatusJson()]),
  },
  { method: 'XlsxDocument.openCollaborative', call: ({ engine }) => scoped(engine.XlsxDocument.openCollaborative(fixture, CLIENT), (d) => d.sheetInfoJson()) },
  {
    method: 'XlsxDocument.openCollaborative',
    name: 'XlsxDocument.openCollaborative (client 0)',
    throws: { name: 'string', reason: 'a client id must be positive' },
    call: ({ engine }) => engine.XlsxDocument.openCollaborative(fixture, 0),
  },
  defineRow({
    method: 'XlsxDocument.openRecoveryCheckpoint',
    setup: ({ doc }: Xlsx) => {
      editCell(doc, 6, 0, 'checkpointed');
      return doc.recoveryCheckpoint(0);
    },
    call: ({ engine }, checkpoint) => scoped(engine.XlsxDocument.openRecoveryCheckpoint(checkpoint, 0), (d) => [d.sheetInfoJson(), d.cellJson(json({ sheet: 0, row: 6, col: 0 }))]),
  }),
  {
    method: 'XlsxDocument.openRecoveryCheckpoint',
    name: 'XlsxDocument.openRecoveryCheckpoint (empty)',
    throws: { name: 'Error', reason: 'empty bytes are not a checkpoint' },
    call: ({ engine }) => engine.XlsxDocument.openRecoveryCheckpoint(new Uint8Array(), 0),
  },
  {
    method: 'XlsxDocument.openRecoveryCheckpoint',
    name: 'XlsxDocument.openRecoveryCheckpoint (checkpoint from the other engine)',
    call: ({ engine }) => {
      const { checkpoint, nonce } = scoped(editedCollab(otherEngine(engine)), (d) => ({ checkpoint: d.recoveryCheckpoint(CHECKPOINT_SEQ), nonce: versionNonce(d) }));
      return scoped(engine.XlsxDocument.openRecoveryCheckpoint(checkpoint, CHECKPOINT_SEQ), (d) =>
        [...hydratedReads(d).map((value) => generatedTokens(value, [nonce])), recoveredClientShape(d.clientId)]);
    },
  },
  {
    method: 'XlsxDocument.recoveryCheckpoint',
    call: ({ engine }) => scoped(atOneTime(() => collab(engine)), (d) => {
      const bytes = d.recoveryCheckpoint(CHECKPOINT_SEQ);
      return maskedBytes(bytes, recoveryRandomRanges(bytes, versionNonce(d)));
    }),
  },
  {
    method: 'XlsxDocument.recoveryCheckpoint',
    name: 'XlsxDocument.recoveryCheckpoint (history on a collaborative workbook)',
    throws: { name: 'Error', reason: 'history recovery needs a standalone workbook' },
    call: ({ engine }) => scoped(collab(engine), (d) => d.recoveryCheckpoint(CHECKPOINT_SEQ, true)),
  },
  {
    method: 'XlsxDocument.recoveryCheckpoint',
    name: 'XlsxDocument.recoveryCheckpoint (fractional sequence)',
    throws: { name: 'TypeError', reason: 'a recovery sequence must be a whole number' },
    call: ({ doc }) => doc.recoveryCheckpoint(1.5),
  },
  { method: 'XlsxDocument.clientId', call: ({ engine }) => scoped(engine.XlsxDocument.openCollaborative(fixture, CLIENT), (d) => d.clientId) },
  { method: 'XlsxDocument.encodeStateVector', call: ({ engine }) => scoped(editedCollab(engine), (d) => d.encodeStateVector()) },
  { method: 'XlsxDocument.encodeStateAsUpdate', call: ({ engine }) => scoped(editedCollab(engine), (d) => d.encodeStateAsUpdate()) },
  {
    method: 'XlsxDocument.encodeDiff',
    call: ({ engine }) => scoped(editedCollab(engine), (d) => d.encodeDiff(scoped(collab(engine, CLIENT + 1), (peer) => peer.encodeStateVector()))),
  },
  {
    method: 'XlsxDocument.applyUpdateJson',
    call: ({ engine }) => scoped(editedCollab(engine), (d) => {
      const update = scoped(collab(engine, CLIENT + 1), (peer) => {
        editCell(peer, 2, 1, '8');
        return peer.encodeDiff(d.encodeStateVector());
      });
      return withoutNonce(d, [d.applyUpdateJson(update), d.sheetInfoJson(), d.readCellsJson(json({ ranges: [at('A1:C5')] }))]);
    }),
  },
  {
    method: 'XlsxDocument.applyUpdateJson',
    name: 'XlsxDocument.applyUpdateJson refuses a standalone document',
    throws: { name: 'string', reason: 'a standalone workbook takes no collaboration updates' },
    call: ({ engine, doc }) => doc.applyUpdateJson(scoped(editedCollab(engine), (d) => d.encodeStateAsUpdate())),
  },
  {
    method: 'XlsxDocument.startUpdateObservation',
    call: ({ engine }) => scoped(collab(engine), (d) => {
      const started = d.startUpdateObservation();
      editCell(d, 1, 1, '12');
      return { started, events: drainAll(d) };
    }),
  },
  {
    method: 'XlsxDocument.drainUpdateEvent',
    call: ({ engine }) => scoped(collab(engine), (d) => {
      d.startUpdateObservation();
      editCell(d, 1, 1, '12');
      return [d.drainUpdateEvent(), d.drainUpdateEvent()];
    }),
  },
  {
    method: 'XlsxDocument.clearUpdateObservation',
    call: ({ engine }) => scoped(collab(engine), (d) => {
      d.startUpdateObservation();
      editCell(d, 1, 1, '12');
      const cleared = d.clearUpdateObservation();
      const queued = d.drainUpdateEvent();
      editCell(d, 2, 1, '8');
      return { cleared, queued, afterEdit: d.drainUpdateEvent() };
    }),
  },
  { method: 'XlsxDocument.version', call: ({ engine }) => engine.XlsxDocument.version() },
  { method: 'XlsxDocument.saveBytes', call: ({ doc }) => new ZipReturn(doc.saveBytes()) },
  { method: 'XlsxDocument.saveWarningsJson', call: ({ doc }) => doc.saveWarningsJson() },
  { method: 'XlsxDocument.sheetInfoJson', call: ({ doc }) => doc.sheetInfoJson() },
  { method: 'XlsxDocument.sheetCount', call: ({ doc }) => doc.sheetCount() },
  { method: 'XlsxDocument.sheetInfoForJson', call: ({ doc }) => doc.sheetInfoForJson(1) },
  { method: 'XlsxDocument.cellJson', call: ({ doc }) => [0, 1, 2].map((col) => doc.cellJson(json({ sheet: 0, row: 2, col }))) },
  { method: 'XlsxDocument.readCellsJson', call: ({ doc }) => doc.readCellsJson(json({ ranges: [at('A1:C5'), at('A1', 'sheet:1')] })) },
  { method: 'XlsxDocument.readSheetLayoutJson', call: ({ doc }) => [0, 1].map((sheet) =>
    doc.readSheetLayoutJson(sheet, json({ columns: 'A:D', rows: '1:5' }))) },
  { method: 'XlsxDocument.listDefinedNamesJson', call: ({ doc }) => doc.listDefinedNamesJson('{}') },
  { method: 'XlsxDocument.documentVersion', call: ({ doc }) => doc.documentVersion() },
  { method: 'XlsxDocument.peerHydrationJson', call: ({ doc }) => doc.peerHydrationJson() },
  defineRow({
    method: 'XlsxDocument.openWithPeerHydrationJson',
    setup: ({ doc }: Xlsx) => doc.peerHydrationJson(),
    call: ({ engine }, hydration) => scoped(engine.XlsxDocument.openWithPeerHydrationJson(fixture, hydration), hydratedState),
  }),
  {
    method: 'XlsxDocument.openWithPeerHydrationJson',
    name: 'XlsxDocument.openWithPeerHydrationJson (hydration from the other engine)',
    call: ({ engine }) => {
      const { hydration, nonce } = scoped(otherEngine(engine).XlsxDocument.openWithCalculationJson(fixture, CONTEXT), (d) => ({ hydration: d.peerHydrationJson(), nonce: hydrationNonce(d) }));
      return scoped(engine.XlsxDocument.openWithPeerHydrationJson(fixture, hydration), (d) => hydratedState(d).map((value) => generatedTokens(value, [nonce])));
    },
  },
  {
    method: 'XlsxDocument.beginPeerSnapshot',
    call: ({ doc }) => {
      const began = doc.beginPeerSnapshot(...SNAPSHOT_BUDGET);
      const chunks = drainSnapshot(doc);
      return { began, count: chunks.length, chunks: maskedSnapshot(chunks) };
    },
  },
  {
    method: 'XlsxDocument.beginPeerSnapshot',
    name: 'XlsxDocument.beginPeerSnapshot (empty budget)',
    throws: { name: 'Error', reason: 'a snapshot budget must be positive' },
    call: ({ doc }) => doc.beginPeerSnapshot(0, SNAPSHOT_BUDGET[1]),
  },
  {
    method: 'XlsxDocument.beginPeerSnapshot',
    name: 'XlsxDocument.beginPeerSnapshot (byte budget below framing)',
    throws: { name: 'Error', reason: 'a chunk budget under 64 bytes cannot hold the framing' },
    call: ({ doc }) => doc.beginPeerSnapshot(SNAPSHOT_BUDGET[0], 63),
  },
  defineRow({
    method: 'XlsxDocument.beginPeerSnapshot',
    name: 'XlsxDocument.beginPeerSnapshot refuses an edited workbook',
    throws: { name: 'Error', reason: 'a peer snapshot needs an unedited workbook' },
    setup: ({ doc }: Xlsx) => editCell(doc, 1, 1, '12'),
    call: ({ doc }) => doc.beginPeerSnapshot(...SNAPSHOT_BUDGET),
  }),
  {
    method: 'XlsxDocument.beginPeerSnapshot',
    name: 'XlsxDocument.beginPeerSnapshot refuses a collaborative workbook',
    throws: { name: 'Error', reason: 'a peer snapshot needs a standalone workbook' },
    call: ({ engine }) => scoped(collab(engine), (d) => d.beginPeerSnapshot(...SNAPSHOT_BUDGET)),
  },
  {
    method: 'XlsxDocument.nextPeerSnapshotChunk',
    call: ({ doc }) => {
      doc.beginPeerSnapshot(...SNAPSHOT_BUDGET);
      const abandoned = maskedSnapshot([0, 1].map(() => Uint8Array.from(doc.nextPeerSnapshotChunk()!)));
      const restarted = maskedSnapshot(snapshotChain(doc));
      return { abandoned, restarted, afterEnd: [doc.nextPeerSnapshotChunk(), doc.nextPeerSnapshotChunk()] };
    },
  },
  {
    method: 'XlsxDocument.nextPeerSnapshotChunk',
    name: 'XlsxDocument.nextPeerSnapshotChunk (no snapshot begun)',
    throws: { name: 'Error', reason: 'chunks need an active peer snapshot' },
    call: ({ doc }) => doc.nextPeerSnapshotChunk(),
  },
  {
    method: 'XlsxDocument.nextPeerSnapshotChunk',
    name: 'XlsxDocument.nextPeerSnapshotChunk refuses after an edit',
    throws: { name: 'Error', reason: 'an edit after begin changes the workbook under the snapshot' },
    call: ({ doc }) => {
      doc.beginPeerSnapshot(...SNAPSHOT_BUDGET);
      doc.nextPeerSnapshotChunk();
      editCell(doc, 1, 1, '12');
      return doc.nextPeerSnapshotChunk();
    },
  },
  {
    method: 'XlsxDocument.endPeerSnapshot',
    call: ({ doc }) => {
      doc.beginPeerSnapshot(...SNAPSHOT_BUDGET);
      doc.nextPeerSnapshotChunk();
      const ended = doc.endPeerSnapshot();
      return { ended, restarted: maskedSnapshot(snapshotChain(doc)) };
    },
  },
  {
    method: 'XlsxDocument.endPeerSnapshot',
    name: 'XlsxDocument.endPeerSnapshot then nextPeerSnapshotChunk',
    throws: { name: 'Error', reason: 'end discards the active peer snapshot' },
    call: ({ doc }) => {
      doc.beginPeerSnapshot(...SNAPSHOT_BUDGET);
      doc.nextPeerSnapshotChunk();
      doc.endPeerSnapshot();
      return doc.nextPeerSnapshotChunk();
    },
  },
  { method: 'XlsxSnapshotBuilder.push', call: ({ engine, doc }) => rebuild(engine, snapshotChain(doc)) },
  {
    method: 'XlsxSnapshotBuilder.push',
    name: 'XlsxSnapshotBuilder.push refuses a chunk out of order',
    throws: { name: 'Error', reason: 'the builder takes the chunks in the order they were made' },
    call: ({ engine, doc }) => withBuilder(engine, (builder) => builder.push(snapshotChain(doc)[1]!)),
  },
  {
    method: 'XlsxSnapshotBuilder.advance',
    call: ({ engine, doc }) => {
      const chunks = snapshotChain(doc);
      return withBuilder(engine, (builder) => {
        for (const chunk of chunks) builder.push(chunk);
        const advanced = advanceUntilReady(builder);
        return { advanced, afterReady: builder.advance(...ADVANCE_BUDGET) };
      });
    },
  },
  {
    method: 'XlsxSnapshotBuilder.advance',
    name: 'XlsxSnapshotBuilder.advance (byte budget below one sheet)',
    throws: { name: 'Error', reason: 'an advance budget must hold one sheet' },
    call: ({ engine }) => withBuilder(engine, (builder) => builder.advance(ADVANCE_BUDGET[0], 1)),
  },
  {
    method: 'XlsxSnapshotBuilder.finish',
    name: 'XlsxSnapshotBuilder.finish (chunks from the other engine)',
    call: ({ engine }) => scoped(otherEngine(engine).XlsxDocument.openWithCalculationJson(fixture, CONTEXT), (source) => {
      const nonce = versionNonce(source);
      const { pushed, advanced, reads } = rebuild(engine, snapshotChain(source));
      return { pushed, advanced, reads: reads.map((value) => generatedTokens(value, [nonce])) };
    }),
  },
  {
    method: 'XlsxSnapshotBuilder.finish',
    name: 'XlsxSnapshotBuilder.finish refuses an incomplete snapshot',
    throws: { name: 'Error', reason: 'finish needs a builder that is ready' },
    call: ({ engine }) => new engine.XlsxSnapshotBuilder().finish(),
  },
  {
    method: 'XlsxDocument.adoptPeerVersion',
    mutates: true,
    call: ({ doc }) => {
      const adopted = doc.adoptPeerVersion(ADOPTED);
      const version = doc.documentVersion();
      return { adopted, version, utf8: new TextEncoder().encode(version) };
    },
  },
  defineRow({
    method: 'XlsxDocument.adoptPeerVersion',
    name: 'XlsxDocument.adoptPeerVersion refuses an edited workbook',
    throws: { name: 'string', reason: 'peer version adoption needs an unedited workbook' },
    setup: ({ doc }: Xlsx) => editCell(doc, 1, 1, '12'),
    call: ({ doc }) => doc.adoptPeerVersion(ADOPTED),
  }),
  { method: 'XlsxDocument.editCellJson', mutates: true, call: ({ doc }) => editCell(doc, 1, 1, '12') },
  { method: 'XlsxDocument.editCellJson', name: 'XlsxDocument.editCellJson (formula)', mutates: true, call: ({ doc }) => editCell(doc, 3, 2, '=SUM(B2:B3)*2') },
  {
    method: 'XlsxDocument.editCellsJson',
    mutates: true,
    call: ({ doc }) => doc.editCellsJson(json({ sheet: 0, edits: [{ row: 3, col: 0, input: 'Plums' }, { row: 3, col: 1, input: '9' }] })),
  },
  {
    method: 'XlsxDocument.patchRangeStyleJson',
    mutates: true,
    call: ({ doc }) => doc.patchRangeStyleJson(json({ sheet: 0, range: 'A2:C3', patch: { italic: true, fillColor: '#abcdef', horizontalAlignment: 'center' } })),
  },
  {
    method: 'XlsxDocument.setRangeNumberFormatJson',
    mutates: true,
    call: ({ doc }) => doc.setRangeNumberFormatJson(json({ sheet: 0, range: 'B2:B3', format: { type: 'currency' } })),
  },
  {
    method: 'XlsxDocument.applyOpsJson',
    mutates: true,
    call: ({ doc }) => doc.applyOpsJson(json({ ops: [{ type: 'mergeCells', sheet: 0, range: { start: { row: 6, col: 0 }, end: { row: 6, col: 2 } } }] })),
  },
  {
    method: 'XlsxDocument.applyOpsJson',
    name: 'XlsxDocument.applyOpsJson (insert rows)',
    mutates: true,
    call: ({ doc }) => doc.applyOpsJson(json({ ops: [{ type: 'insertRows', sheet: 0, at: 1, count: 2 }] })),
  },
  { method: 'XlsxDocument.fillRangeJson', mutates: true, call: ({ doc }) => doc.fillRangeJson(json({ sheet: 1, source: 'A1', destination: 'A1:A3' })) },
  {
    method: 'XlsxDocument.fillRangeJson',
    name: 'XlsxDocument.fillRangeJson refuses on a commented sheet',
    mutates: true,
    throws: { name: 'string', reason: 'fill cannot safely preserve comments' },
    call: ({ doc }) => doc.fillRangeJson(json({ sheet: 0, source: 'C2', destination: 'C2:C4' })),
  },
  { method: 'XlsxDocument.validateEditsJson', call: ({ doc }) => doc.validateEditsJson(editRequest(doc)) },
  { method: 'XlsxDocument.applyEditsJson', mutates: true, call: ({ doc }) => doc.applyEditsJson(editRequest(doc)) },
  defineRow({
    method: 'XlsxDocument.undoJson',
    mutates: true,
    setup: ({ doc }: Xlsx) => editCell(doc, 1, 1, '12'),
    call: ({ doc }) => doc.undoJson(),
  }),
  defineRow({
    method: 'XlsxDocument.redoJson',
    mutates: true,
    setup: ({ doc }: Xlsx) => {
      editCell(doc, 1, 1, '12');
      doc.undoJson();
    },
    call: ({ doc }) => doc.redoJson(),
  }),
  { method: 'XlsxDocument.setActiveSheet', mutates: true, call: ({ doc }) => doc.setActiveSheet(1) },
  {
    method: 'XlsxDocument.setCalculationContextJson',
    mutates: true,
    call: ({ doc }) => {
      const result = doc.setCalculationContextJson(json({ nowSerial: 46000.5, randSeed: 7 }));
      return { result, after: editCell(doc, 7, 0, '=NOW()') };
    },
  },
  { method: 'XlsxDocument.recalculateJson', mutates: true, call: ({ doc }) => doc.recalculateJson() },
  {
    method: 'XlsxDocument.translateFormulasJson',
    call: ({ doc }) => doc.translateFormulasJson(json([{ formula: 'B2*2', from: { row: 1, col: 2 }, to: { row: 4, col: 3 } }, { formula: 'A1', from: { row: 0, col: 0 }, to: { row: 0, col: 0 } }])),
  },
  { method: 'XlsxDocument.proposeJson', mutates: true, call: ({ doc }) => doc.proposeJson(json({ agentId: 'parity-agent', note: null, edits: [{ sheet: 0, row: 3, col: 1, input: '5' }] })) },
  {
    method: 'XlsxDocument.proposeJson',
    name: 'XlsxDocument.proposeJson refuses a number format on a protected sheet',
    throws: { name: 'string', reason: 'the sheet does not allow formatting cells', message: 'sheet "Data" is protected' },
    call: ({ engine }) =>
      scoped(engine.XlsxDocument.openWithCalculationJson(protectedFixture, CONTEXT), (d) =>
        d.proposeJson(json({ agentId: 'parity-agent', note: null, edits: [{ sheet: 0, row: 3, col: 1, input: '5', numberFormat: { type: 'percent' } }] }))),
  },
  defineRow({
    method: 'XlsxDocument.listProposalsJson',
    setup: ({ doc }: Xlsx) => propose(doc),
    call: ({ doc }) => doc.listProposalsJson(),
  }),
  defineRow({
    method: 'XlsxDocument.acceptProposalJson',
    mutates: true,
    setup: ({ doc }: Xlsx) => propose(doc),
    call: ({ doc }, id) => doc.acceptProposalJson(json({ id, force: false })),
  }),
  defineRow({
    method: 'XlsxDocument.rejectProposalJson',
    mutates: true,
    setup: ({ doc }: Xlsx) => propose(doc),
    call: ({ doc }, id) => doc.rejectProposalJson(json({ id })),
  }),
  { method: 'XlsxDocument.displayListJson', call: ({ doc }) => doc.displayListJson(VIEWPORT) },
  {
    method: 'XlsxDocument.displayListJson',
    name: 'XlsxDocument.displayListJson (wrapped text in a row scrolled partly under the frozen pane)',
    mutates: true,
    call: ({ doc }) => {
      const cell = { row: 1, col: 0 };
      doc.applyOpsJson(json({ ops: [{ type: 'patchRangeStyle', sheet: 0, range: { start: cell, end: cell }, patch: { textWrapping: 'wrap' } }] }));
      const list = JSON.parse(doc.displayListJson(json({ x: 0, y: 10, width: 800, height: 400 }))) as { commands: { wrap?: { maxLines?: number } }[] };
      const wraps = list.commands.flatMap((command) => (command.wrap ? [command.wrap] : []));
      if (wraps.length === 0 || wraps.some((wrap) => wrap.maxLines === undefined)) throw new Error(`no line limit: ${JSON.stringify(wraps)}`);
      return wraps;
    },
  },
  {
    method: 'XlsxDocument.displayListJson',
    name: 'XlsxDocument.displayListJson (conditional formats settled across frames)',
    call: ({ engine }) => scoped(engine.XlsxDocument.openWithCalculationJson(conditionalFixture, CONTEXT), (d) => {
      const viewport = json({ x: 0, y: 0, width: 640, height: 600 });
      let frames = 0;
      let list: { commands: { op?: string; color?: string }[]; conditionalPending?: number };
      do {
        list = JSON.parse(d.displayListJson(viewport)) as typeof list;
        frames++;
      } while (list.conditionalPending && frames < 50);
      if (list.conditionalPending) throw new Error(`conditional formats still pending after ${frames} frames`);
      const fills = list.commands.filter((command) => command.op === 'fillRect' && command.color === '#ffc7ce').length;
      if (fills === 0) throw new Error('the settled frame paints no conditional fill');
      return { settled: list.commands, fills, export: d.pngDisplayListJson(viewport) };
    }),
  },
  {
    method: 'XlsxDocument.displayListJson',
    name: 'XlsxDocument.displayListJson (rich text cells carry their runs on the screen, png and print paths)',
    call: ({ engine }) => scoped(engine.XlsxDocument.open(richFixture), (d) => {
      const print = json({ sheet: 0, range: 'A1:C2', metrics: METRICS, gridlines: false });
      const lists = [d.displayListJson(VIEWPORT), d.rangePngDisplayListJson('{}'), d.printDisplayListJson(print)];
      const runs = lists.map((list) =>
        (JSON.parse(list) as { commands: { runs?: unknown[] }[] }).commands.flatMap((command) => (command.runs ? [command.runs] : [])));
      if (runs.some((found) => found.length !== 3)) throw new Error(`rich text cells painted without runs: ${JSON.stringify(runs)}`);
      return lists;
    }),
  },
  { method: 'XlsxDocument.displayListForJson', call: ({ doc }) => doc.displayListForJson(1, VIEWPORT) },
  { method: 'XlsxDocument.pngDisplayListJson', call: ({ doc }) => doc.pngDisplayListJson(VIEWPORT) },
  { method: 'XlsxDocument.rangePngDisplayListJson', call: ({ doc }) => [doc.rangePngDisplayListJson('{}'), doc.rangePngDisplayListJson(json({ range: 'A1:C5', scale: 2 }))] },
  {
    method: 'XlsxDocument.printDisplayListJson',
    call: ({ doc }) => doc.printDisplayListJson(json({ sheet: 0, range: 'A1:C5', metrics: METRICS, gridlines: true })),
  },
  { method: 'XlsxDocument.visibleMergedRangesJson', call: ({ doc }) => doc.visibleMergedRangesJson(0, VIEWPORT) },
  { method: 'XlsxDocument.mergedRangesJson', call: ({ doc }) => doc.mergedRangesJson(json({ sheet: 0, range: 'A1:D10' })) },
  {
    method: 'XlsxDocument.chartAtPointJson',
    call: ({ doc }) => [[350, 80], [10, 10]].map(([x, y]) => doc.chartAtPointJson(json({ viewport: JSON.parse(VIEWPORT), x, y }))),
  },
  {
    method: 'XlsxDocument.resizeChartJson',
    mutates: true,
    call: ({ doc }) => doc.resizeChartJson(json({ sheet: 0, chart: 'xl/drawings/drawing1.xml#0', left: 0, top: 0, right: 40, bottom: 30 })),
  },
  {
    method: 'XlsxDocument.mediaBytes',
    throws: { name: 'string', reason: 'no picture draws xl/media/image1.png' },
    call: ({ doc }) => doc.mediaBytes('xl/media/image1.png'),
  },
  { method: 'XlsxDocument.addPictureJson', mutates: true, call: ({ doc }) => addPicture(doc) },
  {
    method: 'XlsxDocument.picturesJson', mutates: true,
    call: ({ doc }) => { addPicture(doc); return doc.picturesJson(0); },
  },
  {
    method: 'XlsxDocument.movePictureJson', mutates: true,
    call: ({ doc }) => { addPicture(doc); return doc.movePictureJson(json({ ...picture, dx: 40, dy: 20 })); },
  },
  {
    method: 'XlsxDocument.resizePictureJson', mutates: true,
    call: ({ doc }) => { addPicture(doc); return doc.resizePictureJson(json({ ...picture, right: 40, bottom: 20 })); },
  },
  {
    method: 'XlsxDocument.removePictureJson', mutates: true,
    call: ({ doc }) => { addPicture(doc); return doc.removePictureJson(json(picture)); },
  },
  { method: 'XlsxDocument.cellRectJson', call: ({ doc }) => doc.cellRectJson(json({ sheet: 0, row: 4, col: 1 })) },
  { method: 'XlsxDocument.cellPositionJson', call: ({ doc }) => doc.cellPositionJson(json({ sheet: 0, row: 4, col: 0 })) },
  {
    method: 'XlsxDocument.selectionDataJson',
    call: ({ doc }) => ['usedRange', 'merge', 'down'].map((direction) => doc.selectionDataJson(json({ sheet: 0, row: 4, col: 0, direction }))),
  },
  { method: 'XlsxDocument.exportStructuredJson', call: ({ doc }) => doc.exportStructuredJson('{}') },
  { method: 'XlsxDocument.exportMarkdownJson', call: ({ doc }) => doc.exportMarkdownJson('{}', '{}') },
  { method: 'exportXlsxStructuredJson', call: ({ engine }) => engine.exportXlsxStructuredJson(fixture, '{}') },
  { method: 'exportXlsxMarkdownJson', call: ({ engine }) => engine.exportXlsxMarkdownJson(fixture, '{}', '{}') },
  {
    method: 'renderXlsxMarkdownJson',
    call: ({ engine }) => engine.renderXlsxMarkdownJson(wasmEngine.exportXlsxStructuredJson(fixture, '{}'), '{}'),
  },
  { method: 'displayListCellLimit', call: ({ engine }) => engine.displayListCellLimit() },
  { method: 'localizeFormula', call: ({ engine }) => engine.localizeFormula('=SUM(A1,1.5)', 'nl') },
  { method: 'delocalizeFormula', call: ({ engine }) => engine.delocalizeFormula('=SOM(A1;1,5)', 'nl') },
  { method: 'font_preflight', call: ({ engine }) => engine.font_preflight(fixture) },
  { method: 'decodeFontFace', call: ({ engine }) => engine.decodeFontFace(fontFixture('Synthetic-Regular.sfnt.zst'), 'zstd') },
  { method: 'decodeFontFace', name: 'decodeFontFace (uncompressed bytes)', call: ({ engine }) => engine.decodeFontFace(fontFixture('Synthetic-Regular.ttf'), 'zstd') },
];

const GOLDEN = 'scripts/parity/xlsx.ts drives it on both engines against parity/xlsx/expected.json';
const TIMINGS = 'profiling twin of a covered call; only its wall-clock timings differ';
const exclusions: Exclusion[] = [
  { method: 'allocationFailure', reason: 'heap accounting of the calling thread; the native and wasm allocators differ by design' },
  { method: 'install_panic_hook', reason: 'process-wide panic logging with no document result' },
  { method: 'XlsxDocument.free', reason: 'releases the object; the harness frees every document itself' },
  { method: 'XlsxSnapshotBuilder.free', reason: 'releases the object; nothing to compare' },
  { method: 'XlsxDocument.editCellProfiledJson', reason: TIMINGS },
  { method: 'XlsxDocument.applyOpsProfiledJson', reason: TIMINGS },
  { method: 'XlsxDocument.displayListProfiledJson', reason: TIMINGS },
  { method: 'XlsxDocument.applyFormatJson', reason: GOLDEN },
  { method: 'XlsxDocument.calculationStatusJson', reason: GOLDEN },
  { method: 'XlsxDocument.captureFormatJson', reason: GOLDEN },
  { method: 'XlsxDocument.chartsJson', reason: GOLDEN },
  { method: 'XlsxDocument.conditionalFormatsJson', reason: GOLDEN },
  { method: 'XlsxDocument.dataValidationsJson', reason: GOLDEN },
  { method: 'XlsxDocument.editChartsJson', reason: GOLDEN },
  { method: 'XlsxDocument.findTextJson', reason: GOLDEN },
  { method: 'XlsxDocument.historyStateJson', reason: GOLDEN },
  { method: 'XlsxDocument.moveChartJson', reason: GOLDEN },
  { method: 'XlsxDocument.moveRangeJson', reason: GOLDEN },
  { method: 'XlsxDocument.rangeCellsJson', reason: GOLDEN },
  { method: 'XlsxDocument.searchTextJson', reason: GOLDEN },
  { method: 'XlsxDocument.selectionFormattingJson', reason: GOLDEN },
];

const knownDifferences: KnownDifference[] = [];

const notYetCovered: string[] = [];

const NO_RASTERIZER = 'the wasm build carries no rasterizer; wasm draws PNG targets through the canvas in packages/xlsx/src/wasm/enginePng.ts';
const FONT_PACKS = 'native reads installed font pack directories; wasm has no filesystem and loads @betteroffice/fonts bytes in JS (packages/xlsx/src/wasm/enginePngFonts.ts:11)';
const oneEngineOnly: OneEngineOnly[] = [
  { name: 'XlsxDocument.exportPdf', side: 'native', reason: 'BY_DESIGN', note: 'Only the native workbook includes the PDF painter.' },
  { name: 'XlsxDocument.renderPngTarget', side: 'native', reason: 'BY_DESIGN', note: NO_RASTERIZER },
  { name: 'XlsxDocument.renderPngTargetReport', side: 'native', reason: 'BY_DESIGN', note: NO_RASTERIZER },
  { name: 'configureFontPacks', side: 'native', reason: 'BY_DESIGN', note: FONT_PACKS },
  { name: 'fontPackDiagnosticsJson', side: 'native', reason: 'BY_DESIGN', note: FONT_PACKS },
  { name: 'engineHeapLiveBytes', side: 'native', reason: 'PARKED', note: 'heap accounting of the native allocator; no wasm counterpart yet' },
  { name: 'setHeapLimit', side: 'native', reason: 'PARKED', note: 'native heap cap; no wasm counterpart yet' },
  { name: 'engineVersion', side: 'native', reason: 'PARKED', note: 'engine build version; not exported by the wasm build yet' },
  { name: '__napiBindingTarget', side: 'native', reason: 'BUILD_METADATA', note: 'napi-rs build target marker' },
];

function xlsxSurfaces() {
  const read = (path: string) => parseSurface(readFileSync(new URL(`../../${path}`, import.meta.url), 'utf8'));
  const wasm = Object.entries(FORMATS).filter(([name]) => name === 'xlsx' || name.startsWith('xlsx-')).map(([, format]) => read(format.wasm));
  const native = read(FORMATS.xlsx!.native);
  return { surface: surfaceMethods(wasm, native), oneEngine: oneEngineExports(wasm, native) };
}

describe('xlsx native and wasm parity table', () => {
  test('every method on both engines is a row, an exclusion or not yet covered', () => {
    const { surface, oneEngine } = xlsxSurfaces();
    const plan = { rows, exclusions, notYetCovered, knownDifferences, oneEngineOnly };
    printParityCounts('xlsx', surface, plan);
    expect(coverageProblems(surface, plan)).toEqual([]);
    expect(oneEngineProblems(oneEngine, oneEngineOnly)).toEqual([]);
  });

  test('the not yet covered list only shrinks', () => {
    expect(notYetCovered.length).toBe(0);
  });

  test('the hydration version nonce differs between two openings on each engine', () => {
    for (const [side, engine] of [['wasm', wasmEngine], ['native', nativeEngine]] as const) {
      const nonces = [0, 1].map(() => scoped(engine.XlsxDocument.openWithCalculationJson(fixture, CONTEXT), hydrationNonce));
      console.log(`HYDRATION-NONCE-PROBE ${side} ${JSON.stringify(nonces)}`);
      expect(nonces[0]).not.toBe(nonces[1]);
    }
  });

  test('the collaborative version nonce differs between two openings on each engine', () => {
    for (const [side, engine] of ENGINES) {
      const nonces = [0, 1].map(() => scoped(collab(engine), versionNonce));
      console.log(`COLLAB-NONCE-PROBE ${side} ${JSON.stringify(nonces)}`);
      expect(nonces[0]).not.toBe(nonces[1]);
    }
  });

  test('the peer snapshot differs between two openings only in its pinned random fields on each engine', () => {
    const measured = Object.fromEntries(ENGINES.map(([side, engine]) => {
      const [first, second] = [0, 1].map(() =>
        scoped(engine.XlsxDocument.openWithCalculationJson(fixture, CONTEXT), (d) => ({ chunks: snapshotChain(d), nonce: versionNonce(d) })));
      expect(second!.chunks.length).toBe(first!.chunks.length);
      const random = new Map<string, Set<string>>();
      first!.chunks.forEach((chunk, index) => {
        const other = second!.chunks[index]!;
        const fields = snapshotFields(chunk);
        const otherFields = snapshotFields(other);
        expect(otherFields.map((field) => field.name)).toEqual(fields.map((field) => field.name));
        const ours = snapshotValues(chunk, fields, false);
        const theirs = snapshotValues(other, otherFields, false);
        const kind = chunkKind(chunk);
        fields.forEach((field, position) => {
          if (field.name === 'version nonce') expect(new TextDecoder().decode(ours[position] as Uint8Array)).toBe(first!.nonce);
          if (sameWireValue(ours[position]!, theirs[position]!)) return;
          console.log(`PEER-SNAPSHOT-PROBE ${side} ${kind} offset=${field.start} length=${field.end - field.start} ${field.name}`);
          random.set(kind, (random.get(kind) ?? new Set<string>()).add(field.name));
        });
      });
      const found = Object.fromEntries([...random].map(([kind, names]) => [kind, [...names].sort()] as const));
      expect(Object.keys(found).length).toBeGreaterThan(0);
      const kinds = [...new Set(first!.chunks.map(chunkKind))];
      expect(found).toEqual(Object.fromEntries(kinds.map((kind) => [kind, [...snapshotRandomFields(kind)].sort()] as const)));
      return [side, found] as const;
    }));
    expect(measured.native).toEqual(measured.wasm);
  });

  test('the recovery checkpoint differs between two openings only in its digest and version nonce on each engine', () => {
    const layouts = Object.fromEntries(ENGINES.map(([side, engine]) => {
      const [first, second] = [0, 1].map(() =>
        scoped(atOneTime(() => collab(engine)), (d) => ({ bytes: Uint8Array.from(d.recoveryCheckpoint(CHECKPOINT_SEQ)), nonce: versionNonce(d) })));
      expect(second!.bytes.length).toBe(first!.bytes.length);
      const ranges = differingRanges(first!.bytes, second!.bytes);
      for (const { offset, length } of ranges) console.log(`RECOVERY-CHECKPOINT-PROBE ${side} offset=${offset} length=${length}`);
      expect(ranges.length).toBeGreaterThan(0);
      const pinned = recoveryRandomRanges(first!.bytes, first!.nonce);
      expect(recoveryRandomRanges(second!.bytes, second!.nonce)).toEqual(pinned);
      const within = (range: { offset: number; length: number }, field: { offset: number; length: number }) =>
        range.offset >= field.offset && range.offset + range.length <= field.offset + field.length;
      expect(ranges.filter((range) => !pinned.some((field) => within(range, field)))).toEqual([]);
      expect(pinned.filter((field) => !ranges.some((range) => within(range, field))).map((field) => field.name)).toEqual([]);
      return [side, pinned] as const;
    }));
    expect(layouts.native).toEqual(layouts.wasm);
  });

  test('the client id a recovery checkpoint opens with differs between two openings on each engine', () => {
    for (const [side, engine] of ENGINES) {
      const checkpoint = scoped(editedCollab(engine), (d) => Uint8Array.from(d.recoveryCheckpoint(CHECKPOINT_SEQ)));
      const clients = [0, 1].map(() => scoped(engine.XlsxDocument.openRecoveryCheckpoint(checkpoint, CHECKPOINT_SEQ), (d) => d.clientId));
      console.log(`RECOVERY-OPEN-CLIENT-PROBE ${side} ${JSON.stringify(clients)}`);
      expect(clients[0]).not.toBe(clients[1]);
    }
  });

  test('a declared built-in number format id displays like its custom twin on both engines', async () => {
    for (const [id, code, values] of [[41, ACCOUNTING, [-1234, 1234]], [31, EAST_ASIAN_DATE, [45000]]] as const) {
      const declared = await declaredFormat(id, code, [...values]);
      const custom = await declaredFormat(164, code, [...values]);
      const [wasm, native] = ENGINES.map(([, engine]) => notesText(engine, declared, values.length));
      expect(native).toEqual(wasm);
      expect(wasm).toEqual(notesText(wasmEngine, custom, values.length));
      if (id === 41) {
        expect(wasm![0]).toContain('-');
        expect(wasm![0]).not.toContain('(');
      } else {
        expect(wasm![0]).toContain('年');
      }
    }
  });

  test('a declared built-in number format id keeps the file code in a snapshot restored on the other engine', async () => {
    const declared = await declaredFormat(41, ACCOUNTING, [-1234, 1234]);
    for (const [, engine] of ENGINES) {
      const chunks = scoped(engine.XlsxDocument.openWithCalculationJson(declared, CONTEXT), snapshotChain);
      const [shown] = restoredNotesText(otherEngine(engine), chunks, 2);
      expect(shown).toContain('-');
      expect(shown).not.toContain('(');
    }
  });

  for (const row of rows) {
    const known = knownDifferences.find((entry) => entry.method === row.method);
    test(known ? `${rowName(row)} still differs: ${known.reason}` : `${rowName(row)} matches`, async () => {
      await (known ? runKnownDifference(row, makeWasm, makeNative, MAIN_PART) : runRow(row, makeWasm, makeNative, MAIN_PART));
    }, 30_000);
  }
});
