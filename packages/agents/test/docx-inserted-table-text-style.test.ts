import { afterEach, expect, test } from 'bun:test';
import JSZip from 'jszip';
import type { YrsSession } from '@betteroffice/docx/yrs';
import { openDocx, type DocxAgentDocument } from '../src';
import { renderDocxPage } from '../src/render';

type DocxTableFragment = Parameters<YrsSession['insertTableFragment']>[1];

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REGIONS = ['firstRow', 'lastRow', 'firstCol', 'lastCol', 'band1Horz', 'band2Horz', 'band1Vert', 'band2Vert', 'nwCell', 'neCell', 'swCell', 'seCell'];

interface Properties { pPr?: string; rPr?: string }
interface Styles {
  docDefaults?: string;
  normal?: string;
  defaultCharacter?: string;
  character?: string;
  hyperlink?: string;
  defaultTable?: boolean;
  whole?: Properties;
  regions?: Record<string, Properties>;
}

const properties = ({ pPr, rPr }: Properties = {}) => `${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}`;

function stylesXml(styles: Styles) {
  return `<w:styles xmlns:w="${W}">` +
    (styles.docDefaults ? `<w:docDefaults><w:rPrDefault><w:rPr>${styles.docDefaults}</w:rPr></w:rPrDefault></w:docDefaults>` : '') +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>${properties({ rPr: styles.normal })}</w:style>` +
    (styles.defaultCharacter ? `<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:rPr>${styles.defaultCharacter}</w:rPr></w:style>` : '') +
    (styles.character ? `<w:style w:type="character" w:styleId="Accent"><w:name w:val="Accent"/><w:rPr>${styles.character}</w:rPr></w:style>` : '') +
    (styles.hyperlink ? `<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr>${styles.hyperlink}</w:rPr></w:style>` : '') +
    `<w:style w:type="table"${styles.defaultTable ? ' w:default="1"' : ''} w:styleId="Probe"><w:name w:val="Probe"/>${properties(styles.whole)}` +
    '<w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/></w:tblPr>' +
    Object.entries(styles.regions ?? {}).map(([type, region]) => `<w:tblStylePr w:type="${type}">${properties(region)}</w:tblStylePr>`).join('') +
    '</w:style></w:styles>';
}

async function packageWith(styles: Styles) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="${REL}/styles" Target="styles.xml"/></Relationships>`);
  zip.file('word/styles.xml', stylesXml(styles));
  zip.file('word/document.xml', `<w:document xmlns:w="${W}" xmlns:r="${REL}"><w:body>` +
    '<w:p><w:r><w:t>Anchor</w:t></w:r></w:p><w:p><w:r><w:t>After</w:t></w:r></w:p>' +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>' +
    '</w:body></w:document>');
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const opened: DocxAgentDocument[] = [];
async function open(bytes: Uint8Array) {
  const doc = await openDocx(bytes, { renderer: renderDocxPage });
  opened.push(doc);
  return doc;
}
afterEach(() => { opened.splice(0).forEach(doc => doc.close()); });

type Look = Record<'firstRow' | 'lastRow' | 'firstColumn' | 'lastColumn' | 'noHBand' | 'noVBand', boolean>;
const DEFAULT_LOOK: Look = { firstRow: true, lastRow: false, firstColumn: true, lastColumn: false, noHBand: false, noVBand: true };

interface Insert {
  look?: Look;
  run?: (row: number, column: number) => Record<string, unknown>;
  pilcrow?: Record<string, unknown>;
  styleId?: string | null;
}

function table({ look = DEFAULT_LOOK, run = () => ({}), pilcrow = {}, styleId = 'Probe' }: Insert): DocxTableFragment {
  const indexes = [0, 1, 2, 3];
  return {
    tblPr: { width: 9000, widthType: 'dxa', ...(styleId ? { styleId } : {}), look },
    grid: indexes.map(() => 2250),
    rows: indexes.map(row => ({
      trPr: {},
      cells: indexes.map(column => ({
        tcPr: { rowspan: 1, colspan: 1 },
        content: [
          { kind: 'text' as const, text: `Cell ${row}${column}`, attributes: run(row, column) },
          { kind: 'pilcrow' as const, properties: pilcrow, attributes: {} },
        ],
      })),
    })),
  };
}

function insert(doc: DocxAgentDocument, fragment: DocxTableFragment) {
  const after = doc.session.paragraphSpans('body')[1]!;
  doc.session.insertTableFragment({ story: 'body', paraId: after.paraId, offset: 0 }, fragment);
}

interface LayoutParagraph { kind: 'paragraph'; attrs?: Record<string, unknown>; runs: Record<string, unknown>[] }
interface LayoutTable { kind: 'table'; rows: { cells: { blocks: { kind: string }[] }[] }[] }
const PARAGRAPH_ATTRS = ['alignment', 'spacing', 'indent', 'contextualSpacing', 'keepNext', 'keepLines', 'defaultFontSize', 'defaultFontFamily', 'styleId', 'effectiveStyleId'];

/** The resolved formatting each cell paragraph and run of the first table renders with. */
function cellText(session: YrsSession) {
  const table = (session.yrsBlocksForStory('body') as { kind: string }[]).find(block => block.kind === 'table') as LayoutTable;
  return table.rows.map(row => row.cells.map(cell => (cell.blocks.filter(block => block.kind === 'paragraph') as LayoutParagraph[]).map(paragraph => ({
    paragraph: Object.fromEntries(PARAGRAPH_ATTRS.filter(key => paragraph.attrs?.[key] !== undefined).map(key => [key, paragraph.attrs![key]])),
    runs: paragraph.runs.map(({ pmStart: _start, pmEnd: _end, ...run }) => run),
  }))));
}

/** Inserts `fragment` live, then asserts the live table renders as the same table after export and reopen. */
async function expectLiveMatchesReopened(label: string, styles: Styles, fragment: DocxTableFragment) {
  const doc = await open(await packageWith(styles));
  insert(doc, fragment);
  const live = cellText(doc.session);
  const livePage = await doc.render(1);
  const exported = await doc.export();
  const reopened = await open(exported);
  const saved = cellText(reopened.session);
  const savedPage = await reopened.render(1);
  try {
    expect(live).toEqual(saved);
    expect(Buffer.from(livePage.png).equals(Buffer.from(savedPage.png))).toBe(true);
  } catch (error) {
    throw new Error(`${label}: ${error instanceof Error ? error.message : String(error)}`);
  }
  return { live, exported };
}

/** Rows of option indexes in which every pair of options of any two dimensions appears at least once. */
function pairwise(sizes: readonly number[]): number[][] {
  const key = (a: number, x: number, b: number, y: number) => `${a}:${x}:${b}:${y}`;
  const uncovered = new Set<string>();
  sizes.forEach((left, a) => sizes.forEach((right, b) => {
    if (b <= a) return;
    for (let x = 0; x < left; x++) for (let y = 0; y < right; y++) uncovered.add(key(a, x, b, y));
  }));
  const rows: number[][] = [];
  while (uncovered.size) {
    const [a, x, b, y] = uncovered.values().next().value!.split(':').map(Number);
    const row: (number | undefined)[] = sizes.map(() => undefined);
    row[a!] = x;
    row[b!] = y;
    sizes.forEach((size, dimension) => {
      if (row[dimension] !== undefined) return;
      let best = 0;
      let bestScore = -1;
      for (let value = 0; value < size; value++) {
        const score = row.filter((chosen, other) => chosen !== undefined &&
          uncovered.has(other < dimension ? key(other, chosen, dimension, value) : key(dimension, value, other, chosen))).length;
        if (score > bestScore) [best, bestScore] = [value, score];
      }
      row[dimension] = best;
    });
    const complete = row as number[];
    complete.forEach((left, first) => complete.forEach((right, second) => {
      if (second > first) uncovered.delete(key(first, left, second, right));
    }));
    rows.push(complete);
  }
  return rows;
}

const DOC_DEFAULTS = ['', '<w:sz w:val="22"/>', '<w:b/><w:color w:val="555555"/>'];
const NORMAL = ['', '<w:b/>', '<w:color w:val="00AA00"/><w:sz w:val="26"/>'];
const CHARACTER = ['', '<w:sz w:val="30"/><w:color w:val="AA00AA"/>', '<w:b w:val="0"/><w:i/>'];
const WHOLE: Properties[] = [{}, { rPr: '<w:color w:val="0000AA"/><w:sz w:val="18"/>' }, { pPr: '<w:jc w:val="right"/><w:spacing w:after="0"/>', rPr: '<w:b/>' }];
const REGION_KINDS = [
  (color: string): Properties => ({ rPr: `<w:b/><w:color w:val="${color}"/>` }),
  (color: string): Properties => ({ pPr: '<w:jc w:val="center"/>', rPr: `<w:color w:val="${color}"/>` }),
  (color: string): Properties => ({ pPr: '<w:spacing w:before="120"/>', rPr: `<w:sz w:val="32"/><w:i w:val="0"/><w:bCs/><w:color w:val="${color}"/>` }),
];
const LOOKS: Look[] = [
  DEFAULT_LOOK,
  { firstRow: true, lastRow: true, firstColumn: true, lastColumn: true, noHBand: false, noVBand: false },
  { firstRow: false, lastRow: true, firstColumn: false, lastColumn: true, noHBand: true, noVBand: false },
];
const DIRECT: Record<string, unknown>[] = [{}, { bold: true }, { bold: false }, { textColor: { rgb: 'C00000' } }, { italic: true, fontSize: { size: 20 } }];

test('a live inserted styled table renders as it does after export and reopen for every style combination', async () => {
  const cases = pairwise([DOC_DEFAULTS.length, NORMAL.length, CHARACTER.length, WHOLE.length, REGION_KINDS.length, LOOKS.length, DIRECT.length]);
  expect(cases.length).toBeLessThan(25);
  for (const [docDefaults, normal, character, whole, rotation, look, direct] of cases) {
    const regions = Object.fromEntries(REGIONS.map((region, index) =>
      [region, REGION_KINDS[(index + rotation!) % REGION_KINDS.length]!(`${(index * 17 + 0x20).toString(16).padStart(2, '0')}4080`)]));
    const styles: Styles = { docDefaults: DOC_DEFAULTS[docDefaults!], normal: NORMAL[normal!], character: CHARACTER[character!], whole: WHOLE[whole!], regions };
    const run = (row: number, column: number) => ({
      ...((row + column) % 2 === 0 ? DIRECT[direct!] : {}),
      ...(CHARACTER[character!] && column % 2 === 1 ? { runStyle: { styleId: 'Accent' } } : {}),
    });
    await expectLiveMatchesReopened(JSON.stringify({ docDefaults, normal, character, whole, rotation, look, direct }), styles, table({ look: LOOKS[look!], run }));
  }
}, 120_000);

test('a table style size and a character style size on the run render as after reopening', async () => {
  const { live } = await expectLiveMatchesReopened('size', {
    character: '<w:sz w:val="28"/>',
    whole: { rPr: '<w:sz w:val="36"/>' },
    regions: { firstRow: { rPr: '<w:sz w:val="40"/>' } },
  }, table({ run: (_, column) => (column === 1 ? { runStyle: { styleId: 'Accent' } } : {}) }));
  expect(live[1]![1]![0]!.runs[0]).toMatchObject({ fontSize: 14 });
  expect(live[1]![2]![0]!.runs[0]).toMatchObject({ fontSize: 18 });
}, 30_000);

test('complex-script bold from the table style and the default character style renders as after reopening', async () => {
  for (const defaultCharacter of ['<w:bCs/>', '<w:bCs w:val="0"/>']) {
    await expectLiveMatchesReopened(`bCs ${defaultCharacter}`, {
      defaultCharacter,
      whole: { rPr: '<w:bCs/>' },
      regions: { firstRow: { rPr: '<w:bCs w:val="0"/><w:b/>' } },
    }, table({ run: (row, column) => (row === 2 && column === 2 ? { boldCs: true } : {}) }));
  }
}, 30_000);

test('a pilcrow naming a paragraph style the document does not define, or none, renders as after reopening', async () => {
  const styles: Styles = { normal: '<w:color w:val="112233"/>', regions: { firstRow: { pPr: '<w:jc w:val="center"/>', rPr: '<w:b/>' } } };
  for (const pilcrow of [{ pStyle: 'Missing' }, { styleId: 'Missing' }, {}]) {
    await expectLiveMatchesReopened(JSON.stringify(pilcrow), styles, table({ pilcrow }));
  }
}, 30_000);

test('an export of a live inserted styled table writes none of the table style text formatting into its cells', async () => {
  const styles: Styles = {
    whole: { rPr: '<w:color w:val="0000AA"/>' },
    regions: { firstRow: { pPr: '<w:jc w:val="center"/>', rPr: '<w:b/><w:color w:val="C00000"/>' }, firstCol: { rPr: '<w:i/>' } },
  };
  const { live, exported } = await expectLiveMatchesReopened('export', styles, table({}));
  expect(live[0]![1]![0]!).toMatchObject({ paragraph: { alignment: 'center' }, runs: [{ bold: true, color: '#C00000' }] });
  const xml = await (await JSZip.loadAsync(exported)).file('word/document.xml')!.async('string');
  const saved = xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/)![0];
  expect(saved).toContain('<w:tblStyle w:val="Probe"/>');
  expect(saved).not.toMatch(/<w:(?:b|i|color|jc)\b/);
}, 30_000);

const underlined = (run: Record<string, unknown>) => run.underline === true ||
  (typeof run.underline === 'object' && run.underline !== null && (run.underline as { style?: string }).style !== 'none');

test('a hyperlink style run whose underline was turned off renders as after reopening', async () => {
  const underlines: Record<string, unknown>[] = [
    {},
    { underline: { style: 'none' } },
    { underline: { style: 'single', inheritedHyperlink: true } },
    { underline: { style: 'none', inheritedHyperlink: true } },
  ];
  const { live } = await expectLiveMatchesReopened('hyperlink underline', {
    hyperlink: '<w:u w:val="single"/><w:color w:val="0563C1"/>',
    regions: { firstRow: { rPr: '<w:b/>' } },
  }, table({ run: (row, column) => (row < 2 ? { runStyle: { styleId: 'Hyperlink' }, ...underlines[column] } : {}) }));
  for (const row of [0, 1]) {
    expect(underlined(live[row]![0]![0]!.runs[0]!)).toBe(false);
    expect(underlined(live[row]![1]![0]!.runs[0]!)).toBe(false);
    expect(underlined(live[row]![2]![0]!.runs[0]!)).toBe(true);
  }
}, 30_000);

test('a run opting out of the document grid in a styled cell renders as after reopening', async () => {
  const { live, exported } = await expectLiveMatchesReopened('snapToGrid', {
    regions: { firstRow: { rPr: '<w:b/>' } },
  }, table({ run: (_, column) => (column === 1 ? { snapToGrid: false } : {}) }));
  const xml = await (await JSZip.loadAsync(exported)).file('word/document.xml')!.async('string');
  expect(xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/)![0]).not.toContain('w:snapToGrid');
  expect(live[0]![1]![0]!.runs[0]).not.toHaveProperty('snapToGrid');
}, 30_000);

test('a table naming no style renders the default table style text formatting as after reopening', async () => {
  const { live } = await expectLiveMatchesReopened('default table style', {
    defaultTable: true,
    whole: { rPr: '<w:b/>' },
    regions: { firstRow: { rPr: '<w:b/><w:color w:val="C00000"/>' } },
  }, table({ styleId: null }));
  expect(live[0]![1]![0]!.runs[0]).toMatchObject({ bold: true, color: '#C00000' });
  expect(live[2]![1]![0]!.runs[0]).toMatchObject({ bold: true });
}, 30_000);
