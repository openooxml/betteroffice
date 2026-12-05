import { afterEach, expect, spyOn, test } from 'bun:test';
import JSZip from 'jszip';
import { marksKeyToYrsAttrs } from '@betteroffice/docx/yrs';
import {
  openDocx,
  type DocxAgentBatch,
  type DocxAgentBatchInput,
  type DocxAgentDocument,
  type DocxAgentEdit,
  type DocxAgentEditInput,
} from '../src';
import { continueList, insertParagraphsBefore, insertParagraphsWithAnchorFormat } from '../src/docx-edits';
import { editFixture } from './fixture';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const numbering = `<w:numbering xmlns:w="${w}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;

let id = 0x3000;
const p = (pPr: string, text: string, rPr = '') => {
  id++;
  const hex = id.toString(16).toUpperCase().padStart(8, '0');
  return `<w:p w14:paraId="${hex}" w14:textId="7${hex.slice(1)}">${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
};

async function fixture(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await editFixture());
  const types = await zip.file('[Content_Types].xml')!.async('string');
  zip.file('[Content_Types].xml', types.replace('</Types>', '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'));
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
  zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>', '<Relationship Id="numbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>'));
  zip.file('word/numbering.xml', numbering);
  const body = p('<w:pStyle w:val="Heading1"/>', 'Heading')
    + p('', 'Accent anchor', '<w:i/><w:color w:val="C00000"/>')
    + p('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720" w:hanging="360"/>', 'Bullet item')
    + p('', 'Tail');
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml
    .replace('<w:document ', '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14" ')
    .replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, `<w:body>${body}`));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const opened: DocxAgentDocument[] = [];
async function open(bytes?: Uint8Array) {
  const doc = await openDocx(bytes ?? await fixture());
  opened.push(doc);
  return doc;
}
afterEach(() => { opened.splice(0).forEach(doc => doc.close()); });

type Edit = Extract<DocxAgentEditInput, { op: 'insert_paragraphs' }>;
const item = (doc: DocxAgentDocument, text: string) => doc.list({ limit: 100 }).items.find(entry => entry.text === text)!;
async function insert(doc: DocxAgentDocument, anchor: string, edit: Omit<Edit, 'op'>) {
  const where = edit.before !== undefined ? { before: item(doc, anchor).ref } : { after: item(doc, anchor).ref };
  return doc.edit({ version: doc.list().version, edits: [{ op: 'insert_paragraphs', ...edit, ...where }] });
}
async function code(promise: Promise<unknown>) {
  try { await promise; return 'ok'; } catch (error) { return (error as { code: string }).code; }
}
async function documentXml(bytes: Uint8Array) {
  return (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
}
const blocks = (xml: string) => xml.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? [];
const textOf = (paragraph: string) => [...paragraph.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map(match => match[1]).join('');
const on = (rPr: string, tag: string) => new RegExp(`<w:${tag}(?:\\s+w:val="(?:true|1|on)")?\\s*/>`).test(rPr);
/** Characters of one saved paragraph grouped by their bold, italic and underline. */
function marks(paragraph: string) {
  const spans: Array<{ text: string; bold: boolean; italic: boolean; underline: boolean }> = [];
  for (const run of paragraph.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, '').match(/<w:r\b[\s\S]*?<\/w:r>/g) ?? []) {
    const rPr = run.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '';
    const span = { text: textOf(run), bold: on(rPr, 'b'), italic: on(rPr, 'i'), underline: /<w:u w:val="single"\/>/.test(rPr) };
    const last = spans.at(-1);
    if (last && last.bold === span.bold && last.italic === span.italic && last.underline === span.underline) last.text += span.text;
    else if (span.text) spans.push(span);
  }
  return spans;
}
const runsOf = (paragraph: string) => (paragraph.match(/<w:r\b[\s\S]*?<\/w:r>/g) ?? []).map(run => run.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '');
/** Saves, reopens and saves again, returning the reopened document.xml. */
async function roundTrip(doc: DocxAgentDocument) {
  const reopened = await open(await doc.export());
  return documentXml(await reopened.export());
}

const LABELLED = [
  { text: 'Label: ', bold: true }, { text: 'plain, ' }, { text: 'slanted', italic: true },
  { text: ', ' }, { text: 'both', bold: true, italic: true }, { text: ' and ' }, { text: 'lined', underline: true },
];
const EXPECTED = [
  { text: 'Label: ', bold: true, italic: false, underline: false },
  { text: 'plain, ', bold: false, italic: false, underline: false },
  { text: 'slanted', bold: false, italic: true, underline: false },
  { text: ', ', bold: false, italic: false, underline: false },
  { text: 'both', bold: true, italic: true, underline: false },
  { text: ' and ', bold: false, italic: false, underline: false },
  { text: 'lined', bold: false, italic: false, underline: true },
];
const JOINED = 'Label: plain, slanted, both and lined';

type Attrs = Record<string, unknown>;

const BOOLEAN_MARKS = new Set([
  'bold',
  'italic',
  'superscript',
  'subscript',
  'allCaps',
  'smallCaps',
  'emboss',
  'imprint',
  'textShadow',
  'textOutline',
  'hidden',
  'rtl',
]);

function asObject(value: unknown): Attrs | undefined {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
    ? (value as Attrs)
    : undefined;
}

function dropNulls(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(dropNulls);
  const object = asObject(value);
  if (!object) return value;
  const result: Attrs = {};
  for (const [key, entry] of Object.entries(object)) {
    if (entry === null || entry === undefined) continue;
    result[key] = dropNulls(entry);
  }
  return result;
}

const SIMPLE_JSON_KEY = /^[A-Za-z0-9_$]+$/;
const NON_FORMATTING_ATTRS = new Set(['hyperlink', 'ins', 'del']);

function stableStringify(value: unknown): string {
  if (value === null || value === undefined) return 'null';
  if (Array.isArray(value)) {
    let result = '[';
    const length = value.length;
    for (let index = 0; index < length; index += 1) {
      if (index > 0) result += ',';
      if (index in value) {
        const entry = stableStringify(value[index]);
        if (entry !== undefined) result += entry;
      }
    }
    return result + ']';
  }
  const object = asObject(value);
  if (object) return stableStringifyObject(object);
  return JSON.stringify(value);
}

function stableStringifyObject(value: Attrs, omitted?: ReadonlySet<string>): string {
  let result = '{';
  let separator = '';
  for (const key of Object.keys(value).sort()) {
    if (omitted?.has(key)) continue;
    const quotedKey = SIMPLE_JSON_KEY.test(key) ? '"' + key + '"' : JSON.stringify(key);
    result += separator + quotedKey + ':' + stableStringify(value[key]);
    separator = ',';
  }
  return result + '}';
}

function stableStringifyWithout(value: Attrs, omitted: ReadonlySet<string>): string {
  return stableStringifyObject(value, omitted);
}

function releasedMarksKeyToYrsAttrs(marksKey: string | undefined): Attrs | null {
  if (!marksKey) return {};
  const attrs: Attrs = {};
  // Mark attribute JSON does not normally contain `|`; if a custom string
  // does, declining restoration merely coalesces runs and never loses text.
  for (const part of marksKey.split('|')) {
    const colon = part.indexOf(':');
    if (colon <= 0) return null;
    const name = part.slice(0, colon);
    let value: Attrs;
    try {
      value = JSON.parse(part.slice(colon + 1)) as Attrs;
    } catch {
      return null;
    }
    if (name === 'comment' || name === 'footnoteRef') continue;
    if (BOOLEAN_MARKS.has(name)) attrs[name] = true;
    else if (name === 'boldCs' || name === 'italicCs') attrs[name] = value.value;
    else if (name === 'highlight') attrs.highlight = value.color;
    else if (name === 'rPrChange') attrs.rPrChange = value.changes;
    else if (name === 'directionScopes') attrs.directionScopes = value.scopes;
    else if (name === 'insertion' || name === 'deletion') {
      attrs[name === 'insertion' ? 'ins' : 'del'] = dropNulls({
        id: value.revisionId,
        author: value.author,
        date: value.date,
        isMovePair: value.isMovePair,
      });
    } else attrs[name] = dropNulls(value);
  }
  return attrs;
}

test('runs put bold, italic, both and underline on the right characters after save and reopen', async () => {
  for (const placement of [{ after: 'x' }, { before: 'x' }] as const) {
    const doc = await open();
    const receipt = await insert(doc, 'Tail', { ...placement, paragraphs: [{ runs: LABELLED }, { runs: [{ text: 'Second ' }, { text: 'bold', bold: true }] }] });
    const refs = receipt.results[0].refs as string[];
    expect(refs.map(ref => doc.read(ref).text)).toEqual([JOINED, 'Second bold']);
    const xml = await roundTrip(doc);
    expect(marks(blocks(xml).find(paragraph => textOf(paragraph) === JOINED)!)).toEqual(EXPECTED);
    expect(marks(blocks(xml).find(paragraph => textOf(paragraph) === 'Second bold')!)).toEqual([
      { text: 'Second ', bold: false, italic: false, underline: false },
      { text: 'bold', bold: true, italic: false, underline: false },
    ]);
  }
});

test('one unmarked run saves exactly like text in every placement', async () => {
  const cases: Array<[string, Omit<Edit, 'op' | 'paragraphs'>, (paragraph: string) => void]> = [
    ['Tail', { after: 'x' }, paragraph => { expect(paragraph).toContain('<w:pStyle w:val="Normal"/>'); expect(marks(paragraph)).toEqual([{ text: 'Same words', bold: false, italic: false, underline: false }]); }],
    ['Heading', { after: 'x' }, paragraph => { expect(paragraph).toContain('<w:pStyle w:val="Normal"/>'); expect(marks(paragraph)).toEqual([{ text: 'Same words', bold: false, italic: false, underline: false }]); }],
    ['Accent anchor', { before: 'x' }, paragraph => { expect(paragraph).not.toContain('C00000'); expect(marks(paragraph)).toEqual([{ text: 'Same words', bold: false, italic: false, underline: false }]); }],
    ['Accent anchor', { after: 'x', runFormat: 'anchor' }, paragraph => { expect(paragraph).toContain('<w:color w:val="C00000"/>'); expect(marks(paragraph)).toEqual([{ text: 'Same words', bold: false, italic: true, underline: false }]); }],
    ['Accent anchor', { before: 'x', runFormat: 'anchor' }, paragraph => { expect(paragraph).toContain('<w:color w:val="C00000"/>'); expect(marks(paragraph)).toEqual([{ text: 'Same words', bold: false, italic: true, underline: false }]); }],
    ['Bullet item', { after: 'x', list: 'continue' }, paragraph => { expect(paragraph).toContain('<w:numId w:val="1"/>'); expect(marks(paragraph)).toEqual([{ text: 'Same words', bold: false, italic: false, underline: false }]); }],
  ];
  const bytes = await fixture();
  const withoutIds = (xml: string) => xml.replace(/ w14:(?:paraId|textId)="[^"]*"/g, '');
  for (const [anchor, edit, verify] of cases) {
    const withText = await open(bytes);
    const withRuns = await open(bytes);
    await insert(withText, anchor, { ...edit, paragraphs: [{ text: 'Same words' }, { text: '' }] });
    await insert(withRuns, anchor, { ...edit, paragraphs: [{ runs: [{ text: 'Same words' }] }, { runs: [{ text: '' }] }] });
    const runsXml = await documentXml(await withRuns.export());
    expect(withoutIds(runsXml)).toBe(withoutIds(await documentXml(await withText.export())));
    verify(blocks(runsXml).find(paragraph => textOf(paragraph) === 'Same words')!);
  }
});

test('text with runs, neither, empty runs and an empty run beside others are refused', async () => {
  const doc = await open();
  const refused = (paragraphs: unknown[]) => code(insert(doc, 'Tail', { after: 'x', paragraphs: paragraphs as Edit['paragraphs'] }));
  expect(await refused([{ text: 'Both', runs: [{ text: 'Both' }] }])).toBe('INVALID_ARGUMENT');
  expect(await refused([{ style: 'Heading1' }])).toBe('INVALID_ARGUMENT');
  expect(await refused([{ runs: [] }])).toBe('INVALID_ARGUMENT');
  expect(await refused([{ runs: [{ text: 'A', bold: true }, { text: '' }] }])).toBe('INVALID_ARGUMENT');
  expect(await refused([{ runs: [{ text: 'Tab\there' }] }])).toBe('INVALID_ARGUMENT');
  expect(await refused([{ runs: [{ text: 'A', strike: true }] }])).toBe('INVALID_ARGUMENT');
  expect(doc.list({ limit: 100 }).items.map(entry => entry.text)).toEqual(['Heading', 'Accent anchor', 'Bullet item', 'Tail']);
});

test('runFormat anchor copies the anchor run under every run and adds the run marks on top', async () => {
  for (const placement of [{ after: 'x' }, { before: 'x' }] as const) {
    const doc = await open();
    await insert(doc, 'Accent anchor', { ...placement, runFormat: 'anchor', paragraphs: [{ runs: [{ text: 'Strong', bold: true }, { text: ' rest' }, { text: ' upright', italic: false }] }] });
    const saved = blocks(await roundTrip(doc)).find(paragraph => textOf(paragraph) === 'Strong rest upright')!;
    expect(marks(saved)).toEqual([
      { text: 'Strong', bold: true, italic: true, underline: false },
      { text: ' rest', bold: false, italic: true, underline: false },
      { text: ' upright', bold: false, italic: false, underline: false },
    ]);
    expect(runsOf(saved).every(rPr => rPr.includes('<w:color w:val="C00000"/>'))).toBe(true);
  }
});

test('list continue joins the list and keeps the run marks', async () => {
  const doc = await open();
  await insert(doc, 'Bullet item', { after: 'x', list: 'continue', paragraphs: [{ runs: [{ text: 'Term: ', bold: true }, { text: 'definition' }] }] });
  expect(item(doc, 'Term: definition').list).toEqual(item(doc, 'Bullet item').list);
  const saved = blocks(await roundTrip(doc)).find(paragraph => textOf(paragraph) === 'Term: definition')!;
  expect(saved).toContain('<w:numId w:val="1"/>');
  expect(marks(saved)).toEqual([
    { text: 'Term: ', bold: true, italic: false, underline: false },
    { text: 'definition', bold: false, italic: false, underline: false },
  ]);
});

test('run marks sit on top of the paragraph style', async () => {
  const doc = await open();
  const receipt = await insert(doc, 'Tail', {
    after: 'x',
    paragraphs: [{ style: 'Heading1', runs: [{ text: 'Styled ' }, { text: 'slanted', italic: true }, { text: ' plain', bold: false }] }],
  });
  const ref = receipt.results[0].refs![0]!;
  const effectiveRuns = (target: DocxAgentDocument, targetRef: string) => {
    const read = target.read(targetRef);
    return read.runs.map(run => ({
      text: read.text.slice(run.start, run.end),
      bold: Boolean(run.formatting.bold),
      italic: Boolean(run.formatting.italic),
    }));
  };
  const expectedEffective = [
    { text: 'Styled ', bold: true, italic: false },
    { text: 'slanted', bold: true, italic: true },
    { text: ' plain', bold: false, italic: false },
  ];
  expect(effectiveRuns(doc, ref)).toEqual(expectedEffective);

  const exported = await doc.export();
  const reopened = await open(exported);
  const reopenedItem = item(reopened, 'Styled slanted plain');
  expect(reopenedItem.style).toBe('Heading1');
  expect(effectiveRuns(reopened, reopenedItem.ref)).toEqual(expectedEffective);

  const saved = blocks(await documentXml(await reopened.export())).find(paragraph => textOf(paragraph) === 'Styled slanted plain')!;
  expect(saved).toContain('<w:pStyle w:val="Heading1"/>');
  const savedRuns = (saved.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, '').match(/<w:r\b[\s\S]*?<\/w:r>/g) ?? [])
    .map(run => ({ text: textOf(run), rPr: run.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '' }));
  expect(savedRuns.find(run => run.text === 'Styled ')!.rPr).not.toMatch(/<w:b w:val="0"\/>|<w:i(?:\s|\/>)/);
  expect(on(savedRuns.find(run => run.text === 'slanted')!.rPr, 'i')).toBe(true);
  expect(savedRuns.find(run => run.text === 'slanted')!.rPr).not.toContain('<w:b w:val="0"/>');
  expect(savedRuns.find(run => run.text === ' plain')!.rPr).toContain('<w:b w:val="0"/>');
});

test('cleared and copied plain marks stay off after reopening a styled insertion', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const styles = await zip.file('word/styles.xml')!.async('string');
  zip.file('word/styles.xml', styles.replace(/<w:docDefaults>[\s\S]*?<\/w:docDefaults>/, '').replace(
    '</w:styles>',
    '<w:style w:type="paragraph" w:styleId="Emphasis"><w:name w:val="Emphasis"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:i/><w:u w:val="single"/></w:rPr></w:style></w:styles>',
  ));
  const style = '<w:pStyle w:val="Emphasis"/>';
  const xml = await zip.file('word/document.xml')!.async('string');
  const body = p(style, 'Styled anchor')
    + p(`${style}<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>`, 'Styled bullet')
    + p('', 'Plain anchor');
  zip.file('word/document.xml', xml.replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, `<w:body>${body}`));
  const doc = await open(await zip.generateAsync({ type: 'uint8array' }));
  expect(doc.read(item(doc, 'Styled anchor').ref).runs[0]?.formatting).toMatchObject({
    bold: true, italic: true, underline: { style: 'single' },
  });
  const clear = (text: string) => [{ text, bold: false, italic: false, underline: false }];
  await insert(doc, 'Styled anchor', { before: 'x', paragraphs: [{ runs: clear('Before') }] });
  const anchor = doc.session.paragraphs('body').find(paragraph => paragraph.text === 'Styled anchor')!;
  const markIndex = doc.session.locateParagraph('body', anchor.paraId).end;
  doc.session.applyRawOps('body', [{ op: 'format', index: markIndex, len: 1, attrs: { hidden: true } }]);
  await insert(doc, 'Styled anchor', { after: 'x', paragraphs: [{ style: 'Emphasis', runs: clear('After') }] });
  await insert(doc, 'Styled bullet', { after: 'x', list: 'continue', paragraphs: [{ runs: clear('Continued') }] });
  await insert(doc, 'Plain anchor', { before: 'x', runFormat: 'anchor', paragraphs: [{ style: 'Emphasis', runs: [{ text: 'Copied before' }] }] });
  await insert(doc, 'Plain anchor', { after: 'x', runFormat: 'anchor', paragraphs: [{ style: 'Emphasis', runs: [{ text: 'Copied after' }] }] });

  const marksOf = (target: DocxAgentDocument, text: string) => {
    const run = target.session.storySegments('body').find(segment => segment.kind === 'text' && segment.text === text);
    return Object.keys(run!.attributes).filter(key => ['bold', 'italic', 'underline', 'hidden'].includes(key));
  };
  const mark = doc.session.storySegments('body').find(segment => segment.kind === 'pilcrow' && segment.paraId === anchor.paraId);
  expect(mark?.attributes.hidden).toBe(true);
  const bytes = await doc.export();
  const saved = blocks(await documentXml(bytes));
  const reopened = await open(bytes);
  for (const text of ['Before', 'After', 'Continued', 'Copied before', 'Copied after']) {
    expect(marksOf(doc, text)).toEqual([]);
    expect(marksOf(reopened, text)).toEqual([]);
    const [rPr] = runsOf(saved.find(paragraph => textOf(paragraph) === text)!);
    expect(rPr).toContain('<w:b w:val="0"/>');
    expect(rPr).toContain('<w:i w:val="0"/>');
    expect(rPr).toContain('<w:u w:val="none"/>');
  }
});

test('plain insert before keeps the released style attributes and saved run properties', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const xml = await zip.file('word/document.xml')!.async('string');
  const body = p('<w:pStyle w:val="Heading1"/><w:rPr><w:lang w:val="en-GB"/></w:rPr>', 'Heading with language');
  zip.file('word/document.xml', xml.replace('<w:sectPr>', `${body}<w:sectPr>`));
  const doc = await open(await zip.generateAsync({ type: 'uint8array' }));
  await insert(doc, 'Heading with language', { before: 'x', paragraphs: [{ text: 'Plain before' }] });

  const segments = doc.session.storySegments('body');
  const start = segments.findIndex(segment => segment.kind === 'text' && segment.text === 'Plain before');
  expect(Object.keys(segments[start]!.attributes).sort()).toEqual(['bold', 'fontFamily', 'fontSize']);
  const saved = blocks(await documentXml(await doc.export())).find(paragraph => textOf(paragraph) === 'Plain before')!;
  expect(runsOf(saved)).toEqual(['<w:rPr><w:lang w:val="en-GB"/></w:rPr>']);
  const mark = segments[start + 1];
  expect(mark?.kind === 'pilcrow' && mark.properties._originalRunBoundaries).toBeUndefined();
});

test('plain list continuation without a source run keeps the released attributes and saved run properties', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const styles = await zip.file('word/styles.xml')!.async('string');
  zip.file('word/styles.xml', styles.replace(/<w:docDefaults>[\s\S]*?<\/w:docDefaults>/, '').replace(
    '</w:styles>',
    '<w:style w:type="paragraph" w:styleId="BoldList"><w:name w:val="Bold List"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:bCs/></w:rPr></w:style></w:styles>',
  ));
  const xml = await zip.file('word/document.xml')!.async('string');
  const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
  const linked = (style: string, text: string) => p(style + numPr, text)
    .replace('<w:r>', '<w:hyperlink w:anchor="Tail"><w:r>').replace('</w:r>', '</w:r></w:hyperlink>');
  const body = linked('<w:pStyle w:val="BoldList"/>', 'Styled link') + linked('', 'Plain link') + p('', 'Tail');
  zip.file('word/document.xml', xml.replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, `<w:body>${body}`));
  const doc = await open(await zip.generateAsync({ type: 'uint8array' }));
  await insert(doc, 'Styled link', { after: 'x', list: 'continue', paragraphs: [{ text: 'Styled continuation' }] });
  await insert(doc, 'Plain link', { after: 'x', list: 'continue', paragraphs: [{ text: 'Plain continuation' }] });

  const segments = doc.session.storySegments('body');
  const saved = blocks(await documentXml(await doc.export()));
  for (const [text, keys] of [['Styled continuation', ['bold']], ['Plain continuation', []]] as const) {
    const start = segments.findIndex(segment => segment.kind === 'text' && segment.text === text);
    expect(Object.keys(segments[start]!.attributes).sort()).toEqual([...keys]);
    expect(runsOf(saved.find(paragraph => textOf(paragraph) === text)!)).toEqual(['']);
    if (text === 'Plain continuation') {
      const mark = segments[start + 1];
      expect(mark?.kind === 'pilcrow' && mark.properties._originalRunBoundaries).toBeUndefined();
    }
  }
});

test('split surrogate pair across adjacent runs is rejected without changing the document', async () => {
  const doc = await open();
  const version = doc.list().version;
  const baseline = await documentXml(await doc.export());
  expect(await code(insert(doc, 'Tail', {
    after: 'x',
    paragraphs: [{ runs: [{ text: 'Lead \uD83D', bold: true }, { text: '\uDE00 tail' }] }],
  }))).toBe('INVALID_ARGUMENT');
  expect(await code(insert(doc, 'Tail', {
    before: 'x',
    paragraphs: [{ runs: [{ text: '\uD83D' }, { text: '\uDE00', italic: true }] }],
  }))).toBe('INVALID_ARGUMENT');
  expect(doc.list().version).toBe(version);
  expect(await documentXml(await doc.export())).toBe(baseline);

  await insert(doc, 'Tail', {
    after: 'x',
    paragraphs: [{ runs: [{ text: 'Whole 😀 ', bold: true }, { text: 'ok' }] }],
  });
  const saved = blocks(await roundTrip(doc)).find(paragraph => textOf(paragraph) === 'Whole 😀 ok')!;
  expect(marks(saved)).toEqual([
    { text: 'Whole 😀 ', bold: true, italic: false, underline: false },
    { text: 'ok', bold: false, italic: false, underline: false },
  ]);
});

test('DocxAgentEdit keeps insert_paragraphs paragraphs[i].text as string while DocxAgentEditInput accepts runs', async () => {
  const doc = await open();
  const tail = item(doc, 'Tail').ref;
  const plainParagraph: Extract<DocxAgentEdit, { op: 'insert_paragraphs' }>['paragraphs'][number] = { text: 'Plain line' };
  const plainEdit: DocxAgentEdit = {
    op: 'insert_paragraphs',
    after: tail,
    paragraphs: [plainParagraph, { text: 'Styled line', style: 'Heading1' }],
  };
  const readFirstPlain = (edit: DocxAgentEdit): string => {
    if (edit.op !== 'insert_paragraphs') return '';
    const text: string = edit.paragraphs[0].text;
    return text;
  };
  expect(readFirstPlain(plainEdit)).toBe('Plain line');

  const runsBatch: DocxAgentBatchInput = {
    version: doc.list().version,
    edits: [{ op: 'insert_paragraphs', after: tail, paragraphs: [{ runs: [{ text: 'Mixed', bold: true }] }] }],
  };
  void runsBatch;

  const checkXor = () => {
    // @ts-expect-error text and runs are mutually exclusive
    const both: DocxAgentEditInput = { op: 'insert_paragraphs', after: tail, paragraphs: [{ text: 'Both', runs: [{ text: 'Both' }] }] };
    // @ts-expect-error paragraph requires text or runs
    const neither: DocxAgentEditInput = { op: 'insert_paragraphs', after: tail, paragraphs: [{ style: 'Heading1' }] };
    return [both, neither];
  };
  void checkXor;

  const batch: DocxAgentBatch = { version: doc.list().version, edits: [plainEdit] };
  const receipt = await doc.edit(batch);
  const refs = receipt.results[0].refs as string[];
  expect(refs.map(ref => doc.read(ref).text)).toEqual(['Plain line', 'Styled line']);
  expect(doc.read(refs[1]).style).toBe('Heading1');
  const xml = await roundTrip(doc);
  expect(blocks(xml).map(textOf)).toEqual(['Heading', 'Accent anchor', 'Bullet item', 'Tail', 'Plain line', 'Styled line']);
  expect(blocks(xml).find(paragraph => textOf(paragraph) === 'Styled line')).toContain('<w:pStyle w:val="Heading1"/>');
});

async function numberedStyleFixture(withDefaultFonts = true): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await editFixture());
  const types = await zip.file('[Content_Types].xml')!.async('string');
  zip.file('[Content_Types].xml', types.replace('</Types>', '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'));
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
  zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>', '<Relationship Id="numbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>'));
  const numberedLevel = '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="ListNumber"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>';
  const directLevels = '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>'
    + '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>';
  zip.file('word/numbering.xml', `<w:numbering xmlns:w="${w}"><w:abstractNum w:abstractNumId="1">${directLevels}</w:abstractNum><w:abstractNum w:abstractNumId="2">${numberedLevel}</w:abstractNum><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num></w:numbering>`);
  const listStyles = '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="ListNumber"><w:name w:val="List Number"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="3"/></w:numPr><w:spacing w:after="60"/></w:pPr></w:style>';
  const styles = (await zip.file('word/styles.xml')!.async('string')).replace('</w:styles>', `${listStyles}</w:styles>`);
  zip.file('word/styles.xml', withDefaultFonts ? styles : styles.replace(/<w:rFonts[^>]*\/>/, ''));
  const body = p('<w:pStyle w:val="ListNumber"/>', 'Style one')
    + p('<w:pStyle w:val="ListNumber"/>', 'Style two', '<w:b/>')
    + p('<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr>', 'Direct numbered')
    + p('', 'Plain');
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml
    .replace('<w:document ', '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14" ')
    .replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, `<w:body>${body}`));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const markers = (doc: DocxAgentDocument) => (doc.session.yrsBlocksForStory('body') as Array<{ kind: string; attrs?: { listMarker?: string } }>)
  .flatMap(block => block.kind === 'paragraph' && block.attrs?.listMarker ? [block.attrs.listMarker] : []);

test('runs can continue a list or use an explicit numbered style', async () => {
  const doc = await open(await numberedStyleFixture());
  const version = doc.list().version;
  const baseline = await documentXml(await doc.export());

  await expect(insert(doc, 'Style one', { before: 'x', paragraphs: [{ runs: [{ text: 'Refused', bold: true }] }] })).rejects.toMatchObject({
    code: 'UNSUPPORTED',
    message: 'style "ListNumber" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up No batch edits were applied.',
  });
  expect(doc.list().version).toBe(version);
  expect(await documentXml(await doc.export())).toBe(baseline);

  await insert(doc, 'Style one', {
    after: 'x',
    list: 'continue',
    paragraphs: [{ runs: [{ text: 'Step: ', bold: true }, { text: 'details', italic: true }, { text: ' now', underline: true }] }],
  });
  await insert(doc, 'Style two', {
    after: 'x',
    list: 'continue',
    paragraphs: [{ runs: [{ text: 'Keep ', italic: true }, { text: 'plain', bold: false }] }],
  });
  await insert(doc, 'Style one', {
    before: 'x',
    paragraphs: [{ style: 'Normal', runs: [{ text: 'Lead: ', bold: true }, { text: 'intro' }] }],
  });
  await insert(doc, 'Direct numbered', {
    before: 'x',
    paragraphs: [{ runs: [{ text: 'Sub: ', bold: true }, { text: 'item', underline: true }] }],
  });

  expect(item(doc, 'Step: details now').list).toEqual({ level: 0 });
  expect(item(doc, 'Keep plain').list).toEqual({ level: 0 });
  expect(item(doc, 'Lead: intro').list).toBeUndefined();
  expect(item(doc, 'Sub: item').list).toEqual({ level: 1 });
  expect(markers(doc).slice(0, 4)).toEqual(['1.', '2.', '3.', '4.']);

  const xml = await roundTrip(doc);
  const continued = blocks(xml).find(paragraph => textOf(paragraph) === 'Step: details now')!;
  expect(continued).toContain('<w:pStyle w:val="ListNumber"/>');
  expect(continued).not.toContain('<w:numPr>');
  expect(marks(continued)).toEqual([
    { text: 'Step: ', bold: true, italic: false, underline: false },
    { text: 'details', bold: false, italic: true, underline: false },
    { text: ' now', bold: false, italic: false, underline: true },
  ]);

  const cleared = blocks(xml).find(paragraph => textOf(paragraph) === 'Keep plain')!;
  expect(cleared).toContain('<w:pStyle w:val="ListNumber"/>');
  expect(cleared).not.toContain('<w:numPr>');
  expect(marks(cleared)).toEqual([
    { text: 'Keep ', bold: true, italic: true, underline: false },
    { text: 'plain', bold: false, italic: false, underline: false },
  ]);

  const lead = blocks(xml).find(paragraph => textOf(paragraph) === 'Lead: intro')!;
  expect(lead).toContain('<w:pStyle w:val="Normal"/>');
  expect(lead).not.toContain('<w:numPr>');
  expect(marks(lead)).toEqual([
    { text: 'Lead: ', bold: true, italic: false, underline: false },
    { text: 'intro', bold: false, italic: false, underline: false },
  ]);

  const sub = blocks(xml).find(paragraph => textOf(paragraph) === 'Sub: item')!;
  expect(sub).toContain('<w:ilvl w:val="1"/>');
  expect(sub).toContain('<w:numId w:val="2"/>');
  expect(marks(sub)).toEqual([
    { text: 'Sub: ', bold: true, italic: false, underline: false },
    { text: 'item', bold: false, italic: false, underline: true },
  ]);

  const explicit = await open(await numberedStyleFixture(false));
  const refusal = {
    code: 'UNSUPPORTED',
    message: 'style "ListNumber" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up No batch edits were applied.',
  };
  await expect(insert(explicit, 'Plain', { before: 'x', paragraphs: [{ style: 'ListNumber', runs: [{ text: 'Explicit before' }] }] })).rejects.toMatchObject(refusal);
  const text = 'Explicit after';
  await expect(insert(explicit, 'Plain', { after: 'x', paragraphs: [{ style: 'ListNumber', runs: [{ text, bold: true }] }] })).rejects.toMatchObject(refusal);
  await insert(explicit, 'Plain', { after: 'x', paragraphs: [{ style: 'ListNumber', runs: [{ text }] }] });
  const bytes = await explicit.export();
  const reopened = await open(bytes);
  const saved = await documentXml(bytes);
  expect(item(explicit, text).list).toEqual({ level: 0 });
  expect(item(reopened, text).list).toEqual({ level: 0 });
  const pilcrow = (source: DocxAgentDocument) => source.session.paragraphs('body').find(entry => entry.text === text)!.properties;
  expect(pilcrow(reopened)).toEqual(pilcrow(explicit));
  const paragraph = blocks(saved).find(block => textOf(block) === text)!;
  expect(paragraph).toContain('<w:pStyle w:val="ListNumber"/>');
  expect(paragraph).not.toMatch(/<w:(numPr|ind|jc|pageBreakBefore|bidi)\b/);
  expect(marks(paragraph)).toEqual([{ text, bold: false, italic: false, underline: false }]);
});

test('runs inserted before a paragraph after a table format only the new paragraph', async () => {
  const zip = await JSZip.loadAsync(await editFixture());
  const table = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p('', 'Cell text')}</w:tc></w:tr></w:tbl>`;
  const body = p('', 'Prev') + table + p('', 'After table') + p('', 'Tail');
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml
    .replace('<w:document ', '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14" ')
    .replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, `<w:body>${body}`));
  const doc = await open(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  const afterTable = doc.list({ limit: 100 }).items.find(entry => entry.text.endsWith('After table'))!;
  await doc.edit({
    version: doc.list().version,
    edits: [{ op: 'insert_paragraphs', before: afterTable.ref, paragraphs: [{ runs: [{ text: 'A', bold: true }, { text: ' plain' }] }] }],
  });
  const saved = await roundTrip(doc);
  expect(marks(blocks(saved).find(paragraph => textOf(paragraph) === 'A plain')!)).toEqual([
    { text: 'A', bold: true, italic: false, underline: false },
    { text: ' plain', bold: false, italic: false, underline: false },
  ]);
  expect(marks(blocks(saved).find(paragraph => textOf(paragraph) === 'Cell text')!)).toEqual([
    { text: 'Cell text', bold: false, italic: false, underline: false },
  ]);
});

test('noncharacters U+FFFE and U+FFFF in runs or text are rejected before staging', async () => {
  const doc = await open();
  const version = doc.list().version;
  const baseline = await documentXml(await doc.export());
  expect(await code(insert(doc, 'Tail', { after: 'x', paragraphs: [{ runs: [{ text: 'Bad\uFFFE' }] }] }))).toBe('INVALID_ARGUMENT');
  expect(await code(insert(doc, 'Tail', { after: 'x', paragraphs: [{ runs: [{ text: 'Ok ', bold: true }, { text: 'bad\uFFFF' }] }] }))).toBe('INVALID_ARGUMENT');
  expect(await code(insert(doc, 'Tail', { before: 'x', paragraphs: [{ runs: [{ text: '\uFFFE', italic: true }] }] }))).toBe('INVALID_ARGUMENT');
  expect(await code(insert(doc, 'Tail', { after: 'x', paragraphs: [{ text: 'Plain\uFFFF' }] }))).toBe('INVALID_ARGUMENT');
  expect(doc.list().version).toBe(version);
  expect(await documentXml(await doc.export())).toBe(baseline);
});

test('continued directly-numbered list item with formatted runs can be restyled immediately', async () => {
  const doc = await open(await numberedStyleFixture());
  const receipt = await insert(doc, 'Direct numbered', {
    after: 'x',
    list: 'continue',
    paragraphs: [{ runs: [{ text: 'Term: ', bold: true }, { text: 'plain, ' }, { text: 'slanted', italic: true }, { text: ' lined', underline: true }] }],
  });
  const created = receipt.results[0].refs![0]!;
  await doc.edit({ version: doc.list().version, edits: [{ op: 'set_paragraph_style', paragraph: created, style: 'Quote' }] });
  expect(doc.read(created).style).toBe('Quote');
  expect(item(doc, 'Term: plain, slanted lined').list).toEqual({ level: 1 });

  const xml = await roundTrip(doc);
  const saved = blocks(xml).find(paragraph => textOf(paragraph) === 'Term: plain, slanted lined')!;
  expect(saved).toContain('<w:pStyle w:val="Quote"/>');
  expect(saved).toContain('<w:ilvl w:val="1"/>');
  expect(saved).toContain('<w:numId w:val="2"/>');
  expect(marks(saved).map(({ text, bold, underline }) => ({ text, bold, underline }))).toEqual([
    { text: 'Term: ', bold: true, underline: false },
    { text: 'plain, ', bold: false, underline: false },
    { text: 'slanted', bold: false, underline: false },
    { text: ' lined', bold: false, underline: true },
  ]);

  const reopened = await open(await doc.export());
  const reopenedRead = reopened.read(item(reopened, 'Term: plain, slanted lined').ref);
  expect(reopenedRead.style).toBe('Quote');
  expect(reopenedRead.runs.every(run => run.formatting.italic === true)).toBe(true);
});

test('explicit bold and italic leave copied and inherited complex-script variants intact', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const headingCs = '<w:style w:type="paragraph" w:styleId="HeadingCs"><w:name w:val="Heading Cs"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:bCs/><w:i/><w:iCs/></w:rPr></w:style>';
  zip.file('word/styles.xml', (await zip.file('word/styles.xml')!.async('string')).replace('</w:styles>', `${headingCs}</w:styles>`));
  const csMarks = '<w:b/><w:bCs/><w:i/><w:iCs/>';
  const body = p('<w:pStyle w:val="HeadingCs"/>', 'عنوان')
    + p('', 'عربي غامق', `${csMarks}<w:color w:val="C00000"/>`)
    + p(`<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr>${csMarks}</w:rPr>`, 'بند', csMarks)
    + p('', 'نص عادي');
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, `<w:body>${body}`));
  const doc = await open(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));

  interface LiveRun { text?: string; bold?: boolean; boldCs?: boolean; italic?: boolean; italicCs?: boolean }
  const liveRuns = (target: DocxAgentDocument, fullText: string) => {
    const block = (target.session.yrsBlocksForStory('body') as Array<{ kind: string; runs?: LiveRun[] }>)
      .find(entry => entry.kind === 'paragraph' && (entry.runs ?? []).map(run => run.text ?? '').join('') === fullText)!;
    return (block.runs ?? []).map(run => ({
      text: run.text ?? '',
      bold: Boolean(run.bold),
      boldCs: Boolean(run.boldCs),
      italic: Boolean(run.italic),
      italicCs: Boolean(run.italicCs),
    }));
  };
  const savedRuns = (savedXml: string, fullText: string) => {
    const paragraph = blocks(savedXml).find(entry => textOf(entry) === fullText)!;
    return (paragraph.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, '').match(/<w:r\b[\s\S]*?<\/w:r>/g) ?? [])
      .map(run => ({ text: textOf(run), rPr: run.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '' }));
  };

  await insert(doc, 'عربي غامق', { after: 'x', runFormat: 'anchor', paragraphs: [{ runs: [{ text: 'أبقى1 ' }, { text: 'عادي1', bold: false, italic: false }] }] });
  await insert(doc, 'بند', { after: 'x', list: 'continue', paragraphs: [{ runs: [{ text: 'أبقى2 ' }, { text: 'عادي2', bold: false, italic: false }] }] });
  await insert(doc, 'عنوان', { before: 'x', paragraphs: [{ runs: [{ text: 'أبقى3 ' }, { text: 'عادي3', bold: false, italic: false }] }] });
  await insert(doc, 'نص عادي', { after: 'x', paragraphs: [{ style: 'HeadingCs', runs: [{ text: 'أبقى4 ' }, { text: 'عادي4', bold: false, italic: false }] }] });
  await insert(doc, 'نص عادي', { after: 'x', paragraphs: [{ runs: [{ text: 'غامق', bold: true, italic: true }] }] });

  for (const [keep, clear] of [['أبقى1 ', 'عادي1'], ['أبقى2 ', 'عادي2'], ['أبقى3 ', 'عادي3'], ['أبقى4 ', 'عادي4']] as const) {
    expect(liveRuns(doc, `${keep}${clear}`)).toEqual([
      { text: keep, bold: true, boldCs: true, italic: true, italicCs: true },
      { text: clear, bold: false, boldCs: true, italic: false, italicCs: true },
    ]);
  }
  expect(liveRuns(doc, 'غامق')).toEqual([{ text: 'غامق', bold: true, boldCs: false, italic: true, italicCs: false }]);

  const reopenedXml = await roundTrip(doc);
  for (const [keep, clear, styled] of [
    ['أبقى1 ', 'عادي1', false],
    ['أبقى2 ', 'عادي2', false],
    ['أبقى3 ', 'عادي3', true],
    ['أبقى4 ', 'عادي4', true],
  ] as const) {
    const runs = savedRuns(reopenedXml, `${keep}${clear}`);
    const kept = runs.find(run => run.text === keep)!.rPr;
    const cleared = runs.find(run => run.text === clear)!.rPr;
    if (styled) {
      expect(kept).not.toMatch(/<w:(?:b|bCs|i|iCs) w:val="0"\/>/);
      for (const tag of ['b', 'i']) expect(cleared).toContain(`<w:${tag} w:val="0"/>`);
      expect(cleared).not.toMatch(/<w:(?:bCs|iCs) w:val="0"\/>/);
    } else {
      for (const tag of ['b', 'bCs', 'i', 'iCs']) expect(on(kept, tag)).toBe(true);
      for (const tag of ['b', 'i']) expect(on(cleared, tag)).toBe(false);
      for (const tag of ['bCs', 'iCs']) expect(on(cleared, tag)).toBe(true);
    }
  }
  const explicitOn = savedRuns(reopenedXml, 'غامق')[0]!.rPr;
  for (const tag of ['b', 'i']) expect(on(explicitOn, tag)).toBe(true);
  for (const tag of ['bCs', 'iCs']) expect(on(explicitOn, tag)).toBe(false);
});

test('custom-base insertions commit in one insertParagraphs step and record marked runs with round-trippable keys', async () => {
  type InsertFn = (doc: DocxAgentDocument, target: { story: string; paraId: string }, paragraphs: Parameters<typeof continueList>[2]) => Array<{ story: string; paraId: string }>;
  const cases: Array<{ anchor: string; run: InsertFn; plain: 'no-boundary' | 'legacy-boundary' }> = [
    { anchor: 'Accent anchor', run: (doc, target, paragraphs) => insertParagraphsBefore(doc.session, target, paragraphs), plain: 'no-boundary' },
    { anchor: 'Accent anchor', run: (doc, target, paragraphs) => insertParagraphsWithAnchorFormat(doc.session, target, paragraphs), plain: 'legacy-boundary' },
    { anchor: 'Bullet item', run: (doc, target, paragraphs) => continueList(doc.session, target, paragraphs), plain: 'legacy-boundary' },
  ];
  const batches: ReadonlyArray<Parameters<typeof continueList>[2]> = [
    [{ text: 'First plain' }, { text: 'Second plain' }],
    [{ runs: [{ text: 'First ', marks: { bold: true } }, { text: 'plain' }] }, { runs: [{ text: 'Second', marks: { italic: true } }] }],
  ];
  for (const entry of cases) {
    for (const paragraphs of batches) {
      const doc = await open();
      const paraId = doc.session.paragraphs('body').find(paragraph => paragraph.text === entry.anchor)!.paraId;
      const spy = spyOn(doc.session, 'applyEdits');
      try {
        const created = entry.run(doc, { story: 'body', paraId }, paragraphs);
        expect(spy).toHaveBeenCalledTimes(1);
        expect(spy.mock.calls[0]![0].steps.map(step => step.op)).toEqual(['insertParagraphs']);
        const segments = doc.session.storySegments('body');
        const end = segments.findIndex(segment => segment.kind === 'pilcrow' && segment.paraId === created[0]!.paraId);
        const pilcrow = segments[end];
        if (pilcrow?.kind !== 'pilcrow') throw new Error('missing pilcrow');
        let start = end;
        while (start > 0 && segments[start - 1]!.kind !== 'pilcrow') start--;
        const liveRuns = segments.slice(start, end).filter(segment => segment.kind === 'text');
        const boundaries = pilcrow.properties._originalRunBoundaries as Array<{ text: string; marksKey?: string }> | undefined;
        const formatted = paragraphs[0]!.runs !== undefined;
        if (!formatted && entry.plain === 'no-boundary') {
          expect(boundaries).toBeUndefined();
          continue;
        }
        expect(boundaries!.map(boundary => boundary.text)).toEqual(formatted ? ['First ', 'plain'] : ['First plain']);
        if (!formatted && entry.plain === 'legacy-boundary') {
          expect(boundaries![0]!.marksKey).toBeUndefined();
          continue;
        }
        let offset = 0;
        for (const boundary of boundaries!) {
          expect(boundary.marksKey).toBeDefined();
          expect(boundary.marksKey).not.toBe('overlaid');
          const decoded = marksKeyToYrsAttrs(boundary.marksKey);
          expect(decoded).not.toBeNull();
          let cursor = 0;
          const live = liveRuns.find(segment => {
            const len = segment.text.length;
            const hit = cursor <= offset && offset < cursor + len;
            cursor += len;
            return hit;
          })!;
          expect(decoded).toEqual(live.attributes);
          offset += boundary.text.length;
        }
      } finally { spy.mockRestore(); }
    }
  }
});

test('inserted run boundaries decode with the released projection', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const stylesXml = await zip.file('word/styles.xml')!.async('string');
  zip.file('word/styles.xml', stylesXml.replace('</w:styles>',
    '<w:style w:type="paragraph" w:styleId="OffGrid"><w:name w:val="Off Grid"/><w:basedOn w:val="Normal"/><w:rPr><w:snapToGrid w:val="0"/></w:rPr></w:style></w:styles>',
  ));
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/,
    `<w:body>${p('<w:pStyle w:val="OffGrid"/>', 'Grid anchor')}${p('', 'Language anchor', '<w:lang w:val="en-GB" w:eastAsia="ja-JP"/>')}`,
  ));
  const doc = await open(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  const inserted = (text: string) => {
    const paraId = doc.session.paragraphs('body').find(paragraph => paragraph.text === text)!.paraId;
    const segments = doc.session.storySegments('body');
    const end = segments.findIndex(segment => segment.kind === 'pilcrow' && segment.paraId === paraId);
    const mark = segments[end];
    if (mark?.kind !== 'pilcrow') throw new Error('missing pilcrow');
    let start = end;
    while (start > 0 && segments[start - 1]!.kind !== 'pilcrow') start--;
    return {
      live: segments.slice(start, end).filter(segment => segment.kind === 'text'),
      boundaries: mark.properties._originalRunBoundaries as Array<{ text: string; formatting: Attrs; marksKey?: string }>,
    };
  };
  const runs = [
    { text: 'Bold ', bold: true }, { text: 'Italic ', italic: true },
    { text: 'Under', underline: true }, { text: 'lined', underline: true },
  ];
  const text = runs.map(run => run.text).join('');
  await insert(doc, 'Grid anchor', { before: 'x', paragraphs: [{ runs }] });
  const { live, boundaries } = inserted(text);
  expect(boundaries.map(boundary => boundary.text)).toEqual(runs.map(run => run.text));
  expect(live.map(run => run.text).join('')).toBe(text);
  let itemIndex = 0;
  let itemOffset = 0;
  for (const [index, boundary] of boundaries.entries()) {
    const expected = releasedMarksKeyToYrsAttrs(boundary.marksKey);
    const mark = [{ bold: true }, { italic: true }, { underline: { style: 'single' } }][Math.min(index, 2)];
    expect(expected).toMatchObject({ ...mark, snapToGrid: false });
    let remaining = boundary.text.length;
    while (remaining > 0) {
      const item = live[itemIndex]!;
      expect(stableStringifyWithout(item.attributes, NON_FORMATTING_ATTRS)).toBe(stableStringify(expected));
      const consumed = Math.min(remaining, item.text.length - itemOffset);
      remaining -= consumed;
      itemOffset += consumed;
      if (itemOffset === item.text.length) {
        itemIndex += 1;
        itemOffset = 0;
      }
    }
  }
  expect([itemIndex, itemOffset]).toEqual([live.length, 0]);

  const anchor = doc.session.paragraphs('body').find(paragraph => paragraph.text === 'Language anchor')!;
  expect(doc.session.formatTextTarget({ kind: 'paragraph', story: 'body', paraId: anchor.paraId }, {
    language: { eastAsia: null },
  }).ok).toBe(true);
  await insert(doc, 'Language anchor', { after: 'x', runFormat: 'anchor', paragraphs: [{ runs: [{ text: 'Copied' }] }] });
  const copied = inserted('Copied');
  expect(copied.live[0]?.attributes.language).toMatchObject({ eastAsia: null });
  expect(copied.boundaries).toHaveLength(1);
  const copiedBoundary = copied.boundaries[0]!;
  expect(Object.keys(copiedBoundary).sort()).toEqual(['formatting', 'text']);
  expect(copiedBoundary.text).toBe('Copied');
  expect(copiedBoundary.formatting.language).toMatchObject({ latin: 'en-GB' });

  const saved = blocks(await documentXml(await doc.export()));
  const grid = saved.find(paragraph => textOf(paragraph) === text)!;
  expect(grid.match(/<w:r\b[\s\S]*?<\/w:r>/g)?.map(textOf)).toEqual(runs.map(run => run.text));
  const copiedXml = saved.find(paragraph => textOf(paragraph) === 'Copied')!;
  expect(copiedXml).toContain('<w:lang w:val="en-GB"/>');
});

test('anchor runFormat preserves explicit bold:false over a copied character style after save and reopen', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const stylesXml = await zip.file('word/styles.xml')!.async('string');
  zip.file('word/styles.xml', stylesXml.replace(
    '<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>',
    '<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/><w:bCs/></w:rPr></w:style>',
  ));
  const body = p('', 'Strong anchor', '<w:rStyle w:val="Strong"/>') + p('', 'Tail');
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, `<w:body>${body}`));
  const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

  interface LiveRun { text?: string; bold?: boolean; boldCs?: boolean }
  const liveBold = (target: DocxAgentDocument, fullText: string) => {
    const block = (target.session.yrsBlocksForStory('body') as Array<{ kind: string; runs?: LiveRun[] }>)
      .find(entry => entry.kind === 'paragraph' && (entry.runs ?? []).map(run => run.text ?? '').join('') === fullText)!;
    return (block.runs ?? []).map(run => ({ text: run.text ?? '', bold: Boolean(run.bold), boldCs: Boolean(run.boldCs) }));
  };

  for (const placement of [{ after: 'x' }, { before: 'x' }] as const) {
    const doc = await open(bytes);
    await insert(doc, 'Strong anchor', {
      ...placement,
      runFormat: 'anchor',
      paragraphs: [{ runs: [{ text: 'Keep ' }, { text: 'plain', bold: false }] }],
    });
    expect(liveBold(doc, 'Keep plain')).toEqual([
      { text: 'Keep ', bold: true, boldCs: true },
      { text: 'plain', bold: false, boldCs: true },
    ]);

    const reopened = await open(await doc.export());
    const read = reopened.read(item(reopened, 'Keep plain').ref);
    expect(read.runs.map(run => ({ text: read.text.slice(run.start, run.end), bold: Boolean(run.formatting.bold) }))).toEqual([
      { text: 'Keep ', bold: true },
      { text: 'plain', bold: false },
    ]);
    const saved = blocks(await documentXml(await reopened.export())).find(paragraph => textOf(paragraph) === 'Keep plain')!;
    const savedRuns = (saved.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, '').match(/<w:r\b[\s\S]*?<\/w:r>/g) ?? [])
      .map(run => ({ text: textOf(run), rPr: run.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '' }));
    const plainRpr = savedRuns.find(run => run.text === 'plain')!.rPr;
    expect(plainRpr).toContain('<w:rStyle w:val="Strong"/>');
    expect(plainRpr).toContain('<w:b w:val="0"/>');
    expect(plainRpr).not.toContain('<w:bCs w:val="0"/>');
  }
});

test('continued directly-numbered Quote item preserves explicit italic beside omitted marks through restyle and reopen', async () => {
  const zip = await JSZip.loadAsync(await numberedStyleFixture());
  const xml = await zip.file('word/document.xml')!.async('string');
  const quoteItem = p('<w:pStyle w:val="Quote"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>', 'Quote item');
  zip.file('word/document.xml', xml.replace('<w:sectPr>', `${quoteItem}<w:sectPr>`));
  const doc = await open(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  const receipt = await insert(doc, 'Quote item', {
    after: 'x',
    list: 'continue',
    paragraphs: [{ runs: [{ text: 'Keep ', italic: true }, { text: 'follow' }] }],
  });
  const created = receipt.results[0].refs![0]!;
  await doc.edit({ version: doc.list().version, edits: [{ op: 'set_paragraph_style', paragraph: created, style: 'Normal' }] });

  const readItalic = (target: DocxAgentDocument, ref: string) => {
    const read = target.read(ref);
    return read.runs.map(run => ({ text: read.text.slice(run.start, run.end), italic: Boolean(run.formatting.italic) }));
  };
  const expected = [{ text: 'Keep ', italic: true }, { text: 'follow', italic: false }];
  expect(doc.read(created).style).toBe('Normal');
  expect(readItalic(doc, created)).toEqual(expected);

  const reopened = await open(await doc.export());
  const reopenedItem = item(reopened, 'Keep follow');
  expect(reopenedItem.style).toBe('Normal');
  expect(reopenedItem.list).toEqual({ level: 0 });
  expect(readItalic(reopened, reopenedItem.ref)).toEqual(expected);
  const saved = blocks(await documentXml(await reopened.export())).find(paragraph => textOf(paragraph) === 'Keep follow')!;
  expect(saved).toContain('<w:pStyle w:val="Normal"/>');
  expect(marks(saved)).toEqual([
    { text: 'Keep ', bold: false, italic: true, underline: false },
    { text: 'follow', bold: false, italic: false, underline: false },
  ]);
});

test('continuing an empty directly-numbered item with formatted runs records provenance for immediate restyle', async () => {
  const zip = await JSZip.loadAsync(await numberedStyleFixture());
  const xml = await zip.file('word/document.xml')!.async('string');
  id++;
  const hex = id.toString(16).toUpperCase().padStart(8, '0');
  const emptyItem = `<w:p w14:paraId="${hex}" w14:textId="7${hex.slice(1)}"><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr></w:p>`;
  zip.file('word/document.xml', xml.replace('<w:sectPr>', `${emptyItem}<w:sectPr>`));
  const doc = await open(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  const emptyRef = doc.list({ limit: 100 }).items.find(entry => entry.list?.level === 0 && entry.text === '')!.ref;
  const receipt = await doc.edit({
    version: doc.list().version,
    edits: [{
      op: 'insert_paragraphs',
      after: emptyRef,
      list: 'continue',
      paragraphs: [{ runs: [{ text: 'Bold ', bold: true }, { text: 'plain' }] }],
    }],
  });
  const created = receipt.results[0].refs![0]!;
  await doc.edit({ version: doc.list().version, edits: [{ op: 'set_paragraph_style', paragraph: created, style: 'Quote' }] });
  expect(doc.read(created).style).toBe('Quote');
  expect(item(doc, 'Bold plain').list).toEqual({ level: 0 });

  const reopened = await open(await doc.export());
  const reopenedRead = reopened.read(item(reopened, 'Bold plain').ref);
  expect(reopenedRead.style).toBe('Quote');
  expect(reopenedRead.runs.map(run => ({
    text: reopenedRead.text.slice(run.start, run.end),
    bold: Boolean(run.formatting.bold),
    italic: Boolean(run.formatting.italic),
  }))).toEqual([
    { text: 'Bold ', bold: true, italic: true },
    { text: 'plain', bold: false, italic: true },
  ]);
});

test('U+2028 and U+2029 are rejected atomically across every insert_paragraphs placement', async () => {
  const doc = await open();
  const version = doc.list().version;
  const baseline = await documentXml(await doc.export());
  for (const sep of ['\u2028', '\u2029']) {
    const runs = [{ runs: [{ text: 'Ok ', bold: true }, { text: `bad${sep}line` }] }];
    const plain = [{ text: `bad${sep}line` }];
    const attempts: Array<[string, Omit<Edit, 'op'>]> = [
      ['Tail', { after: 'x', paragraphs: runs }],
      ['Accent anchor', { after: 'x', runFormat: 'anchor', paragraphs: runs }],
      ['Accent anchor', { after: 'x', runFormat: 'anchor', paragraphs: plain }],
      ['Accent anchor', { before: 'x', paragraphs: runs }],
      ['Accent anchor', { before: 'x', paragraphs: plain }],
      ['Accent anchor', { before: 'x', runFormat: 'anchor', paragraphs: runs }],
      ['Bullet item', { after: 'x', list: 'continue', paragraphs: runs }],
      ['Bullet item', { after: 'x', list: 'continue', paragraphs: plain }],
    ];
    for (const [anchor, edit] of attempts) {
      expect(await code(insert(doc, anchor, edit))).toBe('INVALID_ARGUMENT');
    }
  }
  expect(doc.list().version).toBe(version);
  expect(await documentXml(await doc.export())).toBe(baseline);
});

test('marked list continuations skip tracked insertions for both live and exported formatting', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const xml = await zip.file('word/document.xml')!.async('string');
  const numPpr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720" w:hanging="360"/>';
  const trackedItem = (content: string) => {
    id++;
    const hex = id.toString(16).toUpperCase().padStart(8, '0');
    return `<w:p w14:paraId="${hex}" w14:textId="7${hex.slice(1)}"><w:pPr>${numPpr}</w:pPr>${content}</w:p>`;
  };
  const body = trackedItem(
    '<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Plain </w:t></w:r>'
    + '<w:ins w:id="1" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:r><w:rPr><w:b/></w:rPr><w:t>added</w:t></w:r></w:ins>',
  )
    + trackedItem(
      '<w:ins w:id="2" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:r><w:rPr><w:b/></w:rPr><w:t>Only tracked</w:t></w:r></w:ins>',
    )
    + p('', 'Tail');
  zip.file('word/document.xml', xml.replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, `<w:body>${body}`));
  const doc = await open(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));

  const first = await insert(doc, 'Plain added', {
    after: 'x',
    list: 'continue',
    paragraphs: [{ text: 'Plain next' }, { runs: [{ text: 'Lead ', bold: true }, { text: 'rest' }] }],
  });
  const second = await insert(doc, 'Only tracked', {
    after: 'x',
    list: 'continue',
    paragraphs: [{ text: 'Fallback plain' }, { runs: [{ text: 'Marked ', bold: true }, { text: 'tail' }] }],
  });

  const liveMarks = (ref: string) => {
    const read = doc.read(ref);
    return read.runs.map(run => ({
      text: read.text.slice(run.start, run.end),
      bold: Boolean(run.formatting.bold),
      italic: Boolean(run.formatting.italic),
      underline: Boolean(run.formatting.underline),
    }));
  };
  const expected = [
    [first.results[0].refs![0]!, 'Plain next', [{ text: 'Plain next', bold: true, italic: false, underline: false }]],
    [first.results[0].refs![1]!, 'Lead rest', [
      { text: 'Lead ', bold: true, italic: true, underline: false },
      { text: 'rest', bold: false, italic: true, underline: false },
    ]],
    [second.results[0].refs![0]!, 'Fallback plain', [{ text: 'Fallback plain', bold: true, italic: false, underline: false }]],
    [second.results[0].refs![1]!, 'Marked tail', [
      { text: 'Marked ', bold: true, italic: false, underline: false },
      { text: 'tail', bold: false, italic: false, underline: false },
    ]],
  ] as const;

  const savedXml = await roundTrip(doc);
  for (const [ref, text, want] of expected) {
    expect(liveMarks(ref)).toEqual([...want]);
    const paragraph = blocks(savedXml).find(entry => textOf(entry) === text)!;
    expect(paragraph).toContain('<w:numId w:val="1"/>');
    expect(marks(paragraph)).toEqual([...want]);
  }
});

test('runFormat anchor retains proofing language and font slots across paragraph style changes', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const stylesXml = await zip.file('word/styles.xml')!.async('string');
  zip.file('word/styles.xml', stylesXml.replace(
    '</w:styles>',
    '<w:style w:type="paragraph" w:styleId="Centered"><w:name w:val="Centered"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr></w:style></w:styles>',
  ));
  const anchorRpr = '<w:rFonts w:cs="Arial"/><w:lang w:val="en-GB" w:eastAsia="en-GB"/>';
  const body = p('', 'Lang anchor', anchorRpr) + p('', 'Tail');
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace(/<w:body>[\s\S]*?(?=<w:sectPr>)/, `<w:body>${body}`));
  const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

  const boundariesOf = (doc: DocxAgentDocument, fullText: string) => {
    const paraId = doc.session.paragraphs('body').find(entry => entry.text === fullText)!.paraId;
    const pilcrow = doc.session.storySegments('body').find(segment => segment.kind === 'pilcrow' && segment.paraId === paraId);
    if (pilcrow?.kind !== 'pilcrow') throw new Error('missing pilcrow');
    return pilcrow.properties._originalRunBoundaries as Array<{ text: string; marksKey?: string }>;
  };

  for (const placement of [{ after: 'x' }, { before: 'x' }] as const) {
    const doc = await open(bytes);
    const receipt = await insert(doc, 'Lang anchor', {
      ...placement,
      runFormat: 'anchor',
      paragraphs: [
        { text: 'Plain heading', style: 'Heading1' },
        { runs: [{ text: 'Slanted ', italic: true }, { text: 'heading' }], style: 'Heading1' },
        { text: 'Centered copy', style: 'Centered' },
        { runs: [{ text: 'Centered marked', italic: true }], style: 'Centered' },
      ],
    });
    const [plainRef, runsRef, centeredRef] = receipt.results[0].refs as string[];
    expect(doc.read(plainRef).style).toBe('Heading1');
    expect(doc.read(plainRef).runs[0]?.formatting.bold).toBeUndefined();
    expect(doc.read(runsRef).runs.map(run => ({
      text: doc.read(runsRef).text.slice(run.start, run.end),
      bold: Boolean(run.formatting.bold),
      italic: Boolean(run.formatting.italic),
    }))).toEqual([
      { text: 'Slanted ', bold: false, italic: true },
      { text: 'heading', bold: false, italic: false },
    ]);
    expect(doc.read(centeredRef).style).toBe('Centered');
    expect(boundariesOf(doc, 'Plain heading')[0]?.marksKey).toBeUndefined();
    expect(boundariesOf(doc, 'Slanted heading').every(boundary => boundary.marksKey === undefined)).toBe(true);
    expect(boundariesOf(doc, 'Centered copy')[0]?.marksKey).toBeUndefined();
    expect(boundariesOf(doc, 'Centered marked')[0]?.marksKey).toBeDefined();

    const savedXml = await roundTrip(doc);
    for (const text of ['Plain heading', 'Slanted heading']) {
      const paragraph = blocks(savedXml).find(entry => textOf(entry) === text)!;
      expect(paragraph).toContain('<w:pStyle w:val="Heading1"/>');
      const rPrs = runsOf(paragraph);
      expect(rPrs.length).toBeGreaterThan(0);
      for (const rPr of rPrs) {
        expect(rPr).toContain('<w:b w:val="0"/>');
        expect(rPr).toContain('<w:sz w:val="22"/>');
        expect(rPr).toContain('<w:rFonts w:cs="Arial"/>');
        expect(rPr).toMatch(/<w:lang\b[^>]*w:val="en-GB"/);
        expect(rPr).toMatch(/<w:lang\b[^>]*w:eastAsia="en-GB"/);
      }
    }
    const centered = blocks(savedXml).find(entry => textOf(entry) === 'Centered copy')!;
    expect(centered).toContain('<w:pStyle w:val="Centered"/>');
    const centeredRpr = runsOf(centered)[0] ?? '';
    expect(centeredRpr).not.toContain('<w:b w:val="0"/>');
    expect(centeredRpr).toContain('<w:rFonts w:cs="Arial"/>');
    expect(centeredRpr).toMatch(/<w:lang\b[^>]*w:val="en-GB"/);
    expect(centeredRpr).toMatch(/<w:lang\b[^>]*w:eastAsia="en-GB"/);
  }
});

test('marked list continuation copies complex-script marks from run XML and styles', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const styles = await zip.file('word/styles.xml')!.async('string');
  const cs = '<w:bCs/><w:iCs/>';
  zip.file('word/styles.xml', styles.replace('</w:styles>',
    `<w:style w:type="paragraph" w:styleId="ListCs"><w:name w:val="List Cs"/><w:basedOn w:val="Normal"/><w:rPr>${cs}</w:rPr></w:style></w:styles>`,
  ));
  const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
  const xml = await zip.file('word/document.xml')!.async('string');
  const body = p(numPr, 'Direct source', cs) + p(`<w:pStyle w:val="ListCs"/>${numPr}`, 'Styled source');
  zip.file('word/document.xml', xml.replace('<w:sectPr>', `${body}<w:sectPr>`));
  const doc = await open(await zip.generateAsync({ type: 'uint8array' }));

  for (const source of ['Direct source', 'Styled source']) {
    const text = `${source} continued`;
    await insert(doc, source, { after: 'x', list: 'continue', paragraphs: [{ runs: [{ text, bold: false, italic: false }] }] });
    const run = doc.session.storySegments('body').find(segment => segment.kind === 'text' && segment.text === text);
    expect(run?.attributes).toMatchObject({ boldCs: true, italicCs: true });
  }
});

test('explicitly cleared marks in a Normal list continuation stay off after restyling to Quote', async () => {
  const zip = await JSZip.loadAsync(await numberedStyleFixture());
  const styles = await zip.file('word/styles.xml')!.async('string');
  zip.file('word/styles.xml', styles.replace('<w:rPr><w:i/></w:rPr></w:style>',
    '<w:rPr><w:b/><w:i/><w:u w:val="single"/></w:rPr></w:style>',
  ));
  const xml = await zip.file('word/document.xml')!.async('string');
  const normalItem = p('<w:pStyle w:val="Normal"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>', 'Normal item');
  zip.file('word/document.xml', xml.replace('<w:sectPr>', `${normalItem}<w:sectPr>`));
  const doc = await open(await zip.generateAsync({ type: 'uint8array' }));
  const receipt = await insert(doc, 'Normal item', {
    after: 'x', list: 'continue',
    paragraphs: [{ runs: [{ text: 'Off ', bold: false, italic: false, underline: false }, { text: 'follows' }] }],
  });
  const ref = receipt.results[0].refs![0]!;
  await doc.edit({ version: doc.list().version, edits: [{ op: 'set_paragraph_style', paragraph: ref, style: 'Quote' }] });

  const expected = [
    { text: 'Off ', bold: false, italic: false, underline: false },
    { text: 'follows', bold: true, italic: true, underline: true },
  ];
  const reopened = await open(await doc.export());
  for (const target of [doc, reopened]) {
    const paragraph = item(target, 'Off follows');
    const read = target.read(paragraph.ref);
    expect(read.style).toBe('Quote');
    expect(paragraph.list).toEqual({ level: 0 });
    expect(read.runs.map(({ start, end, formatting }) => ({
      text: read.text.slice(start, end),
      bold: Boolean(formatting.bold),
      italic: Boolean(formatting.italic),
      underline: asObject(formatting.underline)?.style === 'single',
    }))).toEqual(expected);
  }
});

test('text-only anchor insertion into a bold paragraph style reopens plain', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const styles = await zip.file('word/styles.xml')!.async('string');
  zip.file('word/styles.xml', styles.replace(/<w:docDefaults>[\s\S]*?<\/w:docDefaults>/, ''));
  const doc = await open(await zip.generateAsync({ type: 'uint8array' }));
  const text = 'Plain copied text';
  await insert(doc, 'Tail', {
    after: 'x', runFormat: 'anchor', paragraphs: [{ text, style: 'Heading1' }],
  });

  const reopened = await open(await doc.export());
  const read = reopened.read(item(reopened, text).ref);
  expect(read.style).toBe('Heading1');
  expect(read.runs.map(run => Boolean(run.formatting.bold))).toEqual([false]);
});

test('plain anchor and list text use the released run record and insertion order', async () => {
  for (const placement of [{ after: 'x' }, { before: 'x' }] as const) {
    const doc = await open();
    const text = 'Copied accent';
    await insert(doc, 'Accent anchor', { ...placement, runFormat: 'anchor', paragraphs: [{ text }] });
    const segments = doc.session.storySegments('body');
    const start = segments.findIndex(segment => segment.kind === 'text' && segment.text === text);
    const mark = segments[start + 1];
    expect(mark?.kind === 'pilcrow' && mark.properties._originalRunBoundaries).toEqual([
      { text, formatting: expect.objectContaining({ italic: true }) },
    ]);
    expect(segments[start]?.attributes).toMatchObject({ boldCs: false, italicCs: false });
  }

  const doc = await open();
  const paraId = doc.session.paragraphs('body').find(paragraph => paragraph.text === 'Bullet item')!.paraId;
  const spy = spyOn(doc.session, 'applyEdits');
  const raw = spyOn(doc.session, 'applyRawOps');
  try {
    continueList(doc.session, { story: 'body', paraId }, [{ text: 'List copy' }]);
    expect(spy.mock.calls[0]?.[0].steps[0]).toMatchObject({ op: 'insertParagraphs', paragraphs: [{ text: '' }] });
    expect(raw.mock.calls[0]?.[1]).toMatchObject([{ op: 'insert', text: 'List copy' }]);
  } finally {
    spy.mockRestore();
    raw.mockRestore();
  }
});
