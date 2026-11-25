import { afterEach, expect, test } from 'bun:test';
import JSZip from 'jszip';
import { openDocx, type DocxAgentDocument, type DocxAgentEdit, type DocxAgentPlainParagraph } from '../src';
import { editFixture } from './fixture';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const numbering = `<w:numbering xmlns:w="${w}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
const HEADING = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>';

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
  zip.file('word/styles.xml', (await zip.file('word/styles.xml')!.async('string')).replace('</w:styles>', `${HEADING}</w:styles>`));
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

type Edit = Extract<DocxAgentEdit, { op: 'insert_paragraphs' }>;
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
  const cases: Array<[string, Omit<Edit, 'op' | 'paragraphs'>]> = [
    ['Tail', { after: 'x' }],
    ['Heading', { after: 'x' }],
    ['Accent anchor', { before: 'x' }],
    ['Accent anchor', { after: 'x', runFormat: 'anchor' }],
    ['Accent anchor', { before: 'x', runFormat: 'anchor' }],
    ['Bullet item', { after: 'x', list: 'continue' }],
  ];
  const bytes = await fixture();
  const withoutIds = (xml: string) => xml.replace(/ w14:(?:paraId|textId)="[^"]*"/g, '');
  for (const [anchor, edit] of cases) {
    const withText = await open(bytes);
    const withRuns = await open(bytes);
    await insert(withText, anchor, { ...edit, paragraphs: [{ text: 'Same words' }, { text: '' }] });
    await insert(withRuns, anchor, { ...edit, paragraphs: [{ runs: [{ text: 'Same words' }] }, { runs: [{ text: '' }] }] });
    expect(withoutIds(await documentXml(await withRuns.export()))).toBe(withoutIds(await documentXml(await withText.export())));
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
  await insert(doc, 'Tail', { after: 'x', paragraphs: [{ style: 'Heading1', runs: [{ text: 'Styled ' }, { text: 'slanted', italic: true }] }] });
  const saved = blocks(await roundTrip(doc)).find(paragraph => textOf(paragraph) === 'Styled slanted')!;
  expect(saved).toContain('<w:pStyle w:val="Heading1"/>');
  expect(marks(saved).map(({ text, italic }) => ({ text, italic }))).toEqual([{ text: 'Styled ', italic: false }, { text: 'slanted', italic: true }]);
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

test('text-only insert_paragraphs type-checks, narrows text to string, and behaves as before', async () => {
  const doc = await open();
  const tail = item(doc, 'Tail').ref;
  const plainParagraph: DocxAgentPlainParagraph = { text: 'Plain line' };
  const plainEdit: DocxAgentEdit = {
    op: 'insert_paragraphs',
    after: tail,
    paragraphs: [plainParagraph, { text: 'Styled line', style: 'Heading1' }],
  };
  const readFirst = (edit: DocxAgentEdit): string => {
    if (edit.op !== 'insert_paragraphs') return '';
    const first = edit.paragraphs[0];
    return first.runs ? first.runs.map(run => run.text).join('') : first.text;
  };
  expect(readFirst(plainEdit)).toBe('Plain line');

  const checkXor = () => {
    // @ts-expect-error text and runs are mutually exclusive
    const both: DocxAgentEdit = { op: 'insert_paragraphs', after: tail, paragraphs: [{ text: 'Both', runs: [{ text: 'Both' }] }] };
    // @ts-expect-error paragraph requires text or runs
    const neither: DocxAgentEdit = { op: 'insert_paragraphs', after: tail, paragraphs: [{ style: 'Heading1' }] };
    return [both, neither];
  };
  void checkXor;

  const receipt = await doc.edit({ version: doc.list().version, edits: [plainEdit] });
  const refs = receipt.results[0].refs as string[];
  expect(refs.map(ref => doc.read(ref).text)).toEqual(['Plain line', 'Styled line']);
  expect(doc.read(refs[1]).style).toBe('Heading1');
  const xml = await roundTrip(doc);
  expect(blocks(xml).map(textOf)).toEqual(['Heading', 'Accent anchor', 'Bullet item', 'Tail', 'Plain line', 'Styled line']);
  expect(blocks(xml).find(paragraph => textOf(paragraph) === 'Styled line')).toContain('<w:pStyle w:val="Heading1"/>');
});

async function numberedStyleFixture(): Promise<Uint8Array> {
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
  zip.file('word/styles.xml', (await zip.file('word/styles.xml')!.async('string')).replace('</w:styles>', `${listStyles}</w:styles>`));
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

test('runs work with numbered list paragraph styles: continue succeeds, direct numbered style is refused', async () => {
  const doc = await open(await numberedStyleFixture());
  const version = doc.list().version;
  const baseline = await documentXml(await doc.export());

  expect(await code(insert(doc, 'Plain', { after: 'x', paragraphs: [{ style: 'ListNumber', runs: [{ text: 'Refused', bold: true }] }] }))).toBe('UNSUPPORTED');
  expect(await code(insert(doc, 'Plain', { before: 'x', paragraphs: [{ style: 'ListNumber', runs: [{ text: 'Refused', bold: true }] }] }))).toBe('UNSUPPORTED');
  expect(await code(insert(doc, 'Style one', { before: 'x', paragraphs: [{ runs: [{ text: 'Refused', bold: true }] }] }))).toBe('UNSUPPORTED');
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
