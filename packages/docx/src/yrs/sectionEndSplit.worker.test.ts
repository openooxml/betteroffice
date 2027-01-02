import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { closeCommandEngines, command, execute, openCommandEngine, selection, TIMEOUT, type CommandArm } from './residentCommandTestSupport';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(closeCommandEngines);

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const NAMES = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="${REL}"`;
const run = (content: string) => `<w:r>${content}</w:r>`, words = (text: string) => run(`<w:t xml:space="preserve">${text}</w:t>`);
const line = (id: number, content: string, settings = '') => `<w:p w14:paraId="0E00000${id}">${settings}${content}</w:p>`;
const character = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`);
const A = 'http://schemas.openxmlformats.org/drawingml/2006', SHAPES = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const drawing = (id: number, text: string) => `<w:drawing><wp:inline xmlns:wp="${A}/wordprocessingDrawing" xmlns:a="${A}/main"><wp:extent cx="900000" cy="300000"/><wp:docPr id="${id}" name="Drawing"/><a:graphic><a:graphicData uri="${SHAPES}"><wps:wsp xmlns:wps="${SHAPES}"><wps:cNvSpPr${text ? ' txBox="1"' : ''}/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="300000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>${text && `<wps:txbx><w:txbxContent>${text}</w:txbxContent></wps:txbx>`}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>`;
/** A text box as Word writes it, with its copy for older apps. */
const box = (id: number, text: string) => run(`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">${drawing(id, text)}</mc:Choice><mc:Fallback><w:pict><v:shape type="#_x0000_t202" style="width:71pt;height:24pt"><v:textbox><w:txbxContent>${text}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>`);
const BOX = box(11, line(8, words('In the box'))), SHAPE = run(drawing(12, ''));
const FIELD = character('begin') + run('<w:instrText xml:space="preserve"> DATE </w:instrText>') + character('separate') + words('May') + character('end');
const HELD = {
  'a drawn shape': SHAPE,
  'a field, its code with xml:space as Word writes it,': FIELD,
  'an equation': '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>',
  'a content control': `<w:sdt><w:sdtPr><w:id w:val="55"/></w:sdtPr><w:sdtContent>${words('held')}</w:sdtContent></w:sdt>`,
};
const PIXEL = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=';
const PICTURE = { text: '', inlines: [{ image: { src: PIXEL, width: 20, height: 20 } }] };
const TABLE = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${line(5, words('Cell'))}</w:tc></w:tr></w:tbl>`;

/** Three lines, the second ending a section with `closing`; the first holds `box`, the last `after`. `named`: it names a namespace. */
async function openPage(closing: string, { box = BOX, before = '', after = '', alone = false, named = false } = {}) {
  const section = '<w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="1300"/></w:sectPr></w:pPr>';
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(`<w:document ${NAMES}><w:body>${line(1, words('First') + box)}${before}${named ? line(2, closing, section).replace('<w:p ', '<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ') : line(2, closing, section)}${line(3, words('Last') + after)}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`)],
  ])));
  const worker = start(9701), client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes: bytes.slice(), ...(alone ? { fieldsInChanges: true } : { collaboration: { clientId: 9701 } }) });
  const engine = worker.sessions[0]! as unknown as CommandArm['engine'];
  const arm = { engine, state: { readOnly: false, selection: null, storedMarks: null, stickyPositions: new Map() }, version: 0, seq: 0 } as unknown as CommandArm;
  const saved = async () => new TextDecoder().decode(unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes))['word/document.xml']!);
  return { client, engine, saved,
    length: () => engine.geometryReader.paragraphSpans('body')[1]!.length,
    paste(at: number, ...lines: (string | typeof PICTURE)[]) {
      arm.state.selection = selection(engine.geometryReader.paragraphSpans('body')[1]!.paraId, at);
      return execute(arm, command(arm, 'pasteFragment', { fragment: { paragraphs: lines.map((line) => typeof line === 'string' ? { text: line } : line) } }));
    },
    across(from: number, to: number, kind: 'paragraphBreak' | 'insertPageBreak' = 'paragraphBreak') {
      const [, first, last] = engine.geometryReader.paragraphSpans('body');
      arm.state.selection = { anchor: { story: 'body', paraId: first!.paraId, offset: from }, focus: { story: 'body', paraId: last!.paraId, offset: to } };
      return execute(arm, command(arm, kind, {}));
    },
    back(index: number, offset = 0) {
      arm.state.selection = selection(engine.geometryReader.paragraphSpans('body')[index]!.paraId, offset);
      return execute(arm, command(arm, 'deleteBackward', {}));
    },
    pageBreak(at: number) {
      arm.state.selection = selection(engine.geometryReader.paragraphSpans('body')[1]!.paraId, at);
      return execute(arm, command(arm, 'insertPageBreak', {}));
    },
    put(at: number) {
      arm.state.selection = selection(engine.geometryReader.paragraphSpans('body')[1]!.paraId, at);
      return execute(arm, command(arm, 'insertImage', { image: { src: PIXEL, width: 20, height: 20 } }));
    },
    enter(anchor: number, focus = anchor, suggesting?: { name: string; date: string }) {
      const paraId = engine.geometryReader.paragraphSpans('body')[1]!.paraId;
      arm.state.selection = selection(paraId, anchor, focus);
      return execute(arm, command(arm, 'paragraphBreak', suggesting ? { suggesting } : {}));
    } };
}

for (const [name, held] of Object.entries(HELD)) {
  for (const [place, closing, at] of [['in front of', held, 0], ['in the words before', words('Closing ') + held, 3], ['right before', words('Closing ') + held + words(' line'), 8]] as const)
    test(`Enter ${place} ${name} in the line that ends a section leaves a document that saves`, async () => {
      const page = await openPage(closing);
      try {
        const before = await page.saved();
        expect(page.enter(at)).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
        expect(await page.saved()).toBe(before);
        const paraId = page.engine.geometryReader.paragraphSpans('body')[1]!.paraId;
        page.engine.splitParagraph({ story: 'body', paraId, offset: at });
        await expect(page.saved()).rejects.toThrow('section');
      } finally { page.client.destroy(); }
    }, TIMEOUT);

  test(`Enter behind ${name} that ends a section adds a line`, async () => {
    const page = await openPage(words('Closing ') + held);
    try {
      expect(page.enter(page.length())).toMatchObject({ status: 'applied' });
      expect(await page.saved()).toContain('Closing ');
    } finally { page.client.destroy(); }
  }, TIMEOUT);

  test(`Enter before ${name} that ends a section adds a line with no text box before the last line`, async () => {
    for (const after of ['', BOX]) {
      const page = await openPage(words('Closing ') + held, { box: '', after });
      try {
        expect(page.enter(3)).toMatchObject({ status: 'applied' });
        expect(await page.saved()).toContain('sing ');
      } finally { page.client.destroy(); }
    }
  }, TIMEOUT);
}

const SIMPLE = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>', DRAWN = run('<w:pict><v:rect id="r" style="width:20pt;height:20pt"/></w:pict>');
for (const [name, closing, at] of [['words', words('Closing line'), 3], ['words, in front of them,', words('Closing line'), 0], ['nothing', '', 0], ['a page number', words('Page ') + SIMPLE, 2], ['a drawn line', words('Drawn ') + DRAWN, 0]] as const)
  test(`Enter in a line with ${name} that ends a section adds a line`, async () => {
    const page = await openPage(closing);
    try {
      expect(page.enter(at)).toMatchObject({ status: 'applied' });
      expect(await page.saved()).toContain('<w:sectPr');
    } finally { page.client.destroy(); }
  }, TIMEOUT);

test('Enter in front of the table before such a line adds a line', async () => {
  const page = await openPage(FIELD, { before: TABLE });
  try {
    expect(page.enter(0)).toMatchObject({ status: 'applied' });
    expect(await page.saved()).toContain('Cell');
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('Enter over selected words before a field and as a suggestion leaves a document that saves', async () => {
  const page = await openPage(words('Closing ') + FIELD);
  try {
    const before = await page.saved();
    const author = { name: 'Reader', date: '2026-01-01T00:00:00Z' };
    for (const result of [page.enter(1, 4), page.enter(3, 3, author), page.enter(2, page.length(), author), page.enter(8, 9, author)]) expect(result).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
    expect(await page.saved()).toBe(before);
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('pasted lines with a picture in the words that end a section leave a document that saves', async () => {
  const page = await openPage(words('Closing line'));
  try {
    const before = await page.saved();
    for (const at of [0, 3]) for (const lines of [[PICTURE, 'One'], ['One', PICTURE]]) expect(page.paste(at, ...lines)).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
    expect(await page.saved()).toBe(before);
    expect(page.paste(3, PICTURE)).toMatchObject({ status: 'applied' });
    expect(page.paste(page.length(), 'One', PICTURE)).toMatchObject({ status: 'applied' });
    expect(await page.saved()).toContain('One');
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('Enter in front of a picture put into such a line leaves a document that saves', async () => {
  const page = await openPage(words('Closing line'));
  try {
    expect(page.put(7)).toMatchObject({ status: 'applied' });
    const before = await page.saved();
    expect(page.enter(3)).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
    expect(await page.saved()).toBe(before);
    page.engine.splitParagraph({ story: 'body', paraId: page.engine.geometryReader.paragraphSpans('body')[1]!.paraId, offset: 3 });
    await expect(page.saved()).rejects.toThrow('section');
  } finally { page.client.destroy(); }
}, TIMEOUT);

for (const [name, held] of Object.entries(HELD)) {
  test(`pasted lines in front of ${name} that ends a section leave a document that saves`, async () => {
    const page = await openPage(words('Closing ') + held);
    try {
      const before = await page.saved();
      for (const at of [0, 3, 8]) expect(page.paste(at, 'One', 'Two')).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
      expect(await page.saved()).toBe(before);
      expect(page.paste(3, 'One')).toMatchObject({ status: 'applied' });
      expect(page.paste(page.length(), 'One', 'Two')).toMatchObject({ status: 'applied' });
      expect(await page.saved()).toContain('Two');
    } finally { page.client.destroy(); }
  }, TIMEOUT);
}

for (const [name, held] of Object.entries(HELD)) test(`Enter in the words behind ${name} in the line that ends a section leaves a document that saves`, async () => {
  const page = await openPage(words('Closing ') + held + words(' line'));
  try {
    const before = await page.saved(), author = { name: 'Reader', date: '2026-01-01T00:00:00Z' };
    const [refused, saves] = held === SHAPE ? [[author], true] : held === FIELD ? [[], true] : [[author, undefined], false];
    for (const suggesting of refused) expect(page.enter(11, 11, suggesting)).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
    expect(await page.saved()).toBe(before);
    if (saves) expect(page.enter(11)).toMatchObject({ status: 'applied' });
    else page.engine.splitParagraph({ story: 'body', paraId: page.engine.geometryReader.paragraphSpans('body')[1]!.paraId, offset: 11 });
    if (saves) expect(await page.saved()).toContain('ine</w:t>');
    else await expect(page.saved()).rejects.toThrow('section');
  } finally { page.client.destroy(); }
}, TIMEOUT);

for (const [name, held] of Object.entries(HELD)) test(`Enter over words from an earlier line up to ${name} that ends a section leaves a document that saves`, async () => {
  const page = await openPage(words('Closing ') + held + words(' line'), { before: line(4, words('Middle')) });
  try {
    const before = await page.saved();
    expect(page.across(2, 3)).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
    expect(await page.saved()).toBe(before);
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('Enter over words from an earlier line into the words that end a section keeps the end of the section', async () => {
  for (const alone of [true, false]) {
    const page = await openPage(words('Closing line'), { before: line(4, words('Middle')), alone });
    try {
      expect(page.across(2, 3)).toMatchObject({ status: 'applied' });
      const lines = (await page.saved()).split('</w:p>');
      expect(lines.find((text) => text.includes('sing line'))).toContain('w:left="1300"');
      expect(lines.some((text) => text.includes('>Mi<'))).toBe(true);
    } finally { page.client.destroy(); }
  }
}, TIMEOUT);

const IN_BOX = {
  'a content control': [HELD['a content control'], [0, 3, 8, 11]],
  'a table': [TABLE, [0, 3, 8, 11]],
  'an equation': [HELD['an equation'], [0, 3, 8, 11]],
  'a field': [FIELD, [0, 3, 8]],
  'a drawn shape': [run(drawing(14, '')), [0, 3, 8]],
} as const;
for (const [name, [inner, places]] of Object.entries(IN_BOX)) test(`Enter beside a text box with ${name} in the line that ends a section leaves a document that saves`, async () => {
  const page = await openPage(words('Closing ') + box(13, (inner === TABLE ? inner : '') + line(6, inner === TABLE ? '' : words('Boxed') + inner)) + words(' line'));
  try {
    const before = await page.saved();
    for (const at of places) expect(page.enter(at)).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
    expect(await page.saved()).toBe(before);
    if (places.length === 3) expect(page.enter(11)).toMatchObject({ status: 'applied' });
    else page.engine.splitParagraph({ story: 'body', paraId: page.engine.geometryReader.paragraphSpans('body')[1]!.paraId, offset: 11 });
    if (places.length === 3) expect(await page.saved()).toContain('Boxed');
    else await expect(page.saved()).rejects.toThrow('section');
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('Enter between a picture and a text box in the line that ends a section leaves a document that saves', async () => {
  const page = await openPage(words('Closing ') + SHAPE + box(13, line(6, words('Boxed'))) + words(' line'));
  try {
    const before = await page.saved();
    expect(page.enter(9)).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
    expect(await page.saved()).toBe(before);
    expect(page.enter(10)).toMatchObject({ status: 'applied' });
    expect(await page.saved()).toContain('Boxed');
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('Enter beside a text box in the line that ends a section adds a line and keeps the box', async () => {
  const held = box(13, line(6, words('Boxed')));
  for (const at of [0, 3, 8, 11]) for (const suggesting of [undefined, { name: 'Reader', date: '2026-01-01T00:00:00Z' }]) {
    const page = await openPage(words('Closing ') + held + words(' line'));
    try {
      expect(page.enter(at, at, suggesting)).toMatchObject({ status: 'applied' });
      expect(await page.saved()).toContain(held);
    } finally { page.client.destroy(); }
  }
}, TIMEOUT);

for (const [name, inner] of Object.entries({ ...HELD, 'a text box with a content control': box(13, line(6, HELD['a content control'])) })) test.skipIf(!readFieldsInChanges)(`Enter in front of ${name} that ends a section adds a line where one person has the document open`, async () => {
  const { sections, held } = await (async () => {
    const page = await openPage(inner);
    try {
      expect(page.enter(0)).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
      const xml = await page.saved(), end = xml.indexOf('</w:p>', xml.indexOf('w:left="1300"') + inner.length);
      return { sections: xml.split('<w:sectPr').length, held: xml.slice(xml.lastIndexOf('<w:p ', xml.indexOf('w:left="1300"')), end) };
    } finally { page.client.destroy(); }
  })();
  expect(held).toContain(inner);
  for (const suggesting of [undefined, { name: 'Reader', date: '2026-01-01T00:00:00Z' }]) {
    const page = await openPage(inner, { alone: true });
    try {
      expect(page.enter(0, 0, suggesting)).toMatchObject({ status: 'applied' });
      const xml = await page.saved();
      expect(xml).toContain(held);
      expect(xml.split('<w:sectPr')).toHaveLength(sections);
    } finally { page.client.destroy(); }
  }
}, TIMEOUT);

const BREAK = run('<w:br w:type="page"/>');
const CONTENTS = line(4, character('begin') + run('<w:instrText xml:space="preserve"> TOC </w:instrText>') + character('separate') + words('One')) + line(6, words('Two'));
for (const alone of [true, false]) {
  const who = alone ? 'alone' : 'with others';
  test(`Backspace at the start of the line in front of a section's last line leaves the last line, ${who}`, async () => {
    for (const [going, ahead] of [[words('Three') + character('end'), CONTENTS], [character('end'), CONTENTS], ['<w:r><w:rPr/></w:r>', line(6, words('Two'))], [words('Three'), line(6, words('Two'))]] as const) {
      const page = await openPage(words('Closing'), { box: '', before: ahead + line(7, going), alone });
      try {
        // Every line is written anew where a field goes.
        const saved = async () => (await page.saved()).replaceAll(' xml:space="preserve"', '').split('</w:p>');
        const last = (await saved()).find((text) => text.includes('Closing'))!;
        expect(page.back(ahead === CONTENTS ? 3 : 2)).toMatchObject({ status: 'applied' });
        const lines = await saved();
        expect(lines.find((text) => text.includes('Closing'))).toBe(last);
        if (ahead === CONTENTS) expect(lines.find((text) => text.includes('>Two'))).toContain('w:fldCharType="end"');
      } finally { page.client.destroy(); }
    }
  }, TIMEOUT);

  test(`Backspace at the start of a section's last line with a page break behind its words keeps the section and the break, ${who}`, async () => {
    for (const front of ['', words('Front')]) {
      const page = await openPage(words('Closing') + BREAK, { box: '', before: line(4, front), alone });
      try {
        expect(page.back(2)).toMatchObject({ status: 'applied' });
        const saved = await page.saved();
        expect(saved).toContain('w:left="1300"');
        expect(saved.split('w:type="page"')).toHaveLength(2);
        expect(saved.replaceAll(/<[^>]*>/g, '')).toBe(`First${front && 'Front'}ClosingLast`);
      } finally { page.client.destroy(); }
    }
  }, TIMEOUT);

  test(`Backspace at the start of a section's last line that names a namespace leaves a document that saves, ${who}`, async () => {
    const page = await openPage(words('Closing'), { box: '', before: line(4, words('Front')), alone, named: true });
    try {
      expect(page.back(2)).toMatchObject({ status: 'applied' });
      for (let save = 0; save < 2; save += 1) expect((await page.saved()).split('</w:p>').find((text) => text.includes('w:left="1300"'))?.replaceAll(/<[^>]*>/g, '')).toBe('FrontClosing');
    } finally { page.client.destroy(); }
  }, TIMEOUT);
}

for (const [name, held] of Object.entries(HELD)) test(`a page break in front of ${name} that ends a section leaves a document that saves`, async () => {
  const page = await openPage(words('Closing ') + held);
  try {
    const before = await page.saved();
    for (const at of [3, 8]) expect(page.pageBreak(at)).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
    expect(await page.saved()).toBe(before);
    expect(page.pageBreak(page.length())).toMatchObject({ status: 'applied' });
    expect(await page.saved()).toContain('w:type="page"');
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('a page break at the start of such a line and in a line of words is put in', async () => {
  for (const [closing, at] of [[words('Closing ') + FIELD, 0], [words('Closing line'), 3]] as const) {
    const page = await openPage(closing);
    try {
      expect(page.pageBreak(at)).toMatchObject({ status: 'applied' });
      expect(await page.saved()).toContain('w:type="page"');
    } finally { page.client.destroy(); }
  }
}, TIMEOUT);

for (const [name, held] of Object.entries(HELD)) test(`a page break over words from an earlier line up to ${name} that ends a section leaves a document that saves`, async () => {
  for (const from of [2, 0]) {
    const page = await openPage(words('Closing ') + held + words(' line'), { before: line(4, words('Middle')) });
    try {
      const before = await page.saved();
      if (from) expect(page.across(from, 3, 'insertPageBreak')).toMatchObject({ status: 'refused', reason: 'unsupported-section-end' });
      else expect(page.across(from, 3, 'insertPageBreak')).toMatchObject({ status: 'applied' });
      if (from) expect(await page.saved()).toBe(before);
      else expect(await page.saved()).toContain('w:left="1300"');
    } finally { page.client.destroy(); }
  }
}, TIMEOUT);

test('a page break over words from an earlier line into the words that end a section keeps the end of the section', async () => {
  for (const alone of [true, false]) {
    const page = await openPage(words('Closing line'), { before: line(4, words('Middle')), alone });
    try {
      expect(page.across(2, 3, 'insertPageBreak')).toMatchObject({ status: 'applied' });
      const saved = await page.saved();
      expect(saved.split('</w:p>').find((text) => text.includes('sing line'))).toContain('w:left="1300"');
      expect(saved.split('w:type="page"')).toHaveLength(2);
    } finally { page.client.destroy(); }
  }
}, TIMEOUT);

for (const alone of [true, false]) test(`Backspace behind a page break in front of a section's last line, and once more, leaves no page break and keeps the section, ${alone ? 'alone' : 'with others'}`, async () => {
  for (const front of [words('Front'), '']) for (const closing of ['', words('Closing')]) {
    const page = await openPage(closing, { box: '', before: line(4, front + BREAK), alone });
    try {
      expect(page.back(2, 1)).toMatchObject({ status: 'applied' });
      expect(await page.saved()).not.toContain('w:type="page"');
      expect(page.back(2)).toMatchObject({ status: 'applied' });
      const saved = await page.saved();
      expect(saved).not.toContain('w:type="page"');
      expect(saved).toContain('w:left="1300"');
      expect(saved.replaceAll(/<[^>]*>/g, '')).toBe(`First${front && 'Front'}${closing && 'Closing'}Last`);
    } finally { page.client.destroy(); }
  }
}, TIMEOUT);
