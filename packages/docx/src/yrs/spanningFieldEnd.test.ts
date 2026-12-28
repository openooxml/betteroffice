import { expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import JSZip from 'jszip';
import { parseDocx } from '../docx';
import { repackDocx } from '../docx/rezip';
import { documentToYrs } from './documentToYrs';
import { createYrsSession, saveYrsDocx, type YrsAuthor, type YrsRawOp, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const DOCUMENT_PART = 'word/document.xml';
const BODY_NEXT = 'BODYNEXT';
const INSERTED = 'INSERTED';
const ENTRY_TWO = 'ENTRYTWO';
const PAGE_MARKERS = ['PAGEONE', 'PAGETWO', 'PAGETHREE'] as const;
const S1_EDITS = [
  ['last', 'SPANEND'],
  ['first', 'SPANSTART'],
  ['after', BODY_NEXT],
  ['none', null],
  ['insert_inside', null],
] as const;
const TOC_EDITS = [
  ['last', 'ENTRYTHREE'],
  ['middle', ENTRY_TWO],
  ['first', 'ENTRYONE'],
  ['after', BODY_NEXT],
  ['none', null],
  ['insert_inside', null],
  ['delete_middle', null],
] as const;

const fieldChar = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const fieldStart = (code: string) =>
  fieldChar('begin') + `<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>` + fieldChar('separate');
const textRun = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const paragraph = (content: string) => `<w:p>${content}</w:p>`;
const identifiedParagraph = (content: string) =>
  `<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="1ABC2000">${content}</w:p>`;
const blockSdt = (content: string) =>
  '<w:sdt><w:sdtPr><w:id w:val="42"/><w:docPartObj>' +
  '<w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/>' +
  `</w:docPartObj></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

function entry(number: number, marker: string, pageMarker: string): string {
  return `<w:hyperlink w:anchor="_Toc${number}" w:history="1">${textRun(marker)}<w:r><w:tab/></w:r>` +
    `${fieldStart(`PAGEREF _Toc${number} \\h`)}${textRun(pageMarker)}${fieldChar('end')}</w:hyperlink>`;
}

function body(scenario: 'S1' | 'TA' | 'TB'): string {
  const end = fieldChar('end');
  const paragraphs = scenario === 'S1' ? [
    fieldStart('QUOTE') + textRun('SPANSTART'),
    textRun('SPANEND') + end + textRun('AFTERSPAN'),
  ] : [
    fieldStart('TOC \\o "1-3" \\h \\z \\u') + entry(1, 'ENTRYONE', PAGE_MARKERS[0]),
    entry(2, ENTRY_TWO, PAGE_MARKERS[1]),
    entry(3, 'ENTRYTHREE', PAGE_MARKERS[2]) + (scenario === 'TA' ? end : ''),
  ];
  if (scenario === 'TB') paragraphs.push(end);
  paragraphs.push(textRun(BODY_NEXT));
  return paragraphs.map(paragraph).join('');
}

function packageBytes(body: string, part?: { kind: string; target: string; xml: string }): Promise<Uint8Array> {
  const zip = new JSZip();
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  zip.file('[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    (part ? `<Override PartName="/word/${part.target}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${part.kind}+xml"/>` : '') +
    '</Types>');
  zip.file('_rels/.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/>` +
    '</Relationships>');
  const word14 = body.includes('w14:') ? ` xmlns:w14="${W14}"` : '';
  let sectPr = '<w:sectPr/>';
  if (part) {
    zip.file(`word/${part.target}`, part.xml);
    zip.file('word/_rels/document.xml.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rIdStory" Type="${rel}/${part.kind}" Target="${part.target}"/>` +
      '</Relationships>');
    if (part.kind === 'header' || part.kind === 'footer') {
      sectPr = `<w:sectPr><w:${part.kind}Reference xmlns:r="${rel}" w:type="default" r:id="rIdStory"/></w:sectPr>`;
    }
  }
  zip.file(DOCUMENT_PART, `<w:document xmlns:w="${W}"${word14} xmlns:v="urn:schemas-microsoft-com:vml"><w:body>${body}${sectPr}</w:body></w:document>`);
  return zip.generateAsync({ type: 'uint8array' });
}

async function packagePart(bytes: Uint8Array | ArrayBuffer, path = DOCUMENT_PART) {
  const zip = await JSZip.loadAsync(bytes);
  const part = zip.file(path);
  if (!part) throw new Error(`Missing ${path}`);
  return part;
}

async function readDocument(bytes: Uint8Array | ArrayBuffer): Promise<string> {
  return (await packagePart(bytes)).async('string');
}

function decodeXmlText(text: string): string {
  const entities: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  return text.replace(/&(amp|lt|gt|quot|apos|#\d+|#x[\da-fA-F]+);/g, (entity, name: string) => {
    if (!name.startsWith('#')) return entities[name] ?? entity;
    const code = name.startsWith('#x') ? Number.parseInt(name.slice(2), 16) : Number(name.slice(1));
    return code <= 0x10ffff ? String.fromCodePoint(code) : entity;
  });
}

interface FieldSpan {
  begin: number;
  end: number | null;
  separates: number[];
  instructions: string[];
  result: string;
  parent: number | null;
}

function storyParagraphs(xml: string) {
  return xml.matchAll(/<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/g);
}

function attribute(tag: string, name: string): string | undefined {
  return tag.split(` ${name}="`)[1]?.split('"')[0];
}

function scanStory(xml: string) {
  const paragraphs: string[] = [];
  const fields: FieldSpan[] = [];
  const open: number[] = [];
  const instructions: string[] = [];
  const tabs: number[] = [];
  const endsAt: Array<number | null> = [];
  const markers: string[] = [];
  const markerFields: number[][] = [];
  const bookmarkNames = new Map<string, string>();
  const revisions: string[] = [];
  const paragraphStack: number[] = [];
  let visible = '';
  let runDepth = 0;
  let ends = 0;
  let unpaired = 0;
  for (const [, opening = '', content = ''] of xml.matchAll(/<([^>]*)>([^<]*)/g)) {
    const tag = opening.replace(/\/$/, '').split(/\s+/, 1)[0];
    if (tag === 'w:p') {
      if (!opening.endsWith('/')) paragraphStack.push(paragraphs.length);
      paragraphs.push('');
      tabs.push(0);
    } else if (tag === '/w:p') {
      paragraphStack.pop();
    } else if (tag === 'w:r' && !opening.endsWith('/')) {
      runDepth += 1;
    } else if (tag === '/w:r') {
      runDepth -= 1;
    }

    let id = attribute(opening, 'w:id') ?? '-';
    let kind: string | undefined;
    switch (tag) {
      case 'w:bookmarkStart':
        kind = 'bs';
        bookmarkNames.set(id, attribute(opening, 'w:name') ?? id);
        id = bookmarkNames.get(id)!;
        break;
      case 'w:bookmarkEnd':
        kind = 'be';
        id = bookmarkNames.get(id) ?? id;
        break;
      case 'w:commentRangeStart': kind = 'cs'; break;
      case 'w:commentRangeEnd': kind = 'ce'; break;
      case 'w:commentReference': kind = 'cr'; break;
      case 'w:moveFromRangeStart':
      case 'w:moveFromRangeEnd':
      case 'w:moveToRangeStart':
      case 'w:moveToRangeEnd':
        kind = tag.slice(2);
        break;
      case 'w:ins':
      case 'w:del':
      case 'w:moveFrom':
      case 'w:moveTo':
        kind = tag.slice(2);
        if (!opening.endsWith('/')) revisions.push(id);
        break;
      case '/w:ins':
      case '/w:del':
      case '/w:moveFrom':
      case '/w:moveTo':
        kind = '/' + tag.slice(3);
        id = revisions.pop() ?? '-';
        break;
    }
    if (kind !== undefined) {
      markers.push(`${kind}:${id}@${visible.length}`);
      markerFields.push(open.slice());
    }

    const index = paragraphStack.at(-1);
    if (index === undefined) continue;
    const showsResult = open.every(field => fields[field]!.separates.length > 0);
    if (tag === 'w:fldChar' && opening.includes('w:fldCharType="begin"')) {
      fields.push({ begin: index, end: null, separates: [], instructions: [], result: '',
        parent: open.at(-1) ?? null });
      endsAt.push(null);
      open.push(fields.length - 1);
    } else if (tag === 'w:fldChar' && opening.includes('w:fldCharType="end"')) {
      ends += 1;
      const field = open.pop();
      if (field === undefined) unpaired += 1;
      else {
        fields[field]!.end = index;
        endsAt[field] = visible.length;
      }
    } else if (tag === 'w:fldChar' && opening.includes('w:fldCharType="separate"')) {
      const field = open.at(-1);
      if (field === undefined) unpaired += 1;
      else fields[field]!.separates.push(index);
    } else if (tag === 'w:instrText' && !opening.endsWith('/')) {
      const code = decodeXmlText(content);
      const field = open.at(-1);
      if (field === undefined) unpaired += 1;
      else {
        if (fields[field]!.separates.length) unpaired += 1;
        fields[field]!.instructions.push(code);
      }
      instructions.push(code);
    } else if (tag === 'w:t' && showsResult && !opening.endsWith('/')) {
      const value = decodeXmlText(content);
      visible += value;
      paragraphs[index] += value;
      for (const field of open) {
        if (fields[field]!.separates.length) fields[field]!.result += value;
      }
    } else if (tag === 'w:tab' && showsResult && runDepth > 0) {
      tabs[index] = tabs[index]! + 1;
      visible += '\t';
    }
  }
  return { story: { paragraphs, fields, instructions }, ends, endsAt, visible, tabs, markers,
    markerFields, unpaired: unpaired + open.length };
}

function inspect(xml: string) {
  const saved = scanStory(xml);
  expect(saved.unpaired).toBe(0);
  return saved.story;
}

const spanningCodeParagraphs = [
  '<w:r><w:t xml:space="preserve">Line 041 </w:t></w:r>' + fieldChar('begin') +
    '<w:r><w:instrText xml:space="preserve"> IF 1 = 1 </w:instrText></w:r>',
  '<w:r w:rsidR="10000000"><w:rPr><w:b/></w:rPr><w:instrText xml:space="preserve">"yes" </w:instrText></w:r>',
  '<w:r><w:instrText xml:space="preserve">"no" </w:instrText></w:r>',
  fieldChar('separate') + textRun('yes') + fieldChar('end'),
];
const spanningCode = spanningCodeParagraphs.map((content, index) =>
  `<w:p w14:paraId="1000000${index}">${content}</w:p>`).join('');
const afterSpanningCode = paragraph(textRun('After the field')) + '<!-- x--y -->' + paragraph(textRun(BODY_NEXT));

for (const changeMargin of [false, true]) {
  const name = 'deletion after a table in an open field preserves the following IF on a whole save';
  test(changeMargin ? `${name} with a margin change` : name, async () => {
    const box = paragraph(`<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${
      paragraph(textRun('Box title'))
    }</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`);
    const section = '<w:p w14:paraId="10000004"><w:pPr><w:sectPr><w:pgMar w:left="1440"/></w:sectPr></w:pPr>' +
      textRun('Cover') + '</w:p>';
    const table = '<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc>' +
      paragraph(textRun('Cell')) + '</w:tc></w:tr></w:tbl>';
    const notes = `<w:p w14:paraId="10000006">${textRun('Notes.')}</w:p>`;
    const code = spanningCodeParagraphs.map(paragraph).join('');
    const source = box + section + paragraph(fieldStart('QUOTE "Form"')) + table + notes +
      paragraph(textRun('End of form.')) + paragraph(fieldChar('end')) + code;
    const edit = (session: YrsSession) => {
      if (changeMargin) session.setSectionProperties('10000004', { margins: { left: 1800 } });
      const result = session.applyEdits({
        expectVersion: session.version(),
        steps: [{ op: 'deleteParagraphs', story: 'body', firstParaId: '10000006', lastParaId: '10000006' }],
      });
      expect(result.ok).toBe(true);
      const plan = session.paragraphSavePlan();
      const parts = [...(plan.splicedParts ?? []), ...(plan.sectionSplicedParts ?? []), ...plan.patchedParts];
      expect(parts.map(({ part }) => part)).not.toContain(DOCUMENT_PART);
    };
    const xml = await editAndSave(source, edit);
    const whole = await editAndSave(source.replace(table, '<!-- x--y -->' + table), edit);
    expect(xml).toBe(whole);
    expect(xml).not.toContain('Notes.');
    expect(xml).toContain('End of form.');
    expect(xml).toContain(code);
    expect(xml).toContain(`w:left="${changeMargin ? 1800 : 1440}"`);
  }, 30_000);
}

for (const [location, withParagraphIds] of [['body', true], ['table cell', true], ['body', false], ['table cell', false]] as const) {
  const name = `whole-body save preserves field code spanning paragraphs in the ${location}`;
  test(withParagraphIds ? name : `${name} without paragraph ids`, async () => {
    const code = withParagraphIds ? spanningCode : spanningCodeParagraphs.map(paragraph).join('');
    const sourceBody = (location === 'body' ? code :
      `<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc>${code}</w:tc></w:tr></w:tbl>`) + afterSpanningCode;
    const source = await packageBytes(sourceBody);
    const session = await createYrsSession();
    try {
      session.openDocx(source, true);
      const target = session.searchText(BODY_NEXT, { caseSensitive: true })[0]!;
      const { story, paraId } = target;
      session.replaceRange({ story, start: { paraId, offset: target.start }, end: { paraId, offset: target.end } }, INSERTED);
      const plan = session.paragraphSavePlan();
      expect([...(plan.splicedParts ?? []), ...plan.patchedParts].map(({ part }) => part)).not.toContain(DOCUMENT_PART);

      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
      const reopened = await parseDocx(bytes, { preloadFonts: false });
      expect(reopened.package.document.content).toHaveLength(location === 'body' ? 6 : 3);
      if (location === 'table cell') {
        const [table] = reopened.package.document.content;
        expect(table?.type === 'table' && table.rows[0]?.cells[0]?.content.length).toBe(4);
      }
      const xml = await readDocument(bytes);
      expect(xml).toContain(code);
      const saved = inspect(xml);
      const expected = inspect(sourceBody);
      expect(saved.paragraphs).toHaveLength(expected.paragraphs.length);
      expect(saved.paragraphs.at(-1)).toBe(INSERTED);
      expect(saved.fields).toHaveLength(1);
      const [savedField] = saved.fields;
      expect(savedField!.instructions.join('').trim().replace(/\s+/g, ' ')).toBe('IF 1 = 1 "yes" "no"');
      expect(savedField!.result).toBe('yes');
      expect(savedField!.separates).toEqual(expected.fields[0]!.separates);
      expect(savedField!.end).toBe(expected.fields[0]!.end);
    } finally {
      session.destroy();
    }
  }, 30_000);
}

const comments = `<w:comments xmlns:w="${W}"><w:comment w:id="3" w:author="Ada">${paragraph(textRun('Note'))}</w:comment></w:comments>`;
const notedTable = (...cells: string[]) =>
  '<w:commentRangeStart w:id="3"/>' + paragraph(textRun('Noted')) + '<w:commentRangeEnd w:id="3"/>' +
  paragraph('<w:r><w:commentReference w:id="3"/></w:r>') +
  `<w:tbl><w:tblGrid>${'<w:gridCol w:w="2400"/>'.repeat(cells.length)}</w:tblGrid><w:tr>${cells.map((cell) => `<w:tc>${paragraph(textRun(cell))}</w:tc>`).join('')}</w:tr></w:tbl>`;
for (const [name, beside, edit] of [
  ['deleting a contents line', paragraph(fieldStart('TOC \\h') + entry(1, 'ENTRYONE', PAGE_MARKERS[0])) +
    `<w:p w14:paraId="10000008">${entry(2, ENTRY_TWO, PAGE_MARKERS[1])}</w:p>` + paragraph(fieldChar('end')),
  (session: YrsSession) => expect(session.applyEdits({
    expectVersion: session.version(),
    steps: [{ op: 'deleteParagraphs', story: 'body', firstParaId: '10000008', lastParaId: '10000008' }],
  }).ok).toBe(true)],
  ['shading a cell', notedTable('Cell'), (session: YrsSession) => {
    const cell = { story: 'body', tableIndex: 0, row: 0, column: 0 };
    session.setCellShading({ anchor: cell, head: cell }, 'FFEE00');
  }],
  ['merging two cells', notedTable('Left', 'Right'), (session: YrsSession) => {
    const anchor = { story: 'body', tableIndex: 0, row: 0, column: 0 };
    session.mergeCells({ anchor, head: { ...anchor, column: 1 } });
    expect(session.paragraphSavePlan().splicedParts?.flatMap(({ tablePatches }) => tablePatches ?? [])).toHaveLength(1);
  }],
] as const) {
  test(`${name} keeps an untouched field code spanning paragraphs when the short save is refused`, async () => {
    const untouched = paragraph('<w:proofErr w:type="spellStart"/>' + textRun('Untouched') + '<w:proofErr w:type="spellEnd"/>');
    const source = untouched + spanningCode + beside + paragraph(textRun('Last'));
    const xml = await editAndSave(
      await packageBytes(source, { kind: 'comments', target: 'comments.xml', xml: comments }),
      (session) => {
        edit(session);
        expect(session.paragraphSavePlan().splicedParts?.map(({ part }) => part)).toContain(DOCUMENT_PART);
      },
    );
    expect(xml).not.toContain('<w:proofErr');
    expect(xml).toContain(spanningCode);
  }, 30_000);
}

const codeFirst = spanningCode.replace('<w:r><w:t xml:space="preserve">Line 041 </w:t></w:r>', '');
const alignCode = (session: YrsSession) => {
  const at = { paraId: '10000000', offset: 0 };
  session.setParagraphAttrs({ story: 'body', start: at, end: at }, { alignment: 'center' });
};

test('a comment that ends between two paragraphs ends once beside an aligned field code spanning paragraphs', async () => {
  const noted = `<w:p><w:commentRangeStart w:id="3"/>${textRun('Noted')}</w:p><w:commentRangeEnd w:id="3"/>` +
    paragraph('<w:r><w:commentReference w:id="3"/></w:r>');
  const xml = await editAndSave(
    await packageBytes(codeFirst + noted, { kind: 'comments', target: 'comments.xml', xml: comments }), alignCode,
  );
  expect(xml.match(/<w:commentRange(?:Start|End) /g)).toEqual(['<w:commentRangeStart ', '<w:commentRangeEnd ']);
}, 30_000);

test('text typed behind a table that ends the document stays behind it beside an aligned field code spanning paragraphs', async () => {
  const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc>${paragraph(textRun('Cell'))}</w:tc></w:tr></w:tbl>`;
  const xml = await editAndSave(await packageBytes(codeFirst + table), (session) => {
    alignCode(session);
    const last = (session.paragraphSpans('body') as Array<{ paraId: string; length: number }>).at(-1)!;
    session.insertText({ story: 'body', paraId: last.paraId, offset: last.length }, 'TYPED');
  });
  expect(xml.slice(xml.indexOf('</w:tbl>'))).toContain('TYPED');
  expect(xml.split('TYPED')).toHaveLength(2);
}, 30_000);

test('text typed behind a table in content controls that ends the document stays behind it beside a new margin', async () => {
  const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:sdt><w:sdtContent><w:tr><w:tc>${paragraph(textRun('Cell'))}</w:tc></w:tr></w:sdtContent></w:sdt></w:tbl>`;
  const before = `<w:commentRangeStart w:id="7"/><w:p w14:paraId="20000000">${textRun('First')}</w:p><w:commentRangeEnd w:id="7"/>`;
  const xml = await editAndSave(await packageBytes(before + table), (session) => {
    session.setSectionProperties('final', { margins: { left: 1800 } });
    session.insertText({ story: 'body', paraId: '20000000', offset: 1 }, 'X');
    const last = (session.paragraphSpans('body') as Array<{ paraId: string; length: number }>).at(-1)!;
    session.insertText({ story: 'body', paraId: last.paraId, offset: last.length }, 'TYPED');
  });
  expect(xml).toContain('w:left="1800"');
  expect(xml.slice(xml.indexOf('</w:tbl>'))).toContain('TYPED');
  expect(xml.split('TYPED')).toHaveLength(2);
}, 30_000);

test('a field code spanning paragraphs keeps an aligned middle line when a margin changes', async () => {
  const at = { paraId: '10000001', offset: 0 };
  const xml = await editAndSave(await packageBytes(spanningCode + paragraph(textRun('Last'))), (session) => {
    session.setSectionProperties('final', { margins: { left: 1800 } });
    session.setParagraphAttrs({ story: 'body', start: at, end: at }, { alignment: 'center' });
  });
  expect(xml).toContain('w:left="1800"');
  const paragraphs = xml.match(/<w:p [\s\S]*?<\/w:p>/g)!;
  expect(paragraphs.filter((p) => p.includes('<w:jc w:val="center"/>'))).toEqual([expect.stringContaining('"yes" ')]);
  expect(inspect(xml).fields[0]!.instructions.join('').trim().replace(/\s+/g, ' ')).toBe('IF 1 = 1 "yes" "no"');
}, 30_000);

test.each(['', ' beside a new margin'])('bold over the first paragraph of a field code spanning paragraphs%s is reported when the source is kept', async (margin) => {
  const session = await createYrsSession();
  try {
    const source = codeFirst.replace('<w:p ', '<w:p w:rsidR="00123456" ');
    session.seedFromDocx(await packageBytes(source));
    if (margin) session.setSectionProperties('final', { margins: { left: 1800 } });
    session.formatRange({
      story: 'body', start: { paraId: '10000000', offset: 0 }, end: { paraId: '10000000', offset: 1 },
    }, { bold: true });
    const { bytes, keptUnchanged } = await saveYrsDocx(session, { updateModifiedDate: false });
    expect(await readDocument(bytes)).toContain(source);
    expect(keptUnchanged?.paragraphs.map(({ paraId }) => paraId)).toEqual(['10000000']);
  } finally {
    session.destroy();
  }
}, 30_000);

const instructionRun = (text: string) => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
const label = '<w:r><w:t xml:space="preserve">Line 041 </w:t></w:r>';
const spanningStart = (code: string) => fieldChar('begin') + instructionRun(code);
const spanningResult = (result: string) => fieldChar('separate') + textRun(result) + fieldChar('end');

for (const [name, source, texts, fields] of [
  ['chained fields sharing a paragraph', [
    label + spanningStart(' IF 1 = 1 '),
    instructionRun('"yes" "no" '),
    spanningResult('yes') + '<w:r><w:t xml:space="preserve"> and </w:t></w:r>' + spanningStart(' IF 1 = 1 '),
    instructionRun('"again" "no" '),
    spanningResult('again'),
  ], ['Line 041 ', '', 'yes and ', '', 'again'], [[0, 'IF', ''], [2, 'IF', '']]],
  ['a nested field inside spanning code', [
    label + spanningStart(' IF '),
    fieldStart('PAGE') + textRun('1') + fieldChar('end') + instructionRun(' = 1 "yes" "no" '),
    spanningResult('yes'),
  ], ['Line 041 ', '1', 'yes'], [[0, 'IF', ''], [1, 'PAGE', '1']]],
] as const) {
  test(`whole-body save of ${name} without paragraph ids keeps the earlier write`, async () => {
    const session = await createYrsSession();
    try {
      session.openDocx(await packageBytes(source.map(paragraph).join('') + afterSpanningCode), true);
      const { story, paraId, start, end } = session.searchText(BODY_NEXT, { caseSensitive: true })[0]!;
      session.replaceRange({ story, start: { paraId, offset: start }, end: { paraId, offset: end } }, INSERTED);
      const plan = session.paragraphSavePlan();
      expect([...(plan.splicedParts ?? []), ...plan.patchedParts].map(({ part }) => part)).not.toContain(DOCUMENT_PART);

      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
      const saved = inspect(await readDocument(bytes));
      expect(saved.paragraphs).toEqual([...texts, 'After the field', INSERTED]);
      expect(saved.fields.map(({ begin, separates, end, parent, instructions, result }) => [
        begin, separates, end, parent, instructions.join('').trim().split(/\s+/, 1)[0], result,
      ])).toEqual(fields.map(([at, code, result]) => [at, [at], at, null, code, result]));
    } finally {
      session.destroy();
    }
  }, 30_000);
}

for (const edit of ['result text', 'code text', 'code paragraph deletion'] as const) {
  test(`whole-body save keeps the previous field output after ${edit}`, async () => {
    const session = await createYrsSession();
    try {
      session.openDocx(await packageBytes(spanningCode + afterSpanningCode), true);
      const story = 'body';
      const { paraId } = session.paragraphs(story)[1]!;
      if (edit === 'result text') {
        insertInText(session, 'yes', 1, INSERTED);
      } else if (edit === 'code text') {
        expect(session.insertText({ story, paraId, offset: 0 }, INSERTED).range).toBeDefined();
      } else {
        const result = session.applyEdits({
          expectVersion: session.version(),
          steps: [{ op: 'deleteParagraphs', story, firstParaId: paraId, lastParaId: paraId }],
        });
        expect(result.ok).toBe(true);
      }
      const plan = session.paragraphSavePlan();
      expect([...(plan.splicedParts ?? []), ...plan.patchedParts].map(({ part }) => part)).not.toContain(DOCUMENT_PART);

      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = await readDocument(bytes);
      const expected = paragraph(spanningCodeParagraphs[0]! + fieldChar('separate') + fieldChar('end')) +
        (edit === 'code paragraph deletion' ? '' : paragraph(edit === 'code text' ? textRun(INSERTED) : '')) +
        paragraph('') + paragraph(textRun(edit === 'result text' ? `y${INSERTED}es` : 'yes')) + afterSpanningCode;
      expect(inspect(xml)).toEqual(inspect(expected));
      if (edit === 'code paragraph deletion') expect(xml).not.toContain('w14:paraId="10000001"');
    } finally {
      session.destroy();
    }
  }, 30_000);
}

function spanningSaveMetrics(xml: string, expectedXml: string) {
  const actual = scanStory(xml);
  const expected = scanStory(expectedXml);
  const pageRefs = (fields: FieldSpan[]) => fields.flatMap(field => {
    const code = field.instructions.join('');
    return field.end !== null && code.trim().split(/\s+/, 1)[0] === 'PAGEREF' ? [code] : [];
  });
  const actualRefs = pageRefs(actual.story.fields);
  const expectedRefs = pageRefs(expected.story.fields);
  let kept = 0;
  for (const code of expectedRefs) {
    const index = actualRefs.indexOf(code);
    if (index < 0) continue;
    actualRefs.splice(index, 1);
    kept += 1;
  }
  const instr = JSON.stringify(actual.story.instructions) === JSON.stringify(expected.story.instructions)
    ? 'same' : 'changed';
  const endPara = actual.story.fields[0]?.end ?? 'none';
  const expectedEnd = expected.endsAt[0];
  const after = expectedEnd == null ? -1 : actual.visible.lastIndexOf(expected.visible.slice(expectedEnd));
  const end = actual.endsAt[0];
  const outside = end != null && after >= 0 && end <= after;
  const summary =
    `begins=${actual.story.fields.length} ends=${actual.ends} instr=${instr} ` +
    `pageref=${kept}/${expectedRefs.length} endpara=${endPara} after=${outside ? 'outside' : 'inside'} ` +
    `markers=${actual.markers.join(',') || '-'}`;
  return { actual, expected, summary };
}

function reportSpanningSave(xml: string, expectedXml: string, caseName: string) {
  const metrics = spanningSaveMetrics(xml, expectedXml);
  console.log(`SPANDIFF session ${caseName} ${metrics.summary}`);
  return metrics;
}

function assertSpanningSave(xml: string, expectedXml: string, caseName: string): void {
  const { actual, expected } = reportSpanningSave(xml, expectedXml, caseName);
  expect(actual.unpaired).toBe(expected.unpaired);
  expect(actual.story).toEqual(expected.story);
  expect(actual.tabs).toEqual(expected.tabs);
  expect(actual.endsAt).toEqual(expected.endsAt);
  expect(actual.markers).toEqual(expected.markers);
  expect(actual.markerFields).toEqual(expected.markerFields);
}

function shiftFields(fields: FieldSpan[], after: number, by: number) {
  const shift = (index: number) => index > after ? index + by : index;
  for (const field of fields) {
    field.begin = shift(field.begin);
    if (field.end !== null) field.end = shift(field.end);
    field.separates = field.separates.map(shift);
  }
}

for (const scenario of ['S1', 'TA', 'TB'] as const) {
  const edits = scenario === 'S1' ? S1_EDITS : TOC_EDITS;
  for (const [edit, marker] of edits) {
    test(`${scenario} preserves field boundaries after session save (${edit})`, async () => {
      const sourceBody = body(scenario);
      const source = await packageBytes(sourceBody);
      const expected = inspect(sourceBody);
      const session = await createYrsSession();
      try {
        session.seedFromDocx(source);
        if (marker !== null) {
          const match = session.searchText(marker, { caseSensitive: true }).find(({ story }) => story === 'body');
          if (match) {
            session.insertText({ story: match.story, paraId: match.paraId, offset: match.end }, ' edited');
          } else if (scenario === 'S1' && edit === 'first') {
            const [paragraph] = session.paragraphSpans('body');
            const [field] = session.storySegments('body');
            if (paragraph?.length !== 1 || field?.kind !== 'embed' || field.embedKind !== 'field' ||
                field.payload.displayText !== marker) throw new Error('Missing cached field result at the edit position');
            session.insertText({ story: 'body', paraId: paragraph.paraId, offset: paragraph.length }, ' edited');
          } else {
            throw new Error('Missing searchable edit marker');
          }
          const replace = (text: string) => text.replace(marker, `${marker} edited`);
          expected.paragraphs = expected.paragraphs.map(replace);
          for (const field of expected.fields) field.result = replace(field.result);
        } else if (edit === 'insert_inside' || edit === 'delete_middle') {
          const story = 'body';
          const index = scenario === 'S1' ? 0 : 1;
          const paragraph = session.paragraphs(story)[index];
          if (!paragraph) throw new Error(`Missing paragraph for ${edit}`);
          const { paraId } = paragraph;
          const result = session.applyEdits({
            expectVersion: session.version(),
            steps: [edit === 'insert_inside'
              ? { op: 'insertParagraphs', target: { story, paraId }, at: 'end', paragraphs: [{ text: INSERTED }] }
              : { op: 'deleteParagraphs', story, firstParaId: paraId, lastParaId: paraId }],
          });
          expect(result.ok).toBe(true);
          const outer = expected.fields[0]!;
          if (edit === 'insert_inside') {
            const offset = expected.paragraphs.slice(0, index + 1).join('').length;
            expected.paragraphs.splice(index + 1, 0, INSERTED);
            outer.result = outer.result.slice(0, offset) + INSERTED + outer.result.slice(offset);
            shiftFields(expected.fields, index, 1);
          } else {
            const [removed] = expected.paragraphs.splice(index, 1);
            const [field] = expected.fields.splice(index + 1, 1);
            outer.result = outer.result.replace(removed!, '');
            expected.instructions = expected.instructions.filter((code) => !field!.instructions.includes(code));
            shiftFields(expected.fields, index, -1);
          }
        }
        const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
        const actual = inspect(await readDocument(bytes));
        expect(actual.paragraphs).toEqual(expected.paragraphs);
        expect(actual.instructions).toEqual(expected.instructions);
        expect(actual.fields).toEqual(expected.fields);
        const reopened = await parseDocx(bytes, { preloadFonts: false });
        const [first] = reopened.package.document.content;
        const field = first?.type === 'paragraph' ? first.content.find(node => node.type === 'complexField') : undefined;
        expect(field?.structuredResult?.blockCount).toBe(expected.fields[0]!.end!);
      } finally {
        session.destroy();
      }
    }, 30_000);
  }
}

function insertInText(session: YrsSession, marker: string, offset: number, text: string, storyId = 'body'): void {
  const match = session.searchText(marker, { caseSensitive: true }).find(({ story }) => story === storyId);
  if (!match) throw new Error(`Missing editable text ${marker}`);
  session.insertText({ story: match.story, paraId: match.paraId, offset: match.start + offset }, text);
}

for (const fullWrite of [false, true]) {
  test(`a block SDT keeps its TOC on ${fullWrite ? 'whole' : 'session'} saves`, async () => {
    const source = blockSdt(body('TA').replace(paragraph(textRun(BODY_NEXT)), '')) +
      paragraph(textRun(BODY_NEXT));
    const story = 'body:sdt0';
    for (const marker of ['ENTRYONE', 'ENTRYTHREE']) {
      const xml = await editAndSave(source, session => {
        insertInText(session, marker, 1, ' EDIT ', story);
      }, fullWrite);
      expect(inspect(xml)).toEqual(inspect(source.replace(marker, marker[0] + ' EDIT ' + marker.slice(1))));
      expect(inspect(xml.split('</w:sdtContent>')[0]!).fields[0]?.end).toBe(2);
    }
    const middle = paragraph(entry(2, ENTRY_TWO, PAGE_MARKERS[1]));
    for (const edit of ['insert', 'delete'] as const) {
      const xml = await editAndSave(source, session => {
        const { paraId } = session.paragraphs(story)[1]!;
        const result = session.applyEdits({
          expectVersion: session.version(),
          steps: [edit === 'insert'
            ? { op: 'insertParagraphs', target: { story, paraId }, at: 'end', paragraphs: [{ text: INSERTED }] }
            : { op: 'deleteParagraphs', story, firstParaId: paraId, lastParaId: paraId }],
        });
        expect(result.ok).toBe(true);
      }, fullWrite);
      const expected = source.replace(middle, edit === 'insert' ? middle + paragraph(textRun(INSERTED)) : '');
      expect(inspect(xml)).toEqual(inspect(expected));
      expect(inspect(xml.split('</w:sdtContent>')[0]!).fields[0]?.end).toBe(edit === 'insert' ? 3 : 1);
    }
  }, 30_000);
}

test('deleting the sole continuation puts the carried end after an empty field result', async () => {
  const opening = textRun('BEFORE') + fieldStart('QUOTE');
  const tail = paragraph(textRun(BODY_NEXT));
  const source = paragraph(opening) + paragraph(fieldChar('end')) + tail;
  for (const fullWrite of [false, true]) {
    const xml = await editAndSave(source, session => {
      const { paraId } = session.paragraphs('body')[1]!;
      const result = session.applyEdits({
        expectVersion: session.version(),
        steps: [{ op: 'deleteParagraphs', story: 'body', firstParaId: paraId, lastParaId: paraId }],
      });
      expect(result.ok).toBe(true);
    }, fullWrite);
    expect(inspect(xml)).toEqual(inspect(paragraph(opening + fieldChar('end')) + tail));
  }
}, 30_000);

async function editAndSave(
  source: string | Uint8Array,
  edit: (session: YrsSession) => void,
  fullWrite = false,
  seeder: 'native' | 'projected' = 'native',
  readSaved: (bytes: Uint8Array | ArrayBuffer) => Promise<string> = readDocument,
): Promise<string> {
  const bytes = typeof source === 'string' ? await packageBytes(source) : source;
  const session = await createYrsSession();
  try {
    if (seeder === 'native') {
      session.seedFromDocx(bytes);
    } else {
      session.openDocx(bytes, false);
      documentToYrs(session, await parseDocx(bytes, { preloadFonts: false }));
    }
    edit(session);
    if (fullWrite) {
      const base = session.materializeDocx();
      if (!base) throw new Error('Missing session source model');
      return readSaved(await repackDocx(yrsToDocument(session, base), { updateModifiedDate: false }));
    }
    return readSaved((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
  } finally {
    session.destroy();
  }
}

function fieldMarkerCounts(xml: string): number[][] {
  return Array.from(storyParagraphs(xml), ([p]) => [
    [...p.matchAll(/w:fldCharType="begin"/g)].length,
    [...p.matchAll(/w:fldCharType="end"/g)].length,
  ]);
}

for (const fullWrite of [false, true]) {
  const route = fullWrite ? 'whole' : 'session';
  test(`a body field closes in its table cell on ${route} saves`, async () => {
    const first = paragraph(fieldStart('TOC \\o "1-3" \\h') + textRun('Chapter One entry\t4'));
    const last = identifiedParagraph(textRun('Chapter Three entry\t14') + fieldChar('end'));
    const source = first + `<w:tbl><w:tr><w:tc>${last}</w:tc></w:tr></w:tbl>` + paragraph(textRun(BODY_NEXT));
    const xml = await editAndSave(source, session => {
      insertInText(session, BODY_NEXT, BODY_NEXT.length, ' edited');
    }, fullWrite);
    expect(fieldMarkerCounts(xml)).toEqual([[1, 0], [0, 1], [0, 0]]);
    const cell = xml.match(/<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/)?.[1] ?? '';
    expect(fieldMarkerCounts(cell)).toEqual([[0, 1]]);
    expect(inspect(xml).paragraphs[2]).toBe(`${BODY_NEXT} edited`);
  }, 30_000);

  test(`a header field keeps its closing paragraph on ${route} saves`, async () => {
    const header = paragraph(fieldStart('QUOTE "x"') + textRun('Header one\t4')) +
      paragraph(textRun('Header three\t14') + fieldChar('end'));
    const source = await packageBytes(paragraph(textRun(BODY_NEXT)), {
      kind: 'header', target: 'header1.xml', xml: `<w:hdr xmlns:w="${W}">${header}</w:hdr>`,
    });
    const xml = await editAndSave(source, session => {
      insertInText(session, BODY_NEXT, BODY_NEXT.length, ' edited');
    }, fullWrite, 'native', async bytes => {
      const part = await packagePart(bytes, 'word/header1.xml');
      expect(fieldMarkerCounts(await part.async('string'))).toEqual([[1, 0], [0, 1]]);
      return readDocument(bytes);
    });
    expect(fieldMarkerCounts(xml)).toEqual([[0, 0]]);
    expect(inspect(xml).paragraphs).toEqual([`${BODY_NEXT} edited`]);
  }, 30_000);

  test(`a footer field keeps its closing paragraph on ${route} saves`, async () => {
    const footer = paragraph(fieldStart('QUOTE "x"') + textRun('Footer one')) +
      paragraph(textRun('Footer two') + fieldChar('end'));
    const source = await packageBytes(paragraph(textRun(BODY_NEXT)), {
      kind: 'footer', target: 'footer1.xml', xml: `<w:ftr xmlns:w="${W}">${footer}</w:ftr>`,
    });
    const xml = await editAndSave(source, session => {
      insertInText(session, BODY_NEXT, BODY_NEXT.length, ' edited');
    }, fullWrite, 'native', async bytes => {
      const part = await packagePart(bytes, 'word/footer1.xml');
      expect(fieldMarkerCounts(await part.async('string'))).toEqual([[1, 0], [0, 1]]);
      return readDocument(bytes);
    });
    expect(inspect(xml).paragraphs).toEqual([`${BODY_NEXT} edited`]);
  }, 30_000);

  test(`a footnote field keeps its closing paragraph on ${route} saves`, async () => {
    const footnote = paragraph(fieldStart('QUOTE "x"') + textRun('Footnote one')) +
      paragraph(textRun('Footnote two') + fieldChar('end'));
    const footnotes = `<w:footnotes xmlns:w="${W}">` +
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
      `<w:footnote w:id="1">${footnote}</w:footnote></w:footnotes>`;
    const body = paragraph(textRun('Footnote anchor') + '<w:r><w:footnoteReference w:id="1"/></w:r>') +
      paragraph(textRun(BODY_NEXT));
    const source = await packageBytes(body, { kind: 'footnotes', target: 'footnotes.xml', xml: footnotes });
    const xml = await editAndSave(source, session => {
      insertInText(session, BODY_NEXT, BODY_NEXT.length, ' edited');
    }, fullWrite, 'native', async bytes => {
      const part = await packagePart(bytes, 'word/footnotes.xml');
      expect(fieldMarkerCounts(await part.async('string'))).toEqual([[0, 0], [0, 0], [1, 0], [0, 1]]);
      return readDocument(bytes);
    });
    expect(inspect(xml).paragraphs).toEqual(['Footnote anchor', `${BODY_NEXT} edited`]);
  }, 30_000);

  test(`a comment field keeps its closing paragraph on ${route} saves`, async () => {
    const comment = paragraph(fieldStart('QUOTE "x"') + textRun('Comment one')) +
      paragraph(textRun('Comment two') + fieldChar('end'));
    const comments = `<w:comments xmlns:w="${W}"><w:comment w:id="0" w:author="Author">${comment}</w:comment></w:comments>`;
    const body = paragraph('<w:commentRangeStart w:id="0"/>' + textRun('Comment anchor') +
      '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>') + paragraph(textRun(BODY_NEXT));
    const source = await packageBytes(body, { kind: 'comments', target: 'comments.xml', xml: comments });
    const xml = await editAndSave(source, session => {
      insertInText(session, BODY_NEXT, BODY_NEXT.length, ' edited');
    }, fullWrite, 'native', async bytes => {
      const part = await packagePart(bytes, 'word/comments.xml');
      expect(fieldMarkerCounts(await part.async('string'))).toEqual([[1, 0], [0, 1]]);
      return readDocument(bytes);
    });
    expect(inspect(xml).paragraphs).toEqual(['Comment anchor', `${BODY_NEXT} edited`]);
  }, 30_000);

  test(`a body field closes in its nested table cell on ${route} saves`, async () => {
    const first = paragraph(fieldStart('TOC \\o "1-3" \\h') + textRun('Chapter One entry\t4'));
    const last = identifiedParagraph(textRun('Chapter Three entry\t14') + fieldChar('end'));
    const nested = `<w:tbl><w:tr><w:tc>${last}</w:tc></w:tr></w:tbl>`;
    const table = `<w:tbl><w:tr><w:tc>${nested}${paragraph(textRun('Outer cell'))}</w:tc></w:tr></w:tbl>`;
    const source = first + table + paragraph(textRun(BODY_NEXT));
    const xml = await editAndSave(source, session => {
      insertInText(session, BODY_NEXT, BODY_NEXT.length, ' edited');
    }, fullWrite);
    expect(fieldMarkerCounts(xml)).toEqual([[1, 0], [0, 1], [0, 0], [0, 0]]);
    const cells = xml.split('</w:tc>', 1)[0]!.split(/<w:tc(?:\s[^>]*)?>/);
    expect(cells).toHaveLength(3);
    expect(fieldMarkerCounts(cells[2]!)).toEqual([[0, 1]]);
    expect(inspect(xml).paragraphs[3]).toBe(`${BODY_NEXT} edited`);
  }, 30_000);

  test(`an outer field closes in its table cell after a complete nested field on ${route} saves`, async () => {
    const end = fieldChar('end');
    const outer = fieldStart('QUOTE OUTER') + textRun('OUTER');
    const nested = fieldStart('QUOTE LOCAL') + textRun('LOCAL') + end;
    const table = `<w:tbl><w:tr><w:tc>${identifiedParagraph(end + textRun('CELL'))}</w:tc></w:tr></w:tbl>`;
    const source = paragraph(outer + nested) + table + paragraph(textRun('AFTER')) + paragraph(textRun(BODY_NEXT));
    const xml = await editAndSave(source, session => {
      insertInText(session, BODY_NEXT, BODY_NEXT.length, ' edited');
    }, fullWrite);
    expect(fieldMarkerCounts(xml)).toEqual([[2, 1], [0, 1], [0, 0], [0, 0]]);
    const cell = xml.match(/<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/)?.[1] ?? '';
    expect(fieldMarkerCounts(cell)).toEqual([[0, 1]]);
    expect(inspect(xml).paragraphs.slice(1)).toEqual(['CELL', 'AFTER', `${BODY_NEXT} edited`]);
  }, 30_000);

  test(`visible text with literal tabs is unchanged outside the edit on ${route} saves`, async () => {
    const source = paragraph(fieldStart('TOC \\o "1-3" \\h') + textRun('Chapter One entry\t4')) +
      paragraph(textRun('middle paragraph inside open field')) +
      paragraph(textRun('Chapter Three entry\t14') + fieldChar('end')) +
      paragraph(textRun(BODY_NEXT));
    const xml = await editAndSave(source, session => {
      insertInText(session, BODY_NEXT, BODY_NEXT.length, ' edited');
    }, fullWrite);
    const saved = scanStory(xml);
    expect(saved.visible).toBe(`${scanStory(source).visible} edited`);
    expect(fieldMarkerCounts(xml)).toEqual([[1, 0], [0, 0], [0, 1], [0, 0]]);
    expect(saved.story.paragraphs[3]).toBe(`${BODY_NEXT} edited`);
  }, 30_000);
}

const WORD_TOC_CODE = 'TOC \\o "1-3" \\h \\z \\u';
const WORD_TOC_TITLES = ['ENTRYONE', ENTRY_TWO, 'ENTRYTHREE'];
const WORD_FIGURE_TITLES = ['FIGUREONE', 'FIGURETWO', 'FIGURETHREE'];

interface WordToc {
  paragraphs: string[];
  titles: readonly string[];
  story: 'body' | 'body:sdt0';
}

interface WordTocOptions {
  code?: string;
  titles?: readonly string[];
  firstAnchor?: number;
  inlineEnd?: boolean;
  numbered?: boolean;
  unlinked?: boolean;
  omitLevelOnePages?: boolean;
}

function wordToc({
  code = WORD_TOC_CODE,
  titles = WORD_TOC_TITLES,
  firstAnchor = 1,
  inlineEnd = false,
  numbered = false,
  unlinked = false,
  omitLevelOnePages = false,
}: WordTocOptions = {}): WordToc {
  const tab = '<w:r><w:rPr><w:webHidden/></w:rPr><w:tab/></w:r>';
  const page = '<w:r><w:rPr><w:webHidden/></w:rPr><w:t>3</w:t></w:r>';
  const end = fieldChar('end');
  const paragraphs = titles.map((title, index) => {
    const level = numbered || omitLevelOnePages ? [1, 2, 1][index] : index + 1;
    const anchor = '_Toc' + (firstAnchor + index);
    let content = `<w:pPr><w:pStyle w:val="TOC${level}"/></w:pPr>`;
    if (index === 0) content += fieldStart(code);
    if (!unlinked) content += `<w:hyperlink w:anchor="${anchor}" w:history="1">`;
    if (numbered) content += textRun(['1', '1.1', '2'][index]!) + tab;
    content += textRun(title);
    if (!omitLevelOnePages || level !== 1) {
      content += tab + fieldStart(`PAGEREF ${anchor} \\h`) + page + end;
    }
    if (!unlinked) content += '</w:hyperlink>';
    if (inlineEnd && index === titles.length - 1) content += end;
    return content;
  });
  if (!inlineEnd) paragraphs.push(end);
  return { paragraphs, titles, story: 'body' };
}

const WORD_TOC_SHAPES = [
  ['W1 hyperlinked plain', () => wordToc()],
  ['W2 inline end', () => wordToc({ inlineEnd: true })],
  ['W3 numbered', () => wordToc({ numbered: true })],
  ['W4 unlinked', () => wordToc({ code: 'TOC \\o "1-3"', unlinked: true })],
  ['W5 without level-one pages', () => wordToc({
    code: WORD_TOC_CODE + ' \\n "1-1"', omitLevelOnePages: true,
  })],
  ['W6 block content control', (): WordToc => {
    const toc = wordToc();
    const heading = '<w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr>' + textRun('Contents');
    return { ...toc, paragraphs: [heading, ...toc.paragraphs], story: 'body:sdt0' };
  }],
  ['W7 followed by table of figures', (): WordToc => {
    const toc = wordToc();
    const figures = wordToc({ code: 'TOC \\h \\z \\c "Figure"', titles: WORD_FIGURE_TITLES, firstAnchor: 4 });
    return {
      ...toc,
      paragraphs: [...toc.paragraphs, ...figures.paragraphs],
      titles: [...toc.titles, ...figures.titles],
    };
  }],
  ['W8 single entry', () => wordToc({ titles: WORD_TOC_TITLES.slice(0, 1) })],
] as const;

type WordTocEdit =
  | { kind: 'text'; story: WordToc['story']; marker: string }
  | { kind: 'insert' | 'delete'; story: WordToc['story']; index: number };

const WORD_TOC_EDITS: ReadonlyArray<readonly [string, (toc: WordToc) => WordTocEdit | null]> = [
  ['E1 edit first title', toc => ({ kind: 'text', story: toc.story, marker: toc.titles[0]! })],
  ['E2 edit last title', toc => ({ kind: 'text', story: toc.story, marker: toc.titles.at(-1)! })],
  ['E3 edit middle title', toc => ({ kind: 'text', story: toc.story, marker: toc.titles[1] ?? toc.titles[0]! })],
  ['E4 insert after first entry', toc => ({
    kind: 'insert', story: toc.story, index: toc.story === 'body' ? 0 : 1,
  })],
  ['E5 delete middle entry', toc => toc.titles.length === 1 ? null : {
    kind: 'delete', story: toc.story, index: toc.story === 'body' ? 1 : 2,
  }],
  ['E6 edit following body paragraph', () => ({ kind: 'text', story: 'body', marker: BODY_NEXT })],
];

function wordTocXml(toc: WordToc, paragraphs = toc.paragraphs): string {
  const entries = paragraphs.map(paragraph).join('');
  return (toc.story === 'body' ? entries : blockSdt(entries)) + paragraph(textRun(BODY_NEXT));
}

function applyWordTocEdit(session: YrsSession, edit: WordTocEdit): boolean {
  const { story } = edit;
  if (edit.kind === 'text') {
    const match = session.searchText(edit.marker, { caseSensitive: true }).find(hit => hit.story === story);
    if (!match) return false;
    const receipt = session.insertText({ story, paraId: match.paraId, offset: match.start + 1 }, ' EDIT ');
    return receipt.range !== undefined;
  }
  const target = session.paragraphs(story)[edit.index];
  if (!target) return false;
  const { paraId } = target;
  return session.applyEdits({
    expectVersion: session.version(),
    steps: [edit.kind === 'insert'
      ? { op: 'insertParagraphs', target: { story, paraId }, at: 'end', paragraphs: [{ text: INSERTED }] }
      : { op: 'deleteParagraphs', story, firstParaId: paraId, lastParaId: paraId }],
  }).ok;
}

function editedWordTocXml(toc: WordToc, edit: WordTocEdit, source: string): string {
  if (edit.kind === 'text') {
    const { marker } = edit;
    return source.replace(`>${marker}<`, `>${marker[0]} EDIT ${marker.slice(1)}<`);
  }
  const paragraphs = toc.paragraphs.slice();
  paragraphs.splice(edit.index + (edit.kind === 'insert' ? 1 : 0), edit.kind === 'delete' ? 1 : 0,
    ...(edit.kind === 'insert' ? [textRun(INSERTED)] : []));
  return wordTocXml(toc, paragraphs);
}

async function assertWordTocSave(
  toc: WordToc,
  edit: WordTocEdit,
  caseName: string,
  seeder: 'native' | 'projected' = 'native',
) {
  const source = wordTocXml(toc);
  const expected = editedWordTocXml(toc, edit, source);
  let applied = false;
  const xml = await editAndSave(source, session => {
    applied = applyWordTocEdit(session, edit);
  }, false, seeder);
  assertSpanningSave(xml, expected, caseName);
  expect(applied).toBe(true);
  if (toc.story === 'body:sdt0') {
    const paragraphsInControl = (body: string) => {
      const content = body.match(/<w:sdtContent>([\s\S]*?)<\/w:sdtContent>/)?.[1];
      return content === undefined ? null : [...storyParagraphs(content)].length;
    };
    expect(paragraphsInControl(xml)).toBe(paragraphsInControl(expected));
  }
}

const WORD_TOC_CASES = WORD_TOC_SHAPES.flatMap(([shape, build]) => {
  const toc = build();
  return WORD_TOC_EDITS.flatMap(([name, plan]) => {
    const edit = plan(toc);
    return edit ? [[shape, name, toc, edit] as const] : [];
  });
});

test.each(WORD_TOC_CASES)('%s preserves field boundaries after session save (%s)', async (shape, name, toc, edit) => {
  await assertWordTocSave(toc, edit, `${shape.split(' ')[0]} ${name}`);
}, 30_000);

test('the TypeScript seeder makes the opening unlinked TOC title editable', async () => {
  const toc = wordToc({ code: 'TOC \\o "1-3"', unlinked: true });
  const edit: WordTocEdit = { kind: 'text', story: toc.story, marker: toc.titles[0]! };
  await assertWordTocSave(toc, edit, 'projected W4 E1', 'projected');
}, 30_000);

interface MainState {
  shape: string;
  docx: string;
  update: string;
}

async function mainState(shape: string): Promise<MainState> {
  const fixture = Bun.file(new URL('./__fixtures__/spanning-main-states.json', import.meta.url));
  if (!await fixture.exists()) {
    throw new Error('Missing __fixtures__/spanning-main-states.json. Generate it on main (504f163ef) with .gen-main-states.test.ts.');
  }
  const states = await fixture.json() as MainState[];
  const state = states.find(entry => entry.shape === shape);
  if (!state) throw new Error(`Missing ${shape} in spanning-main-states.json`);
  return state;
}

async function withMainState(
  shape: string,
  run: (session: YrsSession, source: Uint8Array) => Promise<void>,
): Promise<void> {
  const state = await mainState(shape);
  const source = new Uint8Array(Buffer.from(state.docx, 'base64'));
  const update = new Uint8Array(Buffer.from(state.update, 'base64'));
  const session = await createYrsSession({ clientId: 0x1_5350_414e });
  try {
    session.openDocx(source, false);
    session.loadState(update);
    await run(session, source);
  } finally {
    session.destroy();
  }
}

const MAIN_STATE_CASES = WORD_TOC_SHAPES.flatMap(([name, build]) => {
  const shape = name.split(' ')[0]!;
  const toc = build();
  return WORD_TOC_EDITS.map(([label, plan]) => [shape, label.split(' ')[0]!, toc, plan(toc)] as const);
});

test.each(MAIN_STATE_CASES)('mainstate %s %s saves a released session', async (shape, name, toc, edit) => {
  await withMainState(shape, async (session, source) => {
    if (edit) applyWordTocEdit(session, edit);
    const base = session.materializeDocx();
    if (!base) throw new Error('Missing session source model');
    const body = yrsToDocument(session, base).package.document;
    const json = JSON.stringify(body, (_key, value: unknown) => {
      if (value === null || typeof value !== 'object' || Array.isArray(value)) return value;
      const record = value as Record<string, unknown>;
      return Object.fromEntries(Object.keys(record).sort().map(key => [key, record[key]]));
    });
    const docHash = createHash('sha256').update(json).digest('hex');
    const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
    const xml = await (await packagePart(bytes)).async('uint8array');
    const xmlHash = createHash('sha256').update(xml).digest('hex');
    const sourceXml = await readDocument(source);
    const expected = edit ? editedWordTocXml(toc, edit, sourceXml) : sourceXml;
    const { summary } = spanningSaveMetrics(new TextDecoder().decode(xml), expected);
    console.log(`MAINSTATEDIFF ${shape} ${name} doc=${docHash} xml=${xmlHash} ${summary}`);
  });
}, 30_000);

test.each(MAIN_STATE_CASES.filter(([shape]) => shape === 'W4').map(([shape, name, toc, edit]) => {
  const [label] = WORD_TOC_EDITS.find(([label]) => label.startsWith(`${name} `))!;
  const editLabel = label.slice(name.length + 1);
  const refused = ['E1', 'E5'].includes(name);
  const released = ['E2', 'E3', 'E4'].includes(name) ? ', as the released code does' : '';
  const after = refused ? `on save after a refused ${editLabel}` : `after ${editLabel}${released}`;
  const title = 'a session stored before field projection moves a comment inside the first unlinked title ' +
    `to the paragraph start ${after}`;
  const caseName = `stored_unlinked_comment_after_${editLabel.replaceAll(' ', '_')}`;
  return [title, caseName, shape, name, toc, edit, refused] as const;
}))('%s', async (_title, caseName, shape, name, toc, edit, refused) => {
  await withMainState(shape, async (session, source) => {
    if (edit) expect(applyWordTocEdit(session, edit)).toBe(!refused);
    const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
    const xml = await (await packagePart(bytes)).async('uint8array');
    const sourceXml = await readDocument(source);
    const expected = edit ? editedWordTocXml(toc, edit, sourceXml) : sourceXml;
    const { actual, summary } = spanningSaveMetrics(new TextDecoder().decode(xml), expected);
    console.log(`SPANDIFF session ${caseName} ${summary}`);
    expect(actual.markers.find(marker => marker.startsWith('cs:5@'))).toBe('cs:5@0');
    if (name === 'E3') {
      await expectMatchingUnlinkedProjection();
    }
  });
}, 30_000);

async function expectMatchingUnlinkedProjection(): Promise<void> {
  const toc = wordToc({ code: 'TOC', unlinked: true });
  const source = await packageBytes(wordTocXml(toc));
  const native = await createYrsSession();
  try {
    const projected = await createYrsSession();
    try {
      native.openDocx(source, true);
      projected.openDocx(source, false);
      documentToYrs(projected, await parseDocx(source, { preloadFonts: false }));
      const firstTitle = (session: YrsSession) => session.storySegments('body').flatMap(segment =>
        segment.kind === 'text' && segment.attributes.fieldResult ? [segment.text] : []).join('');
      expect(firstTitle(projected)).toBe(firstTitle(native));
      expect(firstTitle(native)).toContain('ENTRYONE');
    } finally {
      projected.destroy();
    }
  } finally {
    native.destroy();
  }
}

test('deleting the last TOC entry closes the field after the last surviving entry', async () => {
  const end = fieldChar('end');
  const second = entry(2, ENTRY_TWO, PAGE_MARKERS[1]);
  const third = entry(3, 'ENTRYTHREE', PAGE_MARKERS[2]);
  const source = body('TA');
  const expected = source.replace(paragraph(third + end), '').replace(second, second + end);
  const xml = await editAndSave(source, session => {
    const { paraId } = session.paragraphs('body')[2]!;
    const result = session.applyEdits({
      expectVersion: session.version(),
      steps: [{ op: 'deleteParagraphs', story: 'body', firstParaId: paraId, lastParaId: paraId }],
    });
    expect(result.ok).toBe(true);
  });
  expect(inspect(xml)).toEqual(inspect(expected));
}, 30_000);

test('merging an end-only paragraph carries the TOC end into the preceding entry', async () => {
  const end = fieldChar('end');
  const third = entry(3, 'ENTRYTHREE', PAGE_MARKERS[2]);
  const source = body('TB');
  const expected = source.replace(paragraph(end), '').replace(third, third + end);
  const xml = await editAndSave(source, session => {
    session.mergeParagraphs('body', session.paragraphs('body')[2]!.paraId);
  });
  expect(inspect(xml)).toEqual(inspect(expected));
}, 30_000);

for (const wrapper of ['ins', 'del']) {
  test(`preserves the boundary and metadata of a marker-only ${wrapper} after an edit`, async () => {
    const boundary = `<w:${wrapper} w:id="17" w:author="Reviewer" w:date="2000-01-01T00:00:00Z">${fieldChar('end')}</w:${wrapper}>`;
    const source = body('S1').replace(fieldChar('end'), boundary);
    for (const fullWrite of [false, true]) {
      const xml = await editAndSave(source, session => insertInText(session, 'SPANEND', 1, ' INSIDE '), fullWrite);
      expect(inspect(xml)).toEqual(inspect(source.replace('SPANEND', 'S INSIDE PANEND')));
      const revision = xml.match(new RegExp(`<w:${wrapper}\\b([^>]*)>([\\s\\S]*?)</w:${wrapper}>`));
      expect(revision?.[1]).toContain('w:id="17"');
      expect(revision?.[1]).toContain('w:author="Reviewer"');
      expect(revision?.[1]).toContain('w:date="2000-01-01T00:00:00Z"');
      expect(revision?.[2]).toContain('w:fldCharType="end"');
    }
  }, 30_000);
}

test('edits on both sides of a spanning end keep the end between the edited texts', async () => {
  const source = body('S1');
  const xml = await editAndSave(source, session => {
    insertInText(session, 'SPANEND', 1, ' INSIDE ');
    insertInText(session, 'AFTERSPAN', 1, ' OUTSIDE ');
  }, true);
  expect(inspect(xml)).toEqual(inspect(source.replace('SPANEND', 'S INSIDE PANEND').replace('AFTERSPAN', 'A OUTSIDE FTERSPAN')));
}, 30_000);

test('consecutive spans keep intervening text outside both fields', async () => {
  const source = [
    fieldStart('QUOTE FIRST') + textRun('FIRST'),
    textRun('FIRSTEND') + fieldChar('end') + textRun('BETWEEN') + fieldStart('QUOTE SECOND') + textRun('SECOND'),
    textRun('SECONDEND') + fieldChar('end') + textRun('OUTSIDE'),
  ].map(paragraph).join('');
  for (const fullWrite of [false, true]) {
    const xml = await editAndSave(source, session => insertInText(session, 'BETWEEN', 1, ' EDIT '), fullWrite);
    expect(inspect(xml)).toEqual(inspect(source.replace('BETWEEN', 'B EDIT ETWEEN')));
  }
}, 30_000);

test('editing a TOC entry twice keeps the PAGEREF result after the label', async () => {
  const source = body('TA');
  for (const fullWrite of [false, true]) {
    for (const label of ['ENTRYONE', 'ENTRYTWO']) {
      const xml = await editAndSave(source, session => {
        insertInText(session, label, 1, ' LONGER ');
        insertInText(session, label[0] + ' LONGER ', 9, 'LABEL ');
      }, fullWrite);
      const expected = source.replace(label, label[0] + ' LONGER LABEL ' + label.slice(1));
      expect(inspect(xml)).toEqual(inspect(expected));
    }
  }
}, 30_000);

test('editing numbered first and last TOC entries keeps their PAGEREF instructions', async () => {
  const tab = '<w:r><w:tab/></w:r>';
  const source = body('TA')
    .replace(textRun('ENTRYONE'), textRun('1') + tab + textRun('ENTRYONE'))
    .replace(textRun('ENTRYTHREE'), textRun('3') + tab + textRun('ENTRYTHREE'));
  for (const fullWrite of [false, true]) {
    for (const label of ['ENTRYONE', 'ENTRYTHREE']) {
      const xml = await editAndSave(source, session => insertInText(session, label, 1, ' LONGER TITLE '), fullWrite);
      const expected = source.replace(label, label[0] + ' LONGER TITLE ' + label.slice(1));
      expect(inspect(xml)).toEqual(inspect(expected));
      const link = [...xml.matchAll(/<w:hyperlink\b[^>]*>([\s\S]*?)<\/w:hyperlink>/g)]
        .find(([, content]) => content?.includes('LONGER TITLE'))?.[1] ?? '';
      expect(link.match(/<w:tab\b/g) ?? []).toHaveLength(2);
      expect(link.lastIndexOf('<w:tab')).toBeLessThan(link.indexOf('w:fldCharType="begin"'));
    }
  }
}, 30_000);

test('a spanning QUOTE keeps a complete nested field in its edited opening result', async () => {
  const source = body('TA').replace('TOC \\o "1-3" \\h \\z \\u', 'QUOTE');
  for (const fullWrite of [false, true]) {
    const xml = await editAndSave(source, session => insertInText(session, 'ENTRYONE', 1, ' EDIT '), fullWrite);
    expect(inspect(xml)).toEqual(inspect(source.replace('ENTRYONE', 'E EDIT NTRYONE')));
  }
}, 30_000);

test('a PAGEREF separator can share the source run with its page text', async () => {
  const source = body('TA').replace(
    fieldChar('separate') + textRun(PAGE_MARKERS[0]),
    '<w:r><w:fldChar w:fldCharType="separate"/><w:t>PAGEONE</w:t></w:r>',
  );
  for (const fullWrite of [false, true]) {
    const xml = await editAndSave(source, session => insertInText(session, 'ENTRYONE', 1, ' EDIT '), fullWrite);
    const expected = source.replace('ENTRYONE', 'E EDIT NTRYONE');
    expect(inspect(xml)).toEqual(inspect(expected));
  }
}, 30_000);

test('nested spanning opens keep the legacy full write', async () => {
  const end = fieldChar('end');
  const outer = fieldStart('QUOTE OUTER') + textRun('OUTER');
  const inner = fieldStart('QUOTE INNER') + textRun('INNER');
  const source = [outer + inner, textRun('INNEREND') + end, textRun('OUTEREND') + end + textRun('AFTER')]
    .map(paragraph).join('');
  const expected = [outer + end, textRun('INNEREND'), textRun('OUTEREND') + textRun('AFTER edited')]
    .map(paragraph).join('');
  const xml = await editAndSave(source, session => insertInText(session, 'AFTER', 5, ' edited'), true);
  expect(inspect(xml)).toEqual(inspect(expected));
}, 30_000);

test('text box and block SDT closes keep the legacy opening paragraph', async () => {
  const end = fieldChar('end');
  const outer = fieldStart('QUOTE OUTER') + textRun('OUTER');
  const nested = fieldStart('QUOTE LOCAL') + textRun('LOCAL') + end;
  const box = paragraph(`<w:r><w:pict><v:shape><v:textbox><w:txbxContent>${
    paragraph(end + textRun('BOX'))
  }</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`);
  const control = blockSdt(paragraph(end + textRun('CONTROL')));
  for (const [container, text] of [[box, 'BOX'], [control, 'CONTROL']] as const) {
    const source = paragraph(outer + nested) + container + paragraph(textRun('AFTER'));
    const xml = await editAndSave(source, session => insertInText(session, 'AFTER', 5, ' edited'), true);
    expect(inspect(xml.slice(0, xml.indexOf('</w:p>') + '</w:p>'.length))).toEqual(inspect(paragraph(outer + end)));
    expect(xml).toContain(`>${text}<`);
    expect(xml).toContain('>AFTER edited<');
  }
}, 30_000);

test('a shared end and begin run keeps the legacy opening paragraph', async () => {
  const first = fieldStart('QUOTE FIRST') + textRun('FIRST');
  const shared = '<w:r><w:fldChar w:fldCharType="end"/><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText>QUOTE SECOND</w:instrText></w:r>' + fieldChar('separate') + textRun('SECOND');
  const source = [first, shared, textRun('LAST') + fieldChar('end')].map(paragraph).join('');
  const xml = await editAndSave(source, session => insertInText(session, 'LAST', 4, ' edited'), true);
  const opening = xml.slice(0, xml.indexOf('</w:p>') + '</w:p>'.length);
  expect(inspect(opening)).toEqual(inspect(paragraph(first + fieldChar('end'))));
  expect(xml).toContain('>SECOND<');
  expect(xml).toContain('>LAST edited<');
}, 30_000);

test('both seeders keep the projection id after a same-paragraph raw end', async () => {
  const end = fieldChar('end');
  const raw = `<w:hyperlink w:anchor="top">${fieldChar('begin')}</w:hyperlink>${end}`;
  const next = fieldStart('QUOTE NEXT') + entry(1, 'ENTRYONE', PAGE_MARKERS[0]) + end;
  const source = await packageBytes(paragraph(raw + next) + paragraph(textRun('AFTER')));
  const parsed = await parseDocx(source, { preloadFonts: false });
  for (const seeder of ['native', 'projected'] as const) {
    const session = await createYrsSession();
    try {
      if (seeder === 'native') session.seedFromDocx(source);
      else documentToYrs(session, parsed);
      const nextField = session.storySegments('body').find(segment =>
        segment.kind === 'embed' && segment.embedKind === 'field' && segment.payload.instruction === 'QUOTE NEXT'
      );
      expect(nextField?.kind === 'embed' && nextField.payload.resultProjection).toMatchObject({ id: 2 });
      expect(session.resolveRawMarks()).toEqual([]);
    } finally {
      session.destroy();
    }
  }
}, 30_000);

test('a tracked insertion in the opening unlinked title is kept and its page reference survives', async () => {
  const source = wordTocXml(wordToc({ code: 'TOC', unlinked: true }));
  const author: YrsAuthor = { name: 'Reviewer', date: '2000-01-01T00:00:00Z' };
  const xml = await editAndSave(source, session => {
    const match = session.searchText('ENTRYONE', { caseSensitive: true })[0];
    if (match) {
      const at = { story: match.story, paraId: match.paraId, offset: match.start + 1 };
      session.insertText(at, 'ADDED', author);
    }
  }, true);
  const inserted = source.replace('>ENTRYONE<', '>EADDEDNTRYONE<');
  const { actual, expected, summary } = reportSpanningSave(xml, inserted, 'tracked_unlinked_title_insertion_is_kept');
  expect(actual.unpaired).toBe(0);
  expect(actual.story).toEqual(expected.story);
  expect(xml.match(/<w:ins [^>]*>[\s\S]*?<\/w:ins>/g)?.map(change => change.replace(/<[^>]*>/g, ''))).toEqual(['ADDED']);
  expect(Number(/<w:ins w:id="(\d+)"/.exec(xml)?.[1])).toBeLessThan(2 ** 31);
  expect(summary.replace(/ins:\d+/g, 'ins'))
    .toBe('begins=4 ends=4 instr=same pageref=3/3 endpara=3 after=outside markers=ins@1,/ins@6');
}, 30_000);

const R5_DELETE_ROUTES = [
  ['full_write', 'full save'],
  ['xml_comment', 'session save with XML comment'],
  ['insert_table', 'session save with table'],
] as const;

const R5_DELETE_CASES = ([
  [WORD_TOC_SHAPES[0], 'keeps all fields and page references', {
    full_write: 'begins=4 ends=4 instr=same pageref=3/3 endpara=0 after=outside markers=-',
    xml_comment: 'begins=4 ends=4 instr=same pageref=3/3 endpara=0 after=outside markers=-',
    insert_table: 'begins=4 ends=4 instr=same pageref=3/3 endpara=2 after=outside markers=-',
  }],
  [WORD_TOC_SHAPES[1], 'keeps all fields and page references', {
    full_write: 'begins=3 ends=3 instr=same pageref=2/2 endpara=0 after=outside markers=-',
    xml_comment: 'begins=3 ends=3 instr=same pageref=2/2 endpara=0 after=outside markers=-',
    insert_table: 'begins=3 ends=3 instr=same pageref=2/2 endpara=2 after=outside markers=-',
  }],
  [WORD_TOC_SHAPES[3], 'loses one page reference as on main', {
    full_write: 'begins=3 ends=3 instr=changed pageref=2/3 endpara=0 after=outside markers=-',
    xml_comment: 'begins=3 ends=3 instr=changed pageref=2/3 endpara=0 after=outside markers=-',
    insert_table: 'begins=3 ends=3 instr=changed pageref=2/3 endpara=2 after=outside markers=-',
  }],
] as const).flatMap(([[shape, build], outcome, summaries]) =>
  R5_DELETE_ROUTES.map(([route, save]) => [
    `Deleting the closer and next paragraph ${outcome}, with the TOC end in the opening entry (${shape}, ${save})`,
    `r5_delete_closer_and_next_${shape.slice(0, 2).toLowerCase()}_${route}`,
    build,
    route,
    summaries[route],
  ] as const));

test.each(R5_DELETE_CASES)('%s', async (_title, caseName, build, route, pinnedSummary) => {
  const toc = build();
  const closer = toc.paragraphs.length - 1;
  const before = route === 'insert_table' ? paragraph(textRun('BEFORE')) : '';
  const tocXml = wordTocXml(toc);
  const source = before + (route === 'xml_comment'
    ? tocXml.replace('</w:p><w:p>', '</w:p><!-- x--y --><w:p>') : tocXml);
  const remaining = toc.paragraphs.slice(0, closer);
  remaining[closer - 1] += fieldChar('end');
  const table = route === 'insert_table' ? `<w:tbl><w:tr><w:tc>${paragraph('')}</w:tc></w:tr></w:tbl>` : '';
  const expected = table + before + remaining.map(paragraph).join('');
  let deleted = false;
  const xml = await editAndSave(source, session => {
    const { story } = toc;
    const paragraphs = session.paragraphs(story);
    const closingIndex = closer + (before ? 1 : 0);
    const first = paragraphs[closingIndex]!;
    const last = paragraphs[closingIndex + 1]!;
    deleted = session.applyEdits({
      expectVersion: session.version(),
      steps: [{ op: 'deleteParagraphs', story, firstParaId: first.paraId, lastParaId: last.paraId }],
    }).ok;
    if (route === 'insert_table') {
      session.insertTable({ story, paraId: paragraphs[0]!.paraId, offset: 0 }, 1, 1);
    }
  }, route === 'full_write');
  const { summary } = reportSpanningSave(xml, expected, caseName);
  expect(summary).toBe(pinnedSummary);
  expect(deleted).toBe(true);
  if (route === 'insert_table') expect(xml).toMatch(/<w:tbl[\s>]/);
}, 30_000);

const R5_MOVE_EDITS = [
  ['split_start', 'splitting at the TOC start'],
  ['merge_blank', 'merging with a blank paragraph'],
] as const;
const R5_MOVE_SAVES = [
  ['session_save', 'session save'],
  ['full_write', 'full save'],
] as const;

const R5_MOVE_CASES = ([
  [WORD_TOC_SHAPES[0], {
    split_start: {
      session_save: 'begins=4 ends=4 instr=same pageref=3/3 endpara=2 after=outside markers=-',
      full_write: 'begins=4 ends=4 instr=same pageref=3/3 endpara=5 after=outside markers=-',
    },
    merge_blank: {
      session_save: 'begins=4 ends=4 instr=same pageref=3/3 endpara=0 after=outside markers=-',
      full_write: 'begins=4 ends=4 instr=same pageref=3/3 endpara=3 after=outside markers=-',
    },
  }],
  [WORD_TOC_SHAPES[1], {
    split_start: {
      session_save: 'begins=4 ends=4 instr=same pageref=3/3 endpara=2 after=outside markers=-',
      full_write: 'begins=4 ends=4 instr=same pageref=3/3 endpara=4 after=outside markers=-',
    },
    merge_blank: {
      session_save: 'begins=4 ends=4 instr=same pageref=3/3 endpara=0 after=outside markers=-',
      full_write: 'begins=4 ends=4 instr=same pageref=3/3 endpara=2 after=outside markers=-',
    },
  }],
  [WORD_TOC_SHAPES[2], {
    split_start: {
      session_save: 'begins=4 ends=4 instr=same pageref=3/3 endpara=2 after=outside markers=-',
      full_write: 'begins=4 ends=4 instr=same pageref=3/3 endpara=5 after=outside markers=-',
    },
    merge_blank: {
      session_save: 'begins=4 ends=4 instr=same pageref=3/3 endpara=0 after=outside markers=-',
      full_write: 'begins=4 ends=4 instr=same pageref=3/3 endpara=3 after=outside markers=-',
    },
  }],
] as const).flatMap(([[shape, build], summaries]) =>
  R5_MOVE_EDITS.flatMap(([edit, action]) =>
    R5_MOVE_SAVES.map(([route, save]) => [
      `The TOC keeps every page reference after ${action} and editing the second title (${shape}, ${save})`,
      `r5_${edit}_edit_second_${shape.slice(0, 2).toLowerCase()}_${route}`,
      build,
      edit,
      route,
      summaries[edit][route],
    ] as const)));

test.each(R5_MOVE_CASES)('%s', async (_title, caseName, build, edit, route, pinnedSummary) => {
  const toc = build();
  const { story } = toc;
  const before = paragraph(edit === 'split_start' ? textRun('BEFORE') : '');
  const tocXml = wordTocXml(toc);
  const titleEdit = { kind: 'text', story, marker: toc.titles[1]! } as const;
  const expectedBefore = edit === 'split_start' ? before + paragraph('') : '';
  const expected = expectedBefore + editedWordTocXml(toc, titleEdit, tocXml);
  let edited = false;
  const xml = await editAndSave(before + tocXml, session => {
    const [previous, opening] = session.paragraphs(story);
    if (edit === 'split_start') {
      session.splitParagraph({ story, paraId: opening!.paraId, offset: 0 });
    } else {
      session.mergeParagraphs(story, previous!.paraId);
    }
    edited = applyWordTocEdit(session, titleEdit);
  }, route === 'full_write');
  const { summary } = reportSpanningSave(xml, expected, caseName);
  expect(summary).toBe(pinnedSummary);
  expect(edited).toBe(true);
}, 30_000);

const LINKED_TITLE_CASES = ['text separator', 'added tab'] as const;

test.each(LINKED_TITLE_CASES.map(kind => [kind] as const))(
  'a linked title edit keeps its page reference (%s)',
  async kind => {
    const tab = '<w:r><w:tab/></w:r>';
    const source = kind === 'text separator' ? body('TA').replace(tab, textRun('...')) : body('TA');
    const added = kind === 'added tab' ? '\t' : 'EDIT';
    const xml = await editAndSave(source, session => insertInText(session, 'ENTRYONE', 1, added), true);
    const expected = source.replace(textRun('ENTRYONE'), kind === 'added tab'
      ? textRun('E') + tab + textRun('NTRYONE')
      : textRun('EEDITNTRYONE'));
    const { actual, expected: original, summary } = reportSpanningSave(
      xml, expected, `linked_title_keeps_pageref_with_${kind.replace(' ', '_')}`,
    );
    expect(actual.unpaired).toBe(0);
    expect(actual.story).toEqual(original.story);
    expect(summary).toBe('begins=4 ends=4 instr=same pageref=3/3 endpara=2 after=outside markers=-');
  },
  30_000,
);

const UNLINKED_NO_PAGE_CASES = (['native', 'projected'] as const).flatMap(seeder =>
  [
    [seeder, 'drops the opening title edit', 'drops_opening_title_edit', 'text'],
    [seeder, 'keeps the continuation entry on a delete request', 'keeps_continuation_on_delete_request', 'delete'],
  ] as const);

test.each(UNLINKED_NO_PAGE_CASES)('%s loader %s in an unlinked TOC without level-one pages', async (seeder, _title, caseName, edit) => {
  const toc = wordToc({ code: 'TOC \\n "1-1"', unlinked: true, omitLevelOnePages: true });
  const plan: WordTocEdit = edit === 'text'
    ? { kind: 'text', story: toc.story, marker: toc.titles[0]! }
    : { kind: 'delete', story: toc.story, index: 1 };
  const source = wordTocXml(toc);
  const xml = await editAndSave(source, session => applyWordTocEdit(session, plan), false, seeder);
  const { actual, summary } = reportSpanningSave(
    xml, editedWordTocXml(toc, plan, source), `${seeder}_unlinked_toc_without_level_one_pages_${caseName}`,
  );
  expect(actual.unpaired).toBe(0);
  expect(actual.story).toEqual(scanStory(source).story);
  expect(summary).toBe(edit === 'text'
    ? 'begins=2 ends=2 instr=same pageref=1/1 endpara=3 after=outside markers=-'
    : 'begins=2 ends=2 instr=changed pageref=0/0 endpara=3 after=outside markers=-');
}, 30_000);

test('deleting the last entry and following paragraph closes the TOC in the last surviving entry', async () => {
  const toc = wordToc({ code: 'TOC', inlineEnd: true, unlinked: true });
  const source = wordTocXml(toc);
  const expected = paragraph(toc.paragraphs[0]!) + paragraph(toc.paragraphs[1]! + fieldChar('end'));
  let applied = false;
  const xml = await editAndSave(source, session => {
    const story = 'body';
    const [, , first, last] = session.paragraphs(story);
    applied = session.applyEdits({
      expectVersion: session.version(),
      steps: [{ op: 'deleteParagraphs', story, firstParaId: first!.paraId, lastParaId: last!.paraId }],
    }).ok;
  });
  assertSpanningSave(xml, expected, 'delete_last_entry_and_following_paragraph_carries_end');
  expect(applied).toBe(true);
}, 30_000);

test('editing a projected title keeps its page reference and omits simple-field text from the TOC result', async () => {
  const simple = `<w:fldSimple w:instr="DATE">${textRun('TODAY')}</w:fldSimple>`;
  const source = body('TA').replace('</w:hyperlink>', '</w:hyperlink>' + simple);
  const xml = await editAndSave(source, session => insertInText(session, 'ENTRYONE', 1, ' EDIT '), true);
  const { actual, summary } = reportSpanningSave(
    xml, source.replace('ENTRYONE', 'E EDIT NTRYONE'), 'projected_title_omits_simple_field_text_from_toc_result',
  );
  expect(actual.unpaired).toBe(0);
  expect(actual.story.fields[0]?.result).toBe('E EDIT NTRYONEPAGEONEENTRYTWOPAGETWOENTRYTHREEPAGETHREE');
  expect(summary).toBe('begins=4 ends=4 instr=same pageref=3/3 endpara=2 after=outside markers=-');
}, 30_000);

test('a code-only field projection saves all three page references', async () => {
  const toc = wordToc({ code: 'TOC', unlinked: true });
  const codeChild = `<w:hyperlink w:anchor="code">${textRun('CODE')}</w:hyperlink>`;
  toc.paragraphs[0] = toc.paragraphs[0]!.replace(fieldChar('separate'), codeChild + fieldChar('separate'));
  const source = wordTocXml(toc);
  const xml = await editAndSave(source, session => {
    const ops: YrsRawOp[] = [];
    let index = 0;
    let owner = false;
    for (const segment of session.storySegments('body')) {
      const len = segment.kind === 'text' ? segment.text.length : 1;
      const mark = segment.attributes.fieldResult as { index: number } | undefined;
      if (mark && mark.index >= 0) ops.unshift({ op: 'delete', index, len });
      if (segment.kind === 'embed' && segment.embedKind === 'field' && segment.payload.fieldType === 'TOC') {
        const projection = segment.payload.resultProjection as { id: number; children: { index: number }[] } | undefined;
        if (projection?.children.some(child => child.index < 0)) {
          owner = true;
          const children = projection.children.filter(child => child.index < 0);
          ops.unshift({ op: 'setEmbedAttr', index, key: 'resultProjection', value: { ...projection, children } });
        }
        break;
      }
      index += len;
    }
    if (owner) {
      session.applyRawOps('body', ops);
      session.exportStructured({ revisionView: 'accepted' });
    }
    insertInText(session, ENTRY_TWO, 1, ' EDIT ');
  }, true);
  const { summary } = reportSpanningSave(
    xml, source.replace(ENTRY_TWO, 'E EDIT NTRYTWO'), 'code_only_projection_keeps_three_pagerefs',
  );
  expect(summary).toBe('begins=4 ends=4 instr=same pageref=3/3 endpara=3 after=outside markers=-');
}, 30_000);
