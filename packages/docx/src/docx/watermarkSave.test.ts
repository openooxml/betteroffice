import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from '../yrs';
import { createResidentEngineSession } from '../yrs/residentEngineSession';
import { createDocx, getDocumentWatermark, parseDocx, repackDocx, setDocumentWatermark } from './index';
import { rezipPartsToArrayBuffer, toBytes } from './rezip/parts';

const generated = (name: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, `../wasm/generated/${name}`)));
beforeAll(async () => {
  await preloadEditWasm(generated('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(generated('opc/ooxml_opc_bg.wasm'));
});

const OOXML = 'http://schemas.openxmlformats.org', MAIN = `${OOXML}/wordprocessingml/2006/main`, REL = `${OOXML}/officeDocument/2006/relationships`;
const PIXEL = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (character) => character.charCodeAt(0));
const shape = (id: string, text: string, style = '') => `<w:pict><v:shape id="${id}" type="#_x0000_t136" style="position:absolute;width:400pt;height:100pt;rotation:315${style}" fillcolor="#123456" stroked="f">` +
  `<v:fill opacity=".4"/><v:textpath style="font-family:&quot;Arial&quot;;font-size:1pt" string="${text}"/></v:shape></w:pict>`;
const MARK = shape('PowerPlusWaterMarkObject7', 'DRAFT'), ART = shape('WordArt 3', 'Letterhead');
const PICTURE = '<w:pict><v:shape id="WordPictureWatermark9" style="position:absolute;width:200pt;height:100pt"><v:imagedata r:id="rId5" o:title="mark" gain="19661f" blacklevel="22938f"/></v:shape></w:pict>';
const typed = '<w:r><w:t>Header text</w:t></w:r>';
const gallery = (content: string) => `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Watermarks"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const HEADERS: Record<string, string> = {
  'beside text': `<w:p><w:r>${MARK}</w:r>${typed}</w:p>`,
  "in Word's gallery control": gallery(`<w:p><w:r>${MARK}</w:r></w:p>`) + `<w:p>${typed}</w:p>`,
  'with an alternative': `<w:p><w:r><mc:AlternateContent><mc:Choice Requires="v">${MARK}</mc:Choice><mc:Fallback/></mc:AlternateContent></w:r>${typed}</w:p>`,
  hidden: `<w:p><w:r>${shape('PowerPlusWaterMarkObject8', 'DRAFT', ';visibility:hidden')}</w:r>${typed}</w:p>`,
};

function file(header: string, first = ''): Uint8Array {
  const type = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const links = (...entries: string[]) => `<Relationships xmlns="${OOXML}/package/2006/relationships">${entries.join('')}</Relationships>`;
  const link = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${REL}/${kind}" Target="${target}"/>`;
  const parts = new Map(Object.entries({
    '[Content_Types].xml': `<Types xmlns="${OOXML}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${type('document', 'document.main')}${type('header1', 'header')}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`,
    '_rels/.rels': links(link('rId1', 'officeDocument', 'word/document.xml'), `<Relationship Id="rId2" Type="${OOXML}/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>`),
    'docProps/core.xml': `<cp:coreProperties xmlns:cp="${OOXML}/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:modified xsi:type="dcterms:W3CDTF">2020-01-01T00:00:00Z</dcterms:modified></cp:coreProperties>`,
    'word/_rels/document.xml.rels': links(link('rId7', 'header', 'header1.xml')),
    'word/_rels/header1.xml.rels': links(link('rId5', 'image', 'media/image1.png')),
    'word/header1.xml': `<w:hdr xmlns:w="${MAIN}" xmlns:r="${REL}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:mc="${OOXML}/markup-compatibility/2006">${header}</w:hdr>`,
    'word/document.xml': `<w:document xmlns:w="${MAIN}" xmlns:r="${REL}"><w:body>${first && `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="${first}"/></w:sectPr></w:pPr></w:p>`}<w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId7"/></w:sectPr></w:body></w:document>`,
  }).map(([path, xml]) => [path, toBytes(xml)] as const));
  parts.set('word/media/image1.png', PIXEL);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

const headers = (bytes: Uint8Array) => Object.entries(unzipContainer(bytes)).filter(([path]) => /^word\/header\d+\.xml$/.test(path)).map(([, part]) => new TextDecoder().decode(part));
const marks = (bytes: Uint8Array) => headers(bytes).map((xml) => (xml.match(/<v:shape /g) ?? []).length);
const open = (bytes: Uint8Array) => parseDocx(bytes.slice().buffer, { preloadFonts: false });
/** A save of the model that writes every part: the new date keeps the file from coming back as it was. */
const round = async (bytes: Uint8Array) => {
  const saved = new Uint8Array(await repackDocx(await open(bytes)));
  expect(headers(saved)[0]).toContain('xmlns:wpc=');
  return saved;
};
const FINAL = { kind: 'text', text: 'FINAL', font: 'Calibri', color: '#C0C0C0', semitransparent: true, layout: 'diagonal' } as const;

describe('a watermark of a header', () => {
  for (const [place, header] of Object.entries(HEADERS)) {
    test(`stays the only one after three saves of the model: ${place}`, async () => {
      const source = file(header), first = await round(source), second = await round(first), third = await round(second);
      for (const saved of [first, second, third]) expect(marks(saved)).toEqual([1]);
      expect(headers(second)).toEqual(headers(first));
      expect(headers(third)).toEqual(headers(first));
      expect(headers(first)[0]).toContain(header.match(/<v:shape .*?<\/v:shape>/)![0]);
      expect(getDocumentWatermark(await open(third))).toEqual(getDocumentWatermark(await open(source)));
    });

    test(`is set anew and removed: ${place}`, async () => {
      const source = file(header);
      const changed = new Uint8Array(await repackDocx(setDocumentWatermark(await open(source), FINAL)));
      const removed = new Uint8Array(await repackDocx(setDocumentWatermark(await open(source), null)));
      const gone = new Uint8Array(await repackDocx(setDocumentWatermark(await open(changed), null)));
      expect([marks(changed), marks(await round(changed)), marks(removed), marks(await round(removed)), marks(gone)]).toEqual([[1], [1], [0], [0], [0]]);
      expect(headers(changed)[0]).toContain('string="FINAL"');
      for (const saved of [changed, removed, gone]) expect(headers(saved)[0]).toContain('Header text');
    });

    test(`stands once in a new file of the model: ${place}`, async () => {
      expect(marks(new Uint8Array(await createDocx(await open(file(header)))))).toEqual([1]);
    });
  }

  test('is set in a header without one, changed and removed again', async () => {
    const source = file(`<w:p>${typed}</w:p>`);
    const set = new Uint8Array(await repackDocx(setDocumentWatermark(await open(source), FINAL)));
    const changed = new Uint8Array(await repackDocx(setDocumentWatermark(await open(set), { ...FINAL, text: 'COPY' })));
    const removed = new Uint8Array(await repackDocx(setDocumentWatermark(await open(changed), null)));
    expect([marks(await round(source)), marks(set), marks(await round(set)), marks(changed), marks(removed)]).toEqual([[0], [1], [1], [1], [0]]);
    expect(headers(changed)[0]).toContain('string="COPY"');
  });

  test('leaves a text mark beside a picture mark that nobody touched', async () => {
    const source = file(`<w:p><w:r>${PICTURE}</w:r></w:p><w:p><w:r>${MARK}</w:r>${typed}</w:p>`);
    const saved = await round(source), again = await round(saved);
    for (const bytes of [saved, again]) {
      expect(marks(bytes)).toEqual([2]);
      expect(headers(bytes)[0]).toContain('string="DRAFT"');
      expect(headers(bytes)[0]).toContain('<v:imagedata');
    }
  });

  for (const [place, header, drawings] of [
    ['in a table', `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r>${PICTURE}</w:r>${typed}</w:p></w:tc></w:tr></w:tbl>`, 1],
    ['beside WordArt and an empty page number', `<w:p><w:r>${PICTURE}<w:t>Header text</w:t></w:r><w:r>${ART}</w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r>` +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r/><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>', 2],
  ] as const) test(`stays in the header as a picture ${place}`, async () => {
    const first = await round(file(header));
    for (const saved of [first, await round(first)]) {
      expect(marks(saved)).toEqual([drawings]);
      expect(headers(saved)[0]!.match(/<v:imagedata /g)).toHaveLength(1);
      expect(getDocumentWatermark(await open(saved))).toMatchObject({ kind: 'picture' });
    }
  });

  test('moves with its header into another document', async () => {
    const moved = async (header: string) => {
      const donor = await open(file(header)), target = await open(file(`<w:p>${typed}</w:p>`));
      target.package.headers!.set('rId7', donor.package.headers!.get('rId7')!);
      return new Uint8Array(await repackDocx(target));
    };
    const two = await moved(`<w:p><w:r>${ART}</w:r></w:p><w:p><w:r>${MARK}</w:r></w:p>`);
    expect([...headers(two)[0]!.matchAll(/ string="([^"]*)"/g)].map(([, text]) => text)).toEqual(['Letterhead', 'DRAFT']);
    const picture = await moved(`<w:p><w:r>${PICTURE}</w:r>${typed}</w:p>`), links = new TextDecoder().decode(unzipContainer(picture)['word/_rels/header1.xml.rels']);
    expect(marks(picture)).toEqual([1]);
    expect(links).toContain(`Id="${headers(picture)[0]!.match(/<v:imagedata r:id="([^"]*)"/)![1]}"`);
  });

  test('takes only the watermark out of a drawing that holds WordArt too', async () => {
    const art = ART.match(/<v:shape .*<\/v:shape>/)![0], source = file(`<w:p><w:r>${MARK.replace('</w:pict>', `${art}</w:pict>`)}</w:r>${typed}</w:p>`);
    const removed = new Uint8Array(await repackDocx(setDocumentWatermark(await open(source), null)));
    const changed = new Uint8Array(await repackDocx(setDocumentWatermark(await open(source), FINAL)));
    expect([marks(await round(source)), marks(removed), marks(changed)]).toEqual([[2], [1], [2]]);
    for (const saved of [removed, changed]) {
      expect(headers(saved)[0]).toContain(art);
      expect(headers(saved)[0]).not.toContain('DRAFT');
    }
    expect(getDocumentWatermark(await open(changed))).toMatchObject({ text: 'FINAL' });
  });

  test('leaves WordArt as it is and stands beside it', async () => {
    const source = file(`<w:p><w:r>${ART}</w:r>${typed}</w:p>`), art = ART.match(/<v:shape .*<\/v:shape>/)![0];
    const kept = await round(source), set = new Uint8Array(await repackDocx(setDocumentWatermark(await open(source), FINAL)));
    const removed = new Uint8Array(await repackDocx(setDocumentWatermark(await open(set), null)));
    expect([marks(kept), marks(set), marks(await round(set)), marks(removed)]).toEqual([[1], [2], [2], [1]]);
    for (const saved of [kept, set, removed]) expect(headers(saved)[0]).toContain(art);
  });
});

const EDITS: Record<string, (session: YrsSession, story: string) => void> = {
  'a letter': (session, story) => { session.insertText({ story, paraId: session.paragraphs(story).at(-1)!.paraId, offset: 0 }, 'x'); },
  'a new paragraph': (session, story) => { session.splitParagraph({ story, paraId: session.paragraphs(story).at(-1)!.paraId, offset: 1 }); },
  'a table': (session, story) => { session.insertTable({ story, paraId: session.paragraphs(story).at(-1)!.paraId, offset: 0 }, 1, 1); },
};
for (const [place, header] of Object.entries(HEADERS)) for (const [name, edit] of Object.entries(EDITS)) {
  test(`a header with ${name} typed into it keeps its watermark once: ${place}`, async () => {
    const session = await createYrsSession({ clientId: 7 });
    try {
      session.openDocx(file(header), true);
      edit(session, session.storyIds().find((id) => id.startsWith('hf:') && session.paragraphs(id).some((entry) => entry.text.includes('Header text')))!);
      const saved = new Uint8Array((await saveYrsDocx(session)).bytes);
      expect(marks(saved)).toEqual([1]);
      expect(headers(saved)[0]).toContain(header.match(/<v:shape .*?<\/v:shape>/)![0]);
    } finally { session.destroy(); }
  });
}

test('a letter in another line of a header leaves its drawings as they are', async () => {
  const drawing = `<w:pict>${[MARK.replace('rotation:315', 'visibility:hidden'), ART, PICTURE.replace('WordPictureWatermark9', 'Logo').replace(/ (gain|blacklevel)="[^"]*"/g, '')]
    .map((pict) => pict.replace(/<\/?w:pict>/g, '')).join('')}</w:pict>`;
  const session = await createYrsSession({ clientId: 7 });
  try {
    session.openDocx(file(`<w:p><w:r>${drawing}</w:r></w:p><w:p>${typed}</w:p>`), true);
    const story = session.storyIds().find((id) => id.startsWith('hf:') && session.paragraphs(id).some((entry) => entry.text.includes('Header text')))!;
    session.insertText({ story, paraId: session.paragraphs(story).at(-1)!.paraId, offset: 0 }, 'x');
    const saved = headers(new Uint8Array((await saveYrsDocx(session)).bytes))[0]!;
    expect(saved).toContain(drawing);
    expect(saved).toContain('xHeader text');
    expect(saved.match(/<v:shape /g)).toHaveLength(3);
  } finally { session.destroy(); }
});

test('a text watermark that is deleted with the text of its header stays deleted', async () => {
  const session = await createYrsSession({ clientId: 7 });
  try {
    session.openDocx(file(`<w:p>${typed}</w:p><w:p><w:r>${ART}</w:r></w:p>`), true);
    const story = session.storyIds().find((id) => id.startsWith('hf:'))!, [first, second] = session.paragraphs(story);
    session.deleteRange({ story, start: { paraId: first!.paraId, offset: first!.text.length }, end: { paraId: second!.paraId, offset: 1 } });
    const saved = headers(new Uint8Array((await saveYrsDocx(session)).bytes))[0]!;
    expect([saved.includes('Header text'), saved.includes('WordArt 3')]).toEqual([true, false]);
  } finally { session.destroy(); }
});

const DRAWN = PICTURE.match(/<v:shape .*<\/v:shape>/)![0];
const pictures = (bytes: Uint8Array) => headers(bytes).map((xml) => (xml.match(/<v:imagedata /g) ?? []).length);
const by = 'w:author="Ada" w:date="2026-01-01T00:00:00Z"';
const PLACES: Record<string, string> = {
  'in the line of the text': `<w:p><w:r>${PICTURE}</w:r>${typed}</w:p>`,
  'in a line of its own': `<w:p><w:r>${PICTURE}</w:r></w:p><w:p>${typed}</w:p>`,
  'in the last line': `<w:p>${typed}</w:p><w:p><w:r>${PICTURE}</w:r></w:p>`,
  "in Word's gallery control": gallery(`<w:p><w:r>${PICTURE}</w:r></w:p>`) + `<w:p>${typed}</w:p>`,
  'in a table': `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r>${PICTURE}</w:r>${typed}</w:p></w:tc></w:tr></w:tbl><w:p>${typed}</w:p>`,
  'beside a changed alignment': `<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="9" ${by}><w:pPr/></w:pPrChange></w:pPr><w:r>${PICTURE}</w:r>${typed}</w:p>`,
  'beside a suggested word': `<w:p><w:r>${PICTURE}</w:r>${typed}<w:ins w:id="9" ${by}><w:r><w:t xml:space="preserve"> new</w:t></w:r></w:ins></w:p>`,
  'beside a text box': `<w:p><w:r>${PICTURE}</w:r>${typed}<w:r><w:pict><v:shape id="Box" style="position:absolute;width:100pt;height:50pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`,
  'under a table': `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p>${typed}</w:p></w:tc></w:tr></w:tbl><w:p><w:r>${PICTURE}</w:r>${typed}</w:p>`,
  'in a first line that is a suggestion': `<w:p><w:pPr><w:rPr><w:ins w:id="9" ${by}/></w:rPr></w:pPr><w:r>${PICTURE}</w:r><w:ins w:id="10" ${by}><w:r><w:t>new</w:t></w:r></w:ins></w:p><w:p>${typed}</w:p>`,
  'beside an empty page number': `<w:p><w:r>${PICTURE}<w:t>Header text</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r/><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
};
type Lines = ReturnType<YrsSession['paragraphs']>;
const ACTS: Record<string, (session: YrsSession, story: string, lines: Lines) => void> = {
  'a letter in every line': (session, story, lines) => { for (const { paraId } of lines) session.insertText({ story, paraId, offset: 0 }, 'x'); },
  'bold': (session, story, lines) => { for (const { paraId, text } of lines) if (text) session.formatRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: text.length } }, { bold: true }); },
  'a new line in front of each': (session, story, lines) => { for (const { paraId } of lines) session.splitParagraph({ story, paraId, offset: 0 }); },
  'a new line behind each': (session, story, lines) => { for (const { paraId, text } of lines) session.splitParagraph({ story, paraId, offset: text.length }); },
  'the first letter of each deleted': (session, story, lines) => { for (const { paraId, text } of lines) if (text) session.deleteRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: 1 } }); },
  'a suggested letter': (session, story, lines) => { for (const { paraId } of lines) session.insertText({ story, paraId, offset: 0 }, 'x', { name: 'Ada', date: '2026-01-01T00:00:00Z' }); },
  'its lines joined': (session, story, lines) => { const first = lines[0]!, last = lines.at(-1)!; if (lines.length > 1) session.deleteRange({ story, start: { paraId: first.paraId, offset: first.text.length }, end: { paraId: last.paraId, offset: 0 } }); },
  'its lines joined, in bold': (session, story, lines) => { ACTS['bold']!(session, story, lines); ACTS['its lines joined']!(session, story, lines); },
  'every change accepted': (session) => { for (const revisionId of new Set(session.listRevisions().map((change) => change.revisionId))) session.acceptChange({ revisionId }); },
  'every change rejected': (session) => { for (const revisionId of new Set(session.listRevisions().map((change) => change.revisionId))) session.rejectChange({ revisionId }); },
};
/** Whether an act changes `header`, and leaves or writes a line that can hold the picture. */
const fits = (what: string, header: string) => {
  if (what === 'every change rejected' && header === PLACES['in a first line that is a suggestion']) return false;
  if (what.startsWith('its lines') && header === PLACES['in the last line']) return false;
  if (what.startsWith('every change')) return /<w:(ins|pPrChange) /.test(header);
  const outside = header.replace(/<w:(tbl|txbxContent)>.*?<\/w:\1>/g, '');
  return !what.startsWith('its lines') || outside.match(/<w:p[ >]/g)!.length > 1;
};
for (const [kind, decide] of [['del', 'acceptChange'], ['ins', 'rejectChange']] as const) {
  const words = kind === 'del' ? '<w:r><w:delText xml:space="preserve">old </w:delText></w:r>' : '<w:r><w:t xml:space="preserve">new </w:t></w:r>';
  const source = file(`<w:p><w:${kind} w:id="8" ${by}><w:r>${PICTURE}</w:r>${words}</w:${kind}>${typed}</w:p>`);
  const act = async (change: (session: YrsSession, story: string) => void) => {
    const session = await createYrsSession({ clientId: 7 });
    try {
      session.openDocx(source, true);
      change(session, session.storyIds().find((id) => id.startsWith('hf:'))!);
      return new Uint8Array((await saveYrsDocx(session)).bytes);
    } finally { session.destroy(); }
  };
  test(`a suggestion with a picture watermark is gone once it is decided: ${kind}, ${decide}`, async () => {
    const saved = await act((session) => { for (const { revisionId } of session.listRevisions()) session[decide]({ revisionId }); });
    expect(pictures(saved)).toEqual([0]);
    expect(headers(saved)[0]).not.toContain('w:id="8"');
    expect(headers(saved)[0]).toContain('Header text');
  });
  test(`a letter beside a picture watermark in a suggestion leaves the suggestion once: ${kind}`, async () => {
    const saved = await act((session, story) => { const { paraId, text } = session.paragraphs(story)[0]!; session.insertText({ story, paraId, offset: text.length }, 'x'); });
    expect(headers(saved)[0]!.match(/ w:id="8"/g)).toHaveLength(1);
    expect(pictures(saved)[0]).toBeLessThan(2);
  });
}

test('a line of a header stays as it is written when the line of the picture watermark behind it is taken away', async () => {
  const known = '<w:p w:rsidR="00AA11BB"><w:r w:rsidRPr="00AA11BB"><w:t>Header text</w:t></w:r></w:p>';
  const session = await createYrsSession({ clientId: 7 });
  try {
    session.openDocx(file(`${known}<w:p><w:r>${PICTURE}</w:r></w:p>`), true);
    const story = session.storyIds().find((id) => id.startsWith('hf:'))!, [first, second] = session.paragraphs(story);
    session.deleteRange({ story, start: { paraId: first!.paraId, offset: first!.text.length }, end: { paraId: second!.paraId, offset: 0 } });
    expect(headers(new Uint8Array((await saveYrsDocx(session)).bytes))[0]).toContain('<w:r w:rsidRPr="00AA11BB"><w:t>Header text</w:t></w:r>');
  } finally { session.destroy(); }
});

test.each(['w:smartTag w:uri="u" w:element="e"', 'w:customXml w:uri="u" w:element="e"'])('a picture watermark in a wrapper is never there twice: %s', async (wrapper) => {
  const session = await createYrsSession({ clientId: 7 });
  try {
    session.openDocx(file(`<w:p><${wrapper}><w:r>${PICTURE}</w:r></${wrapper.split(' ')[0]}>${typed}</w:p>`), true);
    const story = session.storyIds().find((id) => id.startsWith('hf:'))!;
    for (const _save of ['first', 'second']) {
      session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 }, 'x');
      expect(pictures(new Uint8Array((await saveYrsDocx(session)).bytes))[0]).toBeLessThan(2);
    }
  } finally { session.destroy(); }
});

test('a picture watermark stays in a header of two sections when it is edited', async () => {
  const session = await createYrsSession({ clientId: 7 });
  try {
    session.openDocx(file(PLACES['in the line of the text']!, 'rId7'), true);
    const story = session.storyIds().find((id) => id.startsWith('hf:'))!;
    session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 }, 'x');
    const saved = new Uint8Array((await saveYrsDocx(session)).bytes);
    expect(pictures(saved)).toEqual([1]);
    expect(marks(saved)).toEqual([1]);
    expect(headers(saved)[0]).toContain('xHeader text');
  } finally { session.destroy(); }
});

for (const [place, header] of Object.entries(PLACES)) {
  test.each(Object.entries(ACTS).filter(([what]) => fits(what, header)))(`a picture watermark ${place} is in the file once after %s and two saves`, async (what, act) => {
    const session = await createYrsSession({ clientId: 7 });
    try {
      session.openDocx(file(header), true);
      for (const story of session.storyIds().filter((id) => id !== 'body')) act(session, story, session.paragraphs(story));
      const saved = async () => new Uint8Array((await saveYrsDocx(session)).bytes);
      const first = await saved();
      expect(pictures(first)).toEqual([1]);
      if (what === 'a letter in every line') expect(headers(first)[0]).toContain(DRAWN);
      session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 0 }, 'y');
      expect(pictures(await saved())).toEqual([1]);
      const reopened = await createYrsSession({ clientId: 8 });
      try {
        reopened.openDocx(first, true);
        const story = reopened.storyIds().find((id) => id.startsWith('hf:'))!;
        reopened.insertText({ story, paraId: reopened.paragraphs(story)[0]!.paraId, offset: 0 }, 'z');
        expect(pictures(new Uint8Array((await saveYrsDocx(reopened)).bytes))).toEqual([1]);
      } finally { reopened.destroy(); }
    } finally { session.destroy(); }
  });

  test(`a picture watermark ${place} is no part of the text, and stays when all of it is cut`, async () => {
    const session = await createYrsSession({ clientId: 7 });
    const saved = async () => new Uint8Array((await saveYrsDocx(session)).bytes);
    try {
      session.openDocx(file(header), true);
      const story = session.storyIds().find((id) => id.startsWith('hf:'))!;
      expect(session.storySegments(story).filter((segment) => segment.kind === 'embed' && segment.embedKind === 'opaqueDrawing')).toHaveLength(header.includes('txbxContent') ? 1 : 0);
      const lines = session.paragraphs(story), last = lines.at(-1)!;
      session.addUndoBoundary();
      session.deleteRange({ story, start: { paraId: lines[0]!.paraId, offset: 0 }, end: { paraId: last.paraId, offset: last.text.length } });
      expect(pictures(await saved())).toEqual([1]);
      session.undo();
      const back = await saved();
      expect(pictures(back)).toEqual([1]);
      expect(headers(back)[0]).toContain('Header text');
    } finally { session.destroy(); }
  });
}

const LINES: Record<string, string> = {
  'text': PLACES['in the line of the text']!,
  'a border around letters': `<w:p><w:r>${PICTURE}</w:r><w:r><w:rPr><w:bdr w:val="single" w:sz="8" w:space="0" w:color="auto"/></w:rPr><w:t>Header text</w:t></w:r></w:p>`,
  'an indent in characters': `<w:p><w:pPr><w:ind w:startChars="200" w:start="480"/></w:pPr><w:r>${PICTURE}</w:r>${typed}</w:p>`,
  'text in front of it': `<w:p><w:r><w:t xml:space="preserve">Left </w:t></w:r><w:r>${PICTURE.replace('position:absolute;', '')}</w:r>${typed}</w:p>`,
  'a page number': `<w:p><w:r>${PICTURE}</w:r>${typed}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
  'a link around it': `<w:p><w:hyperlink w:anchor="top"><w:r>${PICTURE}</w:r><w:r><w:t xml:space="preserve">Top </w:t></w:r></w:hyperlink>${typed}</w:p>`,
  "the gallery's control around the line": gallery(`<w:p><w:r>${PICTURE}</w:r>${typed}</w:p>`),
  'a second picture watermark': `<w:p><w:r>${PICTURE}</w:r><w:r>${PICTURE.replace('WordPictureWatermark9', 'WordPictureWatermark10')}</w:r>${typed}</w:p>`,
};
test.each(Object.entries(LINES))('a letter and bold beside a picture watermark and %s change nothing else in the line', async (_what, header) => {
  const act = async (change: (session: YrsSession, at: { story: string; paraId: string }, text: string) => void) => {
    const session = await createYrsSession({ clientId: 7 });
    try {
      session.openDocx(file(header), true);
      const story = session.storyIds().find((id) => id.startsWith('hf:') && session.paragraphs(id).length > 0)!, { paraId, text } = session.paragraphs(story)[0]!;
      change(session, { story, paraId }, text);
      const { bytes, keptUnchanged } = await saveYrsDocx(session);
      expect(keptUnchanged?.structure ?? 0).toBe(0);
      return headers(new Uint8Array(bytes))[0]!;
    } finally { session.destroy(); }
  };
  const letter = await act((session, at, text) => session.insertText({ ...at, offset: text.indexOf('Header') + 3 }, 'x'));
  expect(letter).toContain(header.replace('Header text', 'Heaxder text'));
  const bold = await act((session, at, text) => session.formatRange({ ...at, start: { paraId: at.paraId, offset: text.indexOf('Header') }, end: { paraId: at.paraId, offset: text.indexOf('Header') + 11 } }, { bold: true }));
  expect(bold.match(/<w:b\/>/g)).toHaveLength(1);
  expect(bold).toMatch(/<w:b\/>(?:(?!<\/w:rPr>).)*<\/w:rPr><w:t>Header text<\/w:t>/);
  expect(bold.replace(/<w:b\/>|<w:bCs\/>/g, '').replace(/<w:rPr><\/w:rPr>/g, '')).toContain(header);
});

test('the first letter beside a picture watermark takes no look from an empty run', async () => {
  const session = await createYrsSession({ clientId: 7 });
  try {
    session.openDocx(file(`<w:p><w:r><w:rPr><w:position w:val="40"/></w:rPr></w:r><w:r>${PICTURE}</w:r></w:p>`), true);
    const story = session.storyIds().find((id) => id.startsWith('hf:'))!;
    session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 }, 'x');
    const saved = new Uint8Array((await saveYrsDocx(session)).bytes);
    expect(headers(saved)[0]).toMatch(/<w:r><w:t(?: [^>]*)?>x<\/w:t><\/w:r>/);
    expect(pictures(saved)).toEqual([1]);
  } finally { session.destroy(); }
});

test('a letter taken back and a second save leave the header line of a picture watermark as Word wrote it', async () => {
  const header = LINES['a border around letters']!, session = await createYrsSession({ clientId: 7 });
  try {
    session.openDocx(file(header), true);
    const story = session.storyIds().find((id) => id.startsWith('hf:'))!, { paraId } = session.paragraphs(story)[0]!;
    const saved = async () => headers(new Uint8Array((await saveYrsDocx(session)).bytes))[0];
    session.addUndoBoundary();
    session.insertText({ story, paraId, offset: 0 }, 'x');
    for (const _save of ['first', 'second']) expect(await saved()).toContain(header.replace('Header text', 'xHeader text'));
    session.undo();
    expect(await saved()).toContain(header);
  } finally { session.destroy(); }
});

test('a picture watermark that shares its run with text is there once after a letter and bold', async () => {
  const header = `<w:p><w:r>${PICTURE}<w:t>Header text</w:t></w:r></w:p>`;
  for (const act of ['a letter in every line', 'bold']) {
    const session = await createYrsSession({ clientId: 7 });
    try {
      session.openDocx(file(header), true);
      const story = session.storyIds().find((id) => id.startsWith('hf:'))!;
      ACTS[act]!(session, story, session.paragraphs(story));
      expect(pictures(new Uint8Array((await saveYrsDocx(session)).bytes))).toEqual([1]);
    } finally { session.destroy(); }
  }
});

for (const [what, mark] of Object.entries({ 'taken out': null, replaced: FINAL })) {
  test(`a picture watermark ${what} stays so when its line is typed in`, async () => {
    const source = file(LINES.text!), engine = await createResidentEngineSession(undefined, 7), story = 'hf:rId7';
    try {
      const host = engine.openSourceDocx(source.slice(), {});
      engine.setPropertyDocument(setDocumentWatermark(engine.propertyDocument(), mark));
      engine.insertText({ story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 }, 'x');
      const saved = new Uint8Array(await engine.save(source.slice(), host, undefined, [], { full: false }));
      expect(headers(saved)[0]).not.toContain('WordPictureWatermark9');
      expect(headers(saved)[0]).toContain('xHeader text');
      expect(marks(saved)).toEqual([mark ? 1 : 0]);
    } finally { engine.destroy(); }
  });
}

test('a letter in a header line keeps its picture watermark and the link of a suggestion in it', async () => {
  const link = `<w:ins w:id="9" ${by}><w:hyperlink w:anchor="top"><w:r><w:t>linked</w:t></w:r></w:hyperlink></w:ins>`;
  const session = await createYrsSession({ clientId: 7 });
  try {
    session.openDocx(file(`<w:p><w:r>${PICTURE}</w:r>${typed}${link}</w:p>`), true);
    const story = session.storyIds().find((id) => id.startsWith('hf:'))!;
    for (const _save of ['first', 'second']) {
      session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 }, 'x');
      const saved = new Uint8Array((await saveYrsDocx(session)).bytes);
      expect(pictures(saved)).toEqual([1]);
      expect(headers(saved)[0]).toMatch(/<w:ins [^>]*><w:hyperlink w:anchor="top".*?linked.*?<\/w:hyperlink><\/w:ins>/);
    }
  } finally { session.destroy(); }
});
