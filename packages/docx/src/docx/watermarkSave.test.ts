import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from '../yrs';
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

function file(header: string): Uint8Array {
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
    'word/document.xml': `<w:document xmlns:w="${MAIN}" xmlns:r="${REL}"><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId7"/></w:sectPr></w:body></w:document>`,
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
