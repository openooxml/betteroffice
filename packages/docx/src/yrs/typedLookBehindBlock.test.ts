import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { preloadParseWasm } from '../wasm/parse';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const GENERATED = resolve(import.meta.dir, '../wasm/generated');
const O = 'http://schemas.openxmlformats.org';
const PACKAGE = `${O}/package/2006`;

beforeAll(async () => {
  const engine = (path: string) => new Uint8Array(readFileSync(`${GENERATED}/${path}_bg.wasm`));
  await preloadEditWasm(engine('edit/docx_edit'));
  await preloadOpcWasm(engine('opc/ooxml_opc'));
  await preloadParseWasm(engine('parse/docx_parse'));
});

const LOOK = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:b/><w:color w:val="C00000"/><w:sz w:val="40"/>';
const run = (content: string, look = '') => `<w:r>${look && `<w:rPr>${look}</w:rPr>`}${content}</w:r>`;
const paragraph = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`;
const text = (content: string) => paragraph(run(`<w:t>${content}</w:t>`));
const TITLE = run('<w:t>Title</w:t>', LOOK);
const PAGE = run('<w:br w:type="page"/>');
const COLUMN = run('<w:br w:type="column"/>');
const table = (cell: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${cell}</w:tc></w:tr></w:tbl>`;

const BEHIND: Record<string, string> = {
  'a paragraph': text('First') + paragraph(TITLE),
  'a table': table(text('cell')) + paragraph(TITLE),
  'a nested table in a cell': table(table(text('cell')) + paragraph(TITLE)),
  'a content control': `<w:sdt><w:sdtPr/><w:sdtContent>${text('inside')}</w:sdtContent></w:sdt>${paragraph(TITLE)}`,
  'an empty paragraph with a page break': paragraph(PAGE) + paragraph(TITLE),
  'text with a page break': paragraph(run('<w:t>First</w:t>'), PAGE) + paragraph(TITLE),
  'text with a column break': paragraph(run('<w:t>First</w:t>'), COLUMN) + paragraph(TITLE),
  'a column break of the same paragraph': paragraph(COLUMN, TITLE),
};

const file = (body: string) => new Uint8Array(rezipPartsToArrayBuffer(new Map([
  ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`)],
  ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${O}/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`)],
  ['word/document.xml', toBytes(`<w:document xmlns:w="${O}/wordprocessingml/2006/main"><w:body>${body}${text('Last')}<w:sectPr/></w:body></w:document>`)],
])));

type Place = { story: string; paraId: string; offset: number };

/** The document part after `edit` at the start of the title. */
async function saved(body: string, edit: (session: YrsSession, place: Place) => void): Promise<string> {
  const session = await createYrsSession({ clientId: 47 });
  try {
    session.openDocx(file(body), true);
    const [place] = session.storyIds().flatMap((story) => session.paragraphs(story)
      .filter((entry) => entry.text.includes('Title'))
      .map(({ paraId, text: shown }) => ({ story, paraId, offset: shown.indexOf('Title') })));
    edit(session, place!);
    const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
    return new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  } finally {
    session.destroy();
  }
}

/** The formatting of the run that holds `typed`. */
function lookOf(xml: string, typed: string): string {
  const runs = [...xml.matchAll(/<w:r(?: [^>]*)?>(.*?)<\/w:r>/g)].map(([, content]) => content!);
  const holder = runs.find((content) => [...content.matchAll(/<w:t(?: [^>]*)?>([^<]*)/g)].some(([, shown]) => shown!.includes(typed)));
  return /^<w:rPr>(.*?)<\/w:rPr>/.exec(holder ?? '')?.[1] ?? '';
}

describe('text typed at the start of a paragraph takes its look', () => {
  for (const [name, body] of Object.entries(BEHIND)) {
    it(`behind ${name}`, async () => {
      expect(lookOf(await saved(body, (session, at) => session.insertText(at, 'q')), 'q')).toBe(LOOK);
    });

    it(`behind ${name}, as a suggestion`, async () => {
      const xml = await saved(body, (session, at) => session.insertText(at, 'q', { name: 'Ada', date: '2026-07-14T12:00:00Z' }));
      expect(lookOf(xml, 'q')).toBe(LOOK);
      expect(xml).toMatch(/<w:ins [^>]*><w:r><w:rPr>(?:(?!<\/w:ins>).)*>q</);
    });

    it(`behind ${name}, typed again after an undo`, async () => {
      const xml = await saved(body, (session, at) => {
        session.insertText(at, 'x');
        session.undo();
        session.insertText(at, 'q');
      });
      expect(lookOf(xml, 'q')).toBe(LOOK);
      expect(lookOf(xml, 'Title')).toBe(LOOK);
      expect(xml).not.toContain('x</w:t>');
    });
  }
});

describe('text typed between a table and a field stays outside of the field', () => {
  const mark = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`);
  const reference = mark('begin') + run('<w:instrText> REF spot </w:instrText>') + mark('separate') +
    `<w:hyperlink w:anchor="spot">${TITLE}</w:hyperlink>${mark('end')}`;
  const before = table(text('cell'));
  for (const author of [undefined, { name: 'Ada', date: '2026-07-14T12:00:00Z' }]) {
    const how = author ? ', as a suggestion' : '';
    it(`with the look of the field${how}`, async () => {
      const xml = await saved(before + paragraph(reference), (session, at) => session.insertText(at, 'q', author));
      expect(lookOf(xml, 'q')).toBe(LOOK);
      expect(xml).toMatch(/>q<.*w:fldCharType="begin".*Title.*w:fldCharType="end"/);
      expect(/<w:ins [^>]*><w:r>(?:(?!<\/w:ins>).)*>q</.test(xml)).toBe(author !== undefined);
    });

    it(`in place of the line break that begins the field${how}`, async () => {
      const broken = reference.replace(TITLE, run('<w:br/>', LOOK) + TITLE);
      // The table in front counts as one place of the paragraph.
      const xml = await saved(before + paragraph(broken), (session, { story, paraId }) =>
        session.replaceRange({ story, start: { paraId, offset: 1 }, end: { paraId, offset: 2 } }, 'q', author));
      expect(xml).toMatch(/>q<.*w:fldCharType="begin".*Title.*w:fldCharType="end"/);
      expect(/<w:ins [^>]*><w:r>(?:(?!<\/w:ins>).)*>q</.test(xml)).toBe(author !== undefined);
    });
  }
});

describe('text typed between a table and', () => {
  const before = table(text('cell'));
  it('hidden text stays visible', async () => {
    const xml = await saved(before + paragraph(TITLE.replace(LOOK, `${LOOK}<w:vanish/>`)), (session, at) => session.insertText(at, 'q'));
    expect(lookOf(xml, 'Title')).toContain('<w:vanish/>');
    expect(lookOf(xml, 'q')).toBe('');
  });

  const WINGDINGS = LOOK.replaceAll('Courier New', 'Wingdings');
  for (const [name, first] of [
    ['a tick box', run('<w:sym w:font="Wingdings" w:char="F0A8"/>', '<w:b/>')],
    ['a letter in a symbol font', run('<w:t>o</w:t>', WINGDINGS)],
  ]) {
    it(`${name} is not shown as a picture`, async () => {
      const xml = await saved(before + paragraph(first, TITLE), (session, at) =>
        session.insertText({ ...at, offset: at.offset - 1 }, 'q'));
      expect(xml).toMatch(/>q<.*Wingdings.*Title/);
      expect(lookOf(xml, 'q')).toBe('');
    });
  }

  it('text of the other direction stays outside of it', async () => {
    const xml = await saved(before + paragraph(`<w:bdo w:val="rtl">${TITLE}</w:bdo>`), (session, at) => session.insertText(at, 'q'));
    expect(xml).toMatch(/>q<.*<w:bdo [^>]*>.*Title.*<\/w:bdo>/);
    expect(lookOf(xml, 'q')).toBe(LOOK);
  });
});

describe('text typed behind something in the line takes the look of that', () => {
  const ITALIC = '<w:i/>';
  const picture = `<w:drawing><wp:inline xmlns:wp="${O}/drawingml/2006/wordprocessingDrawing"><wp:extent cx="95250" cy="95250"/><wp:docPr id="1" name="Picture"/><a:graphic xmlns:a="${O}/drawingml/2006/main"><a:graphicData uri="${O}/drawingml/2006/picture"><pic:pic xmlns:pic="${O}/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip/><a:stretch/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
  const field = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`, ITALIC);
  const inLine: Record<string, string> = {
    'a tab': run('<w:tab/>', ITALIC),
    'a line break': run('<w:br/>', ITALIC),
    'a picture without one': run(picture),
    'a field': field('begin') + run('<w:instrText> PAGE </w:instrText>', ITALIC) + field('separate') + run('<w:t>1</w:t>', ITALIC) + field('end'),
  };
  for (const [name, content] of Object.entries(inLine)) {
    it(`behind ${name}`, async () => {
      const xml = await saved(text('First') + paragraph(content, TITLE), (session, { story, paraId }) =>
        session.insertText({ story, paraId, offset: 1 }, 'q'));
      expect(xml).toMatch(/q<\/w:t>.*Title/);
      expect(lookOf(xml, 'q')).toBe(name.endsWith('without one') ? '' : ITALIC);
    });
  }
});
