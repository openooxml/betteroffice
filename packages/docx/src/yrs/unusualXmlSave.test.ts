import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import { preloadEditWasm } from '../wasm/edit';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DOCUMENT = 'word/document.xml';

const paragraph = (text: string) => `<w:p w:rsidR="00AA0001"><w:r><w:t>${text}</w:t></w:r></w:p>`;
const FIRST = paragraph('First');
const LAST = paragraph('Last');
// The model does not write w14:textFill or w:fitText back.
const FRAGILE =
  '<w:p><w:r><w:rPr><w:b/><w:fitText w:val="900" w:id="1"/><w14:textFill><w14:solidFill><w14:srgbClr w14:val="FF0000"/></w14:solidFill></w14:textFill></w:rPr><w:t>Fragile</w:t></w:r></w:p>';
const cell = (content: string) =>
  `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;

/** A paragraph reading `Spot` that holds each kind of unusual XML. */
const HOLDERS: Array<[string, string]> = [
  ['an XML comment', '<w:p><!-- note --><w:r><w:t>Spot</w:t></w:r></w:p>'],
  ['an unpreserved outer space', '<w:p><w:r><w:t>Spot </w:t></w:r></w:p>'],
  ['an unprefixed attribute', '<w:p kind="a"><w:r><w:t>Spot</w:t></w:r></w:p>'],
  ['an element of another namespace', '<w:p><x:mark/><w:r><w:t>Spot</w:t></w:r></w:p>'],
];
const BETWEEN = ['<!-- note -->', '<?note text?>', '<x:mark/>'];

function docx(body: string): Uint8Array {
  return new Uint8Array(
    rezipPartsToArrayBuffer(
      new Map(
        Object.entries({
          '[Content_Types].xml':
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
          '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
          [DOCUMENT]: `<w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:x="urn:example"><w:body>${body}<w:sectPr/></w:body></w:document>`,
        }).map(([name, xml]) => [name, toBytes(xml)])
      )
    )
  );
}

const part = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)[DOCUMENT]);

const sessions: YrsSession[] = [];

async function open(bytes: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: 3 });
  sessions.push(session);
  session.openDocx(bytes, true);
  return session;
}

function find(session: YrsSession, text: string): { story: string; paraId: string } {
  for (const story of session.storyIds()) {
    const found = session.paragraphs(story).find((candidate) => candidate.text.startsWith(text));
    if (found) return { story, paraId: found.paraId };
  }
  throw new Error(`no paragraph starts with ${text}`);
}

const type = (session: YrsSession, text: string) =>
  session.insertText({ ...find(session, text), offset: 1 }, 'Q');

async function save(session: YrsSession): Promise<{ bytes: Uint8Array; xml: string }> {
  const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
  return { bytes, xml: part(bytes) };
}

/** Saves `body` after `edit` and expects `kept` to be all of it, as written, but one paragraph. */
async function expectOneRewritten(body: string, text: string, [before, after]: [string, string]) {
  const source = docx(body);
  const session = await open(source);
  type(session, text);
  const { bytes, xml } = await save(session);
  const original = part(source);
  const start = original.indexOf(before) + before.length;
  expect(xml.slice(0, start)).toBe(original.slice(0, start));
  expect(xml.endsWith(after + original.slice(original.indexOf('<w:sectPr/>')))).toBe(true);
  const rewritten = xml.slice(start, xml.lastIndexOf(after));
  expect(rewritten.match(/<w:p[ >]/g)).toHaveLength(1);
  expect(rewritten).toContain(`${text[0]}Q${text.slice(1)}`);

  const reopened = await open(bytes);
  type(reopened, 'Last');
  const again = await save(reopened);
  expect(again.xml).toContain(FRAGILE);
  expect(again.xml.startsWith(xml.slice(0, xml.lastIndexOf('<w:p ')))).toBe(true);
  return rewritten;
}

beforeAll(
  () =>
    preloadEditWasm(
      new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm')))
    ),
  30_000
);

afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

describe('saving a body with XML the model cannot hold', () => {
  for (const [kind, holder] of HOLDERS) {
    it(`copies ${kind} in another paragraph`, async () => {
      const rest = `${holder}${FRAGILE}${LAST}`;
      await expectOneRewritten(`${FIRST}${rest}`, 'First', ['<w:body>', rest]);
    });

    it(`rewrites only the edited paragraph with ${kind}`, async () => {
      await expectOneRewritten(`${FIRST}${FRAGILE}${holder}${FRAGILE}${LAST}`, 'Spot', [
        `${FIRST}${FRAGILE}`,
        `${FRAGILE}${LAST}`,
      ]);
    });

    it(`copies a table cell with ${kind}`, async () => {
      const rest = `${cell(`${holder}${FRAGILE}`)}${LAST}`;
      await expectOneRewritten(`${FIRST}${rest}`, 'First', ['<w:body>', rest]);
    });
  }

  for (const kind of ['page', 'column']) {
    it(`copies a ${kind} break with an unprefixed type`, async () => {
      const rest = `<w:p><w:r><w:br type="${kind}"/><w:t>Break</w:t></w:r></w:p>${FRAGILE}${LAST}`;
      await expectOneRewritten(`${FIRST}${rest}`, 'First', ['<w:body>', rest]);
    });
  }

  for (const spot of BETWEEN) {
    it(`copies ${spot} between paragraphs, beside the edited one too`, async () => {
      const rest = `${spot}${FRAGILE}${LAST}`;
      await expectOneRewritten(`${FIRST}${rest}`, 'First', ['<w:body>', rest]);
      const inCell = `${spot}${FRAGILE}`;
      const [before, after] = cell(`|${inCell}`).split('|') as [string, string];
      await expectOneRewritten(`${before}${paragraph('Cell')}${after}${LAST}`, 'Cell', [
        before,
        `${after}${LAST}`,
      ]);
    });
  }

  for (const [kind, before, after] of [
    ['a comment', '<w:p><w:r><w:t>One</w:t></w:r><!-- note --><w:r><w:t>Two</w:t></w:r></w:p>'],
    ['a comment inside a text', '<w:p><w:r><w:t>One<!-- note -->Two</w:t></w:r></w:p>'],
    [
      'a processing instruction',
      '<w:p><w:r><w:t>One</w:t></w:r><?note text?><w:r><w:t>Two</w:t></w:r></w:p>',
    ],
    [
      'a foreign element',
      '<w:p><w:r><w:t>One</w:t></w:r><x:mark x:n="1">data</x:mark><w:r><w:t>Two</w:t></w:r></w:p>',
    ],
    [
      'a foreign element in a run',
      '<w:p><w:r><w:t>One</w:t><x:mark x:n="1">data</x:mark></w:r><w:r><w:t>Two</w:t></w:r></w:p>',
    ],
    [
      'a CDATA section',
      '<w:p><w:r><w:t>One</w:t></w:r><w:r><w:t><![CDATA[A & B]]></w:t></w:r><w:r><w:t>Two</w:t></w:r></w:p>',
      '<w:p><w:r><w:t>One</w:t></w:r><w:r><w:t>A &amp; B</w:t></w:r><w:r><w:t>Two</w:t></w:r></w:p>',
    ],
  ] as Array<[string, string, string?]>) {
    it(`keeps ${kind} where it is when its own paragraph is typed in`, async () => {
      const source = docx(`${FIRST}${before}${FRAGILE}`);
      const session = await open(source);
      const read = kind.includes('CDATA') ? 'OneA & BTwo' : 'OneTwo';
      expect(session.paragraphs('body')[1]!.text).toBe(read);
      type(session, 'One');
      const { bytes, xml } = await save(session);
      expect(xml).toBe(part(docx(`${FIRST}${(after ?? before).replace('One', 'OQne')}${FRAGILE}`)));
      expect((await open(bytes)).paragraphs('body')[1]!.text).toBe(read.replace('One', 'OQne'));
    });
  }

  it('keeps the text of a CDATA section with a tag in it', async () => {
    const session = await open(
      docx(`${FIRST}<w:p><w:r><w:t><![CDATA[a <b> c]]></w:t></w:r></w:p>`)
    );
    type(session, 'First');
    expect((await save(session)).xml).toContain('<w:t>a &lt;b&gt; c</w:t>');
  });

  it('reports a foreign element, a comment and a processing instruction it cannot keep', async () => {
    const kept = '<w:r><x:mark/></w:r><!-- note --><?note text?></w:p>';
    const session = await open(docx(`${FIRST}${paragraph('Gone').replace('</w:p>', kept)}`));
    type(session, 'Gone');
    expect((await saveYrsDocx(session)).structureDropped).toBeUndefined();
    const { story, paraId } = find(session, 'First');
    session.mergeParagraphs(story, paraId);
    const saved = await saveYrsDocx(session, { updateModifiedDate: false });
    expect(part(saved.bytes)).not.toMatch(/<x:mark|<!--|<\?note/);
    expect(saved.structureDropped).toEqual([
      { part: DOCUMENT, dropped: ['#comment', '#processing-instruction', 'x:mark'], paragraphs: [] },
    ]);
  });

  const AUTHOR = { name: 'Reviewer', date: '2026-01-01T00:00:00Z' };
  const EDITS: Array<[string, (session: YrsSession, story: string, paraId: string, end: number) => void]> = [
    ['typed in as a suggestion', (session, story, paraId) => {
      session.insertText({ story, paraId, offset: 1 }, 'Q', AUTHOR);
    }],
    ['made bold', (session, story, paraId, end) => {
      session.toggleMark({ story, start: { paraId, offset: 0 }, end: { paraId, offset: end } }, { type: 'bold' });
    }],
    ['split', (session, story, paraId) => {
      session.splitParagraph({ story, paraId, offset: 2 });
    }],
    ['replaced', (session, story, paraId, end) => {
      session.replaceRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: end } }, 'New');
    }],
    ['deleted as a suggestion', (session, story, paraId, end) => {
      session.deleteRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: end } }, AUTHOR);
    }],
    ['joined with the one before', (session) => {
      const first = find(session, 'First');
      session.mergeParagraphs(first.story, first.paraId);
    }],
  ];
  for (const [kind, spot, name] of [
    ['a comment', '<!-- note -->', '#comment'],
    ['a processing instruction', '<?note text?>', '#processing-instruction'],
    ['a foreign element', '<x:mark x:n="1">data</x:mark>', 'x:mark'],
    ['a CDATA section', '<w:r><w:t><![CDATA[A & B]]></w:t></w:r>', undefined],
  ] as Array<[string, string, string | undefined]>) {
    for (const [edit, apply] of EDITS) {
      it(`keeps or reports ${kind} when its paragraph is ${edit}`, async () => {
        const holder = `<w:p><w:r><w:t>One</w:t></w:r>${spot}<w:r><w:t>Two</w:t></w:r></w:p>`;
        const session = await open(docx(`${FIRST}${holder}${LAST}`));
        const { story, paraId } = find(session, 'One');
        apply(session, story, paraId, session.paragraphs(story)[1]!.text.length);
        const saved = await saveYrsDocx(session, { updateModifiedDate: false });
        const xml = part(saved.bytes);
        if (name === undefined) {
          expect(xml.includes('A &amp; B')).toBe(edit !== 'replaced');
          return;
        }
        const reported = saved.structureDropped?.flatMap(({ dropped }) => dropped) ?? [];
        // The model writes a foreign element back with its namespace declared on it.
        const kept = xml.includes(name.startsWith('#') ? spot : `<${name}`);
        expect(reported.includes(name)).toBe(!kept);
      });
    }
  }

  for (const [kind, text] of [
    ['a comment', 'One<!-- note -->x'],
    ['a processing instruction', 'One<?note text?>x'],
    ['a CDATA section', '<![CDATA[One]]>x'],
  ] as const) {
    it(`keeps an insertion in a link behind a text with ${kind}`, async () => {
      const inserted =
        '<w:ins w:id="9" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>nk</w:t></w:r></w:ins>';
      const link = `<w:hyperlink w:anchor="a"><w:r><w:t>Li</w:t></w:r>${inserted}</w:hyperlink>`;
      const line = `<w:p><w:r><w:t>${text}</w:t></w:r>${link}<w:r><w:t>Two</w:t></w:r></w:p>`;
      const words = (xml: string) =>
        xml.replace(/<!\[CDATA\[(.*?)\]\]>/g, '$1').replace(/<[^>]*>/g, '');

      const split = await open(docx(`${FIRST}${line}${LAST}`));
      split.splitParagraph({ ...find(split, 'One'), offset: 2 });
      expect(words((await save(split)).xml)).toContain('OnexLinkTwo');

      // The comment between them makes the save write the whole body, which finds a line by its ID.
      const named = line.replace('<w:p>', '<w:p w14:paraId="1A2B3C02">');
      const beside = await open(docx(`${FIRST}<!-- between -->${named}${LAST}`));
      beside.splitParagraph({ ...find(beside, 'First'), offset: 2 });
      expect(words((await save(beside)).xml)).toContain('OnexLinkTwo');
    });
  }

  it('keeps it when a paragraph elsewhere is split or deleted', async () => {
    const rest = `${LAST}<!-- note -->${HOLDERS.map(([, holder]) => holder).join('')}${FRAGILE}`;
    const source = docx(`${FIRST}${paragraph('Second')}${rest}`);

    const split = await open(source);
    split.splitParagraph({ ...find(split, 'First'), offset: 2 });
    const inserted = (await save(split)).xml;
    expect(inserted).toContain(`${paragraph('Second')}${rest}<w:sectPr/>`);
    expect(inserted.match(/<w:p[ >]/g)).toHaveLength(9);

    const merged = await open(source);
    const first = find(merged, 'First');
    merged.mergeParagraphs(first.story, first.paraId);
    const saved = await save(merged);
    const removed = saved.xml;
    expect((await open(saved.bytes)).paragraphs('body')[0]!.text).toBe('FirstSecond');
    expect(removed).toContain(`${rest}<w:sectPr/>`);
    expect(removed.match(/<w:p[ >]/g)).toHaveLength(7);
  });

  it('gives the source back after an undo', async () => {
    const source = docx(
      `${FIRST}<!-- note -->${HOLDERS.map(([, holder]) => holder).join('')}${FRAGILE}`
    );
    for (const text of ['First', 'Spot']) {
      const session = await open(source);
      session.beginUndoCapture();
      type(session, text);
      expect(session.undo()).toBe(true);
      expect((await save(session)).xml).toBe(part(source));
    }
  });

  it('changes one paragraph of the fidelity fixture', async () => {
    const source = new Uint8Array(
      readFileSync(
        resolve(
          import.meta.dir,
          '../../../../crates/betteroffice-docx/tests/fixtures/fidelity.docx'
        )
      )
    );
    const paragraphs = (xml: string) => xml.split(/(?=<w:p w14:paraId=|<w:p bofx:origin=)/);
    const original = paragraphs(part(source));
    for (const text of ['Plain paragraph', 'Foreign inline']) {
      const session = await open(source);
      type(session, text);
      const saved = paragraphs((await save(session)).xml);
      expect(saved).toHaveLength(original.length);
      const changed = saved.filter((xml, index) => xml !== original[index]);
      expect(changed).toHaveLength(1);
    }
  });
});
