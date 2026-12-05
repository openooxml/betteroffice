import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { saveYrsDocx, type YrsSession } from './index';
import {
  buildFixtureDocx, createEditSession, edit, preloadProjectionWasm, random, seedParityFixtures,
} from './projectionParity.support';
import { wrapSession } from './yrsSessionFacade';

const CLIENT = 48101;
const REVIEWER = { name: 'Reviewer', date: '2026-01-01T00:00:00Z' };
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = [
  `xmlns:w="${W}"`,
  `xmlns:r="${R}"`,
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"',
  'xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
  'mc:Ignorable="w14 w15 w16du"',
].join(' ');
const ALTERNATE = '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="7" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr/><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect style="width:72pt;height:36pt"/></w:pict></mc:Fallback></mc:AlternateContent></w:r>';
const BODY = [
  '<w:p w14:paraId="1A000001" w14:textId="2B000001"><w:pPr><w:rPr><w14:ligatures w14:val="standard"/></w:rPr></w:pPr><w:r><w:rPr><w:noProof/></w:rPr><w:t xml:space="preserve">Alpha first </w:t></w:r><w:r><w:t>paragraph</w:t></w:r></w:p>',
  `<w:p w14:paraId="1A000002" w14:textId="2B000002"><w:r><w:t>Beta keeps a shape</w:t></w:r>${ALTERNATE}</w:p>`,
  '<w:p w14:paraId="1A000003" w14:textId="2B000003"><w:r><w:rPr><w:b/><w15:collapsed/></w:rPr><w:t>Gamma bold</w:t></w:r></w:p>',
  '<w:p w14:paraId="1A000005" w14:textId="2B000005"><w:r><w:t>Epsilon plain</w:t></w:r></w:p>',
  '<w:p w14:paraId="1A000006"><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
  '<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins><w:del w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del><w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>',
  '<w:p w14:paraId="1A000004" w14:textId="2B000004" w16du:dateUtc="2026-01-01T00:00:00Z"><w:r><w:t>Delta untouched</w:t></w:r></w:p>',
].join('');
const SECTION = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

function sourceDocx(): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${BODY}${SECTION}</w:body></w:document>`)],
  ])));
}

const SAVED = 'saved';
const SWEEP: Record<string, string[]> = {
  'bookmarks-fields': [
    'saved',
    'body paragraph # holding unprojected Fields/unsourcedField',
    'body paragraph # holding unprojected Markers/bookmarks',
    'body paragraph # holding unprojected Markers/bookmarks',
    'body paragraph # holding unprojected Markers/bookmarks',
  ],
  'comments': [
    'comments',
    'comments',
    'comments',
    'comments',
    'comments',
  ],
  'content-controls': [
    'body paragraph # holding unprojected Fields/sdt',
    'body paragraph # holding unprojected Fields/sdt',
    'body paragraph # holding unprojected Fields/sdt',
    'body paragraph # holding unprojected Fields/sdt',
    'body paragraph # holding unprojected Fields/sdt',
  ],
  'field-code-marks': [
    'body paragraph # holding unprojected Fields/spanningField',
    'body paragraph # holding unprojected Fields/spanningField',
    'body paragraph # holding unprojected Fields/spanningField',
    'an edit inside a table cell or content control',
    'body paragraph # holding unprojected Fields/spanningField',
  ],
  'hyperlinks': [
    'body paragraph # holding unprojected Fields/hyperlink',
    'body paragraph # holding unprojected Fields/hyperlink',
    'body paragraph # holding unprojected Fields/hyperlink',
    'body paragraph # holding unprojected Fields/hyperlink',
    'body paragraph # holding unprojected Fields/hyperlink',
  ],
  'images': [
    'body paragraph # holding unprojected Fields/image',
    'body paragraph # holding unprojected Fields/image',
    'body paragraph # holding unprojected Fields/image',
    'body paragraph # holding unprojected Fields/image',
    'body paragraph # holding unprojected Fields/image',
  ],
  'lists': [
    'saved',
    'saved',
    'saved',
    'saved',
    'saved',
  ],
  'math': [
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
  ],
  'notes': [
    'an edit to word/endnotes.xml',
    'saved',
    'an edit to word/footnotes.xml',
    'an edit to word/footnotes.xml',
    'saved',
  ],
  'opaque-drawings': [
    'body paragraph # holding unprojected Fields/opaqueDrawing',
    'body paragraph # holding unprojected Fields/opaqueDrawing',
    'body paragraph # holding unprojected Fields/opaqueDrawing',
    'body paragraph # holding unprojected Fields/opaqueDrawing',
    'saved',
  ],
  'page-break-beside-field': [
    'body paragraph # holding unprojected Fields/pageBreak',
    'body paragraph # holding unprojected Fields/pageBreak',
    'body paragraph # holding unprojected Fields/pageBreak',
    'body paragraph # holding unprojected Fields/pageBreak',
    'body paragraph # holding unprojected Fields/pageBreak',
  ],
  'pagination-flags': [
    'saved',
    'saved',
    'saved',
    'saved',
    'saved',
  ],
  'rtl-cjk': [
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
  ],
  'sections-headers': [
    'saved',
    'a section edit',
    'a section edit',
    'an edit to word/header3.xml',
    'an edit to word/header1.xml',
  ],
  'sections-next-column': [
    'saved',
    'a section edit',
    'saved',
    'a section edit',
    'a section edit',
  ],
  'shapes': [
    'body paragraph # holding unprojected Fields/shape',
    'body paragraph # holding unprojected Fields/shape',
    'body paragraph # holding unprojected Fields/shape',
    'body paragraph # holding unprojected Fields/shape',
    'body paragraph # holding unprojected Fields/shape',
  ],
  'tables': [
    'saved',
    'saved',
    'an edit inside a table cell or content control',
    'saved',
    'an edit inside a table cell or content control',
  ],
  'tracked-changes': [
    'body paragraph # holding unprojected Markers/ins',
    'body paragraph # holding unprojected Markers/ins',
    'body paragraph # holding unprojected Markers/ins',
    'body paragraph # holding unprojected Markers/ins',
    'body paragraph # holding unprojected Markers/ins',
  ],
  'tracked-moves': [
    'body paragraph # holding unprojected Markers/del',
    'body paragraph # holding unprojected Markers/del',
    'body paragraph # holding unprojected Markers/del',
    'body paragraph # holding unprojected Markers/del',
    'body paragraph # holding unprojected Markers/del',
  ],
};

type Raw = ReturnType<typeof createEditSession> & { save_docx_native(): Uint8Array };
type Edit = (session: YrsSession, paraId: (text: string) => string) => void;

const at = (paraId: string, offset: number) => ({ paraId, offset });
const range = (paraId: string, start: number, end: number) => ({ story: 'body', start: at(paraId, start), end: at(paraId, end) });

const EDITS: Record<string, Edit> = {
  'typing': (session, id) => session.insertText({ story: 'body', ...at(id('Alpha'), 6) }, 'typed '),
  'a deletion': (session, id) => session.deleteRange(range(id('Gamma'), 0, 6)),
  'a replacement': (session, id) => session.replaceRange(range(id('Alpha'), 0, 5), 'Omega'),
  'bold formatting': (session, id) => session.toggleMark(range(id('Alpha'), 0, 5), { type: 'bold' }),
  'removing bold': (session, id) => session.toggleMark(range(id('Gamma'), 0, 5), { type: 'bold' }),
  'a paragraph split': (session, id) => session.splitParagraph({ story: 'body', ...at(id('Alpha'), 5) }),
  'a paragraph merge': (session, id) => session.mergeParagraphs('body', id('Gamma')),
  'typing beside a field': (session, id) => session.insertText({ story: 'body', ...at(id('Page'), 0) }, 'On '),
  'a suggested insertion': (session, id) => session.insertText({ story: 'body', ...at(id('Epsilon'), 8) }, 'typed ', REVIEWER),
  'a suggested deletion': (session, id) => session.deleteRange(range(id('Epsilon'), 0, 8), REVIEWER),
  'a suggested replacement': (session, id) => session.replaceRange(range(id('Gamma'), 0, 5), 'Omega', REVIEWER),
  'a suggested paragraph split': (session, id) => session.splitParagraph({ story: 'body', ...at(id('Alpha'), 5) }, REVIEWER),
  'a suggested paragraph merge': (session, id) => session.mergeParagraphs('body', id('Gamma'), REVIEWER),
  'typing beside source revisions': (session, id) => session.insertText({ story: 'body', ...at(id('Zeta'), 0) }, 'New '),
  'a suggestion beside source revisions': (session, id) => session.insertText({ story: 'body', ...at(id('Zeta'), 19) }, 'more ', REVIEWER),
  'accepting a source insertion': (session, id) => session.acceptChange(range(id('Zeta'), 5, 10)),
  'rejecting a source insertion': (session, id) => session.rejectChange(range(id('Zeta'), 5, 10)),
  'accepting a source deletion': (session, id) => session.acceptChange(range(id('Zeta'), 10, 17)),
  'rejecting a source deletion': (session, id) => session.rejectChange(range(id('Zeta'), 10, 17)),
  'accepting both source revisions': (session, id) => {
    const zeta = id('Zeta');
    session.acceptChange(range(zeta, 5, 10));
    session.acceptChange(range(zeta, 10, 17));
  },
  'accepting a suggestion': (session, id) => {
    session.insertText({ story: 'body', ...at(id('Epsilon'), 8) }, 'typed ', REVIEWER);
    session.acceptChange(range(id('Epsilon'), 8, 14));
  },
  'rejecting a suggestion': (session, id) => {
    session.deleteRange(range(id('Epsilon'), 0, 8), REVIEWER);
    session.rejectChange(range(id('Epsilon'), 0, 8));
  },
};

const SOURCE_REFUSALS: Record<string, string> = {
  'typing beside source revisions': 'ins',
  'a suggestion beside source revisions': 'ins',
  'accepting a source insertion': 'del',
  'rejecting a source insertion': 'del',
  'accepting a source deletion': 'ins',
  'rejecting a source deletion': 'ins',
};

function parts(bytes: Uint8Array): Map<string, string> {
  return new Map(Object.entries(unzipContainer(bytes)).map(([name, data]) => [name, Buffer.from(data).toString('hex')]));
}

function differences(native: Uint8Array, typescript: Uint8Array, nativeRevisionIdOffset = 0): string[] {
  const left = parts(native);
  const right = parts(typescript);
  if (nativeRevisionIdOffset) {
    const path = 'word/document.xml';
    const xml = Buffer.from(left.get(path)!, 'hex').toString('utf8');
    const normalized = xml.replace(/(<w:(?:ins|del) w:id=")(\d+)(")/g,
      (_, start, id, end) => `${start}${Number(id) - nativeRevisionIdOffset}${end}`);
    left.set(path, Buffer.from(normalized).toString('hex'));
  }
  const names = [...new Set([...left.keys(), ...right.keys()])].sort();
  return names.flatMap((name) => {
    if (left.get(name) === right.get(name)) return [];
    const text = (hex: string | undefined) => hex === undefined ? '<missing>' : Buffer.from(hex, 'hex').toString('utf8');
    return [`${name}\n  native:     ${text(left.get(name))}\n  TypeScript: ${text(right.get(name))}`];
  });
}

const REFUSAL = 'the native session save does not write ';

function nativeSave(raw: Raw): Uint8Array | string {
  try {
    return raw.save_docx_native();
  } catch (error) {
    return String(error);
  }
}

function refusal(native: Uint8Array | string): string | undefined {
  if (typeof native !== 'string') return undefined;
  if (!native.startsWith(REFUSAL)) throw new Error(`native save failed: ${native}`);
  return native.slice(REFUSAL.length).replace(/paragraph \d+/g, 'paragraph #');
}

async function bothSaves(raw: Raw, session: YrsSession) {
  const native = nativeSave(raw);
  const typescript = (await saveYrsDocx(session, { updateModifiedDate: false })).bytes;
  return { native, typescript };
}

function open(bytes: Uint8Array): { raw: Raw; session: YrsSession } {
  const raw = createEditSession(CLIENT) as Raw;
  const session = wrapSession(raw, CLIENT);
  session.seedFromDocx(bytes);
  return { raw, session };
}

beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, path)));
  await preloadProjectionWasm();
  await preloadEditWasm(wasm('../wasm/generated/edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('../wasm/generated/opc/ooxml_opc_bg.wasm'));
}, 30_000);

describe('native session save', () => {
  it('returns the source bytes for an unedited session', () => {
    const source = sourceDocx();
    const { raw, session } = open(source);
    try {
      expect(nativeSave(raw)).toEqual(source);
    } finally {
      session.destroy();
    }
  });

  for (const [name, apply] of Object.entries(EDITS)) {
    const sourceMark = SOURCE_REFUSALS[name];
    it(sourceMark ? `refuses to write after ${name}` : `writes the same parts as saveYrsDocx after ${name}`, async () => {
      const source = sourceDocx();
      const { raw, session } = open(source);
      try {
        const paraId = (text: string) => session.paragraphs('body').find((paragraph) => paragraph.text.startsWith(text))!.paraId;
        apply(session, paraId);
        if (sourceMark) {
          expect(refusal(nativeSave(raw))).toBe(`body paragraph # holding unprojected Markers/${sourceMark}`);
          return;
        }
        const { native, typescript } = await bothSaves(raw, session);
        if (typeof native === 'string') throw new Error(native);
        expect(differences(native, typescript)).toEqual([]);
        const untouched = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
        expect(untouched(native)).toContain(BODY.slice(BODY.indexOf('<w:p w14:paraId="1A000004"')));
      } finally {
        session.destroy();
      }
    });
  }

  it('refuses to write a paragraph holding a shape', () => {
    const { raw, session } = open(sourceDocx());
    try {
      const beta = session.paragraphs('body').find((paragraph) => paragraph.text.startsWith('Beta'))!.paraId;
      session.insertText({ story: 'body', ...at(beta, 4) }, ' still');
      expect(refusal(nativeSave(raw))).toBe('body paragraph # holding unprojected Fields/shape');
    } finally {
      session.destroy();
    }
  });

  it('refuses a typed tab that saveYrsDocx writes', async () => {
    const { raw, session } = open(sourceDocx());
    try {
      const epsilon = session.paragraphs('body').find((paragraph) => paragraph.text.startsWith('Epsilon'))!.paraId;
      session.insertText({ story: 'body', ...at(epsilon, 0) }, 'A\tB');
      const { native, typescript } = await bothSaves(raw, session);
      expect(refusal(native)).toBe('body paragraph # holding unprojected Fields/unsourcedTab');
      expect(new TextDecoder().decode(unzipContainer(typescript)['word/document.xml'])).toContain('<w:tab/>');
    } finally {
      session.destroy();
    }
  });

  it('writes the same parts as saveYrsDocx on every seed parity fixture it does not refuse', async () => {
    const outcomes: Record<string, string[]> = {};
    const failures: string[] = [];
    for (const fixture of seedParityFixtures()) {
      const next = random(`native-save:${fixture}`);
      outcomes[fixture] = [];
      for (let trial = 0; trial < 5; trial += 1) {
        const { raw, session } = open(buildFixtureDocx(fixture));
        try {
          for (let batch = 0; batch <= trial; batch += 1) edit(session, next);
          const { native, typescript } = await bothSaves(raw, session);
          outcomes[fixture].push(refusal(native) ?? SAVED);
          if (typeof native === 'string') continue;
          const found = differences(native, typescript, fixture === 'notes' ? 3 : 0);
          if (found.length) failures.push(`${fixture}#${trial}\n${found.join('\n')}`);
        } finally {
          session.destroy();
        }
      }
    }
    expect(failures, failures.join('\n\n')).toEqual([]);
    expect(outcomes, JSON.stringify(outcomes, null, 2)).toEqual(SWEEP);
  }, 120_000);
});
