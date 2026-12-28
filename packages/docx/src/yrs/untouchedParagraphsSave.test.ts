import { afterEach, describe, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { documentXml, SAVE_PATHS, setupStructuralPackageSaves, W, W14 } from './structuralSaveTestSupport';

const TIMEOUT = 60_000;
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const revision = (tag: 'ins' | 'del', id: number, inner: string) =>
  `<w:${tag} w:id="${id}" w:author="A" w:date="2030-01-02T03:04:05Z">${inner}</w:${tag}>`;
const paragraph = (id: string, inner: string) => `<w:p w14:paraId="${id}" w14:textId="${id}">${inner}</w:p>`;
const run = (inner: string) => `<w:r w:rsidR="00B10001">${inner}</w:r>`;
const text = (value: string) => run(`<w:t xml:space="preserve">${value}</w:t>`);
const fieldMark = (type: 'begin' | 'separate' | 'end', data = '') =>
  run(data ? `<w:fldChar w:fldCharType="${type}">${data}</w:fldChar>` : `<w:fldChar w:fldCharType="${type}"/>`);
const code = (value: string) => run(`<w:instrText xml:space="preserve">${value}</w:instrText>`);
const field = (result: string, data = '') =>
  `${fieldMark('begin', data)}${code(' ADDIN X ')}${fieldMark('separate')}${text(result)}${fieldMark('end')}`;

const DATA_IN_LINES = '<w:fldData xml:space="preserve">QUJDREVG\r\nR0hJSktM\r\n</w:fldData>';
/** A field inside an insertion, which a save that writes this paragraph anew leaves out. */
const FIELD_IN_CHANGE = paragraph('0A000002', `${text('See ')}${revision('ins', 7, field('(One, 1999)'))}${text('.')}`);
const DATA_IN_ONE_LINE = '<w:fldData xml:space="preserve">QUJDREVGR0hJSktM</w:fldData>';
const EDITED = '0A0000FF';

function docx(...paragraphs: string[]): Uint8Array {
  const xml = (value: string) => toBytes(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${value}`);
  return new Uint8Array(
    rezipPartsToArrayBuffer(
      new Map([
        ['[Content_Types].xml', xml(
          `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
          '<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ' +
          'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
        )],
        ['_rels/.rels', xml(
          `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`
        )],
        ['word/document.xml', xml(
          `<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>${paragraphs.join('')}<w:sectPr/></w:body></w:document>`
        )],
      ])
    )
  );
}

/** Each paragraph of the saved document by its Word id. */
function paragraphs(xml: string): Map<string, string> {
  return new Map(
    [...xml.matchAll(/<w:p w14:paraId="(\w+)"[\s\S]*?<\/w:p>/g)].map(([source, id]) => [id!, source])
  );
}

type Step = { op: 'insertText'; at: 'start' | 'end'; text: string } | { op: 'formatText'; set: { bold: true } };

describe.each([...SAVE_PATHS])('one edited paragraph, saved by the %s path', (path) => {
  const save = setupStructuralPackageSaves();
  /** The paragraph `id` as saved after `step` in it, every other paragraph being as it was. */
  const edited = async (source: Uint8Array, id: string, step: Step): Promise<string> => {
    const before = paragraphs(documentXml(source));
    const index = [...before.keys()].indexOf(id);
    const saved = await save(path, source, (engine) => {
      const read = engine.readParagraphs({ story: 'body', view: 'accepted' });
      if (!read.ok) throw new Error(JSON.stringify(read));
      const { paraId } = read.paragraphs[index]!;
      const result = engine.applyEdits({
        expectVersion: engine.version(),
        steps: [{ ...step, target: { kind: 'paragraph', story: 'body', paraId } }],
      });
      if (!result.ok) throw new Error(JSON.stringify(result));
    });
    const after = paragraphs(documentXml(saved));
    const written = after.get(id)!;
    before.delete(id);
    after.delete(id);
    expect(after).toEqual(before);
    return written;
  };

  describe('in a document with field data written in lines', () => {
    const CITED = '0A000001';
    const cited = paragraph(CITED, `${field('One', DATA_IN_LINES)}${text(' cited')}`);
    const source = docx(
      cited,
      FIELD_IN_CHANGE,
      paragraph(EDITED, text('Last words'))
    );

    test('keeps the other paragraphs when a word is typed', async () => {
      expect(await edited(source, EDITED, { op: 'insertText', at: 'start', text: 'New ' })).toContain('New ');
    }, TIMEOUT);

    test('keeps the other paragraphs when one letter is typed', async () => {
      expect(await edited(source, EDITED, { op: 'insertText', at: 'end', text: 'x' })).toContain('Last wordsx');
    }, TIMEOUT);

    test('keeps the data in a document without changes when one letter is typed', async () => {
      const plain = docx(cited, paragraph(EDITED, text('Last words')));
      expect(await edited(plain, EDITED, { op: 'insertText', at: 'end', text: 'x' })).toContain('Last wordsx');
    }, TIMEOUT);

    test('writes bold text', async () => {
      expect(await edited(source, EDITED, { op: 'formatText', set: { bold: true } })).toContain('<w:b/>');
    }, TIMEOUT);

    test('keeps the data when its own paragraph is typed in', async () => {
      const written = await edited(source, CITED, { op: 'insertText', at: 'end', text: 'x' });
      expect(written).toContain(' citedx');
      expect(written).toContain(DATA_IN_LINES);
    }, TIMEOUT);
  });
});

describe('formatting a word beside a citation and a tracked insertion', () => {
  setupStructuralPackageSaves();
  const sessions: YrsSession[] = [];
  afterEach(() => {
    for (const session of sessions.splice(0)) session.destroy();
  });
  const DATA = [['in lines', DATA_IN_LINES], ['in one line', DATA_IN_ONE_LINE]] as const;
  const FORMATS = [['bold', { bold: true }], ['a colour', { color: { rgb: '00AA00' } }]] as const;

  test.each(DATA.flatMap(([lines, data]) => FORMATS.map(([name, format]) => [name, lines, data, format] as const)))(
    '%s, its data %s: keeps the paragraph and reports it',
    async (_, __, data, format) => {
      const cited = paragraph(EDITED, `${text('Head ')}${field('One', data)}${revision('ins', 8, text(' tail'))}`);
      const source = docx(FIELD_IN_CHANGE, cited);
      const session = await createYrsSession({ clientId: 4100 });
      sessions.push(session);
      session.openDocx(source, true);
      const { paraId } = session.paragraphs('body')[1]!;
      session.formatRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 4 } }, format);
      const saved = await saveYrsDocx(session, { updateModifiedDate: false });
      expect(paragraphs(documentXml(saved.bytes))).toEqual(paragraphs(documentXml(source)));
      expect(saved.keptUnchanged?.structure).toBe(1);
      expect(saved.keptUnchanged?.paragraphs[0]?.dropped).toContain('w:fldData');
    },
    TIMEOUT
  );
});
