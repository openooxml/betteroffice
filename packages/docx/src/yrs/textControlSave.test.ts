import { describe, expect, test } from 'bun:test';

import { compareDocx } from '../docx/compare';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import {
  beside,
  cell,
  control,
  docx,
  held,
  KINDS,
  line,
  NAMESPACES,
  opened,
  place,
  run,
  table,
  TEXT,
  WAYS,
  xmlOf,
  type Opened,
  type Part,
} from './__fixtures__/textControls';

const ADA = { name: 'Ada', date: '2026-01-02T00:00:00Z' };
const around = (xml: string) => xml.replace(/<w:sdt>.*<\/w:sdt>/s, '');
const split = (open: Opened, offset: number, author?: typeof ADA) =>
  open.session.splitParagraph({ ...place(open, 'title'), offset }, author);

const ENTERS: Record<string, [offset: number, held: string]> = {
  'at the end': [5, 'title^'],
  'in the middle': [2, 'ti^tle'],
  'at the start': [0, '^title'],
};

describe('a content control that holds text alone is saved as one paragraph', () => {
  for (const [kind, settings] of Object.entries(KINDS))
    for (const [where, [offset, expected]] of Object.entries(ENTERS))
      for (const way of WAYS)
        test(`${kind}, a new line ${where}, ${way}`, async () => {
          const bytes = docx(beside() + control(settings, line(run('title'))) + beside());
          await opened(bytes, way, async (open) => {
            split(open, offset);
            const xml = xmlOf(await open.save());
            expect(held(xml)).toEqual([expected]);
            expect(xml).toContain(settings);
          });
        });

  const PLACES: Record<string, [content: string, part: Part]> = {
    'in a cell': [table(cell(control(TEXT, line(run('title'))) + line(''))), 'body'],
    'around a cell': [table(control(TEXT, cell(line(run('title'))))), 'body'],
    'in another control': [control('', control(TEXT, line(run('title'))) + line('')), 'body'],
    'in a header': [control(TEXT, line(run('title'))), 'header'],
    'in a footnote': [control(TEXT, line(run('title'))), 'footnotes'],
  };
  for (const [name, [content, part]] of Object.entries(PLACES))
    for (const way of WAYS)
      test(`${name}, ${way}`, async () => {
        await opened(docx(beside() + content + beside(), part), way, async (open) => {
          split(open, 2);
          const xml = xmlOf(await open.save(), part);
          const at = xml.indexOf(TEXT);
          expect(held(xml.slice(at))).toEqual(['ti^tle']);
        });
      });

  for (const way of WAYS) {
    test(`words in the new line, and a second save, ${way}`, async () => {
      const bytes = docx(beside() + control(TEXT, line(run('title'))) + beside());
      await opened(bytes, way, async (open) => {
        split(open, 5);
        const { story, paraId } = place(open, '');
        open.session.insertText({ story, paraId, offset: 0 }, 'more');
        expect(held(xmlOf(await open.save()))).toEqual(['title^more']);
        open.session.insertText({ story, paraId, offset: 4 }, '!');
        expect(held(xmlOf(await open.save()))).toEqual(['title^more!']);
      });
    });

    test(`a suggested new line is a suggested line break, ${way}`, async () => {
      const bytes = docx(beside() + control(TEXT, line(run('title'))) + beside());
      await opened(bytes, way, async (open) => {
        split(open, 2, ADA);
        const xml = xmlOf(await open.save());
        expect(held(xml)).toEqual(['ti^tle']);
        expect(xml).toMatch(/<w:ins [^>]*w:author="Ada"[^>]*><w:r><w:br\/><\/w:r><\/w:ins>/);
      });
    });

    test(`a file whose control has two paragraphs already, ${way}`, async () => {
      const two = control(TEXT, line(run('title')) + line(run('more')));
      const bytes = docx(beside() + two + beside() + line(run('last')));
      await opened(bytes, way, async (open) => {
        open.session.insertText({ ...place(open, 'last'), offset: 4 }, '!');
        const xml = xmlOf(await open.save());
        expect(held(xml)).toEqual(['title^more']);
        expect(around(xml).replace('last!', 'last')).toBe(around(xmlOf(bytes)));
      });
    });

    test(`every other control stays as it is, ${way}`, async () => {
      const own = control('', line(run('title')) + line(run('more')));
      const fine = control(TEXT, line(`${run('one')}<w:r><w:br/></w:r>${run('two')}`));
      const hint = control(`<w:showingPlcHdr/>${TEXT}`, line(run('click')) + line(run('here')));
      const bytes = docx(beside() + own + fine + hint + beside() + line(run('last')));
      await opened(bytes, way, async (open) => {
        open.session.insertText({ ...place(open, 'last'), offset: 4 }, '!');
        const xml = xmlOf(await open.save());
        expect(xml.replace('last!', 'last')).toBe(xmlOf(bytes));
      });
    });
  }

  for (const part of ['body', 'header'] as const)
    test(`a comparison keeps the lines of the original, in the ${part}`, async () => {
      const two = control(TEXT, line(run('title')) + line(run('more')));
      const original = part === 'body' ? docx(two + line(run('Text'))) : docx(two, part);
      const parts = unzipContainer(original);
      const body = new TextDecoder().decode(parts['word/document.xml']);
      parts['word/document.xml'] = toBytes(body.replace('Text', 'Words'));
      const revised = new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts))));
      const compared = await compareDocx(original, revised, { author: ADA.name, date: ADA.date });
      if (!compared.ok) throw new Error(JSON.stringify(compared.diagnostics));
      expect(compared.changes.length).toBeGreaterThan(0);
      expect(held(xmlOf(compared.docx, part))).toEqual(['title', 'more']);
    });

  test('the data of the package stays as it is', async () => {
    const two = control(TEXT, line(run('title')) + line(run('more')));
    const data = `<w:document ${NAMESPACES}><w:body>${two}</w:body></w:document>`;
    const parts = unzipContainer(docx(two));
    parts['customXml/item1.xml'] = toBytes(data);
    const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts))));
    await opened(bytes, 'alone', async (open) => {
      const saved = unzipContainer(await open.save());
      expect(held(new TextDecoder().decode(saved['word/document.xml']))).toEqual(['title^more']);
      expect(new TextDecoder().decode(saved['customXml/item1.xml'])).toBe(data);
    });
  });

  test('taken back, the file is the one that was opened', async () => {
    const bytes = docx(beside() + control(TEXT, line(run('title'))) + beside());
    await opened(bytes, 'alone', async (open) => {
      split(open, 2);
      open.session.undo();
      expect(xmlOf(await open.save())).toBe(xmlOf(bytes));
    });
  });
});
