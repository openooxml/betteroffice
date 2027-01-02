import { describe, expect, test } from 'bun:test';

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
  type Root,
} from './__fixtures__/textControls';
import type { YrsSession } from './index';

const ROOTS: Root[] = ['no w14', 'w alone'];
type Range = Parameters<YrsSession['setHyperlink']>[0];
const split = (open: Opened, text: string, offset: number) =>
  open.session.splitParagraph({ ...place(open, text), offset });
/** The prefixes `xml` uses and declares nowhere around their place. */
function undeclared(xml: string): string[] {
  const open: string[][] = [];
  const missing: string[] = [];
  for (const [, end, name, attributes, empty] of xml.matchAll(/<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*"[^"]*")*)\s*(\/?)>/g)) {
    if (end) {
      open.pop();
      continue;
    }
    const names = [...attributes.matchAll(/([\w:.-]+)\s*=\s*"/g)].map(([, attribute]) => attribute);
    open.push(names.flatMap((attribute) => attribute.match(/^xmlns:(.*)/)?.[1] ?? []));
    const used = [name, ...names].flatMap((used) => used.match(/^(?!xmlns:|xml:)(.*):/)?.[1] ?? []);
    missing.push(...used.filter((prefix) => !open.some((declared) => declared.includes(prefix))));
    if (empty) open.pop();
  }
  return missing;
}

for (const root of ROOTS)
  describe(`a control that holds text alone is one paragraph when the root declares ${root}`, () => {
    const AROUND = { 'first in the part': ['', ''], 'behind a line': [beside(), beside()] };
    for (const [name, kind] of Object.entries(KINDS))
      for (const [where, [ahead, behind]] of Object.entries(AROUND))
        for (const way of WAYS)
          test(`${name}, ${where}, ${way}`, async () => {
            const bytes = docx(ahead + control(kind, line(run('title'))) + behind, 'body', false, root);
            await opened(bytes, way, async (open) => {
              split(open, 'title', 2);
              split(open, 'tle', 1);
              const xml = xmlOf(await open.save());
              expect(held(xml)).toEqual(['ti^t^le']);
              expect(undeclared(xml)).toEqual([]);
              open.session.insertText({ ...place(open, 'le'), offset: 2 }, '!');
              expect(held(xmlOf(await open.save()))).toEqual(['ti^t^le!']);
            });
          });

    const title = control(TEXT, line(run('title')));
    const PLACES: Record<string, [content: string, part: Part]> = {
      'in a cell': [table(cell(title + line(''))), 'body'],
      'around a cell': [table(control(TEXT, cell(line(run('title'))))), 'body'],
      'in a header': [title, 'header'],
      'in a footnote': [title, 'footnotes'],
    };
    for (const [name, [content, part]] of Object.entries(PLACES))
      for (const way of WAYS)
        test(`${name}, ${way}`, async () => {
          await opened(docx(content, part, false, root), way, async (open) => {
            split(open, 'title', 2);
            const xml = xmlOf(await open.save(), part);
            expect(held(xml.slice(xml.indexOf(TEXT)))).toEqual(['ti^tle']);
            expect(undeclared(xml)).toEqual([]);
          });
        });

    for (const way of WAYS)
      test(`a file whose lines declare a prefix each, ${way}`, async () => {
        const w14 = NAMESPACES.match(/xmlns:w14="[^"]*"/)![0];
        const own = (id: string, text: string) => `<w:p ${w14} w14:paraId="${id}">${run(text)}</w:p>`;
        const two = control(TEXT, own('1A000001', 'title') + own('1A000002', 'more'));
        await opened(docx(two + line(run('last')), 'body', false, root), way, async (open) => {
          open.session.insertText({ ...place(open, 'last'), offset: 4 }, '!');
          const xml = xmlOf(await open.save());
          expect(held(xml)).toEqual(['title^more']);
          expect(undeclared(xml)).toEqual([]);
        });
      });

    const MARKS: Record<string, (session: YrsSession, range: Range) => void> = {
      'a comment': (session, range) => {
        const text = [{ type: 'run', content: [{ type: 'text', text: 'Note' }] }];
        session.addComment([range], 'Ada', '2026-01-02T00:00:00Z', [{ type: 'paragraph', content: text }]);
      },
      'a link': (session, range) => session.setHyperlink(range, { href: 'https://example.org/a' }),
    };
    for (const [name, mark] of Object.entries(MARKS))
      for (const way of WAYS.filter((way) => way !== 'in the editor'))
        test(`${name} on the text, ${way}`, async () => {
          await opened(docx(title, 'body', false, root), way, async (open) => {
            const { story, paraId } = place(open, 'title');
            mark(open.session as YrsSession, { story, start: { paraId, offset: 0 }, end: { paraId, offset: 5 } });
            const xml = xmlOf(await open.save());
            expect(xml).toContain(`<w:sdtContent>${run('title').replace(' xml:space="preserve"', '')}</w:sdtContent>`);
            expect(undeclared(xml)).toEqual([]);
          });
        });

    for (const way of WAYS.filter((way) => way !== 'in the editor'))
      test(`a link in the second line, ${way}`, async () => {
        await opened(docx(title, 'body', false, root), way, async (open) => {
          split(open, 'title', 2);
          const { story, paraId } = place(open, 'tle');
          const range = { story, start: { paraId, offset: 0 }, end: { paraId, offset: 3 } };
          (open.session as YrsSession).setHyperlink(range, { href: 'https://example.org/a' });
          const xml = xmlOf(await open.save());
          expect(held(xml)).toEqual(['ti^tle']);
          expect(undeclared(xml)).toEqual([]);
        });
      });
  });
