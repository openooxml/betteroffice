import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { readDocxContainer } from '../docx/zipContainer';
import { preloadEditWasm } from '../wasm/edit';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { applyClipboardFragment, createYrsSession, saveYrsDocx, type YrsParagraphAttrs, type YrsSession } from './index';

const WASM = resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm');
const KINSOKU = '<w:kinsoku w:val="0"/>';
const ALIGNMENT = '<w:textAlignment w:val="center"/>';
const change = (tag: string, id: number, inner = ''): string =>
  `<w:${tag} w:id="${id}" w:author="Ann" w:date="2030-01-02T03:04:05Z">${inner}</w:${tag}>`;
const run = (text: string): string => `<w:r><w:t>${text}</w:t></w:r>`;
const line = (properties: string, content: string): string =>
  `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;
const SUGGESTED_END = `<w:rPr>${change('ins', 3)}</w:rPr>`;

const documentOf = (bytes: ArrayBuffer | Uint8Array): string => readDocxContainer(bytes as ArrayBuffer).text('word/document.xml') ?? '';

/** Each line of the saved body: the names in its properties, `<` and `>` around an old state, and its text. */
function lines(bytes: ArrayBuffer | Uint8Array): string[] {
  return [...documentOf(bytes).matchAll(/<w:p(?: [^>]*)?>([\s\S]*?)<\/w:p>/g)].map(([, inner]) => {
    const own = /^<w:pPr>([\s\S]*)<\/w:pPr>/.exec(inner!)?.[1] ?? '';
    const names = [...own.replace(/<w:rPr>[\s\S]*?<\/w:rPr>/g, '').matchAll(/<(\/?)w:(\w+)/g)].flatMap(
      ([, end, name]) => (name === 'pPrChange' ? [end ? '>' : '<'] : end || name === 'pPr' ? [] : [name!])
    );
    const text = [...inner!.matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)/g)].map(([, value]) => value).join('');
    return `${names.join(' ')} | ${text}`;
  });
}

describe('paragraph settings the editor does not know', () => {
  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

  const ids = (session: YrsSession): string[] => session.paragraphs('body').map(({ paraId }) => paraId);
  const at = (session: YrsSession, index: number, offset: number) =>
    ({ story: 'body', paraId: ids(session)[index]!, offset });
  const whole = (session: YrsSession, index: number, length: number) =>
    ({ story: 'body', start: at(session, index, 0), end: at(session, index, length) });
  const typeIn = (session: YrsSession): void => void session.insertText(at(session, 0, 1), 'x');
  const reviewer = { name: 'Ben', date: '2030-02-03T04:05:06Z' };
  const decide = (how: 'accept' | 'reject') => (session: YrsSession): void => {
    for (const id of new Set(session.listRevisions().map(({ revisionId }) => revisionId))) {
      if (how === 'accept') session.acceptChange({ revisionId: id });
      else session.rejectChange({ revisionId: id });
    }
  };

  const plain = line(`<w:keepNext/>${KINSOKU}${ALIGNMENT}`, run('ab'));
  const suggested = line(`<w:keepNext/>${KINSOKU}${ALIGNMENT}${SUGGESTED_END}`, run('ab'));
  const inserted = line(`<w:keepNext/>${KINSOKU}${ALIGNMENT}`, change('ins', 4, run('ab')));
  const next = line('<w:keepLines/><w:mirrorIndents/>', run('cd'));
  const formatted = (now: string, old: string): string =>
    line(`<w:keepNext/>${now}${change('pPrChange', 5, `<w:pPr>${old}</w:pPr>`)}`, run('ab'));
  const all = 'keepNext kinsoku textAlignment';

  for (const [name, source, edit, expected] of [
    ['stay after typing in a line with a suggested end', suggested + next, typeIn,
      [`${all} | axb`, 'keepLines mirrorIndents | cd']],
    ['stay after typing in a suggested text', inserted + next, typeIn,
      [`${all} | axb`, 'keepLines mirrorIndents | cd']],
    ['stay when the whole text of a line is deleted',
      line(`${KINSOKU}${ALIGNMENT}`, change('ins', 4, run('ab'))) + next,
      (session: YrsSession) => session.deleteRange(whole(session, 0, 2)),
      ['kinsoku textAlignment | ', 'keepLines mirrorIndents | cd']],
    ['stay with the first line when two are joined', suggested + next,
      (session: YrsSession) => session.mergeParagraphs('body', ids(session)[0]!),
      [`${all} | abcd`]],
    ['stay with the first half after Enter', suggested + next,
      (session: YrsSession) => session.splitParagraph(at(session, 0, 1)),
      [`${all} | a`, 'keepNext | b', 'keepLines mirrorIndents | cd']],
    ['stay out of a line pasted behind an edited one', suggested + next,
      (session: YrsSession) => {
        typeIn(session);
        const end = at(session, 0, 3);
        const pasted = { paragraphs: [{ text: '' }, { text: 'new' }] };
        applyClipboardFragment(session, { story: 'body', start: end, end }, pasted);
      },
      [`${all} | axb`, ' | new', 'keepLines mirrorIndents | cd']],
    ['stay in both states of a suggested alignment', plain + next,
      (session: YrsSession) => session.setParagraphAttrs(whole(session, 0, 2), { alignment: 'center' }, reviewer),
      ['keepNext kinsoku jc textAlignment < keepNext kinsoku spacing textAlignment > | ab', 'keepLines mirrorIndents | cd']],
    ['stay in the state before an open formatting change', formatted(KINSOKU, ALIGNMENT) + next, typeIn,
      ['keepNext kinsoku < textAlignment > | axb', 'keepLines mirrorIndents | cd']],
    ['do not come back with a rejected change', formatted(KINSOKU, '') + next, decide('reject'),
      ['keepNext | ab', 'keepLines mirrorIndents | cd']],
    ['stay when a decided change did not touch them', formatted(KINSOKU, KINSOKU) + next, decide('accept'),
      ['keepNext kinsoku | ab', 'keepLines mirrorIndents | cd']],
  ] as const) {
    it(name, async () => {
      const session = await createYrsSession({ clientId: 61001 });
      try {
        session.openDocx(makeDocx(source), true);
        edit(session);
        const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
        expect(lines(bytes)).toEqual([...expected]);
      } finally {
        session.destroy();
      }
    });
  }

  it('leave room for a first line that somebody sets beside an open change of them', async () => {
    const indent = '<w:ind w:left="400" w:hanging="200"/>';
    const own = async (source: string, attrs: YrsParagraphAttrs, accept: boolean) => {
      const session = await createYrsSession({ clientId: 61003 });
      try {
        session.openDocx(makeDocx(source), true);
        session.setParagraphAttrs(whole(session, 0, 0), attrs);
        if (accept) decide('accept')(session);
        const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
        return /<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(documentOf(bytes).replace(/<w:pPrChange [\s\S]*?<\/w:pPrChange>/g, ''))?.[1];
      } finally { session.destroy(); }
    };
    for (const before of ['<w:jc w:val="center"/>', `${indent}<w:jc w:val="center"/>`]) {
      const [told, open] = ['', change('pPrChange', 5, '<w:pPr/>')].map(noted => line(`${before}${noted}`, run('ab')) + next);
      for (const attrs of [
        { indentFirstLine: 360, other: { hangingIndent: false } }, { indentFirstLine: 360, other: { hangingIndent: true } },
        { indentFirstLine: 360 }, { indentFirstLine: null }, { indentFirstLine: null, other: { hangingIndent: null } },
      ] satisfies YrsParagraphAttrs[]) {
        const wanted = await own(told!, attrs, false);
        expect(wanted!.includes('firstLine="360"') || wanted!.includes('hanging="360"')).toBe(attrs.indentFirstLine === 360);
        for (const accept of [false, true]) expect(await own(open!, attrs, accept)).toBe(wanted);
      }
    }
  });

  it('stay when a field code over several paragraphs makes the whole text be written', async () => {
    const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    const code = (value: string): string => `<w:r><w:instrText xml:space="preserve">${value}</w:instrText></w:r>`;
    const p = (content: string): string => `<w:p>${content}</w:p>`;
    const entry = (name: string): string =>
      `<w:hyperlink w:anchor="${name}">${run(name)}${mark('begin')}${code(` PAGEREF ${name} `)}${mark('separate')}${run('1')}${mark('end')}</w:hyperlink>`;
    const over = p(`${mark('begin')}${code(' IF 1 = 1 ')}`) + p(`${code('"yes" "no"')}${mark('separate')}${run('yes')}${mark('end')}`);
    const contents = p(`${mark('begin')}${code(' TOC ')}${mark('separate')}${entry('one')}`) + p(entry('two')) + p(mark('end'));
    const session = await createYrsSession({ clientId: 61002 });
    try {
      session.openDocx(makeDocx(plain + over + contents + p(run('last'))), true);
      const entries = session.paragraphs('body').filter(({ text }) => text.includes('two'));
      const { paraId } = entries[0]!;
      const deleted = session.applyEdits({
        expectVersion: session.version(),
        steps: [{ op: 'deleteParagraphs', story: 'body', firstParaId: paraId, lastParaId: paraId }],
      });
      expect(deleted.ok).toBe(true);
      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
      expect(lines(bytes)[0]).toBe(`${all} | ab`);
    } finally {
      session.destroy();
    }
  });
});
