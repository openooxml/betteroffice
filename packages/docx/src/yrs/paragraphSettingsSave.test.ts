import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import { readDocxContainer } from '../docx/zipContainer';
import { preloadEditWasm } from '../wasm/edit';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { readClipboardSlice } from './clipboardFragment';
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

const documentOf = (bytes: ArrayBuffer | Uint8Array, part = 'document'): string => readDocxContainer(bytes as ArrayBuffer).text(`word/${part}.xml`) ?? '';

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

  // Each as Word writes it, and how an editor sets it. Without the second: as reading gives it.
  const edge = (side: string): string => `<w:${side} w:val="single" w:sz="4" w:space="1" w:color="FF0000"/>`;
  const SETTINGS: Record<string, [xml: string, attrs?: YrsParagraphAttrs]> = {
    'keep with next': ['<w:keepNext/>'],
    'keep lines together': ['<w:keepLines/>'],
    'a page break before': ['<w:pageBreakBefore/>'],
    'a frame': ['<w:framePr w:w="2000" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:y="1"/>'],
    'no widow control': ['<w:widowControl w:val="0"/>'],
    'no line numbers': ['<w:suppressLineNumbers/>'],
    borders: [`<w:pBdr>${edge('top')}${edge('left')}${edge('bottom')}${edge('right')}</w:pBdr>`],
    shading: ['<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'],
    'tab stops': ['<w:tabs><w:tab w:val="left" w:pos="2000"/></w:tabs>', { tabs: [{ position: 2000, alignment: 'left' }] }],
    'no hyphens': ['<w:suppressAutoHyphens/>'],
    'no grid': ['<w:snapToGrid w:val="0"/>'],
    'right to left': ['<w:bidi/>', { bidi: true }],
    spacing: ['<w:spacing w:before="120" w:after="60" w:line="300" w:lineRule="exact"/>', { spaceBefore: 120, spaceAfter: 60, lineSpacing: 300, lineSpacingRule: 'exact' }],
    indents: ['<w:ind w:left="500" w:right="300" w:firstLine="200"/>', { indentLeft: 500, indentRight: 300, indentFirstLine: 200, other: { hangingIndent: false } }],
    'no space between paragraphs of one style': ['<w:contextualSpacing/>'],
    alignment: ['<w:jc w:val="both"/>', { alignment: 'both' }],
    'an outline level': ['<w:outlineLvl w:val="2"/>'],
  };
  for (const [name, [xml, given]] of Object.entries(SETTINGS)) {
    it(`beside an open change, ${name}: set, cleared and undone, it is in the file as it is without one`, async () => {
      const open = async <T>(source: string, act: (session: YrsSession) => T | Promise<T>): Promise<T> => {
        const session = await createYrsSession({ clientId: 61004 });
        try {
          session.openDocx(makeDocx(source + next), true);
          return await act(session);
        } finally { session.destroy(); }
      };
      const saved = async (session: YrsSession): Promise<string> => {
        const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
        const first = /<w:p[ >][\s\S]*?<\/w:p>/.exec(documentOf(bytes))![0];
        return /<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(first.replace(/<w:pPrChange [\s\S]*?<\/w:pPrChange>/g, ''))?.[1] ?? '';
      };
      const attrs = given ?? await open(line(xml, run('ab')), session => ({ other: session.paragraphs('body')[0]!.properties._originalFormatting as Record<string, unknown> }));
      expect(Object.keys(attrs.other ?? attrs)).not.toHaveLength(0);
      const none = Object.fromEntries(Object.keys(attrs).map(key => [key, key === 'other' ? Object.fromEntries(Object.keys(attrs.other!).map(other => [other, null])) : null])) as YrsParagraphAttrs;
      const parts = [/<w:(\w+)/.exec(xml)![0], ...(xml.match(/w:\w+="[^"]*"/g) ?? [])];
      const own = name === 'an outline level' || name === 'alignment' ? '<w:keepNext/>' : '<w:outlineLvl w:val="4"/>';
      const suggestion = change('pPrChange', 5, '<w:pPr/>');
      const set = (session: YrsSession, to: YrsParagraphAttrs) => session.setParagraphAttrs(whole(session, 0, 0), to);

      for (const [look, noted] of [[own, ''], [own, suggestion], ['', ''], ['', suggestion]] as const) {
        const source = (settings: string) => (settings ? line(settings, run('ab')) : `<w:p>${run('ab')}</w:p>`);
        const held = await open(source(`${look}${noted}`), session => { set(session, attrs); return saved(session); });
        for (const part of parts) expect([look, noted, held]).toEqual([look, noted, expect.stringContaining(part)]);
        expect(held).toContain(look);
        const cleared = await open(source(`${look}${xml}${noted}`), session => { set(session, none); return saved(session); });
        expect([look, noted, cleared]).toEqual([look, noted, look]);
        const undone = await open(source(`${look}${noted}`), session => { session.beginUndoCapture(); set(session, attrs); session.undo(); return saved(session); });
        expect([look, noted, undone]).toEqual([look, noted, look]);
      }
      for (const how of ['accept', 'reject'] as const) {
        const held = await open(line(`${own}${suggestion}`, run('ab')), session => { set(session, attrs); decide(how)(session); return saved(session); });
        for (const part of parts) expect([how, held]).toEqual([how, expect.stringContaining(part)]);
      }
      // Suggested itself: open and accepted it is there, rejected the line is as it was.
      for (const look of [own, '']) {
        for (const how of ['open', 'accept', 'reject'] as const) {
          const held = await open(look ? line(look, run('ab')) : `<w:p>${run('ab')}</w:p>`, session => {
            session.setParagraphAttrs(whole(session, 0, 0), attrs, reviewer);
            expect(session.listRevisions()).toHaveLength(1);
            if (how !== 'open') decide(how)(session);
            return saved(session);
          });
          if (how === 'reject') expect([look, how, held]).toEqual([look, how, look]);
          else for (const part of [look, ...parts]) expect([look, how, held]).toEqual([look, how, expect.stringContaining(part)]);
        }
      }
    });
  }

  it('turned off by hand on a line that has them, and set by two people one after the other, they are in the file', async () => {
    const off = ['keepNext', 'keepLines', 'suppressLineNumbers', 'suppressAutoHyphens'] as const;
    const source = makeDocx(line(off.map(key => `<w:${key}/>`).join(''), run('ab')) + next);
    const [ann, bo] = [await createYrsSession({ clientId: 61008 }), await createYrsSession({ clientId: 61009 })];
    try {
      ann.openDocx(source, true);
      bo.openDocx(source, false);
      bo.loadState(ann.encodeState());
      ann.setParagraphAttrs(whole(ann, 0, 0), { other: Object.fromEntries(off.map(key => [key, false])) });
      bo.applyUpdate(ann.encodeStateAsUpdate(bo.encodeStateVector()));
      bo.setParagraphAttrs(whole(bo, 0, 0), { spaceBefore: 120, other: { outlineLevel: 2 } });
      ann.applyUpdate(bo.encodeStateAsUpdate(ann.encodeStateVector()));
      for (const person of [ann, bo]) {
        const { bytes } = await saveYrsDocx(person, { updateModifiedDate: false });
        const first = /<w:p[ >][\s\S]*?<\/w:p>/.exec(documentOf(bytes))![0];
        for (const key of off) expect(first).toContain(`<w:${key} w:val="0"/>`);
        expect(first).toContain('w:before="120"');
        expect(first).toContain('<w:outlineLvl w:val="2"/>');
      }
    } finally {
      ann.destroy();
      bo.destroy();
    }
  });

  // A field code over several paragraphs: with one of its lines deleted the whole text is written anew.
  const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const code = (value: string): string => `<w:r><w:instrText xml:space="preserve">${value}</w:instrText></w:r>`;
  const para = (content: string): string => `<w:p>${content}</w:p>`;
  const entry = (name: string): string =>
    `<w:hyperlink w:anchor="${name}">${run(name)}${mark('begin')}${code(` PAGEREF ${name} `)}${mark('separate')}${run('1')}${mark('end')}</w:hyperlink>`;
  const WRITTEN_ANEW = para(`${mark('begin')}${code(' IF 1 = 1 ')}`) + para(`${code('"yes" "no"')}${mark('separate')}${run('yes')}${mark('end')}`) +
    para(`${mark('begin')}${code(' TOC ')}${mark('separate')}${entry('one')}`) + para(entry('two')) + para(mark('end')) + para(run('last'));
  const writeAnew = (session: YrsSession): void => {
    const { paraId } = session.paragraphs('body').find(({ text }) => text.includes('two'))!;
    const deleted = session.applyEdits({
      expectVersion: session.version(),
      steps: [{ op: 'deleteParagraphs', story: 'body', firstParaId: paraId, lastParaId: paraId }],
    });
    expect(deleted.ok).toBe(true);
  };

  describe('what a style gives never becomes the own setting of a line', () => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const ALL = `<w:keepNext/><w:keepLines/>${SETTINGS['a frame']![0]}<w:suppressLineNumbers/>${SETTINGS.borders![0]}${SETTINGS.shading![0]}<w:suppressAutoHyphens/><w:snapToGrid w:val="0"/><w:contextualSpacing/><w:outlineLvl w:val="2"/>`;
    const MORE = `<w:widowControl w:val="0"/><w:tabs><w:tab w:val="left" w:pos="2000"/></w:tabs><w:bidi/><w:spacing w:before="120" w:after="60" w:line="300" w:lineRule="auto"/><w:jc w:val="center"/>`;
    const styled = (id: string, settings: string): string =>
      `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="Normal"/><w:pPr>${settings}</w:pPr></w:style>`;
    const HEAD = '<w:style w:type="table" w:customStyle="1" w:styleId="Head"><w:name w:val="Head"/><w:pPr><w:spacing w:after="0"/></w:pPr><w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr></w:tblStylePr></w:style>';
    const GRID = '<w:style w:type="table" w:customStyle="1" w:styleId="Grid"><w:name w:val="Grid"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style>';
    const stylesOf = (settings: string, standard: string | null): string => standard === null
      ? `<w:styles xmlns:w="${W}">${styled('All', settings).replace('<w:basedOn w:val="Normal"/>', '')}${GRID}${HEAD}</w:styles>`
      :
      `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>${standard && `<w:pPr>${standard}</w:pPr>`}</w:style>${styled('All', settings)}${styled('Apart', '').replace('<w:basedOn w:val="Normal"/>', '')}${styled('Listed', `${settings}<w:numPr><w:numId w:val="1"/></w:numPr>`)}${GRID}${HEAD}</w:styles>`;
    const NUMBERING = `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
    /** `source` with a style of these settings; `standard`: those of the standard style, null for a file without one. */
    const withStyles = (source: Uint8Array, settings = ALL, standard: string | null = '', more: [name: string, id: string, xml: string][] = []): Uint8Array => {
      const parts = new Map(Object.entries(unzipContainer(source)));
      const part = (name: string, type: string, xml: string) => {
        const add = (path: string, end: string, more: string) => parts.set(path, toBytes(new TextDecoder().decode(parts.get(path)!).replace(end, `${more}${end}`)));
        const kind = name.replace(/\d+$/, '');
        if (!parts.has(`word/${name}.xml`)) {
          add('[Content_Types].xml', '</Types>', `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`);
          if (!parts.has(RELATIONS)) parts.set(RELATIONS, toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'));
          add(RELATIONS, '</Relationships>', `<Relationship Id="${type}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${name}.xml"/>`);
        }
        parts.set(`word/${name}.xml`, toBytes(xml));
      };
      part('styles', 'rS', stylesOf(settings, standard));
      part('numbering', 'rN', NUMBERING);
      for (const one of more) part(...one);
      return new Uint8Array(rezipPartsToArrayBuffer(parts));
    };
    const RELATIONS = 'word/_rels/document.xml.rels';
    const p = (style: string, text: string): string => `<w:p>${style && `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${run(text)}</w:p>`;
    const cell = (content: string): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;
    type Act = (session: YrsSession, story: string, lineAt: (index: number, offset?: number) => { story: string; paraId: string; offset: number }) => void;
    const of = (place: ReturnType<Parameters<Act>[2]>) => ({ story: place.story, start: place, end: place });
    const putIn: Act = (session, story, place) => {
      const { ok } = session.applyEdits({
        expectVersion: session.version(),
        steps: [{ op: 'insertParagraphs', target: { story, paraId: place(0).paraId }, at: 'end', paragraphs: [{ text: 'new', styleId: 'All' }] }],
      });
      expect(ok).toBe(true);
    };
    const give: Act = (session, story, place) => {
      const { ok } = session.applyEdits({
        expectVersion: session.version(),
        steps: [{ op: 'setParagraphStyle', target: { story, paraId: place(0).paraId }, styleId: 'All' }],
      });
      expect(ok).toBe(true);
    };
    const list: Act = (session, _, place) => session.setParagraphAttrs(of(place(0)), { numPr: { numId: 1, ilvl: 0 } });
    const ACTS: Record<string, [source: string, act: Act, keeps?: RegExp]> = {
      'a plain line that a program gives the style': [p('', 'ab') + p('', 'cd'), give],
      'a plain line that a program gives the style, and that becomes a list': [p('', 'ab') + p('', 'cd'), (...all) => { give(...all); list(...all); }],
      'a list entry that a program gives the style': [p('', 'ab') + p('', 'cd'), (...all) => { list(...all); give(...all); }],
      'a plain line that a program gives the style, and a new one by Enter': [p('', 'ab') + p('', 'cd'), (session, story, place) => { give(session, story, place); session.splitParagraph(place(0, 2)); }],
      'a plain line that gets the style': [p('', 'ab') + p('', 'cd'), (session, _, place) => session.applyParagraphStyle(of(place(0)), 'All')],
      'a line of the style, and a new one by Enter behind it': [p('All', 'ab') + p('', 'cd'), (session, _, place) => void session.splitParagraph(place(0, 2))],
      'a line of the style, parted': [p('All', 'ab') + p('', 'cd'), (session, _, place) => void session.splitParagraph(place(0, 1))],
      'lines of the style, pasted': [p('All', 'ab') + p('All', 'ef') + p('', 'cd'), (session, story, place) => {
        const { start } = session.locateParagraph(story, place(0).paraId);
        const { end } = session.locateParagraph(story, place(1).paraId);
        const { fragment } = readClipboardSlice(session, { story, from: start, to: end });
        expect(fragment).not.toBeNull();
        applyClipboardFragment(session, of(place(2, 1)), fragment!);
      }],
      'a line of the style that a program puts in': [p('All', 'ab') + p('', 'cd'), putIn],
      'a line of the style that a program puts in and makes a list': [p('All', 'ab') + p('', 'cd'), (session, story, place) => {
        putIn(session, story, place);
        session.setParagraphAttrs(of(place(1)), { numPr: { numId: 1, ilvl: 0 } });
      }],
      'a line of the style that becomes a list': [p('All', 'ab') + p('', 'cd'), (session, _, place) => session.setParagraphAttrs(of(place(0)), { numPr: { numId: 1, ilvl: 0 } })],
      'a plain line that gets the style of a list': [p('', 'ab') + p('', 'cd'), (session, _, place) => session.applyParagraphStyle(of(place(0)), 'Listed')],
      'a line of the style of a list, and a new one by Enter': [p('Listed', 'ab') + p('', 'cd'), (session, _, place) => void session.splitParagraph(place(0, 2))],
      'a plain line that a program sets the style for, and takes it away again': [p('', 'ab') + p('', 'cd'), (session, _, place) => {
        for (const pStyle of ['All', null]) session.setParagraphAttrs(of(place(0)), { other: { pStyle } });
      }],
      'a plain line that gets the style, which a program takes away again': [p('', 'ab') + p('', 'cd'), (session, _, place) => {
        session.applyParagraphStyle(of(place(0)), 'All');
        session.setParagraphAttr(place(0).paraId, 'pStyle', null);
      }],
      'a line of the style that a program puts in, and that gets another one': [p('All', 'ab') + p('', 'cd'), (session, story, place) => {
        putIn(session, story, place);
        session.applyParagraphStyle(of(place(1)), 'Apart');
      }],
      'a line of the style of a list that is none any more': [p('Listed', 'ab') + p('', 'cd'), (session, _, place) => session.setParagraphAttrs(of(place(0)), { numPr: null })],
    };
    // Lines without any settings, where the standard style has them all.
    const PLAIN: typeof ACTS = {
      'a plain line that becomes a list': [p('', 'ab') + p('', 'cd'), list],
      'a new line by Enter that becomes a list': [p('', 'ab') + p('', 'cd'), (session, story, place) => { session.splitParagraph(place(0, 2)); list(session, story, (index, offset) => place(index + 1, offset)); }],
      'a plain line that gets a style not based on that one': [p('', 'ab') + p('', 'cd'), (session, _, place) => session.applyParagraphStyle(of(place(0)), 'Apart')],
      'a plain line with a bold word that gets a style not based on that one': [`<w:p>${run('a')}<w:r><w:rPr><w:b/></w:rPr><w:t>b</w:t></w:r></w:p>${p('', 'cd')}`, (session, _, place) => session.applyParagraphStyle(of(place(0)), 'Apart')],
      'a plain line that gets such a style as a suggestion': [p('', 'ab') + p('', 'cd'), (session, _, place) => session.applyParagraphStyle(of(place(0)), 'Apart', reviewer)],
      'a plain line that a program sets such a style for': [p('', 'ab') + p('', 'cd'), (session, _, place) => session.setParagraphAttrs(of(place(0)), { other: { pStyle: 'Apart' } })],
      'a plain line that a program sets such a style for, by its name alone': [p('', 'ab') + p('', 'cd'), (session, _, place) => session.setParagraphAttr(place(0).paraId, 'pStyle', 'Apart')],
      'a plain line that is typed in': [p('', 'ab') + p('', 'cd'), (session, _, place) => void session.insertText(place(0, 1), 'x')],
      'a plain line that is centred': [p('', 'ab') + p('', 'cd'), (session, _, place) => session.setParagraphAttrs(of(place(0)), { alignment: 'center' }), /<w:jc w:val="center"\/>/g],
      'a plain line that becomes a list, and none again': [p('', 'ab') + p('', 'cd'), (session, story, place) => { list(session, story, place); session.setParagraphAttrs(of(place(0)), { numPr: null }); }],
    };
    /** What a line says of itself beside its style, its list, its mark and how it looked before a suggestion. */
    const own = (line: string): string => (/^<w:p\b[^>]*><w:pPr>([\s\S]*?)<\/w:pPr>/.exec(line.replace(/<w:pPrChange [\s\S]*?<\/w:pPrChange>/g, ''))?.[1] ?? '')
      .replace(/<w:pStyle\b[^>]*\/>|<w:numPr>[\s\S]*?<\/w:numPr>|<w:rPr>[\s\S]*?<\/w:rPr>/g, '');
    const linesIn = (xml: string): string[] => [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map(([line]) => line);
    for (const [standard, name, [source, act, keeps]] of [...Object.entries(ACTS).map(entry => ['', ...entry] as const), ...Object.entries(PLAIN).map(entry => [ALL + MORE, ...entry] as const)]) {
      for (const [where, anew] of [['in the text', false], ['in the text', true], ['in a cell', false], ['in a cell', true]] as const) {
        it(`${name}, ${where}${anew ? ', the whole text written anew' : ''}`, async () => {
          const session = await createYrsSession({ clientId: 61005 });
          const other = await createYrsSession({ clientId: 61006 });
          try {
            session.openDocx(withStyles(makeDocx((where === 'in a cell' ? cell(source) + p('', 'end') : source) + (anew ? WRITTEN_ANEW : '')), ALL + (standard ? '' : MORE), standard), true);
            const story = where === 'in a cell' ? session.storyIds().find(id => session.paragraphs(id).some(({ text }) => text === 'cd'))! : 'body';
            act(session, story, (index, offset = 0) => ({ story, paraId: session.paragraphs(story)[index]!.paraId, offset }));
            if (anew) writeAnew(session);
            const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
            for (const line of linesIn(documentOf(bytes))) expect(own(line).replace(keeps ?? /(?!)/g, '')).toBe('');
            // The style changes, and every line with it.
            other.openDocx(withStyles(new Uint8Array(bytes), ''), true);
            for (const id of other.storyIds()) {
              for (const { properties } of other.paragraphs(id)) {
                for (const key of ['keepNext', 'keepLines', 'snapToGrid']) expect(properties).not.toHaveProperty(key);
              }
            }
          } finally {
            session.destroy();
            other.destroy();
          }
        });
      }
    }

    // Each with the style in one step; the last is what the line had before, from the defaults of the file.
    const TOGETHER: Record<string, [attrs: YrsParagraphAttrs, held: RegExp, style?: string]> = {
      'no space behind it': [{ spaceAfter: 0 }, /w:after="0"/],
      'another alignment': [{ alignment: 'right' }, /<w:jc w:val="right"\/>/],
      'another line spacing': [{ lineSpacing: 240, lineSpacingRule: 'auto' }, /w:line="240"/],
      'another direction': [{ bidi: true }, /<w:bidi\/>/, 'Apart'],
      'another tab stop': [{ tabs: [{ position: 3000, alignment: 'left' }] }, /w:pos="3000"/],
      'the space behind it that it had': [{ spaceAfter: 160 }, /w:after="160"/],
    };
    for (const [name, [attrs, held, style = 'All']] of Object.entries(TOGETHER)) {
      it(`a style and ${name}, set in one step: both are on the screen and in the file`, async () => {
        for (const look of ['', '<w:outlineLvl w:val="4"/>']) {
          for (const where of ['in the text', 'in a cell']) {
            const session = await createYrsSession({ clientId: 61019 });
            const other = await createYrsSession({ clientId: 61020 });
            try {
              const source = (look ? line(look, run('ab')) : p('', 'ab')) + p('', 'cd');
              session.openDocx(withStyles(makeDocx(where === 'in a cell' ? cell(source) + p('', 'end') : source), ALL + MORE), true);
              const first = (reader: YrsSession) => {
                const story = reader.storyIds().find(id => reader.paragraphs(id).some(({ text }) => text === 'cd'))!;
                return { story, paragraph: reader.paragraphs(story)[0]! };
              };
              const { story, paragraph } = first(session);
              session.setParagraphAttrs(of({ story, paraId: paragraph.paraId, offset: 0 }), { ...attrs, other: { pStyle: style } });
              const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
              const at = [look, where];
              const saved = linesIn(documentOf(bytes))[0]!;
              expect([...at, saved]).toEqual([...at, expect.stringMatching(held)]);
              expect(saved).toContain(`<w:pStyle w:val="${style}"/>`);
              other.openDocx(new Uint8Array(bytes), true);
              const shown = (reader: YrsSession) => Object.keys(attrs).filter(key => key !== 'tabs').map(key => (first(reader).paragraph.properties as Record<string, unknown>)[key]);
              expect([...at, shown(session)]).toEqual([...at, shown(other)]);
            } finally {
              session.destroy();
              other.destroy();
            }
          }
        }
      });
    }

    it('what the file gives, set in a cell whose table gives something else, is written, in a list as well', async () => {
      for (const listed of [false, true]) {
        const session = await createYrsSession({ clientId: 61022 });
        try {
          const source = p('', 'ab') + p('', 'cd');
          const table = cell(source).replace('<w:tblPr/>', '<w:tblPr><w:tblStyle w:val="Grid"/></w:tblPr>');
          session.openDocx(withStyles(makeDocx(table + p('', 'end')), ''), true);
          const story = session.storyIds().find(id => session.paragraphs(id).some(({ text }) => text === 'cd'))!;
          const first = of({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 });
          if (listed) session.setParagraphAttrs(first, { numPr: { numId: 1, ilvl: 0 } });
          session.setParagraphAttrs(first, { spaceAfter: 160 });
          const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
          expect([listed, linesIn(documentOf(bytes))[0]]).toEqual([listed, expect.stringContaining('w:after="160"')]);
        } finally {
          session.destroy();
        }
      }
    });

    const headed = (content: string): string => cell(content).replace('<w:tblPr/>', '<w:tblPr><w:tblStyle w:val="Head"/><w:tblLook w:val="0020" w:firstRow="1"/></w:tblPr>');

    it('a list line in a row added below the head of a table, and in a copied table, keeps what somebody sets', async () => {
      const NUMBERED = styled('Numbered', '<w:numPr><w:numId w:val="1"/></w:numPr>');
      for (const how of ['added', 'copied'] as const) {
        for (const by of ['a list', 'a style that numbers']) {
          for (const attrs of [{ alignment: 'center' }, { spaceAfter: 160 }] satisfies YrsParagraphAttrs[]) {
            const session = await createYrsSession({ clientId: 61024 });
            try {
              const parts = new Map(Object.entries(unzipContainer(withStyles(makeDocx(headed(p('', 'ab')) + p('', 'end')), ''))));
              parts.set('word/styles.xml', toBytes(new TextDecoder().decode(parts.get('word/styles.xml')!).replace('</w:styles>', `${NUMBERED}</w:styles>`)));
              session.openDocx(new Uint8Array(rezipPartsToArrayBuffer(parts)), true);
              const before = new Set(session.storyIds());
              if (how === 'added') session.insertRow({ story: 'body', tableIndex: 0, row: 0, column: 0 }, 'below');
              else {
                const corner = { story: 'body', tableIndex: 0, row: 0, column: 0 };
                const { fragment } = readClipboardSlice(session, { cells: { anchor: corner, head: corner } });
                const last = { story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 0 };
                applyClipboardFragment(session, of(last), fragment!);
              }
              const story = session.storyIds().find(id => !before.has(id))!;
              const place = { story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 };
              session.insertText(place, 'new');
              if (by === 'a list') session.setParagraphAttrs(of(place), { numPr: { numId: 1, ilvl: 0 } });
              else session.applyParagraphStyle(of(place), 'Numbered');
              session.setParagraphAttrs(of(place), attrs);
              const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
              const saved = linesIn(documentOf(bytes)).find(line => line.includes('new'));
              expect([how, by, saved]).toEqual([how, by, expect.stringContaining('spaceAfter' in attrs ? 'w:after="160"' : '<w:jc w:val="center"/>')]);
            } finally {
              session.destroy();
            }
          }
        }
      }
    });

    it('in an editor that gets the document from its own worker, a style chosen in a cell leaves nothing of the one of the table on the line', async () => {
      const [host, guest] = [await createYrsSession({ clientId: 61026 }), await createYrsSession({ clientId: 61027 })];
      try {
        // With a bold word the line is written from what it shows.
        const bold = `<w:p>${run('a')}<w:r><w:rPr><w:b/></w:rPr><w:t>b</w:t></w:r></w:p>`;
        const table = cell(bold + p('', 'cd')).replace('<w:tblPr/>', '<w:tblPr><w:tblStyle w:val="Grid"/></w:tblPr>');
        const bytes = withStyles(makeDocx(table + p('', 'end')), '<w:keepNext/><w:spacing w:before="240" w:after="80"/>');
        host.openDocx(bytes, true);
        guest.bootstrapPeer(host.encodeState(), host.encodePeerMetadata(), bytes, guest.openDocx(bytes, false));
        const story = guest.storyIds().find(id => guest.paragraphs(id).some(({ text }) => text === 'cd'))!;
        guest.applyParagraphStyle(of({ story, paraId: guest.paragraphs(story)[0]!.paraId, offset: 0 }), 'All');
        const { bytes: saved } = await saveYrsDocx(guest, { updateModifiedDate: false });
        const first = linesIn(documentOf(saved))[0]!;
        expect(first).toContain('<w:pStyle w:val="All"/>');
        expect(own(first)).toBe('');
      } finally {
        host.destroy();
        guest.destroy();
      }
    });

    // The settings of every kind of style. Its indent may stand on the line too: a list has a say in it as well.
    const KINDS: Record<string, string> = {
      'a plain style': '',
      'a heading': '<w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="0"/><w:outlineLvl w:val="0"/>',
      'a numbered heading': '<w:keepNext/><w:keepLines/><w:numPr><w:numId w:val="1"/></w:numPr><w:spacing w:before="240" w:after="0"/><w:outlineLvl w:val="0"/>',
      'a style of list entries': '<w:ind w:left="720"/><w:contextualSpacing/>',
      'a quote': `${SETTINGS.borders![0]}${SETTINGS.shading![0]}<w:spacing w:before="200" w:after="160"/><w:ind w:left="864" w:right="864"/><w:jc w:val="center"/>`,
      'a style with everything': ALL + MORE,
    };
    const choose = (session: YrsSession, place: Parameters<Act>[2], by?: typeof reviewer) => session.applyParagraphStyle(of(place(0)), 'All', by);
    // How many of the lines ab, ef and cd have the style then: ef had it before.
    const WAYS: Record<string, [act: Act, lines: number]> = {
      'from the toolbar': [(session, _, place) => choose(session, place), 2],
      // A program may not choose a style that numbers its lines: see the count below.
      'by a program': [(session, story, place) => void session.applyEdits({
        expectVersion: session.version(),
        steps: [{ op: 'setParagraphStyle', target: { story, paraId: place(0).paraId }, styleId: 'All' }],
      }), 2],
      'as a suggestion': [(session, _, place) => choose(session, place, reviewer), 2],
      'as a suggestion that is accepted': [(session, _, place) => { choose(session, place, reviewer); decide('accept')(session); }, 2],
      'as a suggestion that is rejected': [(session, _, place) => { choose(session, place, reviewer); decide('reject')(session); }, 1],
      'and taken back': [(session, _, place) => { session.beginUndoCapture(); choose(session, place); expect(session.undo()).toBe(true); }, 1],
      'and Enter pressed behind it': [(session, _, place) => { choose(session, place); session.splitParagraph(place(0, 2)); }, 3],
      'for a line that becomes a list entry': [(session, story, place) => { choose(session, place); list(session, story, place); }, 2],
      'for a list entry': [(session, story, place) => { list(session, story, place); choose(session, place); }, 2],
      // What is pasted has its words and no style.
      'by pasting a line that has it between two others': [(session, story, place) => {
        const { start } = session.locateParagraph(story, place(0).paraId);
        const { end } = session.locateParagraph(story, place(2).paraId);
        const { fragment } = readClipboardSlice(session, { story, from: start, to: end });
        expect(fragment).not.toBeNull();
        applyClipboardFragment(session, of(place(2, 2)), fragment!);
      }, 1],
    };
    const END = p('', 'end');
    const PLACES: Record<string, [body: (lines: string) => string, part?: string, more?: (lines: string) => [string, string, string][]]> = {
      'the text': [lines => lines],
      'a cell': [lines => cell(lines) + END],
      'a cell of a table with a style': [lines => cell(lines).replace('<w:tblPr/>', '<w:tblPr><w:tblStyle w:val="Grid"/></w:tblPr>') + END],
      'a content control': [lines => `<w:sdt><w:sdtContent>${lines}</w:sdtContent></w:sdt>${END}`],
      'a header': [() => END, 'header1', lines => [['header1', 'rH', `<w:hdr xmlns:w="${W}">${lines}</w:hdr>`]]],
      'a footnote': [() => `<w:p>${run('end')}<w:r><w:footnoteReference w:id="2"/></w:r></w:p>`, 'footnotes', lines => [['footnotes', 'rF', `<w:footnotes xmlns:w="${W}"><w:footnote w:id="2">${lines}</w:footnote></w:footnotes>`]]],
    };
    const withHeader = (source: Uint8Array): Uint8Array => {
      const parts = new Map(Object.entries(unzipContainer(source)));
      const xml = new TextDecoder().decode(parts.get('word/document.xml')!).replace('<w:sectPr>', '<w:sectPr><w:headerReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:type="default" r:id="rH"/>');
      return new Uint8Array(rezipPartsToArrayBuffer(parts.set('word/document.xml', toBytes(xml))));
    };
    /** Opens `bytes` as the page of the editor does, which gets the document from its own worker. */
    const openAsPage = async (session: YrsSession, bytes: Uint8Array): Promise<void> => {
      const worker = await createYrsSession({ clientId: 61028 });
      try {
        worker.openDocx(bytes, true);
        session.bootstrapPeer(worker.encodeState(), worker.encodePeerMetadata(), bytes, session.openDocx(bytes, false));
      } finally {
        worker.destroy();
      }
    };
    /** What a line shows, but for what is its own by right: its name, its list and the indents of that, and what is open in it. */
    const shownIn = (properties: object) => Object.fromEntries(Object.entries(properties)
      .filter(([key, value]) => value != null && !/^(?:_|paraId|textId|numPr|list|indent|hangingIndent|pPrChange)/.test(key)));
    for (const [kind, settings] of Object.entries(KINDS)) {
      const indent = /<w:ind\b[^>]*\/>/.exec(settings)?.[0] ?? /(?!)/;
      for (const [way, [act, count]] of Object.entries(WAYS)) {
        for (const standard of ['', null]) {
          it(`${kind} chosen ${way} is all that a line says of itself, and it follows the style${standard === null ? ', in a file without a standard style' : ''}`, async () => {
            for (const [where, [body, part, more]] of Object.entries(PLACES)) {
              for (const anew of [false, true]) {
                const session = await createYrsSession({ clientId: 61015 });
                try {
                  const source = p('', 'ab') + p('All', 'ef') + p('', 'cd');
                  const plain = makeDocx(body(source) + (anew ? WRITTEN_ANEW : ''));
                  const file = withStyles(part === 'header1' ? withHeader(plain) : plain, settings, standard, more?.(source));
                  if (anew) session.openDocx(file, true);
                  else await openAsPage(session, file);
                  const storyOf = (reader: YrsSession) => reader.storyIds().find(id => reader.paragraphs(id).some(({ text }) => text === 'ef'))!;
                  const story = storyOf(session);
                  act(session, story, (index, offset = 0) => ({ story, paraId: session.paragraphs(story)[index]!.paraId, offset }));
                  if (anew) writeAnew(session);
                  const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
                  const at = `${where}${anew ? ', anew' : ''}`;
                  const saved = linesIn(documentOf(bytes, part));
                  const chosen = saved.filter(line => line.replace(/<w:pPrChange [\s\S]*?<\/w:pPrChange>/g, '').includes('<w:pStyle w:val="All"/>'));
                  const refused = way === 'by a program' && settings.includes('<w:numPr>');
                  expect([at, chosen.length]).toEqual([at, refused ? 1 : count]);
                  for (const line of chosen) expect([at, own(line).replace(indent, '')]).toEqual([at, '']);
                  // A line without the style, as one that never had it or lost it again, says what the last one says.
                  const unstyled = saved.filter(line => !chosen.includes(line) && /<w:t>(?:ab|cd|ef|cdab)</.test(line));
                  expect([at, unstyled.length > 0]).toEqual([at, true]);
                  for (const line of unstyled) expect([at, own(line)]).toEqual([at, own(unstyled.at(-1)!)]);
                  // The style changes, and every line with it, as the one that nobody touched.
                  for (const changed of ['', ALL + MORE]) {
                    const other = await createYrsSession({ clientId: 61016 });
                    try {
                      other.openDocx(withStyles(new Uint8Array(bytes), changed, standard), true);
                      const lines = other.paragraphs(storyOf(other)).filter(({ text }) => ['ab', 'cd', 'ef', 'cdab'].includes(text));
                      const styled = ({ properties }: (typeof lines)[number]) => (properties as { pStyle?: string }).pStyle === 'All';
                      for (const line of lines) {
                        const untouched = styled(line) ? lines.find(one => one.text === 'ef' && styled(one))! : lines.filter(one => !styled(one)).at(-1)!;
                        expect([at, line.text, shownIn(line.properties)]).toEqual([at, line.text, shownIn(untouched.properties)]);
                      }
                    } finally {
                      other.destroy();
                    }
                  }
                } finally {
                  session.destroy();
                }
              }
            }
          }, 30_000);
        }
      }
    }
  });

  it('stay when a field code over several paragraphs makes the whole text be written', async () => {
    const session = await createYrsSession({ clientId: 61002 });
    try {
      session.openDocx(makeDocx(plain + WRITTEN_ANEW), true);
      writeAnew(session);
      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
      expect(lines(bytes)[0]).toBe(`${all} | ab`);
    } finally {
      session.destroy();
    }
  });
});
