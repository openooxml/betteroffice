import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { parseDocx } from '../docx';
import { repackDocx } from '../docx/rezip';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { readDocxContainer } from '../docx/zipContainer';
import { preloadEditWasm } from '../wasm/edit';
import { createYrsSession, saveYrsDocx, type YrsParagraphAttrs, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

const WASM = resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A setting with three values: as a style gives it, as somebody sets it, and as a line on the screen shows it. */
interface Setting {
  values: readonly (string | number)[];
  given: (value: string | number) => string;
  set: (value: string | number) => YrsParagraphAttrs;
  shown: (attrs: { spacing?: { after?: number }; alignment?: string }) => string | number | undefined;
  own: RegExp;
}
const SETTINGS: Record<string, Setting> = {
  'the space behind it': {
    values: [0, 90, 160],
    given: value => `<w:spacing w:after="${value}"/>`,
    set: value => ({ spaceAfter: Number(value) }),
    shown: attrs => Math.round((attrs.spacing?.after ?? 0) * 15),
    own: /<w:spacing\b/,
  },
  'its alignment': {
    values: ['left', 'center', 'right'],
    given: value => `<w:jc w:val="${value}"/>`,
    set: value => ({ alignment: value as 'left' | 'center' | 'right' }),
    shown: attrs => attrs.alignment ?? 'left',
    own: /<w:jc\b/,
  },
};

describe('what stands over a paragraph: the defaults of the file, the standard style, the style of the table and its own', () => {
  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

  const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
  const line = (properties: string, value: string) => `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}${text(value)}</w:p>`;
  const styled = (type: string, id: string, settings: string, more = '') =>
    `<w:style w:type="${type}" ${more || 'w:customStyle="1"'} w:styleId="${id}"><w:name w:val="${id}"/>${settings && `<w:pPr>${settings}</w:pPr>`}</w:style>`;

  /** Each line says its place, its style and whether it is in a list. */
  const linesOf = (place: string, styles: readonly string[]) => styles.flatMap(style => ['', 'list'].map(list => ({
    name: `${place}/${style}/${list}`,
    xml: line(`${style && `<w:pStyle w:val="${style}"/>`}${list && '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'}`, `${place}/${style}/${list}`),
  })));
  const table = (style: string, content: string) =>
    `<w:tbl><w:tblPr>${style && `<w:tblStyle w:val="${style}"/>`}</w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;

  function fileOf(setting: Setting, defaults: string | number | null, standard: string | number | null) {
    const given = (value: string | number | null) => (value === null ? '' : setting.given(value));
    const styles = ['', 'Silent', ...setting.values.map(value => `P${value}`)];
    const tables = ['', 'TSilent', ...setting.values.map(value => `T${value}`)];
    const xml = (place: string) => linesOf(place, styles).map(one => one.xml).join('');
    const body = xml('body')
      + `<w:sdt><w:sdtContent>${xml('control')}</w:sdtContent></w:sdt>`
      + tables.map(style => `${table(style, xml(`cell ${style}`))}${line('', 'between')}`).join('')
      + tables.map(style => `${table(`T${setting.values[1]}`, `${table(style, xml(`nested ${style}`))}${line('', 'between')}`)}${line('', 'between')}`).join('')
      + table(`T${setting.values[0]}`, `<w:sdt><w:sdtContent>${xml('control in a cell')}</w:sdtContent></w:sdt>${line('', 'between')}`)
      + line('', 'last');
    const part = (name: string, root: string, content: string) => [`word/${name}.xml`, toBytes(`<w:${root} xmlns:w="${W}" xmlns:r="${R}">${content}</w:${root}>`)] as const;
    const type = (name: string, kind: string) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
    const relation = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R}/${kind}" Target="${target}"/>`;
    const relations = (content: string) => toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${content}</Relationships>`);
    const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map([
      ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type('document', 'document.main')}${type('styles', 'styles')}${type('numbering', 'numbering')}${type('header1', 'header')}</Types>`)],
      ['_rels/.rels', relations(relation('r1', 'officeDocument', 'word/document.xml'))],
      ['word/_rels/document.xml.rels', relations(relation('rS', 'styles', 'styles.xml') + relation('rN', 'numbering', 'numbering.xml') + relation('rH', 'header', 'header1.xml'))],
      part('styles', 'styles', `<w:docDefaults><w:pPrDefault><w:pPr>${given(defaults)}</w:pPr></w:pPrDefault></w:docDefaults>${styled('paragraph', 'Normal', given(standard), 'w:default="1"')}${styles.slice(1).map((id, index) => styled('paragraph', id, index ? setting.given(setting.values[index - 1]!) : '')).join('')}${tables.slice(1).map((id, index) => styled('table', id, index ? setting.given(setting.values[index - 1]!) : '')).join('')}`),
      part('numbering', 'numbering', '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'),
      part('header1', 'hdr', xml('header')),
      part('document', 'document', `<w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="rH"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body>`),
    ])));
    return { bytes, styles, tables };
  }

  /** What each line shows on the screen, by its text. */
  function shownIn(session: YrsSession, setting: Setting): Map<string, string | number | undefined> {
    const found = new Map<string, string | number | undefined>();
    const walk = (value: unknown): void => {
      if (typeof value !== 'object' || value === null) return;
      const block = value as { kind?: string; runs?: { text?: string }[]; attrs?: Parameters<Setting['shown']>[0] };
      if (block.kind === 'paragraph') {
        const name = (block.runs ?? []).map(run => run.text ?? '').join('');
        if (name.includes('/')) found.set(name, setting.shown(block.attrs ?? {}));
      } else Object.values(value).forEach(walk);
    };
    for (const story of session.storyIds().filter(id => !/:(?:r\d+c\d+|sdt\d+)/.test(id))) walk(session.yrsBlocksForStory(story));
    return found;
  }

  const SAVERS: Record<string, (session: YrsSession, bytes: Uint8Array) => Promise<Uint8Array>> = {
    patched: async session => new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes),
    'written anew': async (session, bytes) => {
      const parsed = await parseDocx(bytes.slice().buffer as ArrayBuffer, { preloadFonts: false });
      return new Uint8Array(await repackDocx(yrsToDocument(session, parsed)));
    },
  };

  for (const [name, setting] of Object.entries(SETTINGS)) {
    const [low, , high] = setting.values;
    const files = [[high!, null], [high!, low!], [null, high!], [null, null], [low!, null]] as const;
    for (const [defaults, standard] of files.slice(0, name === 'its alignment' ? 2 : undefined)) {
      it(`${name}, the file says ${defaults}, its standard style ${standard}: what somebody set and what nobody set is there again`, async () => {
        const { bytes, styles, tables } = fileOf(setting, defaults, standard);
        for (const own of [undefined, ...setting.values]) {
          const session = await createYrsSession({ clientId: 62001 });
          try {
            session.openDocx(bytes, true);
            // New tables beside the old ones, each with a line of every style.
            for (const style of tables.filter(Boolean)) {
              const places = linesOf(`new ${style}`, styles);
              const last = session.paragraphs('body').at(-1)!;
              session.insertTableFragment({ story: 'body', paraId: last.paraId, offset: 0 }, {
                tblPr: { styleId: style }, grid: [4000], rows: places.map(() => ({ trPr: {}, cells: [{ tcPr: { rowspan: 1, colspan: 1 }, content: [{ kind: 'pilcrow' as const }] }] })),
              });
              const count = session.storyIds().length;
              expect(count).toBeGreaterThan(places.length);
              const empty = session.storyIds().filter(id => /:r\d+c\d+/.test(id) && session.paragraphs(id).length === 1 && session.paragraphs(id)[0]!.text === '');
              expect(empty).toHaveLength(places.length);
              places.forEach((place, index) => {
                const story = empty[index]!;
                const at = { story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 };
                const range = { story, start: at, end: at };
                const [, style, list] = place.name.split('/');
                if (style) session.applyParagraphStyle(range, style);
                if (list) session.setParagraphAttrs(range, { numPr: { numId: 1, ilvl: 0 } });
                session.insertText(at, place.name);
              });
            }
            for (const story of session.storyIds()) {
              for (const { paraId, text: words } of session.paragraphs(story)) {
                if (!words.includes('/')) continue;
                const at = { story, paraId, offset: 0 };
                if (own !== undefined) session.setParagraphAttrs({ story, start: at, end: at }, setting.set(own));
                else session.insertText({ story, paraId, offset: words.length }, ' ');
              }
            }
            const before = shownIn(session, setting);
            // The body, a control, one in a cell and a header; each table old, in another one and new, but for the one without a style.
            expect(before.size).toBe((4 + 3 * tables.length - 1) * styles.length * 2);
            if (own !== undefined) for (const [which, value] of before) expect([which, value]).toEqual([which, own]);
            for (const [saver, save] of Object.entries(SAVERS)) {
              const saved = await save(session, bytes);
              const reopened = await createYrsSession({ clientId: 62002 });
              try {
                reopened.openDocx(saved, true);
                expect([saver, own, [...shownIn(reopened, setting)].sort()]).toEqual([saver, own, [...before].sort()]);
              } finally {
                reopened.destroy();
              }
              if (own !== undefined) continue;
              for (const part of ['document', 'header1']) {
                for (const [xml] of (readDocxContainer(saved.slice().buffer as ArrayBuffer).text(`word/${part}.xml`) ?? '').matchAll(/<w:p[ >](?:(?!<w:p[ >])[\s\S])*?<\/w:p>/g)) {
                  expect([saver, /<w:t\b[^>]*>([^<]*)/.exec(xml)?.[1], setting.own.test(xml)]).toEqual([saver, /<w:t\b[^>]*>([^<]*)/.exec(xml)?.[1], false]);
                }
              }
            }
          } finally {
            session.destroy();
          }
        }
      }, 60_000);
    }
  }
});
