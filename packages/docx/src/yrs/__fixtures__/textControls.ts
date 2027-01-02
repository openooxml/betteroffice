import { parseDocx } from '../../docx';
import { rezipPartsToArrayBuffer, toBytes } from '../../docx/rezip/parts';
import { unzipContainer } from '../../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from '../index';
import { createResidentEngineSession } from '../residentEngineSession';

const OFFICE = 'http://schemas.openxmlformats.org';
const RELATIONS = `${OFFICE}/officeDocument/2006/relationships`;
export const NAMESPACES = `xmlns:w="${OFFICE}/wordprocessingml/2006/main" xmlns:r="${RELATIONS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`;
/** What the root of each part declares. A line that needs more declares it for itself. */
export const ROOTS = {
  'every prefix': NAMESPACES,
  'no w14': NAMESPACES.replace(/ xmlns:w14="[^"]*"/, ''),
  'w alone': `xmlns:w="${OFFICE}/wordprocessingml/2006/main"`,
};
export type Root = keyof typeof ROOTS;

let ids = 0x30000000;
export const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
export const line = (content: string, settings = '') =>
  `<w:p w14:paraId="${(ids += 1).toString(16).toUpperCase()}">${settings}${content}</w:p>`;
export const control = (kind: string, content: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="42"/>${kind}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
export const cell = (content: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
export const table = (row: string) =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${row}</w:tr></w:tbl>`;
/** Lines that a part written anew does not keep as they were. */
export const beside = () =>
  line(`<w:smartTag w:uri="urn:x" w:element="city">${run('Oslo')}</w:smartTag>`) +
  line(run('plain'), '<w:pPr></w:pPr>');

export const KINDS = {
  'plain text': '<w:text/>',
  'plain text of several lines': '<w:text w:multiLine="1"/>',
  'a date': '<w:date><w:dateFormat w:val="yyyy"/></w:date>',
  'a list': '<w:dropDownList><w:listItem w:displayText="One" w:value="1"/></w:dropDownList>',
  'a combo box': '<w:comboBox><w:listItem w:displayText="One" w:value="1"/></w:comboBox>',
};
export const TEXT = KINDS['plain text'];
const PARTS = { body: 'document', header: 'header1', footnotes: 'footnotes' } as const;
export type Part = keyof typeof PARTS;

/** A file with `content` in `part`, and the comment 1 where it is asked for. */
export function docx(
  held: string,
  part: Part = 'body',
  commented = false,
  root: Root = 'every prefix'
): Uint8Array {
  const namespaces = ROOTS[root];
  const bare = (xml: string) =>
    root === 'every prefix' ? xml : xml.replace(/<w:p w14:paraId="[^"]*">/g, '<w:p>');
  const content = bare(held);
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const note = '<w:r><w:footnoteReference w:id="2"/></w:r>';
  const text = line(run('Text') + (part === 'footnotes' ? note : ''));
  const body = part === 'body' ? content : bare(text);
  const own = root === 'w alone' ? ` xmlns:r="${RELATIONS}"` : '';
  const shown = part === 'header' ? `<w:headerReference${own} w:type="default" r:id="rId8"/>` : '';
  const story = {
    body: '',
    header: `<w:hdr ${namespaces}>${content}</w:hdr>`,
    footnotes: `<w:footnotes ${namespaces}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="2">${content}</w:footnote></w:footnotes>`,
  }[part];
  const override = (name: string, kind: string) =>
    `<Override PartName="/word/${name}.xml" ContentType="${type}.${kind}+xml"/>`;
  const relation = (id: string, kind: string, target: string) =>
    `<Relationship Id="${id}" Type="${RELATIONS}/${kind}" Target="${target}"/>`;
  const relations = (held: string) =>
    `<Relationships xmlns="${OFFICE}/package/2006/relationships">${held}</Relationships>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': `<Types xmlns="${OFFICE}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${override('document', 'document.main')}${part === 'body' ? '' : override(PARTS[part], part)}${commented ? override('comments', 'comments') : ''}</Types>`,
    '_rels/.rels': relations(relation('rId1', 'officeDocument', 'word/document.xml')),
    'word/document.xml': `<w:document ${namespaces}><w:body>${body}<w:sectPr>${shown}<w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
    'word/_rels/document.xml.rels': relations(
      (part === 'body' ? '' : relation('rId8', part, `${PARTS[part]}.xml`)) +
        (commented ? relation('rId9', 'comments', 'comments.xml') : '')
    ),
  };
  if (commented)
    parts['word/comments.xml'] =
      `<w:comments ${NAMESPACES}><w:comment w:id="1" w:author="Ada" w:date="2026-01-02T00:00:00Z">${line(run('Note'))}</w:comment></w:comments>`;
  if (part !== 'body') parts[`word/${PARTS[part]}.xml`] = story;
  return new Uint8Array(
    rezipPartsToArrayBuffer(new Map(Object.entries(parts).map(([path, xml]) => [path, toBytes(xml)])))
  );
}

export const WAYS = ['alone', 'by another person', 'in the editor'] as const;
type Way = (typeof WAYS)[number];
type Session = Pick<
  YrsSession,
  'insertText' | 'paragraphs' | 'splitParagraph' | 'undo'
>;
export type Opened = { session: Session; stories: () => string[]; save: () => Promise<Uint8Array> };

export async function opened(bytes: Uint8Array, way: Way, act: (open: Opened) => Promise<void>) {
  const open: { destroy(): void }[] = [];
  try {
    if (way === 'in the editor') {
      const session = await createResidentEngineSession();
      open.push(session);
      const host = session.openSourceDocx(bytes.slice(), { fieldsInChanges: true } as object);
      const record = { full: false };
      const parsed = await parseDocx(bytes.slice().buffer as ArrayBuffer, { preloadFonts: false });
      const { comments = [] } = parsed.package.document;
      await act({
        session: session as unknown as Session,
        stories: () => session.geometryReader.storyIds(),
        save: async () =>
          new Uint8Array(await session.save(bytes.slice(), host, undefined, comments, record)),
      });
      return;
    }
    let session = await createYrsSession({ clientId: 5 });
    open.push(session);
    session.openDocx(bytes.slice(), true);
    if (way === 'by another person') {
      const state = session.encodeStateAsUpdate();
      session = await createYrsSession({ clientId: 6 });
      open.push(session);
      session.openDocx(bytes.slice(), false);
      session.loadState(state);
    }
    await act({
      session,
      stories: () => session.storyIds(),
      save: async () =>
        new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes),
    });
  } finally {
    for (const session of open) session.destroy();
  }
}

export const xmlOf = (file: Uint8Array, part: Part = 'body') =>
  new TextDecoder().decode(unzipContainer(file)[`word/${PARTS[part]}.xml`]);
/** The paragraphs of the control, a line break in them as `^`. */
export function held(xml: string): string[] {
  const start = xml.indexOf('<w:sdtContent>');
  const content = xml.slice(start, xml.indexOf('</w:sdtContent>', start));
  return [...content.matchAll(/<w:p(?: [^>]*)?\/>|<w:p(?: [^>]*)?>(.*?)<\/w:p>/gs)].map(
    ([, paragraph = '']) =>
      [...paragraph.matchAll(/(<w:br\/>)|<w:t(?: [^>]*)?>([^<]*)</g)]
        .map(([, br, text]) => (br ? '^' : text))
        .join('')
  );
}
/** The start of the line that reads `text`. */
export function place({ session, stories }: Opened, text: string) {
  for (const story of stories()) {
    const found = session.paragraphs(story).find((paragraph) => paragraph.text === text);
    if (found) return { story, paraId: found.paraId, offset: 0 };
  }
  throw new Error(`no line ${text}`);
}
