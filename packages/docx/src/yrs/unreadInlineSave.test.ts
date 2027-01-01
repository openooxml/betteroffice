import { describe, expect, test } from 'bun:test';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { createResidentEngineSession } from './residentEngineSession';

const NAMES =
  ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' +
  ' xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" mc:Ignorable="w16se"';
const MATH = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const text = (shown: string, name = 't') => `<w:r><w:${name} xml:space="preserve">${shown}</w:${name}></w:r>`;
const change = (name: string, inner: string) =>
  `<w:${name} w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z">${inner}</w:${name}>`;
const link = (inner: string) => `<w:hyperlink w:anchor="plan">${inner}</w:hyperlink>`;
const field = (inner: string) => `<w:fldSimple w:instr=" REF plan ">${inner}</w:fldSimple>`;

const EMOJI =
  '<w:r><w:rPr><mc:AlternateContent><mc:Choice Requires="w16se"/><mc:Fallback>' +
  '<w:rFonts w:ascii="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji" w:cs="Segoe UI Emoji"/>' +
  '</mc:Fallback></mc:AlternateContent></w:rPr><mc:AlternateContent><mc:Choice Requires="w16se">' +
  '<w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F60A"/></mc:Choice>' +
  '<mc:Fallback><w:t>\u{1F60A}</w:t></mc:Fallback></mc:AlternateContent></w:r>';
const RUBY =
  '<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/></w:rubyPr><w:rt><w:r><w:t>1</w:t></w:r></w:rt>' +
  '<w:rubyBase><w:r><w:t>2</w:t></w:r></w:rubyBase></w:ruby></w:r>';
const EQUATION = `<m:oMath ${MATH}><m:r><m:t>x</m:t></m:r></m:oMath>`;
const NESTED = ['begin', 'separate', 'end']
  .map((kind) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`)
  .join('')
  .replace('"begin"/></w:r>', '"begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>');
const CONTROL =
  '<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:r><w:t>held</w:t></w:r></w:sdtContent></w:sdt>';

const around: Record<string, (inner: string) => string> = {
  'a link': (inner) => link(text('def') + inner + text('ghi')),
  'an insertion': (inner) => change('ins', text('def') + inner + text('ghi')),
  'a deletion': (inner) => change('del', text('def', 'delText') + inner + text('ghi', 'delText')),
  'a link in an insertion': (inner) => change('ins', link(text('def') + inner + text('ghi'))),
};

const cases: Array<[string, string, string]> = [
  ...Object.entries(around).flatMap(([where, host]): Array<[string, string, string]> => [
    [`an emoji in ${where}`, host(EMOJI), '1F60A'],
    [`ruby text in ${where}`, host(RUBY), '<w:ruby>'],
  ]),
  ['a control in a link', link(text('def') + CONTROL + text('ghi')), '<w:sdt>'],
  ['a control alone in a link', link(CONTROL), '<w:sdt>'],
  [
    'an equation beside a control in a link in an insertion',
    change('ins', link(CONTROL) + text('a') + EQUATION + text('b')),
    '<m:oMath',
  ],
  ['an equation in a simple field', field(EQUATION), '<m:oMath'],
  ['an equation beside text in a simple field', field(text('def') + EQUATION), '<m:oMath'],
  ['a control in a simple field', field(CONTROL), '<w:sdt>'],
  [
    'a bookmark in a simple field',
    field(text('def') + '<w:bookmarkStart w:id="51" w:name="kept"/>' + text('ghi') + '<w:bookmarkEnd w:id="51"/>'),
    'w:name="kept"',
  ],
  ['an insertion in a simple field', field(change('ins', text('def'))), '<w:ins '],
  ['a deletion in a simple field', field(text('def') + change('del', text('ghi', 'delText'))), '<w:del '],
];

/** What stands around the line: ahead of it, between it and the next one, and that one. */
type Around = { ahead?: string; between?: string; next?: string };

const document = (line: string, { ahead = '', between = '', next = text('Next') }: Around = {}) => {
  const body = [text('abc') + line + text('jkl'), next, text('Last')];
  const [first, ...rest] = body.map((content) => `<w:p>${content}</w:p>`);
  return makeDocx(ahead + first + between + rest.join(''), '', NAMES);
};

type Session = Pick<
  YrsSession,
  | 'deleteRange'
  | 'destroy'
  | 'formatRange'
  | 'insertText'
  | 'paragraphs'
  | 'splitParagraph'
  | 'storySegments'
>;

/** As the editor opens a document for one person, as a session by itself does, and as a guest. */
const WAYS = ['in the editor', 'alone', 'in a shared document'] as const;
const ways = WAYS.filter((way) => way !== 'in the editor' || readFieldsInChanges !== undefined);
/** The ways a save puts something back into `line`: in the editor not where it has a tracked change. */
const waysFor = (line: string) =>
  ways.filter((way) => way !== 'in the editor' || !/<w:(?:ins|del) /.test(line));

/** What a session shows of the body: letters, with a star for a bold one, and the kinds of objects. */
const seen = (session: Session) =>
  session
    .storySegments('body')
    .flatMap((segment) =>
      segment.kind === 'text'
        ? [...segment.text].map((letter) => (segment.attributes.bold ? `*${letter}` : letter))
        : [segment.kind === 'embed' ? `<${segment.embedKind}>` : '|']
    )
    .join('');

/** The text of each paragraph ahead of the last one in the file. */
const lines = (xml: string) =>
  xml
    .split('</w:p>')
    .slice(0, -1)
    .map((line) => line.replace(/<[^>]*>/g, ''));

/** What the simple field of `xml` holds, without what bold adds to its runs. */
const heldIn = (xml: string) => {
  const from = xml.indexOf('>', xml.indexOf('<w:fldSimple')) + 1;
  return xml
    .slice(from, xml.lastIndexOf('</w:fldSimple>'))
    .replace(/ xmlns:\w+="[^"]*"| xml:space="preserve"|<w:b(Cs)?\/>/g, '')
    .replaceAll('<w:rPr></w:rPr>', '');
};

/** The body of the file after `edit`, which shows the `same` when it is opened again. */
async function edited(
  line: string,
  way: (typeof WAYS)[number],
  edit: (session: Session, paraId: string) => void,
  beside?: Around,
  same = true
) {
  const bytes = document(line, beside);
  const open: Session[] = [];
  const opened = async (source: Uint8Array) => {
    if (way === 'in the editor') {
      const session = await createResidentEngineSession();
      open.push(session);
      const host = session.openSourceDocx(source.slice(), { fieldsInChanges: true } as object);
      const save = async () =>
        new Uint8Array(await session.save(source.slice(), host, undefined, [], { full: false }));
      return { session, save };
    }
    const first = await createYrsSession({ clientId: 5 });
    open.push(first);
    first.openDocx(source.slice(), true);
    let session = first;
    if (way === 'in a shared document') {
      session = await createYrsSession({ clientId: 6 });
      open.push(session);
      session.openDocx(source.slice(), false);
      session.loadState(first.encodeStateAsUpdate());
    }
    const save = async () =>
      new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
    return { session, save };
  };
  try {
    const { session, save } = await opened(bytes);
    const before = seen(session);
    edit(session, session.paragraphs('body')[0]!.paraId);
    expect(seen(session)).not.toBe(before);
    const saved = await save();
    if (same) expect(seen((await opened(saved)).session)).toBe(seen(session));
    const xml = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']!);
    return xml
      .slice(xml.indexOf('<w:body>') + '<w:body>'.length, xml.indexOf('Last'))
      .replace(/<w:p(?!.*<w:p).*$/, '');
  } finally {
    for (const session of open) session.destroy();
  }
}

describe('a line keeps what its text does not show', () => {
  const shown = (xml: string) => xml.replace(/<[^>]*>/g, '');
  for (const [name, line, mark] of cases)
    for (const way of waysFor(line))
      test(`${name}, ${way}`, async () => {
        const saved = await edited(line, way, (session, paraId) =>
          session.insertText({ story: 'body', paraId, offset: 1 }, 'X')
        );
        expect(saved.split(mark).length - 1).toBe(line.split(mark).length - 1);
        expect(lines(saved)).toEqual([`aXbc${shown(line)}jkl`, 'Next']);
        if (line.startsWith('<w:fldSimple')) expect(heldIn(saved)).toBe(heldIn(line));
      });

  const acts: Array<
    [string, (session: Session, paraId: string) => void, (line: string) => string[]]
  > = [
    [
      'Enter',
      (session, paraId) => session.splitParagraph({ story: 'body', paraId, offset: 2 }),
      (line) => ['ab', `c${line}jkl`, 'Next'],
    ],
    [
      'joining the next line',
      (session, paraId) => {
        const segments = session.storySegments('body');
        const line = segments.slice(
          0,
          segments.findIndex((segment) => segment.kind === 'pilcrow')
        );
        const length = line.map((segment) => (segment.kind === 'text' ? segment.text.length : 1));
        session.deleteRange({
          story: 'body',
          start: { paraId, offset: length.reduce((sum, width) => sum + width, 0) },
          end: { paraId: session.paragraphs('body')[1]!.paraId, offset: 0 },
        });
      },
      (line) => [`abc${line}jklNext`],
    ],
    [
      'bold',
      (session, paraId) =>
        session.formatRange(
          { story: 'body', start: { paraId, offset: 2 }, end: { paraId, offset: 4 } },
          { bold: true }
        ),
      (line) => [`abc${line}jkl`, 'Next'],
    ],
  ];
  const held: Array<[string, string, string]> = [
    ...cases.filter(([name]) => name.endsWith('in a simple field')),
    ['a field in a simple field', field(text('def') + NESTED), '"begin"'],
    ['a link in a simple field', field(link(text('def'))), '<w:hyperlink'],
    ['ruby text in a simple field', field(text('def') + RUBY), '<w:ruby>'],
    ['an emoji in a simple field', field(text('def') + EMOJI), '1F60A'],
  ];
  for (const [act, edit, expected] of acts)
    for (const [name, line, mark] of held)
      for (const way of waysFor(line))
        test(`${name}, after ${act}, ${way}`, async () => {
          const saved = await edited(line, way, edit);
          expect(heldIn(saved)).toContain(mark);
          expect(heldIn(saved)).toBe(heldIn(line));
          expect(lines(saved)).toEqual(expected(shown(line)));
          const bold = saved.match(/<w:b\/>(?:(?!<w:r>).)*?<w:t[^>]*>([^<]*)</g) ?? [];
          if (act === 'bold') expect(bold.join()).toContain('>c<');
        });

  const passage = `<w:permStart w:id="5" w:edGrp="everyone"/>${text('Ada')}<w:permEnd w:id="5"/>`;
  /** The first unit of the passage. */
  const inPassage = (session: Session) => {
    const units = session
      .storySegments('body')
      .flatMap((segment) => (segment.kind === 'text' ? [...segment.text] : [segment.kind]));
    return units.indexOf('A');
  };
  const besidePassage: Record<string, (session: Session, paraId: string) => void> = {
    bold: (session, paraId) => {
      const from = inPassage(session);
      const [start, end] = [from, from + 3].map((offset) => ({ paraId, offset }));
      session.formatRange({ story: 'body', start: start!, end: end! }, { bold: true });
    },
    'Enter in the passage': (session, paraId) =>
      session.splitParagraph({ story: 'body', paraId, offset: inPassage(session) + 1 }),
    'Enter at its end': (session, paraId) =>
      session.splitParagraph({ story: 'body', paraId, offset: inPassage(session) + 3 }),
    'joining the next line': acts[1]![1],
  };
  for (const [name, inner] of Object.entries({ 'a control': CONTROL, 'an emoji': EMOJI, 'ruby text': RUBY }))
    for (const [side, line, next] of [
      ['behind a passage', passage + link(inner), undefined],
      ['ahead of a passage', link(inner) + passage, undefined],
      ['in the line behind a passage', passage, link(inner) + text('Next')],
    ] as const)
      for (const [act, edit] of Object.entries(besidePassage))
        for (const way of ways)
          test(`${name} alone in a link ${side} stays out of it, after ${act}, ${way}`, async () => {
            const saved = await edited(line, way, edit, { next }, false);
            const [start, end] = ['<w:permStart', '<w:permEnd'].map((mark) => saved.split(mark));
            expect([start!.length, end!.length]).toEqual([2, 2]);
            const within = saved.slice(start![0]!.length, end![0]!.length);
            expect(within).not.toContain('<w:hyperlink');
          });

  for (const [name, inner] of Object.entries({ 'a control': CONTROL, 'an emoji': EMOJI, 'ruby text': RUBY }))
    for (const gone of [0, 2, 3])
      for (const way of ways)
        test(`${name} at the head of a locked line stays out of the passage it is joined to, over ${gone} lines, ${way}`, async () => {
          const [start, end] = passage.split(text('Ada'));
          const lost = ['One', 'Two', 'Three'].slice(0, gone).map((shown) => `<w:p>${text(shown)}</w:p>`);
          const between = [...lost.slice(0, 1), end, ...lost.slice(1)].join('');
          const join = (session: Session, paraId: string) => {
            const last = session.paragraphs('body')[gone + 1]!.paraId;
            const [from, to] = [{ paraId, offset: 9 }, { paraId: last, offset: 0 }];
            session.deleteRange({ story: 'body', start: from, end: to });
          };
          const next = link(inner) + text('Next');
          const saved = await edited(text('Ada'), way, join, { ahead: start, between, next });
          const within = saved.slice(saved.indexOf('<w:permStart')).split('<w:permEnd')[0];
          expect(within).toContain('Ada');
          expect(within).not.toContain('<w:hyperlink');
        });

  for (const way of ways)
    test(`a link in a simple field is not written into a suggested deletion, ${way}`, async () => {
      const saved = await edited(field(link(text('def'))), way, (session, paraId) => {
        const [start, end] = [3, 4].map((offset) => ({ paraId, offset }));
        session.deleteRange({ story: 'body', start: start!, end: end! }, { name: 'Bo', date: '2026-02-02T00:00:00Z' });
        session.insertText({ story: 'body', paraId, offset: 1 }, 'X');
      }, {}, false);
      const deleted = saved.match(/<w:del .*?<\/w:del>/g) ?? [];
      expect(deleted).toHaveLength(1);
      expect(deleted[0]).not.toMatch(/<w:t[ >]/);
    });

  test('an emoji goes with the words around it', async () => {
    const saved = await edited(around['a link']!(EMOJI), 'alone', (session, paraId) =>
      session.deleteRange({ story: 'body', start: { paraId, offset: 3 }, end: { paraId, offset: 9 } })
    );
    expect(saved).not.toContain('1F60A');
  });

  test('an emoji stays between the letters it stood between', async () => {
    const saved = await edited(around['a link']!(EMOJI), 'alone', (session, paraId) => {
      session.deleteRange({ story: 'body', start: { paraId, offset: 4 }, end: { paraId, offset: 5 } });
      session.insertText({ story: 'body', paraId, offset: 7 }, 'X');
    });
    expect(saved.replace(/<[^>]*>/g, '')).toBe('abcdf\u{1F60A}ghXijklNext');
  });
});

describe('a line that is all there is keeps it too', () => {
  const places: Array<[string, string, (line: string) => string]> = [
    ['in the document', 'body', (line) => line],
    [
      'in a cell',
      'body:t0:r0c0',
      (line) =>
        '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>' +
        `${line}</w:tc></w:tr></w:tbl><w:p/>`,
    ],
  ];
  for (const [place, story, body] of places)
    for (const [name, line, mark] of cases.filter(([, line]) => !/<w:(?:ins|del) /.test(line)))
      test(`${name}, ${place}`, async () => {
        const session = await createYrsSession({ clientId: 5 });
        try {
          session.openDocx(makeDocx(body(`<w:p>${text('abc')}${line}</w:p>`), '', NAMES), true);
          const { paraId } = session.paragraphs(story)[0]!;
          session.insertText({ story, paraId, offset: 1 }, 'X');
          const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
          const saved = unzipContainer(new Uint8Array(bytes))['word/document.xml'];
          const xml = new TextDecoder().decode(saved);
          expect(xml).toContain('aXbc');
          expect(xml.split(mark).length).toBe(line.split(mark).length);
        } finally {
          session.destroy();
        }
      });
});

describe('a line with a comment stays as it was opened when another one is edited', () => {
  const comment =
    '<w:comment w:id="1" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment>';
  const noted = `<w:commentRangeStart w:id="1"/>${text('noted')}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>`;
  const known = (name: string) => cases.find((one) => one[0] === name)![1];
  const both = known('a bookmark in a simple field') + known('an emoji in a link');
  const beside: Array<[string, string]> = [
    ...cases.map(([name, line]): [string, string] => [name, line]),
    ['a bookmark in a simple field beside an emoji in a link', both],
  ];
  for (const [name, line] of beside)
    for (const shared of [false, true])
      test(`${name}, ${shared ? 'in a shared document' : 'alone'}`, async () => {
        const content = text('abc') + line + noted;
        const bytes = makeDocx(`<w:p>${content}</w:p><w:p>${text('Next')}</w:p>`, comment, NAMES);
        const open: YrsSession[] = [];
        try {
          let session = await createYrsSession({ clientId: 5 });
          open.push(session);
          session.openDocx(bytes.slice(), true);
          if (shared) {
            const state = session.encodeStateAsUpdate();
            session = await createYrsSession({ clientId: 6 });
            open.push(session);
            session.openDocx(bytes.slice(), false);
            session.loadState(state);
          }
          const paraId = session.paragraphs('body')[1]!.paraId;
          session.insertText({ story: 'body', paraId, offset: 1 }, 'X');
          const saved = (await saveYrsDocx(session, { updateModifiedDate: false })).bytes;
          const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
          expect(xml).toContain(content);
          expect(xml).toContain('NXext');
        } finally {
          for (const session of open) session.destroy();
        }
      });
});
