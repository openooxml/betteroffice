import { describe, expect, test } from 'bun:test';

import {
  beside,
  cell,
  control,
  docx,
  held,
  KINDS,
  line,
  opened,
  place,
  run,
  table,
  TEXT,
  WAYS,
  xmlOf,
  type Opened,
} from './__fixtures__/textControls';
import { createYrsSession, type YrsSession } from './index';

const BOX =
  '<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>';
const COMMENT = {
  start: '<w:commentRangeStart w:id="1"/>',
  end: '<w:commentRangeEnd w:id="1"/>',
  reference: '<w:r><w:commentReference w:id="1"/></w:r>',
};
/** An emoji as Word writes it. */
const EMOJI =
  '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" Requires="w16se"><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/></mc:Choice><mc:Fallback><w:t>\u{1F600}</w:t></mc:Fallback></mc:AlternateContent></w:r>';
const SHARED = WAYS.filter((way) => way !== 'in the editor');

const range = (open: Opened, from: number, to: number) => {
  const { story, paraId } = place(open, 'title');
  return { story, start: { paraId, offset: from }, end: { paraId, offset: to } };
};
const comment = (open: Opened, from: number, to: number) => {
  const note = { type: 'paragraph', content: [{ type: 'run', content: [{ type: 'text', text: 'Note' }] }] };
  const session = open.session as YrsSession;
  session.addComment([range(open, from, to)], 'Ada', '2026-01-02T00:00:00Z', [note]);
};
/** The control, what stands right ahead of it and right behind it, and what it holds. */
function controlOf(xml: string, kind: string) {
  const start = xml.lastIndexOf('<w:sdt>', xml.indexOf(kind));
  const end = xml.indexOf('</w:sdt>', start) + '</w:sdt>'.length;
  const whole = xml.slice(start, end);
  const content = whole.slice(whole.indexOf('<w:sdtContent>'));
  return { ahead: xml.slice(0, start), content, behind: xml.slice(end) };
}
const words = (xml: string) =>
  [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map(([, text]) => text).join('');

/** What begins and what ends a link around a control. */
const LINK = {
  begin: /<w:r><w:fldChar w:fldCharType="begin"\/><\/w:r><w:r><w:instrText [^>]*> HYPERLINK &quot;https:\/\/example.org\/a&quot; (?:\\h )?<\/w:instrText><\/w:r><w:r><w:fldChar w:fldCharType="separate"\/><\/w:r>$/,
  end: '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
};
/** What the page has of the controls in a line of the body when a saved file is opened again. */
async function shown(file: Uint8Array): Promise<string> {
  const session = await createYrsSession({ clientId: 9 });
  try {
    session.openDocx(file.slice(), true);
    const segments = session.storySegments('body');
    return JSON.stringify(segments.filter((segment) => segment.kind === 'embed'));
  } finally {
    session.destroy();
  }
}

/** The words each comment of a saved file stands at, as the file is opened again. */
async function commented(file: Uint8Array): Promise<string[]> {
  const session = await createYrsSession({ clientId: 9 });
  try {
    session.openDocx(file.slice(), true);
    return session.listComments().map(({ id }) =>
      session
        .resolveComment(id)
        .map(({ story, start, end }) => {
          const text = session
            .storySegments(story)
            .map((segment) => (segment.kind === 'text' ? segment.text : '\uFFFC'));
          return text.join('').slice(start, end);
        })
        .join('|')
    );
  } finally {
    session.destroy();
  }
}

describe('a comment on a content control that holds text alone stands around the control', () => {
  const PLACES: Record<string, (held: string) => string> = {
    'on its own': (held) => beside() + held + beside(),
    'in a cell': (held) => beside() + table(cell(held + line(''))) + beside(),
    'in another control': (held) => beside() + control('', held + line('')) + beside(),
  };
  for (const [name, kind] of Object.entries({ ...KINDS, 'a check box': BOX }))
    for (const [where, put] of Object.entries(PLACES))
      for (const [part, from, to] of [
        ['all of it', 0, 5],
        ['some of it', 2, 4],
      ] as const)
        for (const way of SHARED)
          test(`${name}, ${where}, ${part}, ${way}`, async () => {
            const bytes = docx(put(control(kind, line(run('title')))));
            await opened(bytes, way, async (open) => {
              comment(open, from, to);
              const xml = xmlOf(await open.save());
              const { ahead, content, behind } = controlOf(xml, kind);
              expect(words(content)).toBe('title');
              expect(content).not.toContain('omment');
              expect(ahead).toMatch(/<w:commentRangeStart [^>]*>$/);
              expect(behind).toMatch(/^<w:commentRangeEnd [^>]*><w:r>.*?<w:commentReference [^>]*>/);
            });
          });

  for (const way of SHARED)
    test(`a control in a line, ${way}`, async () => {
      const bytes = docx(line(run('To ') + control(TEXT, run('title')) + run('.')) + beside());
      await opened(bytes, way, async (open) => {
        const session = open.session as YrsSession;
        const { paraId } = session.paragraphs('body')[0]!;
        const at = { story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 5 } };
        session.addComment([at], 'Ada', '2026-01-02T00:00:00Z', []);
        const { content } = controlOf(xmlOf(await open.save()), TEXT);
        expect(content).not.toContain('commentReference');
        expect(words(content)).toBe('title');
      });
    });

  for (const way of WAYS)
    test(`a file that has the comment in the control already, ${way}`, async () => {
      const { start, end, reference } = COMMENT;
      const inside = control(TEXT, line(`${run('ti')}${start}${run('tle')}${end}${reference}`));
      const bytes = docx(beside() + inside + beside() + line(run('last')), 'body', true);
      await opened(bytes, way, async (open) => {
        open.session.insertText({ ...place(open, 'last'), offset: 4 }, '!');
        const file = await open.save();
        const { ahead, content, behind } = controlOf(xmlOf(file), TEXT);
        expect(words(content)).toBe('title');
        expect(ahead.endsWith(start)).toBe(true);
        expect(behind.startsWith(end + reference)).toBe(true);
        const source = xmlOf(bytes);
        expect(ahead).toStartWith(source.slice(0, source.indexOf('<w:sdt>')));
      });
    });

  for (const way of SHARED) {
    const note = [{ type: 'paragraph', content: [{ type: 'run', content: [{ type: 'text', text: 'Note' }] }] }];
    const whole = (open: Opened, text: string) => {
      const { story, paraId } = place(open, text);
      // A control right ahead of a line counts as one unit of it.
      const session = open.session as YrsSession;
      const end = session.paragraphSpans(story).find((span) => span.paraId === paraId)!.length;
      return { story, start: { paraId, offset: end - text.length }, end: { paraId, offset: end } };
    };
    /** Whether the comment 1 begins ahead of the title and ends behind the subtitle. */
    const overBoth = (xml: string) => {
      const marks = [...xml.matchAll(/<w:commentRange(Start|End) w:id="1"\/>/g)];
      const [first, last] = [marks[0], marks.at(-1)!];
      const between = words(xml.slice(first.index, last.index));
      return first[1] === 'Start' && last[1] === 'End' && between === 'titlesubtitle';
    };
    const SUBTITLES = {
      'a line': line(run('subtitle')),
      'another control': control(TEXT, line(run('subtitle'))),
    };
    for (const [name, subtitle] of Object.entries(SUBTITLES))
      test(`of a title and ${name} below it is at both when the file is opened again, ${way}`, async () => {
        const bytes = docx(control(TEXT, line(run('title'))) + subtitle + line(run('last')));
        await opened(bytes, way, async (open) => {
          (open.session as YrsSession).addComment([whole(open, 'title'), whole(open, 'subtitle')], 'Ada', '2026-01-02T00:00:00Z', note);
          const file = await open.save();
          expect([overBoth(xmlOf(file)), (await commented(file)).length]).toEqual([true, 1]);
          await opened(file, 'alone', async (again) => {
            again.session.insertText({ ...place(again, 'last'), offset: 4 }, '!');
            const next = await again.save();
            expect([overBoth(xmlOf(next)), (await commented(next)).length]).toEqual([true, 1]);
          });
        });
      });

    test(`of a title and the line below it is kept beside one on a word of the title, ${way}`, async () => {
      const bytes = docx(control(TEXT, line(run('title'))) + line(run('subtitle')) + line(run('last')));
      await opened(bytes, way, async (open) => {
        const session = open.session as YrsSession;
        session.addComment([whole(open, 'title'), whole(open, 'subtitle')], 'Ada', '2026-01-02T00:00:00Z', note);
        comment(open, 1, 3);
        const file = await open.save();
        expect([overBoth(xmlOf(file)), (await commented(file)).length]).toEqual([true, 2]);
      });
    });

    test(`from the title into the next line stays in the title, ${way}`, async () => {
      const { start, end, reference } = COMMENT;
      const title = control(TEXT, line(start + run('title')));
      const bytes = docx(title + line(run('more') + end + reference) + line(run('last')), 'body', true);
      await opened(bytes, way, async (open) => {
        open.session.insertText({ ...place(open, 'last'), offset: 4 }, '!');
        const file = await open.save();
        expect(xmlOf(file)).toContain(title);
        expect(await commented(file)).toHaveLength(1);
      });
    });
  }

  test('is at the words of the control when the file is opened again, and the next save keeps it', async () => {
    const bytes = docx(beside() + control(TEXT, line(run('title'))) + beside() + line(run('last')));
    await opened(bytes, 'alone', async (open) => {
      comment(open, 2, 4);
      const file = await open.save();
      expect(await commented(file)).toHaveLength(1);
      await opened(file, 'alone', async (again) => {
        again.session.insertText({ ...place(again, 'last'), offset: 4 }, '!');
        const next = await again.save();
        expect(xmlOf(next).replace('last!', 'last')).toBe(xmlOf(file));
        expect(await commented(next)).toEqual(await commented(file));
      });
    });
  });
});

describe('a link on a content control that holds text alone', () => {
  const link = (open: Opened, from: number, to: number) =>
    (open.session as YrsSession).setHyperlink(range(open, from, to), { href: 'https://example.org/a' });

  for (const [name, kind] of Object.entries(KINDS))
    for (const way of SHARED) {
      test(`stands around the control when all of it is linked, ${name}, ${way}`, async () => {
        await opened(docx(beside() + control(kind, line(run('title'))) + beside()), way, async (open) => {
          link(open, 0, 5);
          const file = await open.save();
          const { ahead, content, behind } = controlOf(xmlOf(file), kind);
          expect(ahead).toMatch(LINK.begin);
          expect(behind).toStartWith(LINK.end);
          expect(await shown(file)).toContain('"text":"title"');
          expect(words(content)).toBe('title');
          expect(content).not.toContain('w:hyperlink');
        });
      });

      test(`stands around the control with a comment on a word of it, ${name}, ${way}`, async () => {
        await opened(docx(beside() + control(kind, line(run('title'))) + beside()), way, async (open) => {
          link(open, 0, 5);
          comment(open, 1, 3);
          const file = await open.save();
          const { ahead, content, behind } = controlOf(xmlOf(file), kind);
          expect(ahead).toMatch(LINK.begin);
          expect(ahead.replace(LINK.begin, '')).toMatch(/<w:commentRangeStart [^>]*>$/);
          expect(behind).toStartWith(`${LINK.end}<w:commentRangeEnd `);
          expect(words(content)).toBe('title');
          expect(content).not.toContain('w:hyperlink');
          expect(await commented(file)).toHaveLength(1);
        });
      });

      test(`stands around the control with a suggested word in it, ${name}, ${way}`, async () => {
        await opened(docx(beside() + control(kind, line(run('title'))) + beside()), way, async (open) => {
          const ada = { name: 'Ada', date: '2026-01-02T00:00:00Z' };
          open.session.insertText({ ...place(open, 'title'), offset: 5 }, ' new', ada);
          const { story, paraId } = place(open, 'title new');
          const all = { story, start: { paraId, offset: 0 }, end: { paraId, offset: 9 } };
          (open.session as YrsSession).setHyperlink(all, { href: 'https://example.org/a' });
          const { ahead, content, behind } = controlOf(xmlOf(await open.save()), kind);
          expect(ahead).toMatch(LINK.begin);
          expect(behind).toStartWith(LINK.end);
          expect(words(content)).toBe('title new');
          expect(content).toMatch(/<w:ins [^>]*w:author="Ada"/);
        });
      });

      test(`is its words when a part is linked, ${name}, ${way}`, async () => {
        await opened(docx(beside() + control(kind, line(run('title'))) + beside()), way, async (open) => {
          link(open, 2, 5);
          const xml = xmlOf(await open.save());
          expect(held(xml.slice(xml.indexOf(kind)))).toEqual(['title']);
          expect(xml).not.toContain('<w:hyperlink');
        });
      });
    }
});

for (const way of WAYS)
  test(`a picture stands behind the control in the deletion it stood in, ${way}`, async () => {
    const change = 'w:id="5" w:author="Ada" w:date="2026-01-02T00:00:00Z"';
    const deleted = `<w:del ${change}><w:r><w:pict/></w:r></w:del>`;
    const bytes = docx(beside() + control(TEXT, line(run('title') + deleted)) + line(run('last')));
    await opened(bytes, way, async (open) => {
      open.session.insertText({ ...place(open, 'last'), offset: 4 }, '!');
      const { content, behind } = controlOf(xmlOf(await open.save()), TEXT);
      expect(words(content)).toBe('title');
      expect(behind).toStartWith(`${deleted}</w:p>`);
    });
  });

for (const way of WAYS)
  test(`an emoji with a letter to fall back to is that letter, ${way}`, async () => {
    const title = control(TEXT, line(run('title ') + EMOJI + run(' end')));
    await opened(docx(beside() + title + line(run('last'))), way, async (open) => {
      open.session.insertText({ ...place(open, 'last'), offset: 4 }, '!');
      const { content } = controlOf(xmlOf(await open.save()), TEXT);
      expect(words(content)).toBe('title \u{1F600} end');
      expect(content).not.toContain('AlternateContent');
    });
  });

test('a control with its text and nothing else is saved as it was opened', async () => {
  const { start, end, reference } = COMMENT;
  const fine = [
    control(TEXT, line(run('one'), '<w:pPr><w:jc w:val="center"/></w:pPr>')),
    line(start + control(TEXT, run('two')) + end + reference),
    `<w:bookmarkStart w:id="7" w:name="here"/>${control(KINDS['a date'], line(run('three')))}<w:bookmarkEnd w:id="7"/>`,
    control(BOX, line(EMOJI)),
    control(BOX, line('<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>')),
  ].join('');
  const bytes = docx(beside() + fine + beside() + line(run('last')), 'body', true);
  for (const way of WAYS)
    await opened(bytes, way, async (open) => {
      open.session.insertText({ ...place(open, 'last'), offset: 4 }, '!');
      expect(xmlOf(await open.save()).replace('last!', 'last')).toBe(xmlOf(bytes));
    });
});
