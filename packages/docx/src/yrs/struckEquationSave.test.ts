import { afterEach, describe, expect, test } from 'bun:test';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { openedAsSet, readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const text = (shown: string) => `<w:r><w:t xml:space="preserve">${shown}</w:t></w:r>`;
const struck = (shown: string) => text(shown).replaceAll('w:t', 'w:delText');
const EQUATION = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>5</m:t></m:r></m:oMath>';
const change = (name: string, inner: string) => `<w:${name} w:id="5" w:author="Ada" w:date="2026-01-01T00:00:00Z">${inner}</w:${name}>`;
/** A change that holds an equation, and the decision that leaves its words as text. */
const LINES: [name: string, line: string, decision: 'acceptChange' | 'rejectChange'][] = [
  ['a deletion', change('del', struck('in ') + EQUATION + struck(' on')), 'rejectChange'],
  ['an insertion', change('ins', text('in ') + EQUATION + text(' on')), 'acceptChange'],
  ['text moved away', change('moveFrom', struck('in ') + EQUATION + struck(' on')), 'rejectChange'],
];
const sessions: { destroy(): void }[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

async function opened(bytes: Uint8Array, alone: boolean): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: 7 });
  sessions.push(session);
  if (alone) readFieldsInChanges!(true);
  try {
    openedAsSet(session).openDocx(bytes.slice(), true);
  } finally {
    if (alone) readFieldsInChanges!(false);
  }
  return session;
}

function decide(session: YrsSession, decision: 'acceptChange' | 'rejectChange') {
  for (let [next] = session.listRevisions(); next; [next] = session.listRevisions()) session[decision]({ revisionId: next.revisionId });
}

function strike(session: YrsSession, from: number, to: number, name: string) {
  const { paraId } = session.paragraphs('body')[0]!;
  session.deleteRange({ story: 'body', start: { paraId, offset: from }, end: { paraId, offset: to } }, { name, date: '2026-01-02T00:00:00Z' });
}

/** The changes and links around each equation of `line`, or around the words "in ", from the outside in, with the author of a change. */
function around(line: string, what: 'equation' | 'words' = 'equation'): string[][] {
  const open: string[] = [], found: string[][] = [];
  for (const [tag, end, name] of line.matchAll(/<(\/?)((?:w:(?:ins|del|moveFrom|moveTo|hyperlink)|m:oMath)(?=[ >])|w:(?:t|delText)[^>]*>(?=in ))[^>]*>?/g)) {
    if (/^w:(?:t|delText)[ >]/.test(name!)) {
      if (what === 'words') found.push([...open]);
    } else if (end) open.pop();
    else {
      if (name === 'm:oMath' && what === 'equation') found.push([...open]);
      open.push([name!.slice(2), /w:author="(\w+)"/.exec(tag)?.[1]].filter(Boolean).join(' '));
    }
  }
  return found;
}

/** The first line of the saved file: its letters, `=` for the equation, and who struck what in brackets; and how many equations the whole file holds. */
async function saved(session: YrsSession) {
  const bytes = new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  const line = xml.match(/<w:p[ >].*?<\/w:p>/s)![0];
  const shown = line
    .replace(/<m:oMath.*?<\/m:oMath>/gs, (equation) => /<w:del [^>]*>/.test(equation) ? `${/<w:del [^>]*>/.exec(equation)![0]}#</w:del>` : '=')
    .replace(/<w:del [^>]*w:author="(\w+)"[^>]*>/g, '[$1: ')
    .replaceAll('</w:del>', ']')
    .replace(/<[^>]+>/g, '')
    // A deletion ends ahead of an equation it is written in, and goes on behind it.
    .replace(/\[(\w+): ([^[\]]*)\]\[\1: #\]/g, '[$1: $2#]')
    .replace(/\[(\w+): ([^[\]]*#)\]\[\1: /g, '[$1: $2')
    .replaceAll('#', '=');
  return { bytes, line: shown, around: around(line), words: around(line, 'words'), equations: xml.match(/<m:oMath[ >]/g)?.length ?? 0 };
}

const WAYS = [['alone', true], ['in a shared document', false]] as const;
/** The width of the equation: one person alone is shown it, and its deletion is written inside it. */
const widthOf = (alone: boolean) => (alone ? 1 : 0);
describe('an equation in a change goes with the words around it', () => {
  for (const [way, alone] of WAYS) for (const [name, line, decision] of LINES) for (const author of ['Bob', 'Ada'])
    (alone && !readFieldsInChanges ? test.skip : test)(`in ${name} that was decided and is struck by ${author}, ${way}`, async () => {
      const session = await opened(makeDocx(`<w:p>${text('ab ')}${line}${text(' cd')}</w:p><w:p>${text('Last')}</w:p>`), alone);
      decide(session, decision);
      expect((await saved(session)).line).toBe('ab in = on cd');
      strike(session, 0, 'ab in  on cd'.length + widthOf(alone), author);
      const { bytes, line: written, around } = await saved(session);
      expect(written).toBe(`[${author}: ab in = on cd]`);
      expect(around).toEqual([alone ? [] : [`del ${author}`]]);
      for (const [last, left] of [['rejectChange', 'ab in = on cd'], ['acceptChange', '']] as const) {
        const again = await opened(bytes, alone);
        decide(again, last);
        expect((await saved(again)).line).toBe(left);
      }
    });

  for (const [way, alone] of WAYS) for (const [side, from, to, expected] of [
    ['ahead of', 0, 6, '[Bob: ab in ]= on cd'],
    ['behind', 6, 12, 'ab in =[Bob:  on cd]'],
  ] as const)
    (alone && !readFieldsInChanges ? test.skip : test)(`and stays where only the words ${side} it are struck, ${way}`, async () => {
      const session = await opened(makeDocx(`<w:p>${text('ab ')}${LINES[0]![1]}${text(' cd')}</w:p><w:p>${text('Last')}</w:p>`), alone);
      decide(session, 'rejectChange');
      const ahead = side === 'behind' ? widthOf(alone) : 0;
      strike(session, from + ahead, to + ahead, 'Bob');
      const { bytes, line } = await saved(session);
      expect(line).toBe(expected);
      const again = await opened(bytes, alone);
      decide(again, 'acceptChange');
      expect((await saved(again)).line).toBe(expected.replace(/\[.*\]/, ''));
    });

  const link = (inner: string) => `<w:hyperlink w:anchor="a">${inner}</w:hyperlink>`;
  for (const [way, alone] of WAYS) for (const [place, line, holder] of [
    ['an insertion nobody decided', LINES[1]![1], 'ins Ada'],
    ['a deletion nobody decided', LINES[0]![1], 'del Ada'],
    ['an insertion in a link', link(LINES[1]![1]), 'hyperlink'],
  ] as const)
    (alone && !readFieldsInChanges ? test.skip : test)(`once, in all that holds the words beside it: ${place}, ${way}`, async () => {
      const session = await opened(makeDocx(`<w:p>${text('ab ')}${line}${text(' cd')}</w:p><w:p>${text('Last')}</w:p>`), alone);
      // An equation in a link is shown to nobody.
      const shown = alone && holder !== 'hyperlink';
      strike(session, 0, session.paragraphs('body')[0]!.text.length + widthOf(shown), 'Bob');
      const { around, words, line: written } = await saved(session);
      expect(words).toHaveLength(1);
      expect(words[0]).toContain(holder);
      if (shown) expect([around, written]).toEqual([[holder === 'del Ada' ? [] : [holder]], holder === 'del Ada' ? '[Bob: ab ][Ada: in = on][Bob:  cd]' : '[Bob: ab ][Bob: in = on][Bob:  cd]']);
      else expect(around).toEqual(words);
    });

  const old = `<w:del w:id="6" w:author="Bob" w:date="2026-01-01T00:00:00Z">${struck('old')}</w:del>`;
  /** What stands in the line, what is done to it once its insertions are accepted or as it is, the line then, the line with everything rejected and accepted, and all three for one person alone where they differ. `own` is the width of the equation. */
  const EDGES: [name: string, line: string, accept: boolean, run: (session: YrsSession, own: number) => unknown, now: string, rejected: string, accepted: string, alone?: [now: string, rejected: string, accepted: string]][] = [
    ['the letter behind it deleted, a deletion ahead of its insertion', text('ab ') + old + change('ins', `${EQUATION}${text(' new')}`) + text(' cd'), false,
      (session, own) => remove(session, 6 + own, 7 + own), 'ab [Bob: old]=new cd', 'ab old cd', 'ab =new cd'],
    ['the letter ahead of it deleted, a deletion behind its insertion', text('ab ') + change('ins', `${text('new ')}${EQUATION}`) + old + text(' cd'), false,
      (session) => remove(session, 6, 7), 'ab new=[Bob: old] cd', 'ab old cd', 'ab new= cd'],
    ['last in its line, the word ahead of it struck', text('ab ') + change('ins', `${text('we see that ')}${EQUATION}`), true,
      (session) => strike(session, 10, 15, 'Bob'), 'ab we see [Bob: that ]=', 'ab we see that =', 'ab we see ='],
    ['first in its line, the word behind it struck', change('ins', `${EQUATION}${text(' is known')}`) + text(' here'), true,
      (session, own) => strike(session, own, 3 + own, 'Bob'), '=[Bob:  is] known here', '= is known here', '= known here'],
    ['last in its line, the whole line struck', text('ab ') + change('ins', `${text('we see that ')}${EQUATION}`), true,
      (session, own) => strike(session, 0, 15 + own, 'Bob'), '[Bob: ab we see that =]', 'ab we see that =', ''],
    ['first in its line, the whole line struck', change('ins', `${EQUATION}${text(' is known')}`) + text(' here'), true,
      (session, own) => strike(session, 0, 14 + own, 'Bob'), '[Bob: = is known here]', '= is known here', ''],
    ['the letter behind it gone for good, the word ahead of it struck', text('ab ') + LINES[1]![1] + text(' cd'), true,
      (session, own) => [remove(session, 6 + own, 7 + own), strike(session, 3, 6, 'Bob')], 'ab [Bob: in ]=on cd', 'ab in =on cd', 'ab =on cd'],
    ['a letter typed where it stands, struck with the words ahead of it', text('ab ') + LINES[1]![1] + text(' cd'), true,
      (session, own) => [session.insertText(here(session, 6 + own), 'Z'), strike(session, 0, 7 + own, 'Bob')], '[Bob: ab in ]=[Bob: Z] on cd', 'ab in =Z on cd', '= on cd', ['[Bob: ab in =Z] on cd', 'ab in =Z on cd', ' on cd']],
    ['a letter typed where it stands, the whole line struck', text('ab ') + LINES[1]![1] + text(' cd'), true,
      (session, own) => [session.insertText(here(session, 6 + own), 'Z'), strike(session, 0, 13 + own, 'Bob')], '[Bob: ab in =Z on cd]', 'ab in =Z on cd', ''],
    ['a letter typed where it stands, struck with the words behind it', text('ab ') + LINES[1]![1] + text(' cd'), true,
      (session, own) => [session.insertText(here(session, 6 + own), 'Z'), strike(session, 6 + own, 13 + own, 'Bob')], 'ab in =[Bob: Z on cd]', 'ab in =Z on cd', 'ab in ='],
    ['the words ahead of it struck, then its line split where it stands', text('ab ') + LINES[1]![1] + text(' cd'), true,
      (session, own) => [strike(session, 0, 6, 'Bob'), session.splitParagraph(here(session, 6 + own))], '[Bob: ab in ]=', 'ab in =', '='],
    ['the words behind it struck, then its line split where it stands', text('ab ') + LINES[1]![1] + text(' cd'), true,
      (session, own) => [strike(session, 6 + own, 12 + own, 'Bob'), session.splitParagraph(here(session, 6 + own))], 'ab in =', 'ab in =', 'ab in ='],
    ['the whole line struck, then split where it stands', text('ab ') + LINES[1]![1] + text(' cd'), true,
      (session, own) => [strike(session, 0, 12 + own, 'Bob'), session.splitParagraph(here(session, 6 + own))], '[Bob: ab in =]', 'ab in =', ''],
    ['its line split where it stands, the first half struck', text('ab ') + LINES[1]![1] + text(' cd'), true,
      (session, own) => [session.splitParagraph(here(session, 6 + own)), strike(session, 0, 6, 'Bob')], '[Bob: ab in ]=', 'ab in =', '='],
    ['the next line joined behind it, its own words struck', text('ab ') + change('ins', `${text('we see that ')}${EQUATION}`), true,
      (session, own) => [join(session, own), strike(session, 0, 15, 'Bob')], '[Bob: ab we see that ]=Last', 'ab we see that =Last', '=Last'],
    ['the next line joined behind it, both struck', text('ab ') + change('ins', `${text('we see that ')}${EQUATION}`), true,
      (session, own) => [join(session, own), strike(session, 0, 19 + own, 'Bob')], '[Bob: ab we see that =Last]', 'ab we see that =Last', ''],
    ['the letter behind it gone for good, the whole line struck', text('ab ') + LINES[1]![1] + text(' cd'), true,
      (session, own) => [remove(session, 6 + own, 7 + own), strike(session, 0, 11 + own, 'Bob')], '[Bob: ab in ]=[Bob: on cd]', 'ab in =on cd', '=', ['[Bob: ab in =on cd]', 'ab in =on cd', '']],
  ];
  const join = (session: YrsSession, own: number) => {
    const [first, second] = session.paragraphs('body');
    session.deleteRange({ story: 'body', start: { paraId: first!.paraId, offset: first!.text.length + own }, end: { paraId: second!.paraId, offset: 0 } });
  };
  const here = (session: YrsSession, offset: number) => ({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset });
  const remove = (session: YrsSession, from: number, to: number) => {
    const { paraId } = session.paragraphs('body')[0]!;
    session.deleteRange({ story: 'body', start: { paraId, offset: from }, end: { paraId, offset: to } });
  };
  for (const [way, alone] of WAYS) for (const [name, line, accept, run, now, rejected, accepted, own] of EDGES)
    (alone && !readFieldsInChanges ? test.skip : test)(`with ${name}, ${way}`, async () => {
      const session = await opened(makeDocx(`<w:p>${line}</w:p><w:p>${text('Last')}</w:p>`), alone);
      if (accept) session.acceptChange({ revisionId: '5' });
      run(session, widthOf(alone));
      const [struck, kept, left] = alone && own ? own : [now, rejected, accepted];
      const { bytes, line: written, equations } = await saved(session);
      expect([written, equations]).toEqual([struck, 1]);
      for (const [last, expected] of [['rejectChange', kept], ['acceptChange', left]] as const) {
        const again = await opened(bytes, alone);
        decide(again, last);
        const { line, equations } = await saved(again);
        expect([line, equations]).toEqual([expected, expected.includes('=') ? 1 : 0]);
      }
    });

  const hidden = `<w:del w:id="6" w:author="Cy" w:date="2026-01-01T00:00:00Z">${struck('x')}</w:del>`;
  test('beside something else nobody is shown, at the end of a struck line in a shared document', async () => {
    const session = await opened(makeDocx(`<w:p>${text('ab ')}${change('ins', `${text('see ')}${hidden}${EQUATION}`)}</w:p><w:p>${text('Last')}</w:p>`), false);
    session.acceptChange({ revisionId: '5' });
    strike(session, 0, 'ab see '.length, 'Bob');
    expect((await saved(session)).line).toBe('[Bob: ab see ][Cy: x]=');
  });

  const START = '<w:commentRangeStart w:id="9"/>', END = '<w:commentRangeEnd w:id="9"/><w:r><w:commentReference w:id="9"/></w:r>';
  // The mark of a comment in the line is a place of its own.
  for (const [name, line, length, expected] of [
    ['behind it, something else hidden ahead of it', text('ab ') + change('ins', text('see ') + hidden + EQUATION) + START + text(' cd') + END, 10, '[Bob: ab see ][Cy: x]=[Bob:  cd]'],
    ['ahead of it, something else hidden behind it', text('ab ') + START + change('ins', EQUATION + hidden + text(' see')) + text(' cd') + END, 10, '[Bob: ab ]=[Cy: x][Bob:  see cd]'],
    ['on both sides, something else hidden ahead of it', text('ab ') + START + change('ins', text('see ') + hidden + EQUATION) + END + text(' cd'), 11, '[Bob: ab ][Bob: see ][Cy: x]=[Bob:  cd]'],
    ['behind it, nothing else hidden', text('ab ') + change('ins', text('see ') + EQUATION) + START + text(' cd') + END, 10, '[Bob: ab see =][Bob:  cd]'],
  ] as const)
    test(`with everything hidden in the line kept where the mark of a comment stands ${name}, in a shared document`, async () => {
      const comment = `<w:comment w:id="9" w:author="Dee" w:date="2026-01-01T00:00:00Z" w:initials="D"><w:p>${text('Note')}</w:p></w:comment>`;
      const session = await opened(makeDocx(`<w:p>${line}</w:p><w:p>${text('Last')}</w:p>`, comment), false);
      session.acceptChange({ revisionId: '5' });
      strike(session, 0, length, 'Bob');
      expect((await saved(session)).line).toBe(expected);
    });

  test('behind the end of a passage only some may edit, where the words in it are struck in a shared document', async () => {
    const passage = `<w:permStart w:id="9" w:edGrp="everyone"/>${text('mine ')}${change('ins', `${text('too ')}<w:permEnd w:id="9"/>${EQUATION}`)}`;
    const session = await opened(makeDocx(`<w:p>${passage}</w:p><w:p>${text('Last')}</w:p>`), false);
    session.acceptChange({ revisionId: '5' });
    strike(session, 0, 'mine too '.length, 'Bob');
    expect((await saved(session)).around).toEqual([[]]);
  });
});
