import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { applyClipboardFragment, readClipboardSlice } from './clipboardFragment';
import { createYrsSession, saveYrsDocx, type YrsLoc, type YrsSession, type YrsStoryRange } from './index';

const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', path)));
beforeAll(async () => {
  await preloadEditWasm(wasm('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
}, 30_000);

const ADA = { name: 'Ada', date: '2026-01-01T00:00:00Z' }, BEN = { name: 'Ben', date: '2026-01-02T00:00:00Z' };

/** One letter a unit, `/` a line end, `[` and `]` a bookmark, `1` a table, `2` a page break, `3` a control around a line. */
const SCENES = ['ab/n1Seed/cd/', 'abc/n1S[ee]d/e/', 'ab1cd/ef/', 'ab/n2Seed/cd/', 'ab/n3Seed/cd/', 'a[bc]/n3Seed/cd/', 'n1Seed/', 'abc/1xy/m2no/p/', 'ab/c1d3ef/gh/', 'ab//n1/cd/', 'ab/m1Se/n1ed/cd/', 'abc/2xy/n1Seed/', 'abc/1xy/n1Seed/'];
const KINDS: Record<string, string> = { 1: 'table', 2: 'pageBreak', 3: 'blockSdt' };
const isBlock = (unit: string) => unit in KINDS;

function file(lines: string): Uint8Array<ArrayBuffer> {
  const run = (text: string) => text === '[' ? '<w:bookmarkStart w:id="1" w:name="mark"/>' : text === ']' ? '<w:bookmarkEnd w:id="1"/>' : `<w:r><w:t>${text}</w:t></w:r>`;
  const body = lines.split('/').slice(0, -1).map((line) => `<w:p>${(line.match(/[[\]]|[^[\]]+/g) ?? []).map(run).join('')}</w:p>`).join('');
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/document.xml', toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr/></w:body></w:document>`)],
  ])));
}

/** A table as `insertTable` makes one. */
let table: Record<string, unknown> | undefined;
async function tablePayload(): Promise<Record<string, unknown>> {
  if (table) return table;
  const donor = await createYrsSession({ clientId: 99 });
  donor.openDocx(file('a/'), true);
  donor.insertTable({ story: 'body', paraId: donor.paragraphSpans('body')[0]!.paraId, offset: 0 }, 1, 1);
  const segment = donor.storySegments('body').find((each) => each.kind === 'embed') as { payload: Record<string, unknown> };
  donor.destroy();
  return table = segment.payload;
}

/** Two people in the document of `scene`, its blocks stored where they stand there (`odd`) or in front of their line. */
async function two(scene: string, odd: boolean) {
  const source = file(scene.replace(/\d/g, ''));
  const people = [await createYrsSession({ clientId: 1001 }), await createYrsSession({ clientId: 2001 })] as const;
  const [ada, ben] = people;
  ada.openDocx(source, true);
  let start = 0, count = 0;
  const payload = await tablePayload();
  for (const line of scene.replace(/[[\]]/g, '').split('/').slice(0, -1)) {
    const inFront = [...line].filter(isBlock).join('') + [...line].filter((unit) => !isBlock(unit)).join('');
    [...odd ? line : inFront].forEach((unit, at) => {
      if (!isBlock(unit)) return;
      const story = `body:x${++count}`;
      if (unit !== '2') ada.createStory(story, 'in');
      const rows = (payload.rows as { cells: Record<string, unknown>[] }[]).map((row) => ({ ...row, cells: row.cells.map((cell) => ({ ...cell, story })) }));
      const held = unit === '1' ? { ...payload, rows } : unit === '3' ? { story, sdtType: 'richText' } : {};
      ada.applyRawOps('body', [{ op: 'insertEmbed', index: start + at, kind: KINDS[unit]!, payload: held } as never]);
    });
    start += line.length + 1;
  }
  ben.loadState(ada.encodeState());
  return { people, source };
}

type Document = Awaited<ReturnType<typeof two>>;
const meet = ({ people: [ada, ben] }: Document) => {
  ben.applyUpdate(ada.encodeStateAsUpdate(ben.encodeStateVector()));
  ada.applyUpdate(ben.encodeStateAsUpdate(ada.encodeStateVector()));
};

/** Everything a reader of the document finds in it, unit by unit, every name replaced by when it first comes up. */
function seen(session: YrsSession): string[] {
  const names = new Map<string, string>();
  const known = new Set([...session.storyIds().filter((id) => id !== 'body'), ...session.listRevisions().map(({ revisionId }) => revisionId)]);
  const word = (value: unknown): string => JSON.stringify(value, (key, each) => {
    if (each && typeof each === 'object' && !Array.isArray(each)) return Object.fromEntries(Object.entries(each as object).filter(([, held]) => held != null).sort(([a], [b]) => a < b ? -1 : 1));
    if (typeof each !== 'string' || !(known.has(each) || /id$/i.test(key) && /\d/.test(each) || /^[\dA-F]{8}$/.test(each))) return each;
    if (!names.has(each)) names.set(each, `#${names.size + 1}`);
    return names.get(each);
  }) ?? 'undefined';
  const all: string[] = [], stories = ['body'];
  for (const story of stories) {
    all.push(`== ${word({ storyId: story })}`);
    for (const segment of session.storySegments(story)) {
      if (segment.kind === 'text') { for (const letter of segment.text) all.push(`${letter} ${word(segment.attributes)}`); continue; }
      all.push(`${segment.kind === 'pilcrow' ? '/' : '#'} ${word(segment)}`);
      if (segment.kind === 'embed') JSON.stringify(segment.payload, (key, value) => { if (key === 'story' && !stories.includes(value)) stories.push(value); return value; });
    }
    for (const span of session.paragraphSpans(story)) all.push(`line ${word(span)}`);
  }
  for (const comment of session.listComments()) all.push(`comment ${word(comment)} at ${word(session.resolveComment(comment.id))}`);
  for (const revision of session.listRevisions()) all.push(`suggestion ${word(revision)}`);
  for (const mark of session.resolveRawMarks()) all.push(`mark ${word(mark)}`);
  for (const match of session.searchText('e')) all.push(`found ${word(match)}`);
  // What cannot be laid out opens for nobody.
  all.push(`${session.yrsBlocksForStory('body').length} blocks`);
  return all;
}

const story = 'body';
type Spot = [line: number, offset: number];
type Act = { who: 0 | 1; name: string; picks: number[] };
/** What an act is done with: places are picked from the document as both read it. */
function hands(session: YrsSession, picks: number[]) {
  let next = 0;
  const pick = (below: number) => picks[next++ % picks.length]! % Math.max(1, below);
  const lines = session.paragraphSpans(story);
  const leading = (line: number) => {
    const own = session.paragraphSegments(story, lines[line]!.paraId) ?? [];
    return own.filter((segment) => segment.kind === 'embed' && Object.values(KINDS).includes(segment.embedKind)).length;
  };
  const loc = ([line, offset]: Spot): YrsLoc => ({ story, paraId: lines[line]!.paraId, offset });
  const spot = (): Spot => { const line = pick(lines.length); return [line, pick(2) ? pick(lines[line]!.length + 1) : pick(3) % (lines[line]!.length + 1)]; };
  const over = ([a, b]: [Spot, Spot]): YrsStoryRange => { const [start, end] = a[0] < b[0] || a[0] === b[0] && a[1] <= b[1] ? [loc(a), loc(b)] : [loc(b), loc(a)]; return { story, start, end } as YrsStoryRange; };
  const range = (): YrsStoryRange => {
    const from = spot(), way = pick(4);
    if (way === 0) return over([[from[0], 0], from[0] + 1 < lines.length ? [from[0] + 1, 0] : [from[0], lines[from[0]]!.length]]);
    if (way === 1) return over([from, spot()]);
    return over([from, [from[0], Math.min(lines[from[0]]!.length, from[1] + 1 + pick(3))]]);
  };
  const target = () => { const { start, end } = range(); return { kind: 'range', story, start: { paraId: start.paraId, offset: start.offset }, end: { paraId: end.paraId, offset: end.offset }, view: 'accepted' }; };
  const by = () => pick(2) ? [ADA, BEN][pick(2)]! : undefined;
  /** Where a line may end: in a line that holds a block only in front of everything, since a line end takes along what is stored behind it. */
  const ending = (): Spot => { const at = spot(); return leading(at[0]) > 0 ? [at[0], 0] : at; };
  /** Where a block may go in such a line: between its blocks, since behind a letter it ends the line there. */
  const between = (): Spot => { const at = spot(), blocks = leading(at[0]); return blocks > 0 ? [at[0], pick(blocks + 1)] : at; };
  const all = () => over([[0, 0], [lines.length - 1, lines.at(-1)!.length]]);
  return { session, all, pick, lines, loc, spot, range, target, by, ending, between, over, leading };
}
type Hands = ReturnType<typeof hands>;
const program = ({ session }: Hands, steps: unknown[]) => {
  const { outcome, status, failures, refusals } = session.applyEdits({ expectVersion: session.version(), steps } as never) as unknown as Record<string, unknown>;
  const text = JSON.stringify({ outcome, status, failures, refusals });
  if (/fail|refus/i.test(text)) throw new Error(text.replace(/"(paraId|story|id)":"[^"]*"/g, ''));
};
const decide = (kind: 'acceptChange' | 'rejectChange') => (h: Hands) => {
  const all = h.session.listRevisions();
  if (h.pick(3) === 0) { h.session[kind](h.range() as never); return; }
  if (!all.length) return;
  h.session[kind]({ revisionId: all[h.pick(all.length)]!.revisionId });
};
const marked = (h: Hands) => h.pick(2) ? { suggest: { author: 'Ada', date: ADA.date } } : {};
let copied: unknown;
const ACTS: Record<string, (h: Hands) => unknown> = {
  type: (h) => h.session.insertText(h.loc(h.spot()), 'xyz'.slice(h.pick(3)), h.by()),
  'delete': (h) => h.session.deleteRange(h.range(), h.by()),
  'suggest to delete': (h) => h.session.deleteRange(h.range(), ADA),
  'suggest to delete a line': (h) => { const line = h.pick(Math.max(1, h.lines.length - 1)); return h.session.deleteRange(h.over([[line, 0], line + 1 < h.lines.length ? [line + 1, 0] : [line, h.lines[line]!.length]]), ADA); },
  'type over': (h) => h.session.replaceRange(h.range(), 'q', h.by()),
  'end a line': (h) => h.session.splitParagraph(h.loc(h.ending()), h.by()),
  'join lines': (h) => h.session.mergeParagraphs(story, h.lines[h.pick(h.lines.length)]!.paraId, h.by()),
  bold: (h) => h.session.toggleMark(h.range(), { type: 'bold' } as never, h.by()),
  link: (h) => h.session.setHyperlink(h.range(), { href: 'https://example.com/' }, h.by()),
  centre: (h) => h.session.setParagraphAttrs(h.range(), { alignment: 'center' } as never, h.by()),
  'put in a table': (h) => h.session.insertTable(h.loc(h.between()), 1, 1, h.by()),
  'put in a page break': (h) => h.session.insertPageBreak(h.loc(h.between())),
  'put in a picture': (h) => h.session.insertImage(h.loc(h.spot()), { src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', widthEmu: 381000, heightEmu: 190500 }, h.by()),
  comment: (h) => h.session.addComment([h.range()], 'Ada', ADA.date, 'said'),
  'move a comment': (h) => { const all = h.session.listComments(); if (all.length) h.session.setCommentRanges(all[h.pick(all.length)]!.id, [h.range()]); },
  accept: decide('acceptChange'),
  'accept everything': (h) => h.session.acceptChange(h.all()),
  'reject everything': (h) => h.session.rejectChange(h.all()),
  reject: decide('rejectChange'),
  'paragraphs by a program': (h) => { const line = h.pick(h.lines.length); program(h, [{ op: 'insertParagraphs', target: { story, paraId: h.lines[line]!.paraId }, at: h.leading(line) > 0 || h.pick(2) ? 'end' : 'start', paragraphs: [['', 'new'], ['new'], [''], ['one', ''], ['', '']][h.pick(5)]!.map((text) => ({ text })), ...marked(h) }]); },
  'text by a program': (h) => program(h, [{ ...(h.pick(2) ? { op: 'replaceText' } : { op: 'insertText', at: 'end' }), target: h.target(), text: 'r', ...marked(h) }]),
  'paragraphs deleted by a program': (h) => { const line = h.pick(h.lines.length); program(h, [{ op: 'deleteParagraphs', story, firstParaId: h.lines[line]!.paraId, lastParaId: h.lines[Math.min(h.lines.length - 1, line + h.pick(2))]!.paraId, ...marked(h) }]); },
  copy: (h) => {
    const unit = ({ paraId, offset }: { paraId: string; offset: number }) => { const line = h.lines.findIndex((each) => each.paraId === paraId); return h.lines.slice(0, line).reduce((sum, { length }) => sum + length + 1, 0) + offset; };
    const { start, end } = h.range() as never, slice = readClipboardSlice(h.session as never, { story, from: unit(start), to: unit(end) }); copied = structuredClone((slice as { fragment?: unknown })?.fragment ?? null); return JSON.stringify(slice); },
  paste: (h) => {
    const at = h.spot(), lines = [['P'], ['P', 'Q'], ['P', '', 'Q'], ['', 'Q']][h.pick(4)]!, given = (copied && h.pick(2) ? copied : { paragraphs: lines.map((text) => ({ text })) }) as { paragraphs: { text: string }[] };
    return applyClipboardFragment(h.session as never, h.over([at, at]), (h.leading(at[0]) > 0 ? { paragraphs: [{ text: given.paragraphs[0]!.text }] } : given) as never, h.by());
  },
  'delete a table': (h) => { if (h.session.tablePayload(story, 0)) h.session.deleteTable({ story, tableIndex: 0 }, h.by()); },
  undo: (h) => h.session.undo(),
  redo: (h) => h.session.redo(),
};

const inWords = (error: unknown) => String((error as Error)?.message ?? error).replace(/[\dA-F]{8}|\d{3,}[\w:-]*|body:[\w:-]+/g, '#');
function perform(document: Document, { who, name, picks }: Act): string {
  const session = document.people[who];
  session.addUndoBoundary();
  try { ACTS[name]!(hands(session, picks)); return 'done'; } catch (error) { return inWords(error); }
}

/** What holds in every document, so it says nothing about the order (a strike that an Undo leaves or takes is not seen here either): a place kept by a letter that is gone may be in front of the blocks of
    its line or behind them, and who takes back an edit that somebody else wrote into may leave a suggestion on the units around or not. */
function known(all: string[], undone: boolean): string {
  let at = 0, blocks = true;
  const behind = new Map<number, number>();
  for (const line of all.slice(1, all.findIndex((each, index) => index > 0 && each.startsWith('line ')))) {
    blocks = line.startsWith('#') && (blocks || all[at]![0] === '/');
    behind.set(at++, blocks ? 1 : 0);
  }
  const moved = (from: number): number => behind.get(from) ? moved(from + 1) : from;
  return all.filter((line) => !undone || !line.startsWith('suggestion')).map((line) => undone ? line.replace(/"(ins|del)":\{[^}]*\},?/g, '').replace(/#\d+/g, '#').replace(/,\}/g, '}') : line)
    .map((line) => line.startsWith('comment ') ? line.replace(/"(start|end)":(\d+)/g, (_, key, place) => `"${key}":${moved(Number(place))}`) : line).join('\n');
}

/** What a person reads: the letters with their look and the blocks, without the names and what hangs on them. */
const letters = (all: string[]) => all.slice(0, all.findIndex((line) => line.startsWith('line '))).map((line) => `${line[0]}${['ins', 'del', 'bold', 'hyperlink'].filter((key) => line.includes(`"${key}":`)).join()}`).join(' ');
/** The acts that did something in some course: one that fails alike in both says nothing. */
const did = new Set<string>();

/** The first thing that differs between the document and its healthy twin after `acts`, or nothing. */
async function differs(scene: string, acts: Act[], apart: boolean): Promise<string | null> {
  const [odd, healthy] = [await two(scene, true), await two(scene, false)];
  const undone = acts.some(({ name }) => name === 'undo' || name === 'redo') && new Set(acts.map(({ who }) => who)).size > 1;
  // Once the two differ in what may go either way, the next act is no longer the same one in both: from then on
  // only what holds for the odd document alone is asked.
  let parted = false;
  const compare = (when: string): string | null => {
    // A document in order that nobody can open any more says nothing about this one.
    try { healthy.people.forEach(seen); } catch { return 'END'; }
    const [mine, theirs] = odd.people.map((person) => { try { return letters(seen(person)); } catch (error) { return `SHUT: ${inWords(error)}`; } }) as [string, string];
    if (mine.startsWith('SHUT') || mine !== theirs) return `${when}: one person reads\n  ${mine}\n  the other\n  ${theirs}`;
    if (apart && parted) return null;
    for (const person of [0, 1] as const) {
      let [got, wanted] = [odd, healthy].map(({ people }) => { try { return seen(people[person]); } catch (error) { return [`SHUT: ${inWords(error)}`]; } }) as [string[], string[]];
      // What is written at one place at one moment may go either way: nothing of it may be missing.
      parted ||= got.join('\n') !== wanted.join('\n');
      if (apart && !got[0]!.startsWith('SHUT')) [got, wanted] = [got, wanted].map((all) => all.slice(0, all.findIndex((line) => line.startsWith('line '))).map((line) => line.slice(0, 2)).sort()) as [string[], string[]];
      const at = wanted.findIndex((line, index) => line !== got[index]);
      if ((at >= 0 || got.length !== wanted.length) && known(got, undone) === known(wanted, undone)) continue;
      const text = (all: string[]) => all.slice(1, all.findIndex((line, index) => index > 0 && line.startsWith('line '))).map((line) => line[0]).join('');
      if (at >= 0 || got.length !== wanted.length) return `${when}, person ${person}: reads ${text(got)} and not ${text(wanted)}\n  got    ${got[at < 0 ? wanted.length : at]}\n  wanted ${wanted[at] ?? 'nothing'}`;
    }
    return null;
  };
  try {
    const first = compare('before anything');
    if (first) return first;
    for (const [index, act] of acts.entries()) {
      copied = copied && structuredClone(copied);
      const kept = copied;
      const wanted = perform(healthy, act), after = copied;
      copied = kept;
      const got = perform(odd, act);
      const label = `after ${index + 1}, ${act.name} by ${act.who}`;
      if (got === 'done') did.add(act.name);
      if (!parted && got !== wanted) return `${label}: ${got} and not ${wanted}`;
      if (!parted && act.name === 'copy' && JSON.stringify(copied) !== JSON.stringify(after)) return `${label}: copied ${JSON.stringify(copied)} and not ${JSON.stringify(after)}`;
      if (!apart || index % 2) { meet(odd); meet(healthy); const found = compare(label); if (found) return found === 'END' ? null : found; }
    }
    if (apart) return null;
    // By who edited it, and by somebody who opens the document.
    const files = await Promise.all([odd, healthy].map(async ({ people, source }) => {
      const reader = await createYrsSession({ clientId: 3001 });
      try {
        reader.openDocx(source, false);
        reader.loadState(people[0].encodeState());
        const saved = [];
        for (const session of [people[0], reader]) saved.push(new TextDecoder().decode(unzipContainer(new Uint8Array((await saveYrsDocx(session)).bytes))['word/document.xml']));
        // Names differ from one document to the next, and where a run is cut says nothing.
        return saved.map((xml) => xml.replace(/ (w14:paraId|w14:textId|w:rsid\w*|w:id|w:date)="[^"]*"/g, '').replace(/<\/w:(t|delText)><\/w:r><w:r>(<w:rPr>.*?<\/w:rPr>)?<w:\1[^>]*>/g, ''));
      } finally { reader.destroy(); }
    }));
    for (const [by, expected] of files[1]!.entries()) {
      const saved = files[0]![by]!, at = [...expected].findIndex((letter, index) => letter !== saved[index]) >>> 0;
      if (saved !== expected) return `the file by ${by ? 'a reader' : 'who edited it'}: ${saved.slice(Math.max(0, at - 60), at + 160)}\n  wanted ${expected.slice(Math.max(0, at - 60), at + 160)}`;
    }
    return null;
  } finally { copied = undefined; for (const { people } of [odd, healthy]) people.forEach((session) => session.destroy()); }
}

/** The shortest course that still differs. */
async function shortest(scene: string, acts: Act[], apart: boolean): Promise<[Act[], string]> {
  let found = (await differs(scene, acts, apart))!;
  for (let at = acts.length - 1; at >= 0; at--) {
    const less = acts.filter((_, index) => index !== at), still = await differs(scene, less, apart).catch((error) => `broke: ${inWords(error)}`);
    if (still) { acts = less; found = still; }
  }
  return [acts, found];
}

test.each([false, true])('a line whose block is stored behind text is edited like any other (at one moment: %p)', async (apart) => {
  const first = Number(process.env.SEED ?? 20270102), courses = Number(process.env.COURSES ?? 100), length = Number(process.env.ACTS ?? 8), names = Object.keys(ACTS), red: string[] = [];
  for (let count = 0; count < courses; count++) {
    let seed = first + count * 7919;
    const pick = (below: number) => { seed = (Math.imul(seed, 1103515245) + 12345) >>> 0; return (seed >>> 8) % below; };
    const scene = SCENES[pick(SCENES.length)]!;
    const acts = Array.from({ length: 1 + pick(length) }, (): Act => ({ who: pick(2) as 0 | 1, name: names[pick(names.length)]!, picks: Array.from({ length: 12 }, () => pick(5040)) }));
    if (!await differs(scene, acts, apart)) continue;
    const [less, what] = await shortest(scene, acts, apart);
    red.push(`Seed ${first + count * 7919}, ${scene}: ${JSON.stringify(less.map(({ who, name, picks }) => [name, who, ...picks]))}\n${what}`);
  }
  expect(red).toEqual([]);
  expect(names.filter((name) => !did.has(name))).toEqual([]);
}, 120_000);

test.each(['acceptChange', 'rejectChange'] as const)('%s of everything, where the one block behind text goes as well', async (decision) => {
  const scene = decision === 'acceptChange' ? 'abc/2xy/n1Seed/' : 'abc/2xy/Seed/', both = [await two(scene, true), await two(scene, false)], steps: [string[], string[]] = [[], []];
  try {
    for (const [twin, each] of both.entries()) {
      const { people: [ada, ben] } = each, at = (line: number, offset: number): YrsLoc => ({ story, paraId: ada.paragraphSpans(story)[line]!.paraId, offset });
      const all = () => ({ story, start: at(0, 0), end: at(ada.paragraphSpans(story).length - 1, ada.paragraphSpans(story).at(-1)!.length) });
      // Struck out, or put in as a suggestion: the line above a break, and the table that stands behind a letter.
      if (decision === 'acceptChange') {
        ben.deleteTable({ story, tableIndex: 0 }, BEN);
        ada.deleteRange({ story, start: at(0, 0), end: at(1, 0) }, ADA);
      } else {
        ben.insertTable(at(2, 0), 1, 1, BEN);
        if (twin) meet(each);
        ada.insertText(at(2, twin), 'n');
        ada.splitParagraph(at(1, 0), ADA);
        ada.insertText(at(1, 0), 'new', ADA);
      }
      meet(each);
      for (const turn of [() => ada[decision](all()), () => ada.undo(), () => ada.redo()]) {
        ada.addUndoBoundary();
        turn();
        meet(each);
        expect(seen(ben)).toEqual(seen(ada));
        // Whether a strike of two people comes back with an Undo is another matter in every document.
        steps[twin]!.push(letters(seen(ben)).replace(/[^#/a-zA-Z]|ins|del/g, ''));
      }
    }
    expect(steps[0]).toEqual(steps[1]!);
    expect(steps[0]).toEqual(decision === 'acceptChange' ? ['#xy/nSeed/', 'abc/#xy/#nSeed/', '#xy/nSeed/'] : ['abc/#xy/nSeed/', 'abc/new/#xy/#nSeed/', 'abc/#xy/nSeed/']);
  } finally { for (const { people } of both) people.forEach((session) => session.destroy()); }
});

test('a table that goes gives its look to no other block', async () => {
  for (const scene of ['n12Seed/', 'n1Seed/2x/', 'ab1c2d/']) for (const look of ['link', 'strike'] as const) for (const odd of [true, false]) {
    const each = await two(scene, odd), { people: [ada, ben] } = each, at = (offset: number): YrsLoc => ({ story, paraId: ada.paragraphSpans(story)[0]!.paraId, offset });
    try {
      const where = { story, start: at(0), end: at(ada.paragraphSpans(story)[0]!.length) };
      if (look === 'link') ada.setHyperlink(where, { href: 'https://example.com/' }); else ada.deleteRange(where, ADA);
      meet(each);
      ben.insertPageBreak(at(1));
      meet(each);
      const before = letters(seen(ada)).split(' ').slice(1);
      ben.deleteTable({ story, tableIndex: 0 });
      meet(each);
      expect({ scene, look, odd, text: letters(seen(ada)).split(' ').slice(1) }).toEqual({ scene, look, odd, text: before.slice(1) });
    } finally { each.people.forEach((session) => session.destroy()); }
  }
});
