import { unzipContainer } from '../docx/wasm';
import type { BlockContent, Document, Paragraph } from '../types/document';
import type { DocxParagraphSavePlan } from './paragraphIdentity';
import type { YrsSession } from './index';
import { flowTokens, projectedSessionKey } from './yrsToDocument';

interface Breaks {
  page: number;
  column: number;
}

const same = (left: Breaks, right: Breaks): boolean => left.page === right.page && left.column === right.column;
const plus = (left: Breaks, right: Breaks): Breaks => ({ page: left.page + right.page, column: left.column + right.column });
const minus = (left: Breaks, right: Breaks): Breaks => ({ page: left.page - right.page, column: left.column - right.column });
const count = (tokens: readonly string[]): Breaks =>
  ({ page: tokens.filter((token) => token === 'page').length, column: tokens.filter((token) => token === 'column').length });

/** The page and column breaks anywhere in `value`. */
function breaksIn(value: unknown, found: Breaks = { page: 0, column: 0 }): Breaks {
  if (Array.isArray(value)) for (const entry of value) breaksIn(entry, found);
  else if (value && typeof value === 'object' && !ArrayBuffer.isView(value)) {
    const { type, breakType } = value as { type?: unknown; breakType?: unknown };
    if (type === 'break' && (breakType === 'page' || breakType === 'column')) found[breakType] += 1;
    else for (const entry of Object.values(value)) breaksIn(entry, found);
  }
  return found;
}

interface StoryLine {
  key: string;
  /** Whether a page break opens it. That one is a property, which Enter copies. */
  opens: boolean;
  /** The breaks between it and the line before: what that one holds behind its words, and the column breaks that open this one. */
  front: Breaks;
}

/** The lines of the body story in order, and one without a key for what stands behind the last. */
function storyLines(session: YrsSession, opened: ReadonlySet<string>): StoryLine[] {
  const lines: StoryLine[] = [];
  let front: Breaks = { page: 0, column: 0 };
  for (const segment of session.storySegments('body')) {
    if (segment.kind === 'embed' && segment.embedKind === 'pageBreak') front.page += 1;
    if (segment.kind === 'embed' && segment.embedKind === 'columnBreak') front.column += 1;
    if (segment.kind !== 'pilcrow') continue;
    lines.push({ key: segment.paraId, opens: segment.properties.pageBreakBeforeRun === true && opened.has(segment.paraId), front });
    front = { page: 0, column: 0 };
  }
  return [...lines, { key: '', opens: false, front }];
}

/** Where the story holds the breaks of a paragraph as it was opened. */
function places(order: string): { opens: boolean; front: Breaks; behind: Breaks } {
  const tokens = order.split(' ');
  const words = tokens.includes('visible');
  const first = words ? Number(tokens[0] !== 'visible') : tokens.lastIndexOf('column') + 1;
  const opens = words && tokens[0] === 'page';
  return { opens, front: count(opens ? [] : tokens.slice(0, first)), behind: count(tokens.slice(first)) };
}

/**
 * The document does not know the place of each break and holds one it does not know in front of the next line, or at
 * the end of the last. `stand` are the lines nobody edited whose own breaks nobody touched and that got none: their
 * source is right. `twice` is how many breaks the document holds in front of a line that stand in the one before.
 */
function untouched(
  lines: readonly StoryLine[], sources: ReadonlyMap<string, string>, written: ReadonlyMap<string, string>, edited: ReadonlySet<string>
): { stand: Set<string>; twice: Map<string, number> } {
  const stand = new Set<string>();
  const twice = new Map<string, number>();
  const none: Breaks = { page: 0, column: 0 };
  let front = lines[0]!.front;
  let before = none;
  for (const [index, line] of lines.slice(0, -1).entries()) {
    const next = lines[index + 1]!;
    const own = places(sources.get(line.key) ?? '');
    const behind = minus(next.front, places(sources.get(next.key) ?? '').front);
    const held = minus(count((written.get(line.key) ?? '').split(' ')), plus(front, { page: Number(line.opens), column: 0 }));
    const keeps = sources.has(line.key) && !edited.has(line.key) && own.opens === line.opens
      && behind.page >= own.behind.page && behind.column >= own.behind.column;
    const moved = keeps ? minus(own.behind, held) : none;
    const some = Math.max(moved.page, 0) + Math.max(moved.column, 0);
    if (some > 0 && next.key !== '') twice.set(next.key, some);
    const placed = ` ${written.get(line.key)}`.endsWith(` ${sources.get(line.key)}`);
    if (keeps && (!placed || same(front, plus(before, own.front)))) stand.add(line.key);
    before = moved;
    front = minus(next.front, held);
  }
  return { stand, twice };
}

/**
 * Whether every break of a paragraph is an ordinary one. One that came in a change leaves a break without a mark
 * behind when the change is rejected, and the story does not tell it from one that stands.
 */
function ownBreaks(block: BlockContent): boolean {
  if (block.type !== 'paragraph') return true;
  return same(breaksIn(block.content), breaksIn(block.content.filter(({ type }) => type === 'run')));
}

/** Where the breaks of a paragraph stand between what else it shows. */
const order = ({ content }: Paragraph): string =>
  flowTokens(content).filter((token, index, all) => token !== 'visible' || all[index - 1] !== 'visible').join(' ');

function partXml(file: ArrayBuffer, part: string): string {
  const bytes = unzipContainer(new Uint8Array(file))[part];
  return bytes ? new TextDecoder().decode(bytes) : '';
}

function xmlBreaks(xml: string): Breaks {
  const count = (kind: string) => xml.match(new RegExp(`<w:br\\b[^>]*\\bw:type="${kind}"`, 'g'))?.length ?? 0;
  return { page: count('page'), column: count('column') };
}

/** What a line written anew can do without: runs are put together, Word finds two marks again, notes show nothing. */
const SPARE = /^<\/?(?:w:(?:r|t|delText|instrText|rPr|pPr|proofErr|lastRenderedPageBreak)[\s/>]|w:br\b[^>]*\bw:type=["'](?:page|column)|!--|\?)/;
const SPARE_SETTING = /^(?:w:rsid\w*|w14:textId|xml:space)$/;
const TAG = /<!--[^]*?-->|<\?[^]*?\?>|<\/?[\w.:-](?:[^>"']|"[^"]*"|'[^']*')*>/g;
const EMPTY = /<([\w.:-]+)((?:[^>"'/]|"[^"]*"|'[^']*')*)><\/\1>/g;

/** `tag` with its settings in one order. One without a prefix means something in a drawing and nothing in Word's own elements. */
function plainTag(tag: string): string {
  const name = /^<\/?[\w.:-]+/.exec(tag)![0];
  const settings = Array.from(tag.slice(name.length).matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g), ([, key, double, single]) => ({ key: key!, value: double ?? single }));
  return [name, ...settings.filter(({ key }) => !SPARE_SETTING.test(key) && (key.includes(':') || !/^<\/?w:/.test(name)))
    .map(({ key, value }) => `${key}="${value}"`).sort()].join(' ');
}

/** What a paragraph holds, in its order: each letter and each element, with the formatting of its run. */
function held(paragraph: string): Array<{ what: string; formatting: ReadonlySet<string> }> {
  const units: Array<{ what: string; formatting: ReadonlySet<string> }> = [];
  const xml = paragraph.replace(/<!\[CDATA\[([^]*?)\]\]>/g, (_, text: string) => text.replace(/&/g, '&amp;').replace(/</g, '&lt;')).replace(EMPTY, '<$1$2/>');
  let formatting = new Set<string>();
  let run = 0;
  let mark = 0;
  let at = 0;
  let before = '';
  for (const { 0: tag, index } of xml.matchAll(TAG)) {
    const text = xml.slice(at, index).replace(/&quot;/g, '"').replace(/&apos;/g, "'");
    if (text.trim() !== '' || /^<(?:w:(?:t|delText|instrText)|m:t)[\s>]/.test(before)) for (const what of text) units.push({ what, formatting });
    at = index + tag.length;
    before = tag;
    const opens = !tag.endsWith('/>');
    if (/^<\/?w:r[\s>]/.test(tag)) formatting = new Set();
    if (/^<\/?w:pPr[\s>]/.test(tag) && opens) mark += tag[1] === '/' ? -1 : 1;
    if (/^<\/?w:rPr[\s>]/.test(tag) && opens && mark === 0) run += tag[1] === '/' ? -1 : 1;
    if (SPARE.test(tag)) continue;
    if (run > 0) formatting.add(plainTag(tag));
    else units.push({ what: plainTag(tag), formatting });
  }
  return units;
}

/** The words of each paragraph of `xml` with the page and column breaks between them, in the order the paragraphs open. */
function shown(xml: string): string[] {
  return xml.split(/(?=<w:p[\s/>])/).slice(1).map((paragraph) => paragraph.replace(/<w:br\b[^>]*\bw:type="(page|column)"[^>]*>/g, '\n$1\n')
    .replace(/<w:(?:br|cr|tab)\/>/g, '\t').replace(/<[^>]*>/g, '').replace(/&quot;/g, '"').replace(/&apos;/g, "'"));
}

/** Whether `xml` shows each of `lines`, as often as they name it. */
function shows(xml: string, lines: readonly string[]): boolean {
  const found = new Map<string, number>();
  for (const line of lines.length ? shown(xml) : []) found.set(line, (found.get(line) ?? 0) + 1);
  return lines.every((line) => {
    const left = found.get(line) ?? 0;
    found.set(line, left - 1);
    return left > 0;
  });
}

/** Whether the paragraph `next` holds all that `xml` does. The formatting of a line break hardly shows. */
function keepsParagraph(xml: string, next: string): boolean {
  if (xml === next) return true;
  const [before, after] = [held(xml), held(next)];
  return before.length === after.length && before.every(({ what, formatting }, index) =>
    what === after[index]!.what && (/^<w:br\b/.test(what) || [...formatting].every((entry) => after[index]!.formatting.has(entry))));
}

/** Whether `next` keeps what each paragraph of `xml` holds. The document does not know all a line can hold. */
function keepsAll(xml: string, next: string): boolean {
  const [before, after] = [xml, next].map((part) => part.replace(/<w:p\b([^>]*)\/>/g, '<w:p$1></w:p>').split('</w:p>'));
  return before!.length === after!.length && before!.every((paragraph, index) => keepsParagraph(paragraph, after![index]!));
}

export interface WrittenAnew {
  /** The paragraphs the plan keeps as their source although their breaks are others now. */
  paragraphs: readonly number[];
  /** By session key, how many breaks at the front of a paragraph stand in the source of the one before it. */
  twice: ReadonlyMap<string, number>;
}

/**
 * What of `part` to write anew for its breaks, whether a saved file has as many breaks as `document`, and whether the
 * `next` one, written so, is better than that one. Undefined where nothing differs, null where it cannot be said, as
 * where `document` does not hold every break of the story: the source of a paragraph is then the better account.
 */
export function savedBreaks(
  session: YrsSession, document: Document, source: Readonly<Document> | null | undefined, plan: DocxParagraphSavePlan, part: string, file: ArrayBuffer
): WrittenAnew & { holds: (saved: ArrayBuffer) => boolean; better: (next: ArrayBuffer, saved: ArrayBuffer) => boolean } | null | undefined {
  const entry = plan.splicedParts?.find((spliced) => spliced.part.replace(/^\//, '') === part);
  const opened = source?.package.document.content;
  if (!entry || !opened) return undefined;
  if (!opened.every(ownBreaks)) return null;
  const sources = new Map<number, string>();
  for (const block of opened) {
    if (block.type === 'paragraph' && block.sourceOrdinal !== undefined) sources.set(block.sourceOrdinal, order(block));
  }
  const content = document.package.document.content;
  const written = new Map<string, string>();
  const behindBlock = new Set<string>();
  for (const [index, block] of content.entries()) {
    const key = block.type === 'paragraph' ? projectedSessionKey(block) ?? block.paraId : undefined;
    if (!key || block.type !== 'paragraph') continue;
    written.set(key, order(block));
    if (index > 0 && content[index - 1]!.type !== 'paragraph') behindBlock.add(key);
  }
  // One of which only the formatting changed is written from its source too.
  const changed = new Set(entry.changed.filter((ordinal) => !entry.formatOnly?.includes(ordinal)));
  const differs = entry.paragraphs.filter(([ordinal, key]) =>
    sources.has(ordinal) && written.has(key) && written.get(key) !== sources.get(ordinal) && !changed.has(ordinal));
  if (differs.length === 0) return undefined;
  const lines = storyLines(session, new Set(entry.paragraphs.map(([, key]) => key)));
  const opening = new Map(entry.paragraphs.flatMap(([ordinal, key]) => sources.has(ordinal) ? [[key, sources.get(ordinal)!]] : []));
  const edited = new Set(entry.paragraphs.flatMap(([ordinal, key]) => changed.has(ordinal) ? [key] : []));
  const { stand, twice } = untouched(lines, opening, written, edited);
  const paragraphs = differs.flatMap(([ordinal, key]) => stand.has(key) ? [] : [ordinal]);
  // The document can hold a break behind the table it stood in front of.
  const opens = (held: string | undefined) => /^(?:page|column)/.test(held ?? '');
  if (entry.paragraphs.some(([ordinal, key]) => behindBlock.has(key) && !twice.has(key) && opens(written.get(key)) && !opens(sources.get(ordinal)))) return null;
  // Those in a table stay out of it: the document does not hold each of them, and no line there is written again.
  const openedXml = partXml(file, part);
  const [was, model, now] = [xmlBreaks(openedXml), ...[opened, content].map((blocks) => breaksIn(blocks.filter(({ type }) => type === 'paragraph')))] as [Breaks, Breaks, Breaks];
  const story = lines.reduce((all, { opens, front }) => plus(all, { page: front.page + Number(opens), column: front.column }), { page: 0, column: 0 });
  if (!same(story, now)) return null;
  const wanted = { page: was.page - model.page + now.page, column: was.column - model.column + now.column };
  const off = (saved: ArrayBuffer) => {
    const { page, column } = minus(xmlBreaks(partXml(saved, part)), wanted);
    return Math.abs(page) + Math.abs(column);
  };
  // Where a line cannot be written by itself, the whole body comes from the document, which does not know these breaks.
  const standing = (): string[] => {
    const lines = shown(openedXml);
    return entry.paragraphs.flatMap(([ordinal, key]) => stand.has(key) && /page|column/.test(sources.get(ordinal)!) ? [lines[ordinal] ?? ''] : []);
  };
  return {
    paragraphs, twice, holds: (saved) => off(saved) === 0,
    better: (next, saved) => off(next) < off(saved) && keepsAll(partXml(saved, part), partXml(next, part)) && shows(partXml(next, part), standing()),
  };
}
