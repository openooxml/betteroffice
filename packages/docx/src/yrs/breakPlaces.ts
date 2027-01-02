import type { BlockContent, BreakContent, Document, Paragraph, ParagraphContent } from '../types/document';
import type { DocxParagraphSavePlan } from './paragraphIdentity';
import { flowBreaks, projectedSessionKey, withFlowBreaks } from './yrsToDocument';

type SplicedPart = NonNullable<DocxParagraphSavePlan['splicedParts']>[number];

type ToldBreaks = { lines: readonly unknown[] };

/** What the plan tells of the breaks of each line of `part` that is kept as its source. */
export function toldBreaks(part: SplicedPart): { breaks?: ToldBreaks } {
  const { breaks } = part as SplicedPart & { breaks?: ToldBreaks };
  return breaks === undefined ? {} : { breaks };
}

/** The breaks of the body and of the edited controls in it. None or null: there is none to tell of. Empty: there are or were some, and the plan cannot say which is which. */
type TellsBreaks = { breakPlaces?: readonly Told[] | null };

/** Whether the plan cannot say where the breaks belong: the shared document was filled from another version of the file. */
export function breaksUntold(plan: DocxParagraphSavePlan): boolean {
  return (plan as DocxParagraphSavePlan & TellsBreaks).breakPlaces?.length === 0;
}

type Kind = 'page' | 'column';

/**
 * A break, the line it stands in, how many units of it before, and from and to which other places it could
 * stand as well. One that `opens` its line is a setting of it, which the document does not always write; one without a
 * line is no longer there.
 */
type Told = [kind: Kind | 'opens', line: string, place: [at: number, from: number, to: number]];

/**
 * By session key, the content of each paragraph of the body of `document` and its controls that holds a break of
 * another line, lacks one of its own or has one elsewhere. The document holds a break whose place it does not know in
 * front of the next line, the plan says where each belongs. None where the plan does not know.
 */
export function breaksInTheirPlaces(document: Document, plan: DocxParagraphSavePlan): Map<string, ParagraphContent[]> {
  const { breakPlaces } = plan as DocxParagraphSavePlan & TellsBreaks;
  if (!breakPlaces?.length) return new Map();
  const byLine = new Map<string, Array<[number, Told]>>();
  for (const entry of breakPlaces.entries()) {
    const [, [, line]] = entry;
    byLine.set(line, [...(byLine.get(line) ?? []), entry]);
  }
  return new Map(inTheirPlaces(document.package.document.content, byLine));
}

/** The same for the lines of `story` and of the controls in it, by what is told of each line. A break never leaves its story. */
function inTheirPlaces(story: readonly BlockContent[], byLine: ReadonlyMap<string, Array<[number, Told]>>): Array<[string, ParagraphContent[]]> {
  const controls = story.flatMap((block) => block.type === 'blockSdt' ? inTheirPlaces(block.content, byLine) : []);
  const paragraphs = new Map<string, Paragraph>();
  const held = new Map<string, ReturnType<typeof flowBreaks>>();
  for (const block of story) {
    const line = block.type === 'paragraph' ? projectedSessionKey(block) ?? block.paraId : undefined;
    if (block.type !== 'paragraph' || !line) continue;
    paragraphs.set(line, block);
    const found = flowBreaks(block.content);
    if (found.length > 0) held.set(line, found);
  }

  const here = [...paragraphs.keys()].flatMap((line) => byLine.get(line) ?? []).sort(([left], [right]) => left - right);
  if (here.length === 0) return controls;

  // One of another line is moved for each break that the document does not hold in a place of its own.
  const own = new Set<BreakContent>();
  const away = here.map(([, told]) => told).filter(([kind, line, [, from, to]]) => {
    const found = held.get(line)?.find(({ entry, at }) =>
      !own.has(entry) && entry.breakType === (kind === 'opens' ? 'page' : kind) && at >= from && at <= to);
    if (found) own.add(found.entry);
    return !found && kind !== 'opens';
  });
  const spare = { page: [] as Array<[string, BreakContent]>, column: [] as Array<[string, BreakContent]> };
  for (const [line, found] of held) for (const { entry } of found) if (!own.has(entry)) spare[entry.breakType as Kind].push([line, entry]);
  const lines = new Map<string, { goes: Set<BreakContent>; comes: Array<{ kind: Kind; at: number }> }>();
  const of = (line: string) => {
    const found = lines.get(line) ?? { goes: new Set(), comes: [] };
    lines.set(line, found);
    return found;
  };
  const moved = { page: 0, column: 0 };
  for (const [told, line, [at]] of away) {
    const kind = told as Kind;
    const from = spare[kind][moved[kind]++];
    if (from) of(from[0]).goes.add(from[1]);
    of(line).comes.push({ kind, at });
  }
  return [...controls, ...[...lines].map(([line, { goes, comes }]): [string, ParagraphContent[]] =>
    [line, withFlowBreaks(paragraphs.get(line)!.content, goes, comes)])];
}
