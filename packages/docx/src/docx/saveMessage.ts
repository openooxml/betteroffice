// A save request as a Hyperfly message. saveMessage.json is written by the test of
// crates/docx-parse/src/serializer/save_message.rs from the Rust types.
import type { IRNode } from 'hyperfly';
import { EncodeError, pooledWriter, type PooledSchema } from 'hyperfly/pooled';
import type { RustParagraphIds } from './rustSaveFacade';
import wire from './saveMessage.json';
import { namesFields } from './schemaNames';

type Node<K extends IRNode['kind']> = Extract<IRNode, { kind: K }>;
const { schema, limits } = wire as unknown as { schema: PooledSchema & { ir: Node<'defs'> }; limits: Record<string, number> };
/**
 * A writer keeps the room of its largest message, so one that wrote more than this is let go. None is
 * kept while it writes, so one that an error stopped is not used again.
 */
const KEPT_BYTES = 2 ** 24;
let writer: ReturnType<typeof pooledWriter> | undefined;
let plansFields: ReturnType<typeof namesFields>;

export interface SaveRequest {
  headerEntries: readonly (readonly [string, unknown])[];
  footerEntries: readonly (readonly [string, unknown])[];
  relationshipEntries: readonly (readonly [string, unknown])[];
  paragraphIds?: RustParagraphIds;
}

/**
 * A message has no list of two types and no object that names its kind by its key: both get names.
 * What is no pair or names two kinds stays as it is, and the writer refuses it.
 */
const pairs = (list: readonly (readonly [unknown, unknown])[] | undefined) =>
  list?.map((pair) => (pair.length === 2 ? { $0: pair[0], $1: pair[1] } : pair));
function named(value: object) {
  const [[$is, $of] = [], ...others] = Object.entries(value);
  return others.length ? value : { $is, $of };
}
const stayed = <T extends { runs: { paragraph: object }[] }>(list: T[] | undefined) =>
  list?.map((units) => ({ ...units, runs: units.runs.map((run) => ({ ...run, paragraph: named(run.paragraph) })) }));

type ToldBreaks = { lines: readonly (readonly [unknown, unknown, unknown])[] };
const told = (breaks: ToldBreaks | undefined) =>
  breaks && { ...breaks, lines: breaks.lines.map((line) => (line.length === 3 ? { $0: line[0], $1: line[1], $2: line[2] } : line)) };

/** The plan in the forms of a message. */
export function paragraphPlan(ids: RustParagraphIds) {
  return {
    ...ids,
    patchedParts: ids.patchedParts?.map((part) => ({ ...part, paraIds: pairs(part.paraIds) })),
    touchedParts: ids.touchedParts?.map((part) => ({
      ...part,
      unedited: pairs(part.unedited),
      names: pairs((part as { names?: [string | null, unknown][] }).names),
      lines: part.lines && { ...part.lines, stayed: stayed(part.lines.stayed), edited: pairs(part.lines.edited) },
    })),
    pageNumbers: ids.pageNumbers && { ...ids.pageNumbers, paragraphs: pairs(ids.pageNumbers.paragraphs) },
    openedWatermarks: pairs((ids as { openedWatermarks?: [string, unknown][] }).openedWatermarks),
    openedFields: pairs((ids as { openedFields?: [string, unknown][] }).openedFields),
    splicedParts: ids.splicedParts?.map((part) => ({
      ...part,
      inserted: part.inserted?.map(named),
      replaced: pairs(part.replaced),
      stayed: stayed(part.stayed),
      breaks: told((part as { breaks?: ToldBreaks }).breaks),
    })),
  };
}

/** Whether the schema names every field of a plan, in which the engine lets nothing unknown pass. */
function isWhollyNamed(plan: object): boolean {
  plansFields ??= namesFields(typeOf(typeOf(schema.ir.root, 'request'), 'paragraphIds'), new Map(schema.ir.defs.map(({ name, type }) => [name, type])));
  return plansFields?.(plan) ?? true;
}
const typeOf = (struct: IRNode, name: string) => (struct as Node<'struct'>).fields.find((field) => field.name === name)!.type;

/**
 * The request as a message of its own memory. There is none, and `undefined` comes back, of what
 * only JSON takes, such as NaN or a boxed number in a caller's model, and of a plan that the
 * engine has to refuse for a field it does not know.
 */
export function writeSaveMessage(request: SaveRequest, ordinals?: object, fieldsInChanges = false): Uint8Array | undefined {
  const paragraphIds = request.paragraphIds && paragraphPlan(request.paragraphIds);
  if (paragraphIds && !isWhollyNamed(paragraphIds)) return undefined;
  const taken = writer ?? pooledWriter(schema, { limits, nullAsAbsent: true });
  writer = undefined;
  let bytes: Uint8Array | undefined;
  try {
    bytes = taken.write({
      request: {
        ...request,
        headerEntries: pairs(request.headerEntries),
        footerEntries: pairs(request.footerEntries),
        relationshipEntries: pairs(request.relationshipEntries),
        paragraphIds,
      },
      ordinals,
      fieldsInChanges,
    });
  } catch (error) {
    if (!(error instanceof EncodeError)) throw error;
  }
  if (bytes && bytes.length <= KEPT_BYTES) writer = taken;
  return bytes;
}
