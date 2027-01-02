// What every message between the engine and this package has in common; crates/pptx-edit/src/messages.rs is its
// other end.
import { pooledReader, pooledWriter, type PooledSchema } from 'hyperfly/pooled';
import { messageRefusal, type MessageNode } from '../../../../shared/messageRefusal';
import limits from './messageLimits.json';

type Schema = PooledSchema & { ir: MessageNode };

/** A schema from its JSON text, which is parsed when the first message needs it. */
export function schemaOf(text: string): () => Schema {
  let schema: Schema | undefined;
  return () => (schema ??= JSON.parse(text) as Schema);
}

/** Reads one kind of answer. The reader is compiled for the first one that comes. */
export function answerReader<T>(schema: string): (message: Uint8Array) => T {
  let read: ((message: Uint8Array) => T) | undefined;
  return (message) => (read ??= pooledReader<T>(schemaOf(schema)(), { limits }))(message);
}

/** A writer keeps the room of its largest message, so one that wrote more than this is let go. */
const KEPT_BYTES = 2 ** 20;

/**
 * What the JSON text of `value` holds: every field is read once and in order, `toJSON` is asked, NaN is null and
 * what has no JSON is left out or thrown.
 */
export const asJson = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T;

/** Writes one kind of request, which {@link asJson} gave. A refusal is thrown as its words alone, as the engine does. */
export function requestWriter(schema: () => Schema): (request: object) => Uint8Array {
  let kept: ReturnType<typeof pooledWriter> | undefined;
  return (request) => {
    const writer = kept ?? pooledWriter(schema(), { limits });
    // One that an error stops is not used again.
    kept = undefined;
    try {
      const message = writer.write(request);
      if (message.byteLength <= KEPT_BYTES) kept = writer;
      return message;
    } catch (error) {
      throw messageRefusal(schema().ir, request) ?? error;
    }
  };
}

/**
 * The first field of `request` that its schema does not name, in words, looked for only at the `closed` places:
 * paths such as `paragraphs.*.runs.*`, in which `*` stands for every item of a list.
 */
export function unknownField({ ir }: Schema, closed: readonly string[], request: object): string | undefined {
  const named = new Map(ir.kind === 'defs' ? ir.defs.map(({ name, type }) => [name, type]) : []);
  const plain = (node: MessageNode): MessageNode => node.kind === 'ref' ? plain(named.get(node.name)!)
    : node.kind === 'nullable' ? plain(node.inner) : node.kind === 'defs' ? plain(node.root) : node;

  function look(node: MessageNode | undefined, value: unknown, [step, ...rest]: string[], at: string): string | undefined {
    if (!node || typeof value !== 'object' || value === null) return undefined;
    const inside = (name: string | number) => (at ? `${at}.${name}` : `${name}`);
    const part = plain(node);
    if (step === '*') {
      if (part.kind !== 'array' || !Array.isArray(value)) return undefined;
      return value.map((item, index) => look(part.element, item, rest, inside(index))).find(Boolean);
    }
    const own = value as Record<string, unknown>;
    const variant = part.kind === 'union' ? part.variants.find(({ name }) => name === own[part.tag])?.type : part;
    const struct = variant && plain(variant);
    // What stands beside the name of a variant without fields is read past.
    if (struct?.kind !== 'struct' || (part.kind === 'union' && !struct.fields.length)) return undefined;
    const known = (name: string) => struct.fields.find((field) => field.name === name);
    if (step !== undefined) return look(known(step)?.type, own[step], rest, inside(step));
    const other = Object.keys(own).find((name) => !known(name) && !(part.kind === 'union' && name === part.tag));
    return other === undefined ? undefined : `${inside(other)} is not a known field`;
  }

  return closed.map((path) => look(ir, request, path.split('.'), '')).find(Boolean);
}
