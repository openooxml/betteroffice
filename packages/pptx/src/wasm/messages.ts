// What every message between the engine and this package has in common; crates/pptx-edit/src/messages.rs is its
// other end.
import { messageRefusal, type MessageNode } from '../../../../shared/messageRefusal';

type MessageSchema = { ir: MessageNode };

/** A schema from its JSON text, which is parsed when somebody asks for it. */
export function schemaOf(text: string): () => MessageSchema {
  let schema: MessageSchema | undefined;
  return () => (schema ??= JSON.parse(text) as MessageSchema);
}

/**
 * What the JSON text of `value` holds: every field is read once and in order, `toJSON` is asked, NaN is null and
 * what has no JSON is left out or thrown.
 */
export const asJson = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T;

/**
 * Writes one kind of request, which {@link asJson} gave. A refusal is thrown as its words alone, as the engine does; only
 * they need the schema.
 */
export function requestWriter(write: (request: object) => Uint8Array, schema: () => MessageSchema): (request: object) => Uint8Array {
  return (request) => {
    try {
      return write(request);
    } catch (error) {
      throw messageRefusal(schema().ir, request) ?? error;
    }
  };
}

/**
 * The first field of `request` that its schema does not name, in words, looked for only at the `closed` places:
 * paths such as `paragraphs.*.runs.*`, in which `*` stands for every item of a list.
 */
export function unknownField({ ir }: MessageSchema, closed: readonly string[], request: object): string | undefined {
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
