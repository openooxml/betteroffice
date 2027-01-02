/** A node of a Hyperfly schema, as far as a refusal has to name what it expects. */
export type MessageNode =
  | { kind: 'bool' | 'float64' | 'string' | 'bytes' | 'json' }
  | { kind: 'int'; min?: number; max?: number }
  | { kind: 'enum'; members: string[] }
  | { kind: 'nullable'; inner: MessageNode }
  | { kind: 'array'; element: MessageNode; length?: number }
  | { kind: 'struct'; fields: { name: string; type: MessageNode; optional?: boolean; nullable?: boolean }[] }
  | { kind: 'union'; tag: string; variants: NamedNode[] }
  | { kind: 'map'; value: MessageNode }
  | { kind: 'oneOf'; variants: MessageNode[] }
  | { kind: 'defs'; defs: NamedNode[]; root: MessageNode }
  | { kind: 'ref'; name: string };

type NamedNode = { name: string; type: MessageNode };

export interface MessageRefusalOptions {
  /** Refuse a field the schema does not know. */
  strict?: boolean;
  /** Take null for "not given" in an optional field, as a writer with `nullAsAbsent` does. */
  nullAsAbsent?: boolean;
}

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null && !Array.isArray(value);

const HALF = 'holds half of a character';
const halved = (text: string) => /\p{Surrogate}/u.test(text);

/**
 * The first part of `value` that a message of `schema` cannot carry, in words, such as `row must be
 * a whole number from 0 to 4294967295`; undefined when all of it fits.
 */
export function messageRefusal(
  schema: MessageNode, value: unknown, { strict = false, nullAsAbsent = false }: MessageRefusalOptions = {}
): string | undefined {
  const named = new Map(schema.kind === 'defs' ? schema.defs.map(({ name, type }) => [name, type]) : []);
  return refusalAt(schema.kind === 'defs' ? schema.root : schema, value, '');

  function refusalAt(node: MessageNode, value: unknown, at: string): string | undefined {
    const must = (be: string) => `${at || 'the value'} must be ${be}`;
    const inside = (name: string | number) => (at ? `${at}.${name}` : `${name}`);
    switch (node.kind) {
      case 'bool':
        return typeof value === 'boolean' ? undefined : must('true or false');
      case 'float64':
        return typeof value === 'number' && Number.isFinite(value) ? undefined : must('a number');
      case 'int': {
        const { min = Number.MIN_SAFE_INTEGER, max = Number.MAX_SAFE_INTEGER } = node;
        const fits = Number.isSafeInteger(value) && (value as number) >= min && (value as number) <= max;
        return fits ? undefined : must(`a whole number from ${min} to ${max}`);
      }
      case 'string':
        if (typeof value !== 'string') return must('text');
        return halved(value) ? `${at || 'the value'} ${HALF}` : undefined;
      case 'enum':
        return node.members.includes(value as string) ? undefined : must(`one of ${node.members.join(', ')}`);
      case 'nullable':
        return value === null ? undefined : refusalAt(node.inner, value, at);
      case 'array': {
        const { element, length } = node;
        if (!Array.isArray(value)) return must('a list');
        if (length !== undefined && value.length !== length) return must(`a list of ${length}`);
        for (let index = 0; index < value.length; index += 1) {
          const refusal = refusalAt(element, value[index], inside(index));
          if (refusal) return refusal;
        }
        return undefined;
      }
      case 'struct': {
        if (!isRecord(value)) return must('an object');
        for (const [name, field] of Object.entries(value)) {
          const known = node.fields.find((one) => one.name === name);
          if (field === undefined || (!known && !strict)) continue;
          if (!known) return `${inside(name)} is not a known field`;
          if (field === null && (known.nullable || (known.optional && nullAsAbsent))) continue;
          const refusal = refusalAt(known.type, field, inside(name));
          if (refusal) return refusal;
        }
        const missing = node.fields.find(({ name, optional }) => !optional && value[name] === undefined);
        return missing && `${inside(missing.name)} is missing`;
      }
      case 'union': {
        if (!isRecord(value)) return must('an object');
        const { [node.tag]: tag, ...rest } = value;
        const variant = node.variants.find(({ name }) => name === tag);
        return variant
          ? refusalAt(variant.type, rest, at)
          : `${inside(node.tag)} must be one of ${node.variants.map(({ name }) => name).join(', ')}`;
      }
      case 'map': {
        if (!isRecord(value)) return must('an object');
        for (const [name, entry] of Object.entries(value)) {
          if (halved(name)) return `a name in ${at || 'the value'} ${HALF}`;
          const refusal = entry === undefined ? undefined : refusalAt(node.value, entry, inside(name));
          if (refusal) return refusal;
        }
        return undefined;
      }
      case 'ref':
        return refusalAt(named.get(node.name)!, value, at);
      default:
        return undefined;
    }
  }
}
