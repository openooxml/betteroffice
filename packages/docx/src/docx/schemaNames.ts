import type { IRNode } from 'hyperfly';

type Struct = Extract<IRNode, { kind: 'struct' }>;
type Ask = (value: any) => boolean;

/**
 * Asks a value whether all its objects hold only fields that `node` names, which a message leaves
 * out and JSON refuses. There is nothing to ask, and no answer, where the schema has no such object.
 */
export function namesFields(node: IRNode, defs: ReadonlyMap<string, IRNode>, made = new Map<string, Ask>()): Ask | undefined {
  const of = (next: IRNode) => namesFields(next, defs, made);
  const ofStruct = ({ fields }: Struct, tag?: string): Ask => {
    const asks = new Map(fields.map(({ name, type }) => [name, of(type)]));
    return (value) => {
      if (value === null || typeof value !== 'object') return true;
      for (const key of Object.keys(value)) {
        const ask = asks.get(key);
        if (ask ? !ask(value[key]) : !asks.has(key) && key !== tag && value[key] !== undefined) return false;
      }
      return true;
    };
  };
  switch (node.kind) {
    case 'struct':
      return ofStruct(node);
    case 'union': {
      const asks = new Map(node.variants.map(({ name, type }) => [name, ofStruct((type.kind === 'ref' ? defs.get(type.name) : type) as Struct, node.tag)]));
      return (value) => asks.get(value?.[node.tag])?.(value) ?? true;
    }
    case 'array': {
      const ask = of(node.element);
      return ask && ((value) => !Array.isArray(value) || value.every(ask));
    }
    case 'map': {
      const ask = of(node.value);
      return ask && ((value) => value === null || typeof value !== 'object' || Object.values(value).every(ask));
    }
    case 'nullable':
      return of(node.inner);
    case 'ref':
      return (value) => {
        let ask = made.get(node.name);
        if (!ask) made.set(node.name, (ask = of(defs.get(node.name)!) ?? (() => true)));
        return ask(value);
      };
  }
  return undefined;
}
