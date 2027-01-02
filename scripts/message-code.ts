/**
 * Writes the readers and writers of Hyperfly messages out as plain script, from the descriptions their Rust types give.
 *
 * The library builds them in the browser from the same descriptions. Such code is interpreted for its first messages and
 * takes several times as long as JSON there; written out, every field is one step, and no description is loaded. It gives
 * what the library gives, byte for byte and field for field, and throws where the library refuses. A kind of node that is
 * not known here stops this script, never a page.
 */
import type { MessageNode } from '../shared/messageRefusal';

export interface MessageSchema {
  ir: MessageNode;
  fingerprint: string;
}
export interface WriterOptions {
  /** NaN and the infinities are null where null is allowed, as in JSON. */
  nonFiniteAsNull?: boolean;
  /** With `strict` a field that the description does not name does not fit; a writer without this option ignores it. */
  strict?: boolean;
}
type Struct = Extract<MessageNode, { kind: 'struct' }>;

const LARGEST = Number.MAX_SAFE_INTEGER;
const bytesFor = (bits: number) => (bits + 7) >> 3;

/** Functions and tables by their source, each written once. */
class Code {
  readonly lines: string[] = [];
  private readonly names = new Map<string, string>();

  constructor(private readonly prefix: string) {}

  fn(kind: string, parameter: string, body: string): string {
    return this.once(`${parameter}|${body}`, kind, (name) => `function ${name}(${parameter}) { ${body} }`);
  }

  table(members: readonly string[]): string {
    return this.once(JSON.stringify(members), 'names', (name) => `const ${name} = ${JSON.stringify(members)};`);
  }

  /** A function that may call itself: it has its name before its body is known. */
  named(key: string, kind: string, parameter: string, body: () => string): string {
    const known = this.names.get(key);
    if (known) return known;
    const name = this.name(kind);
    this.names.set(key, name);
    const text = body();
    this.lines.push(`function ${name}(${parameter}) { ${text} }`);
    return name;
  }

  private once(key: string, kind: string, line: (name: string) => string): string {
    const known = this.names.get(key);
    if (known) return known;
    const name = this.name(kind);
    this.names.set(key, name);
    this.lines.push(line(name));
    return name;
  }

  private name(kind: string): string {
    return `${this.prefix}${kind}${this.names.size}`;
  }
}

/** Looks names up in the definitions of one description, and says which of them hold themselves. */
function definitions(ir: MessageNode) {
  const named = new Map(ir.kind === 'defs' ? ir.defs.map(({ name, type }) => [name, type]) : []);
  const plain = (node: MessageNode): MessageNode => (node.kind === 'ref' ? plain(named.get(node.name)!) : node);
  const names = (value: unknown): string[] => (typeof value !== 'object' || value === null ? []
    : 'kind' in value && value.kind === 'ref' ? [(value as { name: string }).name] : Object.values(value).flatMap(names));
  const holdsItself = (name: string) => {
    const seen = new Set<string>();
    const open = names(named.get(name));
    for (let next = open.pop(); next !== undefined; next = open.pop()) {
      if (!seen.has(next)) open.push(...names(named.get(next)));
      seen.add(next);
    }
    return seen.has(name);
  };
  return { plain, holdsItself };
}

/** Stops at a list whose items take no byte: a reader refuses more items than there are bytes left, as the library does. */
function stopAtNothing(item: MessageNode, plain: (node: MessageNode) => MessageNode): void {
  const isNothing = (given: MessageNode): boolean => {
    const node = plain(given);
    if (node.kind === 'array') return node.length === 0;
    return node.kind === 'struct' && node.fields.every(({ type, optional, nullable }) => !optional && !nullable && isNothing(type));
  };
  if (isNothing(item)) throw new Error('A list of values without a byte is not written out');
}

/** The fields of a struct with the places of their bits: whether one is there, then whether it is null. */
function layout({ fields }: Struct) {
  let present = 0;
  let nulls = 0;
  const placed = fields.map((field) => {
    if (field.name in {}) throw new Error(`A field named ${field.name} is not written out`);
    return { ...field, present: field.optional ? present++ : -1, null: field.nullable ? nulls++ : -1 };
  });
  return { fields: placed, present, nulls, size: bytesFor(present) + bytesFor(nulls), nullsAt: bytesFor(present) };
}

/** What is added to the distance from `min` that a message holds. Numbers hold that exactly only up to a limit of their own. */
function distance(min: number, max: number): string {
  if (max - min > LARGEST) throw new Error(`A whole number from ${min} to ${max} is not written out`);
  return min ? ` + ${min}` : '';
}

const property = (name: string) => (/^[A-Za-z_$][\w$]*$/.test(name) ? `.${name}` : `[${JSON.stringify(name)}]`);
/** Texts that are kept after their message: a cut from its text block would keep that whole block in memory. */
const isKept = (name: string) => /(^id|Ids?|Key)$/.test(name);
const isStruct = (node: MessageNode) => node.kind === 'struct' || node.kind === 'union' || node.kind === 'oneOf';

function readerOf(code: Code, { ir }: MessageSchema, scope: string): string {
  const { plain, holdsItself } = definitions(ir);

  function read(node: MessageNode, kept = false): string {
    switch (node.kind) {
      case 'defs': return read(node.root);
      case 'ref': {
        const type = plain(node);
        // Written in its place, it is one function with all that are equal to it.
        if (!isStruct(type) || !holdsItself(node.name)) return read(type, kept);
        return `${code.named(`${scope}:${node.name}`, 'type', '', () =>
          `return ${read(type)};`)}()`;
      }
      case 'bool': return 'flag()';
      case 'string': return kept ? 'keptString()' : 'string()';
      case 'float64': return 'float64()';
      case 'bytes': return 'binary()';
      case 'int': {
        const { min, max = LARGEST } = node;
        return min === undefined ? `atMost(signed(), ${max})` : `atMost(unsigned()${distance(min, max)}, ${max})`;
      }
      case 'enum': return `oneOfNames(${code.table(node.members)})`;
      case 'nullable': return `(flag() ? ${read(node.inner, kept)} : null)`;
      case 'array': {
        stopAtNothing(node.element, plain);
        const count = node.length ?? 'count()';
        if (plain(node.element).kind === 'float64') return `numbers(${count})`;
        return `${code.fn('list', '', `const size = ${count}, list = new Array(size); for (let i = 0; i < size; i++) list[i] = ${read(node.element, kept)}; return list;`)}()`;
      }
      case 'map':
        return `${code.fn('map', '', `const map = {}; for (let left = count(); left > 0; left--) enter(map, newKey(map), ${read(node.value)}); return map;`)}()`;
      case 'oneOf':
        return `${code.fn('form', '', `switch (unsigned()) { ${node.variants.map((one, i) => `case ${i}: return ${read(one)};`).join(' ')} } no();`)}()`;
      case 'union':
        return `${code.fn('form', '', `switch (unsigned()) { ${node.variants.map(({ name, type }, i) =>
          `case ${i}: return ${struct(plain(type) as Struct, [node.tag, name])};`).join(' ')} } no();`)}()`;
      case 'struct': return struct(node);
      default: throw new Error(`A ${(node as MessageNode).kind} is not written out`);
    }
  }

  function struct(node: Struct, tag?: [string, string]): string {
    const { fields, present, nulls, size, nullsAt } = layout(node);
    const steps: string[] = [];
    if (size) steps.push(`const bits = at; if ((at += ${size}) > end) no();`);
    if (present & 7) steps.push(`if (bytes[bits + ${nullsAt - 1}] >> ${present & 7}) no();`);
    if (nulls & 7) steps.push(`if (bytes[bits + ${size - 1}] >> ${nulls & 7}) no();`);
    const bit = (place: number, from: number) => `bytes[bits + ${from + (place >> 3)}] & ${1 << (place & 7)}`;
    // The fields before the first that may be missing are made with the object, which keeps the order of all.
    const first = tag ? [`${JSON.stringify(tag[0])}: ${JSON.stringify(tag[1])}`] : [];
    const later: string[] = [];
    for (const field of fields) {
      const text = read(field.type, isKept(field.name));
      const value = field.null < 0 ? text : `${bit(field.null, nullsAt)} ? null : ${text}`;
      if (field.present < 0 && !later.length) first.push(`${JSON.stringify(field.name)}: ${value}`);
      else if (field.present < 0) later.push(`value${property(field.name)} = ${value};`);
      else {
        later.push(`if (${bit(field.present, 0)}) value${property(field.name)} = ${value};`);
        if (field.null >= 0) later.push(`else if (${bit(field.null, nullsAt)}) no();`);
      }
    }
    steps.push(later.length ? `const value = { ${first.join(', ')} }; ${later.join(' ')} return value;` : `return { ${first.join(', ')} };`);
    return `${code.fn('fields', '', steps.join(' '))}()`;
  }

  return read(ir);
}

function writerOf(code: Code, { ir }: MessageSchema, scope: string, { strict, nonFiniteAsNull }: WriterOptions): string {
  const { plain, holdsItself } = definitions(ir);

  /** A statement that writes `value`. */
  function write(node: MessageNode, value: string): string {
    switch (node.kind) {
      case 'defs': return write(node.root, value);
      case 'ref': {
        const type = plain(node);
        return isStruct(type) && holdsItself(node.name) ? `${code.named(`${scope}:${node.name}`, 'type', 'value', () => write(type, 'value'))}(${value});` : write(type, value);
      }
      case 'bool': return `putFlag(${value});`;
      case 'string': return `putString(${value});`;
      case 'float64': return `putFloat64(${value});`;
      case 'bytes': return `putBinary(${value});`;
      case 'int': {
        const { min, max = LARGEST } = node;
        if (min === undefined) return `putSigned(${value}, ${max});`;
        distance(min, max);
        return `putUnsigned(${value}, ${min}, ${max});`;
      }
      case 'enum': return `putName(${code.table(node.members)}, ${value});`;
      case 'nullable': return `${code.fn('maybe', 'value', `room(); if (value === null${
        nonFiniteAsNull && plain(node.inner).kind === 'float64' ? ' || typeof value === \'number\' && value - value !== 0' : ''
      }) out[size++] = 0; else { out[size++] = 1; ${write(node.inner, 'value')} }`)}(${value});`;
      case 'array':
        stopAtNothing(node.element, plain);
        return `${code.fn('list', 'list', `if (!Array.isArray(list)${node.length === undefined ? '' : ` || list.length !== ${node.length}`} || typeof list.toJSON === 'function') unfit(); const count = list.length; ${
          node.length === undefined ? 'putSize(count); ' : ''}for (let i = 0; i < count; i++) { const value = list[i]; ${write(node.element, 'value')} }`)}(${value});`;
      case 'map':
        return `${code.fn('map', 'map', `plain(map); const names = Object.keys(map).filter((name) => map[name] !== undefined); putSize(names.length); for (const name of names) { putString(name); const value = map[name]; ${write(node.value, 'value')} }`)}(${value});`;
      case 'oneOf': return `${code.fn('form', 'value', `${forms(node.variants.map(plain)).map((test, i) =>
        `if (${test}) { putCount(${i}); ${write(node.variants[i]!, 'value')} return; }`).join(' ')} unfit();`)}(${value});`;
      case 'union':
        return `${code.fn('form', 'value', `plain(value); switch (value${property(node.tag)}) { ${node.variants.map(({ name, type }, i) =>
          `case ${JSON.stringify(name)}: putCount(${i}); ${struct(plain(type) as Struct, 'value', node.tag)} return;`).join(' ')} } unfit();`)}(${value});`;
      case 'struct': return struct(node, value);
      default: throw new Error(`A ${(node as MessageNode).kind} is not written out`);
    }
  }

  function struct(node: Struct, given: string, tag?: string): string {
    const { fields, size, nullsAt } = layout(node);
    const steps = ['plain(from);'];
    const all = fields.length + (tag ? 1 : 0);
    const always = all - fields.filter(({ present }) => present >= 0).length;
    if (size) steps.push(`const bits = noBits(${size}); let value;`);
    if (strict && always < all) steps.push(`let named = ${always};`);
    const mark = (place: number, from: number) => `out[bits + ${from + (place >> 3)}] |= ${1 << (place & 7)};`;
    for (const field of fields) {
      // No writer takes undefined, so that a field that must be there is not asked about by itself.
      if (field.present < 0 && field.null < 0) {
        steps.push(write(field.type, `from${property(field.name)}`));
        continue;
      }
      const isNull = nonFiniteAsNull && plain(field.type).kind === 'float64' ? '(value === null || typeof value === \'number\' && value - value !== 0)' : 'value === null';
      const put = field.null < 0 ? write(field.type, 'value') : `if (${isNull}) { ${mark(field.null, nullsAt)} } else { ${write(field.type, 'value')} }`;
      steps.push(`value = from${property(field.name)}; ${field.present < 0 ? put : `if (value !== undefined) { ${strict ? 'named++; ' : ''}${mark(field.present, 0)} ${put} }`}`);
    }
    if (strict) steps.push(`if (strict) onlyNamed(from, ${always < all ? 'named' : all});`);
    return `${code.fn('fields', 'from', steps.join(' '))}(${given});`;
  }

  return write(ir, 'value');
}

/** How the values of a `oneOf` are told apart, in the order of its forms. */
function forms(variants: readonly MessageNode[]): string[] {
  const tests: Record<string, string> = { bool: "typeof value === 'boolean'", int: "typeof value === 'number'", float64: "typeof value === 'number'",
    string: "typeof value === 'string'", enum: "typeof value === 'string'", bytes: 'isBytes(value)', array: 'Array.isArray(value)' };
  const all = variants.map(({ kind }) => tests[kind] ?? "typeof value === 'object'");
  // An object is asked for last; the order of the others makes no difference.
  return all.map((test) => (test.endsWith("'object'") ? `${test} && !Array.isArray(value) && !isBytes(value)` : test));
}

const FAILING = `/** Why a message is not read, or a value not written: it does not fit, or it is more than one message may hold. */
export class MessageError extends Error { constructor(words, large = false) { super(words); this.large = large; } }`;

const READING = `
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
let bytes, view, text = '', strings = [], kept = [], at = 0, end = 0, used = 0, budget = 0, wide = false;
function no(why = 'is damaged') { throw new MessageError('A message of the engine ' + why); }
function byte() { return at < end ? bytes[at++] : no(); }
function further() { let value = 0; for (let scale = 1, i = 1; i < 8; i++, scale *= 128) { const next = byte(); value += (next & 127) * scale; if (next < 128) return next ? value : no(); } no(); }
function unsigned() { const next = byte(); return next < 128 ? next : further() * 128 + (next & 127); }
function signed() { const next = byte(), half = ((next & 127) >> 1) + (next < 128 ? 0 : further() * 64); return next & 1 ? -half - 1 : half; }
function atMost(value, max) { return Number.isSafeInteger(value) && value <= max ? value : no(); }
function flag() { const next = byte(); return next > 1 ? no() : next === 1; }
function float64() { if (at + 8 > end) no(); const value = view.getFloat64(at, true); at += 8; return value - value !== 0 || value === 0 && 1 / value < 0 ? no() : value; }
function numbers(size) { if (at + size * 8 > end) no(); const list = new Array(size); for (let i = 0; i < size; i++) list[i] = float64(); return list; }
function count() { const size = unsigned(); return size > end - at ? no() : size; }
function oneOfNames(names) { const index = unsigned(); return index < names.length ? names[index] : no(); }
function newKey(map) { const key = string(); return Object.hasOwn(map, key) ? no() : key; }
function enter(map, key, value) {
  // An assignment to __proto__ would set the prototype.
  if (key === '__proto__') Object.defineProperty(map, key, { value, configurable: true, enumerable: true, writable: true });
  else map[key] = value;
}
function binary() { const size = count(); return new Uint8Array(bytes.subarray(at, at += size)); }
function place() {
  const next = unsigned();
  if (next & 1) {
    const index = (next - 1) / 2;
    if (index >= strings.length || (budget -= strings[index].length) < 0) no();
    return index;
  }
  const from = used;
  used += next / 2;
  if (used > text.length || wide && text.charCodeAt(used) >> 10 === 55) no();
  return strings.push(text.slice(from, used)) - 1;
}
function string() { return strings[place()]; }
function keptString() {
  const index = place();
  if (!kept[index]) { kept[index] = true; strings[index] = (' ' + strings[index]).slice(1); }
  return strings[index];
}
function open(message, header) {
  const last = message.length - 4;
  for (let i = 0; i < 19; i++) if (message[i] !== header[i]) no('is of another version');
  const stop = last - (message[last] + message[last + 1] * 256 + message[last + 2] * 65536 + message[last + 3] * 16777216);
  if (stop < 19) no();
  // Nothing of this message is kept before all of it that could run other code has run.
  const block = last > stop ? utf8.decode(message.slice(stop, last)) : '';
  bytes = message;
  view = new DataView(message.buffer, message.byteOffset);
  text = block;
  wide = block.length < last - stop;
  // What the texts of a message may come to, with every repetition counted.
  budget = (last + 4) * 2 ** 20;
  at = 19;
  end = stop;
}
function whole(value) { return at < end || used < text.length ? no() : value; }
function close() { bytes = view = undefined; text = ''; used = 0; if (strings.length) strings = []; if (kept.length) kept = []; }
`;

const WRITING = `
const encoder = new TextEncoder(), lone = /\\p{Surrogate}/u;
let out = new Uint8Array(1024), numbersOut = new DataView(out.buffer), size = 0, seen = new Map(), texts = '', strict = false, items = 0, letters = 0, busy = false;
function unfit() { throw new MessageError('This value does not fit its message'); }
function large() { throw new MessageError('This value is more than a message may hold', true); }
function room(more = 16) { if (size + more + 16 > out.length) { const larger = new Uint8Array((size + more + 16) * 2); larger.set(out.subarray(0, size)); out = larger; numbersOut = new DataView(out.buffer); } }
function plain(value) { if (typeof value !== 'object' || value === null || typeof value.toJSON === 'function') unfit(); const parent = Object.getPrototypeOf(value); if (parent !== Object.prototype && parent !== null && !isRoot(parent)) unfit(); }
// What another frame made has that frame's Object.prototype and Uint8Array: the first is its constructor's own, which
// nobody can change, and the second says its name through a getter that no object can write over.
function isRoot(parent) { const make = Object.getPrototypeOf(parent) === null && Object.hasOwn(parent, 'constructor') && parent.constructor; const own = typeof make === 'function' && Object.getOwnPropertyDescriptor(make, 'prototype'); return own && own.value === parent && !own.writable && !own.configurable && make.name === 'Object'; }
const nameOfArray = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(Uint8Array.prototype), Symbol.toStringTag).get;
function isBytes(value) { return nameOfArray.call(value) === 'Uint8Array'; }
function onlyNamed(from, named) { const names = Object.keys(from); if (named !== names.length && named !== names.filter((name) => from[name] !== undefined).length) unfit(); }
// Room for the bits of an object, which are set as its fields are met.
function noBits(count) { room(count); const bits = size; for (let i = 0; i < count; i++) out[size++] = 0; return bits; }
function putCount(value) { room(); for (; value > 127; value = Math.floor(value / 128)) out[size++] = value & 127 | 128; out[size++] = value; }
function putSize(count) { if ((items -= count) < 0) large(); putCount(count); }
function putFlag(value) { if (typeof value !== 'boolean') unfit(); room(); out[size++] = value ? 1 : 0; }
function putFloat64(value) { if (typeof value !== 'number' || value - value !== 0) unfit(); room(); numbersOut.setFloat64(size, value + 0, true); size += 8; }
function putUnsigned(value, min, max) { if (!Number.isSafeInteger(value) || value < min || value > max) unfit(); putCount(value - min); }
function putSigned(value, max) { if (!Number.isSafeInteger(value) || value > max) unfit(); const sign = value < 0 ? 1 : 0, half = sign ? -value - 1 : value, high = Math.floor(half / 64), low = (half & 63) << 1 | sign; room(); out[size++] = high ? low | 128 : low; if (high) putCount(high); }
function putName(names, value) { const index = names.indexOf(value); if (index < 0) unfit(); putCount(index); }
function putBinary(value) { if (!isBytes(value)) unfit(); putCount(value.length); room(value.length); try { out.set(value, size); } catch { unfit(); } size += value.length; }
function putString(value) {
  const index = seen.get(value);
  if (index === undefined && (typeof value !== 'string' || lone.test(value))) unfit();
  if ((letters -= value.length) < 0) large();
  if (index !== undefined) return putCount(index * 2 + 1);
  seen.set(value, seen.size);
  texts += value;
  putCount(value.length * 2);
}
function finish() {
  if (texts.length < 4096) {
    room(texts.length * 3 + 4);
    const length = encoder.encodeInto(texts, out.subarray(size)).written;
    numbersOut.setUint32(size + length, length, true);
    return out.slice(0, size + length + 4);
  }
  // A picture is a long text: its message takes the room it needs and no more.
  const text = encoder.encode(texts), message = new Uint8Array(size + text.length + 4);
  message.set(out.subarray(0, size));
  message.set(text, size);
  new DataView(message.buffer).setUint32(size + text.length, text.length, true);
  return message;
}
function forget() { texts = ''; if (seen.size) seen = new Map(); if (out.length > 4e6) { out = new Uint8Array(1024); numbersOut = new DataView(out.buffer); } }
function message(header, put, value, onlyKnown, mostItems, mostLetters) {
  // A getter may write a message of its own while its object is read.
  const outer = busy ? [out, numbersOut, size, seen, texts, strict, items, letters] : undefined;
  if (outer) { out = new Uint8Array(1024); numbersOut = new DataView(out.buffer); seen = new Map(); texts = ''; }
  busy = true; strict = onlyKnown; items = mostItems; letters = mostLetters;
  try { out.set(header); size = 19; put(value); return finish(); }
  finally { forget(); if (outer) [out, numbersOut, size, seen, texts, strict, items, letters] = outer; else busy = false; }
}
`;

const header = (fingerprint: string) => [0x68, 0x66, 1, ...fingerprint.match(/../g)!.map((byte) => Number.parseInt(byte, 16))];
const upper = (name: string) => `${name[0]!.toUpperCase()}${name.slice(1)}`;

/**
 * One module with `readNAME(message)` and `writeNAME(value, strict = false, items = 2 ** 25, letters = 2 ** 29)` for each
 * description. A writer throws a MessageError that is `large` for more items in all lists and maps, or more letters in
 * all texts with every repetition counted.
 */
export function messageCode(
  readers: Readonly<Record<string, MessageSchema>>, writers: Readonly<Record<string, MessageSchema & { options?: WriterOptions }>> = {},
): string {
  const reading = new Code('read_');
  const writing = new Code('write_');
  const ends = Object.entries({ ...readers, ...writers }).map(([name, { fingerprint }]) => `const header_${name} = [${header(fingerprint).join(', ')}];`);
  for (const [name, schema] of Object.entries(readers)) {
    const value = readerOf(reading, schema, name);
    ends.push(`export function read${upper(name)}(message) { try { open(message, header_${name}); return whole(${value}); } finally { close(); } }`);
  }
  for (const [name, schema] of Object.entries(writers)) {
    const value = writerOf(writing, schema, name, schema.options ?? {});
    ends.push(`function put${upper(name)}(value) { ${value} }`, `export function write${upper(name)}(value, strict = false, items = 2 ** 25, letters = 2 ** 29) { return message(header_${name}, put${upper(name)}, value, strict, items, letters); }`);
  }
  return ['// Written by scripts/message-code.ts from the descriptions beside it. Do not edit.', FAILING, READING.trim(),
    ...(Object.keys(writers).length ? [WRITING.trim()] : []), ...reading.lines, ...writing.lines, ...ends, ''].join('\n');
}

/** The declarations of {@link messageCode}'s module. */
export function messageCodeTypes(readers: readonly string[], writers: readonly string[] = []): string {
  return ['// Written by scripts/message-code.ts. Do not edit.',
    'export class MessageError extends Error {', '  /** It is more than one message may hold; otherwise it does not fit. */', '  large: boolean;', '}',
    ...readers.map((name) => `export function read${upper(name)}(message: Uint8Array): unknown;`),
    ...writers.map((name) => `export function write${upper(name)}(value: object, strict?: boolean, items?: number, letters?: number): Uint8Array<ArrayBuffer>;`), ''].join('\n');
}

const root = new URL('../', import.meta.url);
const described = async (path: string): Promise<Record<string, MessageSchema>> => Object.fromEntries(
  Object.entries(await Bun.file(new URL(path, root)).json() as Record<string, string>).map(([name, text]) => [name, JSON.parse(text)]));

/** The files this writes, by their paths, as they should stand. */
export async function messageCodeFiles(): Promise<Record<string, string>> {
  const pptx = 'packages/pptx/src/wasm/';
  const { command, ...answers } = await described(`${pptx}editMessages.json`);
  const readers = { ...await described(`${pptx}deckMessages.json`), ...answers, ...await described(`${pptx}rendererMessages.json`) };
  return {
    [`${pptx}messageCode.js`]: messageCode(readers, { command: command! }),
    [`${pptx}messageCode.d.ts`]: messageCodeTypes(Object.keys(readers), ['command']),
  };
}

if (import.meta.main) for (const [path, text] of Object.entries(await messageCodeFiles())) await Bun.write(new URL(path, root), text);
