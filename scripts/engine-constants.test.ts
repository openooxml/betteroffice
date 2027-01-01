import { expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

/** A source without its comments on lines of their own. */
const read = (path: string) => readFileSync(fileURLToPath(new URL(`../${path}`, import.meta.url)), 'utf8')
  .replace(/^\s*\/\/.*$/gm, '').replace(/^\s*\/\*[\s\S]*?\*\/\s*$/gm, '');

/** The constants of a Rust or TypeScript source whose value is a number or an expression of numbers. */
function numbers(path: string): Map<string, number> {
  const declaration = /^(?:pub(?:\([a-z]+\))? |export )?const ([A-Z][A-Z0-9_]*)(?:: [a-z0-9]+)? = ([0-9a-fxA-F_.\s*+<()-]+);$/gm;
  return new Map([...read(path).matchAll(declaration)].map(([, name, value]) =>
    [name!, Function(`return ${value!.replaceAll('_', '')}`)() as number]));
}

function expectPairs(rust: string, typescript: string, names: readonly (string | readonly [string, string])[]) {
  const [engine, page] = [numbers(rust), numbers(typescript)];
  for (const name of names) {
    const [left, right] = typeof name === 'string' ? [name, name] : name;
    expect(engine.get(left), `${rust}: ${left}`).toBeNumber();
    expect(page.get(right), `${typescript}: ${right}`).toBe(engine.get(left)!);
  }
}

test('the page reads the frames of documents the engine writes', () => {
  const [rust, typescript] = ['crates/docx-edit/src/frame_delta.rs', 'packages/docx/src/layout/render/frameDelta.ts'];
  const shared = (path: string) => [...numbers(path).keys()]
    .filter((name) => /^(FRAME_DELTA_VERSION$|FRAME_FLAG_|PAGE_OP_(?!LEN$)|SHIFT_SPAN_|POSITION_|VALUE_|GLYPH_)/.test(name)).sort();
  expect(shared(rust)).toHaveLength(27);
  expect(shared(typescript)).toEqual(shared(rust));
  expectPairs(rust, typescript, [...shared(rust),
    ['FRAME_HEADER_LEN', 'FRAME_DELTA_HEADER_BYTES'], ['PAGE_OP_LEN', 'FRAME_DELTA_PAGE_OP_BYTES']]);
});

test('the page names the peer metadata the engine writes', () => {
  const [rust, typescript] = ['crates/docx-edit/src/peer_bootstrap.rs', 'packages/docx/src/yrs/peerMetadata.ts'];
  expectPairs(rust, typescript, [['FORMAT_VERSION', 'VERSION'], ['HEADER_LEN', 'HEADER_LENGTH']]);
  const shape = /^const SHAPE: &str = "([^"]+)";$/m.exec(read(rust))![1]!;
  expect(read(typescript)).toContain(`const SHAPE = '${createHash('sha256').update(shape).digest('hex')}';`);
  const magic = /^const MAGIC: \[u8; 8\] = \*b"([A-Z]+)((?:\\0)*)";$/m.exec(read(rust))!;
  const bytes = [...Buffer.from(magic[1]!), ...Array(magic[2]!.length / 2).fill(0)];
  expect(read(typescript)).toContain(`const MAGIC = [${bytes.join(', ')}];`);
});

test('the engine and the packages read the same font slices', () => {
  const [rust, typescript] = ['crates/betteroffice-fonts/src/slices.rs', 'packages/fonts/src/slices.ts'];
  expectPairs(rust, typescript, ['HEADER', 'RUN', 'NO_CHUNK', ['SLICES_FORMAT', 'FORMAT']]);
  const magic = /^pub const SKELETON_MAGIC: \[u8; 4\] = \*b"([A-Z]{4})";$/m.exec(read(rust))![1]!;
  expect(numbers(typescript).get('MAGIC')).toBe(Buffer.from(magic).readUInt32BE());
});

test('query messages have the same limits on both sides', () => {
  const evaluate = (value: string) => Function(`return ${value}`)() as number;
  const limits = (source: string, unbounded: RegExp, entry: RegExp) => {
    const most = evaluate(unbounded.exec(source)![1]!);
    return Object.fromEntries([...source.matchAll(entry)].map(([, name, value]) =>
      [name!.replace(/_([a-z])/g, (_, letter: string) => letter.toUpperCase()), value === 'unbounded' ? most : evaluate(value!)]));
  };
  // 1 << 52 in Rust is a 64-bit number, 2 ** 52 in TypeScript.
  const rust = read('crates/docx-layout/src/query_wire.rs').replace(/\b1 << (\d+);/g, '2 ** $1;');
  const typescript = read('packages/docx/src/wasm/queryWire.ts');
  const engine = limits(rust, /let unbounded = ([^;]+);/, /limits\.(max_[a-z_]+) = ([^;]+);/g);
  const page = limits(typescript, /const unbounded = ([^;]+);/, /\b(max[A-Z][A-Za-z]+): ([^,\n]+)/g);
  expect(Object.keys(engine).sort()).toEqual(
    ['maxByteAmplification', 'maxByteLength', 'maxDepth', 'maxItems', 'maxTotalBytes', 'maxTotalItems']);
  expect(page).toEqual(engine);
  // Every codec of these messages is made with them.
  const codecs = (source: string, made: RegExp) => [...source.matchAll(made)].map(([call]) => call);
  expect(codecs(rust, /TypedCodec(?:::<\w+>)?::(?!schema\b)\w+\(.*/g).map((call) => /, limits\(\)\);?$/.test(call))).toEqual([true, true, true]);
  expect(rust.match(/Limits::default\(\)/g)).toHaveLength(1);
  expect(codecs(typescript, /pooled(?:Reader|Writer)\([^)]*\)/g).map((call) => /\{ limits\b/.test(call))).toEqual([true, true, true, true]);
});

test('the limits the engine and the page both check are the same', () => {
  const limits: [string, string, string[]][] = [
    ['crates/docx-edit/src/ops/table.rs', 'packages/docx/src/yrs/clipboardFragment.ts', ['MAX_FRAGMENT_DEPTH']],
    ['crates/docx-edit/src/lib.rs', 'packages/docx/src/collaboration/protocol.ts', ['MAX_UPDATE_BYTES']],
    ['crates/docx-edit/src/lib.rs', 'packages/docx/src/yrs/residentCommandActions.ts', ['MAX_UPDATE_BYTES']],
    ['crates/docx-edit/src/seed.rs', 'packages/docx/src/yrs/documentToYrs.ts', ['OPAQUE_SEED_BUDGET_BYTES']],
    ['crates/betteroffice-xlsx/src/authority.rs', 'packages/xlsx/src/collaboration/protocol.ts', ['MAX_STATE_VECTOR_ENTRIES']],
    ['crates/pptx-edit/src/lib.rs', 'packages/pptx/src/collaboration/protocol.ts', ['MAX_STATE_VECTOR_ENTRIES']],
    ['crates/pptx-render/src/layout.rs', 'packages/pptx/src/session/commandHost.ts', ['MAX_TEXT_PARAGRAPHS']],
    ['crates/pptx-raster/src/lib.rs', 'packages/pptx/src/render/canvas.ts', ['MAX_SHADOW_PIXELS']],
    ['crates/docx-raster/src/lib.rs', 'packages/docx/src/layout/render/canvasBackend.ts', ['MAX_PICTURE_FILL_TILES']],
    ['crates/ooxml-drawingml/src/media.rs', 'shared/media.ts', ['MAX_TIFF_BYTES']],
    ['crates/betteroffice-fonts/src/face.rs', 'packages/fonts/src/decode.ts', ['DEFAULT_MAX_OUTPUT']],
    ['crates/betteroffice-fonts/src/lib.rs', 'packages/fonts/src/decode.ts', ['WOFF2T_MAX_OUTPUT']],
    ['crates/betteroffice-agents/src/reading.rs', 'packages/agents/src/document.ts', ['MAX_TEXT']],
  ];
  for (const [rust, typescript, names] of limits) expectPairs(rust, typescript, names);
});
