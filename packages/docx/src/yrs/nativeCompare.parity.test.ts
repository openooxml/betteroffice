import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { compareDocx, type DocxCompareOptions, type DocxCompareResult } from '../docx/compare';
import {
  BOLD_CHAIN_OPTIONS, fixture, OPTIONS, paragraphCases, redlines, refusalCases, serviceAgreement, text, type ComparePair,
} from '../docx/compare.fixtures';
import { preloadEditWasm } from '../wasm/edit';
import { compare_docx_native } from '../wasm/generated/edit/docx_edit.js';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { preloadProjectionWasm } from './projectionParity.support';

interface Case {
  name: string;
  pair: ComparePair;
  options: DocxCompareOptions;
  nativeRefusal?: string;
}

function cases(): Case[] {
  const service = serviceAgreement();
  const pair: ComparePair = [service.original, service.revised];
  const identical: ComparePair = [service.original, service.original];
  const [short, long] = redlines.trailingParagraphs();
  const one = fixture({ body: text('One') });
  const many = fixture({ body: [text('a'), text('b'), text('c'), text('d')].join('') });
  const inserted = fixture({
    body: [text('a'), text('n1'), text('b'), text('n2'), text('c'), text('n3'), text('d')].join(''),
  });
  return [
    ...(['word', 'char'] as const).map((granularity) => ({ name: `service ${granularity}`, pair, options: { ...OPTIONS, granularity } })),
    { name: 'identical', pair: identical, options: OPTIONS },
    { name: 'identical over maxOutputBytes', pair: identical, options: { ...OPTIONS, limits: { maxOutputBytes: 1 } } },
    { name: 'maxChanges', pair, options: { ...OPTIONS, limits: { maxChanges: 2 } } },
    { name: 'maxOutputBytes', pair, options: { ...OPTIONS, limits: { maxOutputBytes: 64 } } },
    { name: 'formatting', pair: redlines.formatting(), options: OPTIONS },
    { name: 'shared formatting', pair: redlines.sharedFormatting(), options: { ...OPTIONS, granularity: 'char' } },
    { name: 'mixed paragraphs', pair: redlines.mixedParagraphs(), options: OPTIONS },
    { name: 'whole trailing insertions', pair: [short, long], options: OPTIONS },
    { name: 'whole trailing deletions', pair: [long, short], options: OPTIONS },
    ...(['implicit', 'explicit'] as const).map((defaults) => ({ name: `complex script ${defaults}`, pair: redlines.complexScript(defaults), options: OPTIONS })),
    ...(['Off', 'Toggled'] as const).map((style) => ({ name: `style toggle ${style}`, pair: redlines.styleToggle(style), options: OPTIONS })),
    { name: 'bold styles', pair: redlines.boldStyles(), options: OPTIONS },
    ...(['paragraph', 'character'] as const).map((type) => ({ name: `bold ${type} chain`, pair: redlines.boldChain(type), options: BOLD_CHAIN_OPTIONS })),
    ...(['word', 'char'] as const).map((granularity) => ({
      name: `unicode ${granularity}`,
      pair: redlines.unicode(),
      options: { ...OPTIONS, granularity },
      nativeRefusal: 'unprojected Fields/unsourcedTab',
    })),
    { name: 'properties', pair: redlines.properties(), options: OPTIONS },
    { name: 'blocks', pair: redlines.blocks(), options: OPTIONS },
    { name: 'repeated ids', pair: redlines.repeatedIds(), options: OPTIONS },
    ...paragraphCases().flatMap(([original, revised, code]) =>
      (['fail', 'report'] as const).map((unsupported) => ({
        name: `whole ${code} ${unsupported}`, pair: [original, revised] as ComparePair, options: { ...OPTIONS, unsupported },
      }))
    ),
    { name: 'whole maxChanges', pair: [many, inserted], options: { ...OPTIONS, limits: { maxChanges: 2 } } },
    ...refusalCases().flatMap(([original, revised, code]) =>
      (['fail', 'report'] as const).map((unsupported) => ({ name: `${code} ${unsupported}`, pair: [original, revised] as ComparePair, options: { ...OPTIONS, unsupported } }))
    ),
    ...[
      { ...OPTIONS, author: '  ' },
      { ...OPTIONS, date: '2024-05-06' },
      { ...OPTIONS, limits: { maxChanges: 1000 } },
      { ...OPTIONS, limits: { maxResultBytes: 1023 } },
    ].map((options, index) => ({ name: `invalid options ${index}`, pair: [one, one] as ComparePair, options })),
    { name: 'invalid docx', pair: [new Uint8Array([1, 2, 3]), one], options: OPTIONS },
    { name: 'truncated diagnostics', pair: [many, inserted], options: { ...OPTIONS, unsupported: 'report', limits: { maxDiagnostics: 2 } } },
  ];
}

function nativeCompare([original, revised]: ComparePair, options: DocxCompareOptions): DocxCompareResult {
  const { result, docx } = compare_docx_native(original, revised, JSON.stringify(options));
  const { noop, ...final } = JSON.parse(result) as DocxCompareResult & { noop?: boolean };
  if (!final.ok) {
    expect(docx).toBeUndefined();
    return final;
  }
  return { ...final, docx: noop ? original.slice() : docx! };
}

function differences(native: Uint8Array, typescript: Uint8Array): string[] {
  const left = unzipContainer(native);
  const right = unzipContainer(typescript);
  const decode = (bytes: Uint8Array | undefined) => (bytes ? new TextDecoder().decode(bytes) : '<missing>');
  return [...new Set([...Object.keys(left), ...Object.keys(right)])].sort().flatMap((name) =>
    Buffer.compare(Buffer.from(left[name] ?? []), Buffer.from(right[name] ?? [])) === 0
      ? []
      : [`${name}\n  native:     ${decode(left[name])}\n  TypeScript: ${decode(right[name])}`]
  );
}

beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, path)));
  await preloadProjectionWasm();
  await preloadEditWasm(wasm('../wasm/generated/edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('../wasm/generated/opc/ooxml_opc_bg.wasm'));
}, 30_000);

describe('native compare', () => {
  it('matches compareDocx on supported cases and reports expected native refusals', async () => {
    const failures: string[] = [];
    for (const { name, pair, options, nativeRefusal } of cases()) {
      const typescript = await compareDocx(pair[0], pair[1], options);
      const native = nativeCompare(pair, options);
      if (name.startsWith('whole ') && !options.limits) {
        expect(typescript.ok, name).toBe(true);
        expect(native.ok, name).toBe(true);
        expect(typescript.diagnostics[0]?.severity).toBe('info');
      }
      if (name === 'shared formatting' || name === 'mixed paragraphs' || name.startsWith('whole trailing ')) {
        expect(typescript.ok).toBe(true);
        expect(typescript.diagnostics[0]).toMatchObject({ code: 'formatting-change', severity: 'info' });
      } else if (typescript.ok) {
        expect(typescript.diagnostics.some(({ code }) => code === 'formatting-change'), name).toBe(false);
      }
      if (nativeRefusal) {
        expect(typescript.ok, name).toBe(true);
        expect(native.ok, name).toBe(false);
        expect(native.diagnostics.map(({ code }) => code), name).toEqual(['serialization-failed']);
        expect(native.diagnostics[0]?.message.endsWith(nativeRefusal), name).toBe(true);
        continue;
      }
      const { docx: typescriptDocx, ...typescriptRest } = typescript as DocxCompareResult & { docx?: Uint8Array };
      const { docx: nativeDocx, ...nativeRest } = native as DocxCompareResult & { docx?: Uint8Array };
      const found = typescriptDocx && nativeDocx ? differences(nativeDocx, typescriptDocx) : [];
      if (Boolean(typescriptDocx) !== Boolean(nativeDocx) || (typescriptDocx && Buffer.compare(Buffer.from(nativeDocx!), Buffer.from(typescriptDocx)) !== 0)) {
        found.push('the packages differ');
      }
      if (!Bun.deepEquals(nativeRest, typescriptRest)) {
        found.push(`native:     ${JSON.stringify(nativeRest)}\nTypeScript: ${JSON.stringify(typescriptRest)}`);
      }
      if (found.length) failures.push(`${name}\n${found.join('\n')}`);
    }
    expect(failures, failures.join('\n\n')).toEqual([]);
  }, 120_000);
});
