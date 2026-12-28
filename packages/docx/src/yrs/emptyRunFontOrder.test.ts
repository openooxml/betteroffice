import { expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { toBytes } from '../docx/rezip/parts';
import {
  buildResidentRegionLayoutRequest,
  computeLayout,
  getLayoutKernelInputs,
} from '../editor/computeLayout';
import { createRustMeasureSource, type ResidentFontRequirement } from '../layout/measure';
import { PARAGRAPH_MARK_FACE } from '../layout/measure/defaultFontProvider';
import { preloadEditWasm } from '../wasm/edit';
import { engineKind } from '../wasm/engineEdit';
import { rezipContainer } from '../wasm/opc';
import { createYrsSession } from './index';

const repetitions = 20;

function emptyParagraphDocument(): Uint8Array {
  const run = (family: string) =>
    `<w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}"/></w:rPr><w:t>Text</w:t></w:r>`;
  const text = (family: string) => `<w:p>${run(family)}</w:p>`;
  const references = (id: number) => `
    <w:r><w:rPr><w:sz w:val="144"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>
    <w:r><w:footnoteReference w:id="${id + 1}"/></w:r>`;
  const group =
    text('Poppins') +
    '<w:p/>' +
    text('Liberation Sans') +
    '<w:p><w:r><w:rPr><w:sz w:val="32"/></w:rPr><w:t/></w:r></w:p>';
  return rezipContainer({
    '[Content_Types].xml': toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
    </Types>`),
    '_rels/.rels': toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
    </Relationships>`),
    'word/_rels/document.xml.rels': toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>
    </Relationships>`),
    'word/footnotes.xml': toBytes(`<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:footnote w:id="1">${text('Poppins')}</w:footnote>
      <w:footnote w:id="2">${text('Liberation Sans')}</w:footnote>
      <w:footnote w:id="3">${text('Poppins')}</w:footnote>
      <w:footnote w:id="4">${text('Liberation Sans')}</w:footnote>
    </w:footnotes>`),
    'word/document.xml': toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body>
        ${text('Liberation Sans')}<w:p>${references(1)}</w:p>${group.repeat(repetitions)}${text('Poppins')}
        <w:p>${run('Poppins')}${references(3)}${run('Liberation Sans')}</w:p>
        <w:p>${run('Poppins')}${run('Liberation Sans')}</w:p>
        <w:p><w:r><w:t>Text</w:t></w:r></w:p>
        <w:sectPr><w:footnotePr><w:numFmt w:val="none"/></w:footnotePr></w:sectPr>
      </w:body>
    </w:document>`),
  });
}

function fontBytes(file: string): ArrayBuffer {
  const path = new URL(`../../../fonts/assets/${file}-Regular.ttf`, import.meta.url);
  return Uint8Array.from(readFileSync(path)).buffer;
}

test.skipIf(engineKind !== 'wasm')('empty runs without a matching face use the first registered font', async () => {
  const wasm = new URL('../wasm/generated/edit/docx_edit_bg.wasm', import.meta.url);
  await preloadEditWasm(new Uint8Array(readFileSync(wasm)));
  const bytes = emptyParagraphDocument();
  const fonts = new Map([
    ['poppins', fontBytes('Poppins')],
    ['liberation sans', fontBytes('LiberationSans')],
  ]);

  async function snapshot(order: string[], markFamily?: string) {
    const session = await createYrsSession({ clientId: 24872 });
    const pending = new Map<string, (bytes: ArrayBuffer) => void>();
    const source = createRustMeasureSource({
      engine: session,
      bundled: {
        resolve(family) {
          const key = family.toLowerCase();
          if (!fonts.has(key)) return undefined;
          return () => new Promise<ArrayBuffer>(resolve => pending.set(key, resolve));
        },
      },
    });
    try {
      const { document } = session.openDocx(bytes, true);
      const request = buildResidentRegionLayoutRequest(document, 24, {});
      const requirements = JSON.parse(
        session.layoutFontRequirementsJson(JSON.stringify(request))
      ) as ResidentFontRequirement[];
      const preparing = source.prepareFontRequirements(requirements);
      await new Promise<void>(resolve => setImmediate(resolve));
      expect(pending.size).toBe(2);
      for (const family of order) {
        pending.get(family)!(fonts.get(family)!);
        await Promise.resolve();
      }
      await preparing;
      const measurement = source.measurementConfigForRequirements(requirements)!;
      expect(order.map(family => measurement.fontChains[`${family}|0|0`]?.[0])).toEqual([0, 1]);
      expect(measurement.fontChains[PARAGRAPH_MARK_FACE]).toBeUndefined();
      expect(measurement.fontChains[`${measurement.defaults.fontFamily.toLowerCase()}|0|0`]).toBeUndefined();
      if (markFamily) measurement.fontChains[PARAGRAPH_MARK_FACE] = [order.indexOf(markFamily)];

      const { layout } = computeLayout({ document, pageGap: 24, session, renderEnv: {}, measurement });
      const { measured } = getLayoutKernelInputs(layout)!;
      expect(measured).toHaveLength(4 * repetitions + 6);
      expect(layout.pages.length).toBeGreaterThan(1);
      const positions = new Map(layout.pages.flatMap((page, index) =>
        page.fragments.map(fragment => [fragment.blockId, { page: index, y: fragment.y }] as const)
      ));
      const lines = measured.slice(0, -3).map(({ block, measure }, index) => {
        if (block.kind !== 'paragraph' || measure.kind !== 'paragraph') {
          throw new Error('Expected a paragraph');
        }
        expect(measure.lines).toHaveLength(1);
        const { lineHeight, width, ascent, descent } = measure.lines[0]!;
        if (index === 1) {
          expect(measure.lines[0]!.syntheticFallback).not.toBe(true);
          expect(block.runs).toHaveLength(2);
          for (const [i, run] of block.runs.entries()) {
            if (run.kind !== 'text') throw new Error('Expected a footnote reference');
            expect(run.footnoteRefId).toBe(i + 1);
            expect(run.text).toBe('');
            expect(run.hidden).not.toBe(true);
            const family = run.fontFamily ?? measurement.defaults.fontFamily;
            const key = `${family.toLowerCase()}|${run.bold ? 1 : 0}|${run.italic ? 1 : 0}`;
            expect(measurement.fontChains[key]).toBeUndefined();
          }
        }
        if (index % 2 === 1) {
          const family = block.attrs?.defaultFontFamily ?? measurement.defaults.fontFamily;
          expect(measurement.fontChains[`${family.toLowerCase()}|0|0`]).toBeUndefined();
          expect(width).toBe(0);
        } else {
          expect(measure.lines[0]!.syntheticFallback).not.toBe(true);
          expect(width).toBeGreaterThan(0);
        }
        expect(lineHeight).toBeGreaterThan(0);
        const position = positions.get(block.id)!;
        return { page: position.page, y: position.y, lineHeight, ascent, descent };
      });
      expect(lines[0]!.lineHeight).not.toBe(lines[2]!.lineHeight);
      const lineAt = (index: number) => {
        const { measure } = measured.at(index)!;
        if (measure.kind !== 'paragraph') throw new Error('Expected a paragraph');
        expect(measure.lines).toHaveLength(1);
        return measure.lines[0]!;
      };
      const mixed = lineAt(-3);
      const plain = lineAt(-2);
      expect(plain.runAdvances).toHaveLength(2);
      for (const run of plain.runAdvances!) expect(run.advance!).toBeGreaterThan(0);
      expect(mixed.runAdvances?.map(a => a.runIndex)).toEqual([0, 3]);
      expect(mixed.runAdvances?.map(a => a.advance)).toEqual(plain.runAdvances!.map(a => a.advance));
      expect(mixed.width).toBe(plain.width);
      expect(lineAt(-1).syntheticFallback).toBe(true);
      const indices = new Map(measured.map(({ block }, index) => [block.id, index]));
      const pageStarts = layout.pages.map(page => indices.get(page.fragments[0]!.blockId));
      return {
        lines,
        pageStarts,
        mixed: { width: mixed.width, advances: mixed.runAdvances },
        plain: { width: plain.width, advances: plain.runAdvances },
      };
    } finally {
      source.clear();
      session.destroy();
    }
  }

  const order = [...fonts.keys()];
  const reverse = [...order].reverse();
  const forward = await snapshot(order);
  const backward = await snapshot(reverse);
  expect(forward.lines[1]!.lineHeight).not.toBe(backward.lines[1]!.lineHeight);
  expect(await snapshot(reverse, order[0])).toEqual(forward);
  expect(await snapshot(order, reverse[0])).toEqual(backward);
}, 20_000);
