import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import type {
  DecorationPrimitive,
  DisplayList,
  GlyphRunPrimitive,
} from '@betteroffice/docx/layout/render';
import {
  buildDisplayListJson,
  preloadLayoutWasm,
  registerMeasureFont,
} from '@betteroffice/docx/wasm/layout';
import { peerlessCaretColor } from './caretColor';

const FONT = resolve(
  import.meta.dir,
  '../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'
);

let fontId = -1;

beforeAll(async () => {
  await preloadLayoutWasm();
  fontId = registerMeasureFont(new Uint8Array(readFileSync(FONT)));
}, 30_000);

/** One line holding "June", a tracked insertion by Ada, shaped as the layout wasm builds it. */
function insertedLine(): DisplayList {
  const input = {
    measured: [
      {
        block: {
          kind: 'paragraph',
          id: 1,
          pmStart: 1,
          pmEnd: 6,
          runs: [
            {
              kind: 'text',
              text: 'June',
              pmStart: 1,
              pmEnd: 5,
              fontFamily: 'Liberation Sans',
              fontSize: 12,
              isInsertion: true,
              changeAuthor: 'Ada',
              changeDate: '2026',
              changeRevisionId: 5,
              revisionPaint: { insertionColor: '#5D5A58' },
            },
          ],
        },
        measure: {
          kind: 'paragraph',
          totalHeight: 24,
          lines: [
            {
              headRun: 0,
              headChar: 0,
              tailRun: 0,
              tailChar: 4,
              width: 160,
              ascent: 12,
              descent: 4,
              lineHeight: 24,
            },
          ],
        },
      },
    ],
    fontChains: { 'liberation sans|0|0': [fontId] },
    options: { trackedChangeAppearance: 'word' },
    layout: {
      pages: [
        {
          size: { w: 400, h: 200 },
          margins: {},
          fragments: [
            {
              kind: 'paragraph',
              blockId: 1,
              x: 50,
              y: 50,
              width: 300,
              height: 24,
              fromLine: 0,
              toLine: 1,
              pmStart: 1,
              pmEnd: 6,
            },
          ],
        },
      ],
    },
  };
  return JSON.parse(buildDisplayListJson(JSON.stringify(input))) as DisplayList;
}

test('a caret inside inserted words takes the revision color of the insertion', () => {
  const page = insertedLine().pages[0]!;
  const words = page.primitives.find(
    (primitive): primitive is GlyphRunPrimitive =>
      primitive.kind === 'glyphRun' && primitive.text === 'June'
  )!;
  const rule = page.primitives.find(
    (primitive): primitive is DecorationPrimitive =>
      primitive.kind === 'decoration' &&
      primitive.deco === 'underline' &&
      primitive.revision?.kind === 'ins'
  )!;
  const first = words.glyphs[0]!;
  const last = words.glyphs.at(-1)!;
  const caret = {
    x: (first.x + last.x + (last.advance ?? 0)) / 2,
    y: first.y - 12,
    width: 1,
    height: 16,
  };

  expect(peerlessCaretColor(page, caret)).toBe(rule.color);
});
