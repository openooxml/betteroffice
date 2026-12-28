import { fontPreflightFixture } from '../../packages/pptx/src/wasm/__fixtures__/fontPreflight';
import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, test } from 'bun:test';
import * as wasm from '../../packages/pptx/src/index';
import { FORMATS } from '../../scripts/api-surface';
import { expectSavedPartsEqual } from '../native-parity';

type Pptx = typeof wasm;
type PresentationHandle = wasm.PresentationHandle;

const fixture = readFileSync(new URL('../../apps/demo/public/betteroffice-demo.pptx', import.meta.url));
let native: Pptx;

beforeAll(async () => {
  native = await import('./dist/index.js') as unknown as Pptx;
  await native.initWasm();
  await wasm.initWasm(readFileSync(new URL('../../packages/pptx/src/wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
});

async function compare(script: (presentation: PresentationHandle) => unknown) {
  const nativePresentation = native.openPresentation(fixture, { clientId: 4321 });
  const wasmPresentation = wasm.openPresentation(fixture, { clientId: 4321 });
  try {
    expect(script(nativePresentation)).toEqual(script(wasmPresentation));
    await expectSavedPartsEqual(nativePresentation.save(), wasmPresentation.save());
  } finally {
    nativePresentation.dispose();
    wasmPresentation.dispose();
  }
}

describe('pptx native/wasm package parity', () => {
  test('each entry exports the names of the matching @betteroffice/pptx entry', async () => {
    const manifest = JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf8'));
    expect(Object.keys(FORMATS.pptx.entries)).toEqual(Object.keys(manifest.exports));
    for (const [entry, source] of Object.entries(FORMATS.pptx.entries)) {
      const nativeKeys = Object.keys(await import(new URL(manifest.exports[entry].import, import.meta.url).href));
      const wasmKeys = Object.keys(await import(`../../packages/pptx/${source}`));
      expect(nativeKeys.sort()).toEqual(wasmKeys.sort());
    }
  });

  test('text formatting and shape edits', async () => {
    await compare((presentation) => {
      const slideId = presentation.snapshot().slides[0].id;
      const textBox = presentation.addTextBox(slideId, {
        name: 'Parity text', rect: { x: 100000, y: 200000, width: 3000000, height: 1000000 },
        text: 'Initial', style: { fontFamily: 'Arial', fontSizePt: 18, color: '#123456' },
        autofit: 'normal', textInsets: { left: 0, top: 0, right: 0, bottom: 0 },
      });
      const shape = presentation.snapshot().slides[0].shapes.find((candidate) => candidate.id === textBox.shapeId)!;
      const storyId = shape.textStories[0].id;
      presentation.insertText(storyId, 7, ' styled', { bold: true, italic: true, color: '#654321', fontSizePt: 20 });
      presentation.formatText(storyId, 0, 7, { underline: 'sng', fontFamily: 'Arial', fontSizePt: 16 });
      presentation.setParagraphAlignment(storyId, 0, 14, 'ctr');
      presentation.insertParagraphBreak(storyId, 7);
      presentation.deleteText(storyId, 0, 2);
      const added = presentation.addShape(slideId, {
        name: 'Parity shape', geometry: 'roundRect',
        rect: { x: 500000, y: 600000, width: 2000000, height: 1500000 }, fill: '#112233',
      });
      presentation.setShapeFill(slideId, added.shapeId, '#abcdef');
      presentation.setShapeStroke(slideId, added.shapeId, { color: '#445566', widthPt: 2.5 });
      presentation.moveShape(slideId, added.shapeId, 700000, 800000);
      presentation.resizeShape(slideId, added.shapeId, 2500000, 1800000);
      presentation.setShapeRect(slideId, added.shapeId, { x: 900000, y: 1000000, width: 2600000, height: 1900000 });
      presentation.setShapeAdjust(slideId, added.shapeId, { adj: 25000 });
      presentation.setShapeRotation(slideId, added.shapeId, 30);
      const story = presentation.story(storyId);
      return {
        length: story.length,
        paragraphs: story.paragraphs.map(({ alignment, level, bulletJson, runs }) => ({ alignment, level, bulletJson, runs })),
      };
    });
  });

  test('lines, dashed/arrowed strokes, and embedded-text shapes match wasm', async () => {
    await compare((presentation) => {
      const slideId = presentation.snapshot().slides[0].id;
      const straight = presentation.addLine(slideId, {
        name: 'Parity arrow',
        from: { x: 4_500_000, y: 1_800_000 },
        to: { x: 1_200_000, y: 900_000 },
        stroke: {
          color: '#1D4ED8',
          widthPt: 2.25,
          dash: 'dashDot',
          headEnd: { type: 'oval', width: 'sm', length: 'sm' },
          tailEnd: { type: 'stealth', width: 'med', length: 'lg' },
        },
      });
      const bent = presentation.addLine(slideId, {
        name: 'Parity elbow',
        from: { x: 1_000_000, y: 2_500_000 },
        to: { x: 3_500_000, y: 3_500_000 },
        geometry: 'bentConnector3',
        stroke: { color: '#059669', widthPt: 1.5, dash: 'dot', tailEnd: { type: 'triangle' } },
      });
      presentation.setShapeStroke(slideId, bent.shapeId, {
        dash: 'lgDash',
        headEnd: { type: 'diamond', width: 'sm', length: 'sm' },
      });
      const card = presentation.addShape(slideId, {
        name: 'Parity card',
        geometry: 'roundRect',
        rect: { x: 800_000, y: 600_000, width: 2_400_000, height: 1_000_000 },
        fill: '#EEF2FF',
        text: 'Service Node',
        style: { bold: true, fontSizePt: 14, color: '#1E1B4B' },
        textAnchor: 'ctr',
      });
      const shapes = presentation.snapshot().slides[0].shapes.filter(
        (shape) => shape.id === straight.shapeId || shape.id === bent.shapeId || shape.id === card.shapeId
      );
      const primitives = presentation.layoutSlide(0).primitives.filter(
        (primitive) => (primitive.kind === 'shape' || primitive.kind === 'textBox') && (
          primitive.shapeId === straight.shapeId || primitive.shapeId === bent.shapeId || primitive.shapeId === card.shapeId
        )
      );
      return { shapes, primitives };
    });
  });

  test('connectors routed between given sides match wasm', async () => {
    await compare((presentation) => {
      const slideId = presentation.snapshot().slides[0].id;
      const turned = presentation.addLine(slideId, {
        from: { x: 400_000, y: 200_000 },
        to: { x: 600_000, y: 500_000 },
        fromSide: 'right',
        toSide: 'right',
        detour: 200_000,
      });
      const placed = presentation.addLine(slideId, {
        from: { x: 200_000, y: 200_000 },
        to: { x: 600_000, y: 500_000 },
        geometry: 'bentConnector3',
        fromSide: 'bottom',
        toSide: 'top',
        adjustValues: { adj1: 1.75 },
      });
      const cornered = presentation.addLine(slideId, {
        from: { x: 200_000, y: 200_000 },
        to: { x: 600_000, y: 500_000 },
        fromSide: 'bottom',
        toSide: 'left',
      });
      const ids = [turned.shapeId, placed.shapeId, cornered.shapeId];
      const shapes = presentation.snapshot().slides[0].shapes.filter((shape) => ids.includes(shape.id));
      expect(shapes.map((shape) => [shape.geometry, shape.rotationDeg, shape.adjustValues])).toEqual([
        ['bentConnector3', 0, { adj1: 2 }],
        ['bentConnector3', 90, { adj1: 1.75 }],
        ['bentConnector2', 90, {}],
      ]);
      const drawn = presentation.layoutSlide(0).primitives;
      const primitives = ids.map((id) =>
        drawn.filter((primitive) => primitive.kind === 'shape' && primitive.shapeId === id)
      );
      expect(primitives.map((own) => own.length)).toEqual([1, 1, 1]);
      return { shapes, primitives };
    });
  });

  test('Markdown without block markers matches wasm', async () => {
    const options = { includeNotes: true };
    const markdownOptions = { blockMarkers: false, maxBytes: 1_024 };
    const snapshot = await native.exportPptxMarkdown(fixture, options, markdownOptions);
    expect(snapshot.anchors).toEqual([]);
    expect(snapshot.markdown).not.toContain('<!-- pptx-export:');
    expect(Buffer.byteLength(snapshot.markdown)).toBeLessThanOrEqual(markdownOptions.maxBytes);
    expect(snapshot).toEqual(await wasm.exportPptxMarkdown(fixture, options, markdownOptions));
    await compare((presentation) => {
      const read = presentation.exportMarkdown(options, markdownOptions);
      if (!read.ok) throw new Error(read.failure.message);
      expect(read.content.markdown).toBe(snapshot.markdown);
      return read.content;
    });
  });

  test('content reads and structured exports', async () => {
    await compare((presentation) => {
      const read = presentation.readContent();
      if (!read.ok) throw new Error('Expected presentation content');
      const { version, ...content } = read;
      expect(typeof version).toBe('string');
      return content;
    });
    expect(await native.exportPptxMarkdown(fixture)).toEqual(await wasm.exportPptxMarkdown(fixture));
    expect(await native.exportPptxStructured(fixture)).toEqual(await wasm.exportPptxStructured(fixture));
  });
});

describe('font pack diagnostics', () => {
  test('both packages report the installed packs alike', async () => {
    expect(await native.fontPackDiagnostics()).toEqual(await wasm.fontPackDiagnostics());
  });

  test('a broken installed pack is named with the same reason and detail by the native loader and the package check', async () => {
    const fs = require('node:fs') as typeof import('node:fs');
    const path = require('node:path') as typeof import('node:path');
    const { checkInstalledPacks } = await import('../../packages/fonts/src/packDiagnostics');
    const source = require('node:url').fileURLToPath(new URL('../../packages/fonts-intl', import.meta.url));
    const nativeReport = (directory: string) => {
      const script = `const raw = require('./index.js'); raw.configureFontPacks(undefined, ${JSON.stringify(directory)}, undefined); console.log('RESULT ' + raw.fontPackDiagnosticsJson());`;
      const child = Bun.spawnSync([process.execPath, '-e', script], { cwd: require('node:url').fileURLToPath(new URL('.', import.meta.url)) });
      const line = child.stdout.toString().split('\n').find((text) => text.startsWith('RESULT '));
      expect(line, child.stderr.toString()).toBeDefined();
      return JSON.parse(line!.slice(7));
    };
    const breakages: Array<[string, (assets: string) => void, string]> = [
      ['intact', () => {}, ''],
      ['missing file', (assets) => fs.rmSync(path.join(assets, 'NotoSansThai-Bold.ttf.zst')), 'missing-file'],
      ['other release', (assets) => {
        const manifest = path.join(assets, 'manifest.json');
        fs.writeFileSync(manifest, JSON.stringify({ ...JSON.parse(fs.readFileSync(manifest, 'utf8')), version: '0.0.1' }));
      }, 'version-mismatch'],
      ['no manifest', (assets) => fs.rmSync(path.join(assets, 'manifest.json')), 'missing-file'],
      ['unreadable manifest', (assets) => fs.writeFileSync(path.join(assets, 'manifest.json'), '{'), 'invalid-manifest'],
      ['no assets directory', (assets) => fs.rmSync(assets, { recursive: true }), 'missing-file'],
    ];
    for (const [name, damage, reason] of breakages) {
      const root = fs.mkdtempSync(path.join(require('node:os').tmpdir(), 'font-pack-'));
      try {
        fs.cpSync(path.join(source, 'src'), path.join(root, 'src'), { recursive: true });
        fs.cpSync(path.join(source, 'assets'), path.join(root, 'assets'), { recursive: true });
        damage(path.join(root, 'assets'));
        const { INTL_FONT_ASSET_URLS } = await import(path.join(root, 'src/index.ts'));
        const fromPackage = await checkInstalledPacks({
          latin: async () => undefined, intl: async () => INTL_FONT_ASSET_URLS, cjk: async () => undefined,
        });
        const fromNative = nativeReport(path.join(root, 'assets'));
        expect([name, fromNative.map((entry: { pack: string; reason: string }) => [entry.pack, entry.reason])])
          .toEqual([name, reason ? [['intl', reason]] : []]);
        expect([name, fromPackage]).toEqual([name, fromNative]);
      } finally {
        fs.rmSync(root, { recursive: true, force: true });
      }
    }
  });
});

test('standalone font preflight matches through both package entries', async () => {
  const bytes = await fontPreflightFixture();
  const wasmCore = await import('../../packages/pptx/src/index');
  const nativeCore = await import('./dist/index.js') as unknown as typeof wasmCore;
  await nativeCore.preloadPreflightWasm();
  expect(await nativeCore.fontPreflight(bytes)).toEqual(await wasmCore.fontPreflight(bytes));
});
