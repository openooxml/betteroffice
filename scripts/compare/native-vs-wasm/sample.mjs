import { readFile } from 'node:fs/promises';
import { performance } from 'node:perf_hooks';
import { setImmediate } from 'node:timers/promises';

const [engine, format, doc, ...extra] = process.argv.slice(2);
if (!['native', 'wasm'].includes(engine) || !['xlsx', 'docx', 'pptx'].includes(format) || !doc || extra.length) {
  throw new Error('Usage: sample.mjs <native|wasm> <xlsx|docx|pptx> <docPath>');
}

const packageName = `@betteroffice/${format}${engine === 'native' ? '-native' : ''}`;
const fontFamily = 'Liberation Sans';
const fontPath = new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url);
const sample = {
  format, doc, engine, initMs: null, open: null, edit: null, save: null, layout: null, export: null,
  peakRssFirstMiB: null, peakRssMiB: null, errors: [],
};

async function loadXlsx() {
  const { initWasm, openWorkbook, exportXlsxMarkdown } = await import(packageName);
  await initWasm();
  return async (bytes, _font, time) => {
    const workbook = await time('open', () => openWorkbook(bytes, {
      calculation: { nowSerial: 46023, randSeed: 2181 },
    }));
    try {
      await time('edit', () => {
        const { activeSheet } = workbook.sheetInfo();
        const merges = workbook.mergedRanges(activeSheet, 'A1:A1048576');
        let count = 0;
        for (let row = 0; row < 1_048_576 && count < 200; row += 1) {
          if (merges.some(({ start, end }) => start.row < row && row <= end.row && start.col === 0)) continue;
          const receipt = workbook.editCell(activeSheet, row, 0, String(1000 + count));
          if (!receipt.applied) throw new Error(`Cell edit at A${row + 1} was not applied`);
          count += 1;
        }
        if (count !== 200) throw new Error('Fewer than 200 editable rows');
      });
      const saved = await time('save', () => workbook.save());
      await time('layout', () => {
        for (let index = 0; index < 20; index += 1) {
          workbook.displayList({ x: 0, y: index * 40, width: 800, height: 600 });
        }
      });
      await time('export', () => exportXlsxMarkdown(saved));
    } finally {
      workbook.dispose();
    }
  };
}

async function loadDocx() {
  console.debug = console.error;
  const [
    { exportDocxMarkdown, fontPackDiagnostics },
    { createYrsSession, saveYrsDocx },
    { buildResidentRegionLayoutRequest },
  ] = await Promise.all([
    import(packageName), import(`${packageName}/yrs`), import(`${packageName}/editor`),
  ]);
  const initial = await createYrsSession({ clientId: 1 });
  initial.destroy();
  await fontPackDiagnostics();
  await setImmediate();

  return async (bytes, font, time) => {
    const session = await createYrsSession({ clientId: 2 });
    try {
      const { document } = await time('open', () => session.seedFromDocx(bytes));
      await time('edit', () => {
        const marks = session.listComments().flatMap(({ id }) => session.resolveComment(id))
          .filter(({ story }) => story === 'body').flatMap(({ start, end }) => [start, end]);
        for (const { story, offset } of session.resolveRawMarks()) {
          if (story === 'body') marks.push(offset);
        }
        const spans = session.paragraphSpans('body');
        let start = 0;
        const paragraphs = session.paragraphs('body').filter(({ text, properties }, index) => {
          const { length } = spans[index];
          const end = start + length;
          const editable = length > 0 && text.length === length && !properties.bookmarks?.length
            && !marks.some(offset => start <= offset && offset <= end);
          start = end + 1;
          return editable;
        });
        if (!paragraphs.length) throw new Error('Document has no plain body paragraphs available for edits');
        for (let index = 0; index < 200; index += 1) {
          const { paraId } = paragraphs[index % paragraphs.length];
          const receipt = session.insertText({ story: 'body', paraId, offset: 0 }, 'Update ');
          if (!receipt.range) throw new Error(`Text insert ${index + 1} returned no range`);
        }
      });
      const saved = await time('save', async () => {
        const result = await saveYrsDocx(session, { updateModifiedDate: false });
        if (result.keptUnchanged || result.structureDropped) {
          throw new Error('DOCX save did not preserve the edits and structure');
        }
        return result.bytes;
      });
      await time('layout', () => {
        const fontId = session.registerFont(font);
        const request = buildResidentRegionLayoutRequest(document, 0, {});
        const compat = document.package.settings?.compatibilityFlags;
        request.measurement = {
          fontChains: {}, defaults: { fontSize: 11, fontFamily },
          compat: {
            noLeading: compat?.noLeading ?? false,
            doNotExpandShiftReturn: compat?.doNotExpandShiftReturn ?? false,
          },
          authoritativeShaping: true,
        };
        const requirements = JSON.parse(session.layoutFontRequirementsJson(JSON.stringify(request)));
        request.measurement.fontChains = Object.fromEntries(requirements.map(({ key }) => [key, [fontId]]));
        session.layoutDocumentWithRegionsRetainedJson(JSON.stringify(request));
      });
      await time('export', () => exportDocxMarkdown(saved, { revisionView: 'accepted' }));
    } finally {
      session.destroy();
    }
  };
}

async function loadPptx() {
  const { initWasm, openPresentation, exportPptxMarkdown } = await import(packageName);
  await initWasm();
  return async (bytes, font, time) => {
    const deck = await time('open', () => openPresentation(bytes, { clientId: 2 }));
    try {
      const slideCount = await time('edit', () => {
        const { slides } = deck.snapshot();
        if (!slides.length) throw new Error('Presentation has no slides');
        const slideId = slides[0].id;
        const { shapeId } = deck.addTextBox(slideId, {
          name: 'Benchmark text', text: 'Review', style: { fontFamily, fontSizePt: 14 },
          rect: { x: 100000, y: 200000, width: 3000000, height: 1000000 },
        });
        const content = deck.readContent({ slideIds: [slideId] });
        if (!content.ok) throw new Error(`Could not read the edited slide: ${JSON.stringify(content)}`);
        const story = content.stories.find(candidate => candidate.shapeId === shapeId);
        if (!story) throw new Error('Added text box has no text story');
        for (let index = 0; index < 100; index += 1) deck.insertText(story.storyId, 0, ' x');
        return slides.length;
      });
      const saved = await time('save', () => deck.save());
      await time('layout', () => {
        deck.registerFont({ family: fontFamily, bytes: font });
        deck.registerFallbackFont({ family: fontFamily, bytes: font });
        for (let index = 0; index < slideCount; index += 1) deck.layoutSlide(index);
      });
      await time('export', () => exportPptxMarkdown(saved));
    } finally {
      deck.dispose();
    }
  };
}

function addError(phase, step, error) {
  sample.errors.push({ phase, step, message: error instanceof Error ? error.message : String(error) });
}

async function runIteration(iterate, bytes, font, phase) {
  let step = 'open';
  const time = async (name, operation) => {
    step = name;
    const start = performance.now();
    const output = await operation();
    if (phase === 'measurement') sample[name] = performance.now() - start;
    step = 'between steps';
    return output;
  };
  try {
    await iterate(bytes, font, time);
  } catch (error) {
    addError(phase, step, error);
  }
}

let setupStep = 'input';
try {
  const bytes = await readFile(doc);
  const font = format === 'xlsx' ? undefined : await readFile(fontPath);
  setupStep = 'initMs';
  const load = { xlsx: loadXlsx, docx: loadDocx, pptx: loadPptx }[format];
  const start = performance.now();
  const iterate = await load();
  sample.initMs = performance.now() - start;

  await runIteration(iterate, bytes, font, 'warmup');
  sample.peakRssFirstMiB = process.resourceUsage().maxRSS / 1024;
  await runIteration(iterate, bytes, font, 'measurement');
} catch (error) {
  addError('setup', setupStep, error);
}
sample.peakRssMiB = process.resourceUsage().maxRSS / 1024;
process.stdout.write(`${JSON.stringify(sample)}\n`);
