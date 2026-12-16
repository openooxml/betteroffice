import { createRoot } from 'react-dom/client';
import JSZip from 'jszip';
import type { XlsxAsyncEditorApi } from '@betteroffice/xlsx-react';
import { initWasm, openWorkbook } from '@betteroffice/xlsx';
import { XlsxEditor } from '../../../packages/xlsx-react/src/XlsxEditor';
import { xlsxSessionPaintPixels } from '../../../packages/xlsx-react/src/worker/sessionPaint';
import { xlsxPaintScriptFamilies, xlsxSessionPaint } from '@betteroffice/shared/office-session/xlsxSessionPaint';
import { cellScriptFontKey } from '@betteroffice/shared/office-session/xlsxScriptFonts';
import chartsUrl from '../../../packages/xlsx/test-fixtures/charts.xlsx?url';
import sampleUrl from '../../../packages/xlsx/test-fixtures/sample.xlsx?url';
import showcaseUrl from '../../../apps/demo/public/showcase.xlsx?url';
import syntheticFontUrl from '../../../crates/betteroffice-fonts/tests/fixtures/Synthetic-Regular.ttf?url';
import syntheticBoldUrl from '../../../crates/betteroffice-fonts/tests/fixtures/Synthetic-Bold.ttf?url';
import hebrewControlUrl from '../../../packages/fonts/assets/NotoSansHebrew-Bold.ttf?url';
import type { FontFaceLoader } from '@betteroffice/shared/fontFaceRequest';
import { pngFontsWorkbook } from '../../xlsx-png-fonts';
import { compareXlsxPixels, installXlsxFrameCapture, replayXlsxFrame, type XlsxFrameReplay } from './xlsx-frame-capture';
import type { XlsxWorkerPaintReply, XlsxWorkerPaintRequest, XlsxWorkerPaintResult } from './xlsx-worker-paint-worker';
import type { XlsxPaintFixture } from './xlsx-worker-paint-types';

const fixtureUrls = { charts: chartsUrl, sample: sampleUrl, showcase: showcaseUrl, wmedia: '/xlsx-worker-paint-wmedia.xlsx' };
const officeRels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relationships = (id: string, type: string, target: string) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="${officeRels}/${type}" Target="${target}"/></Relationships>`;
const rtlText = 'ש 123';
const hebrewFamily = 'bo-xlsx-editor-Noto Sans Hebrew';
const syntheticFamily = 'BetterOffice Paint Synthetic';
const syntheticGlyph = 'A';
const missingFamily = 'BetterOffice Paint Missing 9b16d461';
const mixedText = 'ABC עברית العربية 日本語 नमस्ते';
const mixedScripts = [['hebrew', 'עברית'], ['arabic', 'العربية'], ['devanagari', 'नमस्ते']] as const;
const pictureColor = '#238d61';
const stageTimeout = 30_000;

async function withDeadline<T>(promise: Promise<T>, stage: string): Promise<T> {
  let timer: number | undefined;
  try {
    return await Promise.race([promise, new Promise<never>((_, reject) => {
      timer = window.setTimeout(() => reject(new Error(`timed out after ${stageTimeout} ms`)), stageTimeout);
    })]);
  } catch (error) {
    throw new Error(`${stage}: ${error instanceof Error ? error.message : String(error)}`);
  } finally {
    window.clearTimeout(timer);
  }
}

async function solidPng() {
  const canvas = new OffscreenCanvas(8, 8);
  const context = canvas.getContext('2d')!;
  context.fillStyle = pictureColor;
  context.fillRect(0, 0, canvas.width, canvas.height);
  return (await canvas.convertToBlob({ type: 'image/png' })).arrayBuffer();
}

async function syntheticWorkbook(fixture: Exclude<XlsxPaintFixture, keyof typeof fixtureUrls>) {
  if (fixture === 'missing') return pngFontsWorkbook({ family: missingFamily, latinOnly: true });
  const zip = await JSZip.loadAsync(await pngFontsWorkbook({ family: syntheticFamily }));
  const path = 'xl/worksheets/sheet1.xml';
  const sheet = await zip.file(path)!.async('string');
  if (fixture === 'mixed') {
    zip.file(path, sheet.replace('width="40"', 'width="88"').replace('日本語 नमस्ते', mixedText));
  } else if (fixture === 'rtl') {
    zip.file(path, sheet.replace('<cols>', '<sheetViews><sheetView workbookViewId="0" rightToLeft="1"/></sheetViews><cols>')
      .replace('日本語 नमस्ते', rtlText));
  } else {
    zip.file(path, sheet.replace('ABCABC', syntheticGlyph).replace('日本語 नमस्ते', 'anchored picture')
      .replace('<worksheet ', `<worksheet xmlns:r="${officeRels}" `)
      .replace('</worksheet>', '<drawing r:id="rIdDrawing"/></worksheet>'));
    const types = await zip.file('[Content_Types].xml')!.async('string');
    zip.file('[Content_Types].xml', types.replace('</Types>',
      '<Default Extension="png" ContentType="image/png"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'));
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', relationships('rIdDrawing', 'drawing', '../drawings/drawing1.xml'));
    zip.file('xl/drawings/_rels/drawing1.xml.rels', relationships('rIdImage', 'image', '../media/picture.png'));
    zip.file('xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${officeRels}">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>9525</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>9525</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="2" name="Solid colour"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>`);
    zip.file('xl/media/picture.png', await solidPng());
  }
  return zip.generateAsync({ type: 'uint8array' });
}

async function loadWorkbook(fixture: XlsxPaintFixture) {
  if (fixture === 'picture' || fixture === 'rtl' || fixture === 'mixed' || fixture === 'missing') return syntheticWorkbook(fixture);
  const response = await fetch(fixtureUrls[fixture]);
  if (!response.ok) throw new Error(`${fixture} fetch failed: ${response.status}`);
  return new Uint8Array(await response.arrayBuffer());
}

async function loadFontBytes(url: string) {
  const response = await fetch(url);
  if (!response.ok) throw new Error(`Font fetch failed (${response.status}): ${url}`);
  return response.arrayBuffer();
}

function startPaintWorker(stage: string) {
  try {
    return new Worker(new URL('./xlsx-worker-paint-worker.ts', import.meta.url), { type: 'module' });
  } catch (error) {
    throw new Error(`${stage}: module worker could not start: ${String(error)}`);
  }
}

function paintInWorker(worker: Worker, replay: XlsxWorkerPaintRequest, stage: string): Promise<XlsxWorkerPaintResult> {
  return new Promise((resolve, reject) => {
    const fail = (message: string) => {
      clear();
      reject(new Error(`${stage}: ${message}`));
    };
    const onMessage = ({ data }: MessageEvent<XlsxWorkerPaintReply>) => {
      if ('stage' in data) console.log(`${stage}: ${data.stage}`);
      else if ('error' in data) fail(data.error);
      else { clear(); resolve(data); }
    };
    const onError = (event: ErrorEvent) => fail(event.message || 'module worker failed to load');
    const onMessageError = () => fail('worker reply could not be decoded');
    const clear = () => {
      window.clearTimeout(timer);
      worker.removeEventListener('message', onMessage);
      worker.removeEventListener('error', onError);
      worker.removeEventListener('messageerror', onMessageError);
    };
    const timer = window.setTimeout(() => fail(`timed out after ${stageTimeout} ms`), stageTimeout);
    worker.addEventListener('message', onMessage);
    worker.addEventListener('error', onError);
    worker.addEventListener('messageerror', onMessageError);
    try { worker.postMessage(replay); } catch (error) { fail(String(error)); }
  });
}

async function mount(fixture: XlsxPaintFixture) {
  const pictureSource = `url(${JSON.stringify(syntheticFontUrl)})`;
  const capture = installXlsxFrameCapture(fixture === 'picture' ? [[syntheticFamily,
    `url(${JSON.stringify(new URL(syntheticFontUrl, location.href).href)})`]] : []);
  const file = await loadWorkbook(fixture);
  let style: HTMLStyleElement | undefined;
  if (fixture === 'picture') {
    style = document.createElement('style');
    style.textContent = `@font-face { font-family: "${syntheticFamily}"; src: ${pictureSource}; }`;
    document.head.append(style);
    if (!(await document.fonts.load(`24px "${syntheticFamily}"`, syntheticGlyph)).length) {
      throw new Error('CSS fixture face did not load');
    }
  }
  let loadFontFace: FontFaceLoader | undefined;
  if (fixture === 'rtl') {
    const bytes = await loadFontBytes(syntheticFontUrl);
    loadFontFace = async ({ family, bold, italic }) =>
      family.trim().toLowerCase() === syntheticFamily.toLowerCase() && !bold && !italic ? bytes : null;
  }
  const hebrewControl = fixture === 'rtl' ? await loadFontBytes(hebrewControlUrl) : undefined;
  const root = createRoot(document.getElementById('worker-paint-root')!);
  const editor = await new Promise<XlsxAsyncEditorApi>((resolve, reject) => {
    const fonts = fixture === 'mixed' ? [{ family: syntheticFamily, src: syntheticFontUrl }] : undefined;
    root.render(<XlsxEditor file={file} experimentalWorkerOpen readOnly showToolbar={false} loadFontFace={loadFontFace}
      fonts={fonts} fontSource={fonts ? 'bundled' : fixture === 'picture' || fixture === 'missing' ? 'backstop' : undefined}
      onReady={(api) => { resolve(api); }} onError={reject} />);
  });
  const scroll = document.querySelector<HTMLElement>('[data-testid="xlsx-scroll"]')!;
  const canvas = scroll.querySelector('canvas')!;

  function waitForPaint(stage: string, zoom: number, x: number, y: number) {
    const state = () => {
      const paint = capture.latest(canvas);
      const { clientWidth: width, clientHeight: height } = scroll;
      const dpr = devicePixelRatio;
      return {
        editorError: document.querySelector('[data-testid="xlsx-error"]')?.textContent ?? null,
        captured: Boolean(paint),
        provisional: paint?.frame.provisional ?? null,
        conditionalPending: paint?.list.conditionalPending ?? null,
        picturesReady: paint?.picturesReady ?? null,
        'canvas.dataset.defaultFonts': canvas.dataset.defaultFonts ?? null,
        'document.fonts.status': document.fonts.status,
        request: paint?.frame.request ?? null,
        expectedRequest: { dpr, zoom, sheet: 0, viewport: { x, y }, width, height },
        canvas: { width: canvas.width, height: canvas.height },
        expectedCanvas: { width: Math.round(width * dpr), height: Math.round(height * dpr) },
      };
    };
    return new Promise<void>((resolve, reject) => {
      let frame = 0;
      const timer = window.setTimeout(() => {
        cancelAnimationFrame(frame);
        reject(new Error(`${stage} timed out after ${stageTimeout} ms: ${JSON.stringify(state())}`));
      }, stageTimeout);
      function check() {
        const current = state();
        const { request, expectedRequest, expectedCanvas, editorError } = current;
        if (editorError !== null) {
          window.clearTimeout(timer);
          reject(new Error(`${stage}: ${editorError || 'XLSX editor failed'}`));
        } else if (current.captured && request && !current.provisional && !current.conditionalPending && current.picturesReady &&
          current['canvas.dataset.defaultFonts'] === 'settled' && current['document.fonts.status'] === 'loaded' &&
          request.dpr === expectedRequest.dpr && request.zoom === expectedRequest.zoom && request.sheet === expectedRequest.sheet &&
          request.viewport.x === expectedRequest.viewport.x && request.viewport.y === expectedRequest.viewport.y &&
          request.width === expectedRequest.width && request.height === expectedRequest.height &&
          current.canvas.width === expectedCanvas.width && current.canvas.height === expectedCanvas.height) {
          window.clearTimeout(timer);
          resolve();
        } else {
          frame = requestAnimationFrame(check);
        }
      }
      check();
    });
  }

  return {
    async compare(zoom: number, scrolled: boolean) {
      const label = `${fixtureLabel} zoom=${zoom} ${scrolled ? 'scrolled' : 'origin'}`;
      if (editor.commands.getState('zoom').value !== zoom) {
        const stage = `${label} zoom command`;
        console.log(stage);
        const result = await withDeadline(editor.commands.execute('zoom', { scale: zoom }), stage);
        if (!result.ok) throw new Error(`${stage}: ${result.failure.message}`);
      }
      const top = scrolled ? 17 : 0;
      scroll.scrollTo(0, top);
      if (scroll.scrollLeft !== 0 || scroll.scrollTop !== top) throw new Error(`${label} could not scroll to 0,${top}`);
      const paintStage = `${label} waitForPaint`;
      console.log(paintStage);
      await waitForPaint(paintStage, zoom, 0, top / zoom);
      console.log(`${label} page replay`);
      const { frame, replay, page, fontFor } = capture.snapshot(canvas);
      const { displayList, request } = frame;
      const picture = displayList.commands.find((command) => command.op === 'image');
      const picturePixel = picture && ((Math.floor((picture.y + picture.h / 2) * replay.scale) * replay.width +
        Math.floor((picture.x + picture.w / 2) * replay.scale)) * 4);
      const glyph = fixture === 'picture' ? syntheticGlyph : fixture === 'rtl' ? rtlText : null;
      const family = fixture === 'rtl' ? hebrewFamily : syntheticFamily;
      const command = displayList.commands.find((cmd) => cmd.op === 'text' && cmd.text === glyph);
      const text = command?.op === 'text' ? command : undefined;
      const glyphProbe = text && { text: text.text, font: fontFor(text) };
      const fontFamily = glyphProbe?.font.includes(`"${family}"`) && replay.fonts.some(([name]) => name === family) ? family : null;
      const clip = { list: displayList, scale: replay.scale };
      const main = replayXlsxFrame(replay);
      const pageComparison = compareXlsxPixels(page, main, fixture === 'charts' ? { ...clip, label: `${label} page vs main` } : clip);
      const workerStage = `${label} session worker pixels`;
      console.log(workerStage);
      const readPixels = xlsxSessionPaintPixels.get(canvas);
      if (!readPixels) throw new Error(`${workerStage}: no session paint was requested`);
      const scriptFamilies = capture.latest(canvas)?.list[xlsxPaintScriptFamilies];
      const offThread = await withDeadline(readPixels(), workerStage);
      console.log(`${label} fontBytes=${offThread.fontBytes} transferredBytes=${offThread.transferredBytes} copiedBytes=${offThread.copiedBytes}`);
      const scriptFaces = fixture === 'mixed' ? await Promise.all(mixedScripts.map(async ([script, sample]) => {
        const family = scriptFamilies?.get(cellScriptFontKey({ script, fontFamily: syntheticFamily, bold: false, italic: false }));
        const inStack = family && replay.scriptFonts.some(([, families]) => families.includes(family));
        const page = inStack && (await document.fonts.load(`24px "${family}"`, sample))
          .some((face) => face.status === 'loaded' && face.family.replace(/^(['"])(.*)\1$/, '$2') === family);
        return { script, page: page ? family! : null,
          worker: family && offThread.loadedFamilies.includes(family.toLowerCase()) ? family : null };
      })) : [];
      let glyphDiff = 0;
      let controlGlyphMetrics: XlsxWorkerPaintResult['glyphMetrics'];
      if (glyphProbe) {
        const fonts: XlsxFrameReplay['fonts'] = hebrewControl
          ? replay.fonts.map(([name, source, descriptors]) => [name, name === family ? hebrewControl : source, descriptors])
          : replay.fonts.filter(([name]) => name !== family);
        const glyphStage = `${workerStage} ${hebrewControl ? 'with bold Hebrew control' : `without ${family}`}`;
        console.log(glyphStage);
        const controlWorker = startPaintWorker(glyphStage);
        try {
          const control = await paintInWorker(controlWorker, { ...replay, fonts, glyphProbe }, glyphStage);
          glyphDiff = compareXlsxPixels(offThread, control.pixels, clip).unexpectedPixels;
          controlGlyphMetrics = control.glyphMetrics;
        } finally {
          controlWorker.terminate();
        }
      }
      if (glyph && glyphDiff === 0) {
        const rect = text?.clip ?? text?.rotationBox;
        const viewportWidth = Math.min(displayList.width, replay.width / replay.scale);
        const viewportHeight = Math.min(displayList.height, replay.height / replay.scale);
        const rectInsideViewport = rect ? rect.x >= 0 && rect.y >= 0 && rect.x + rect.w <= viewportWidth &&
          rect.y + rect.h <= viewportHeight : null;
        const fonts = replay.fonts.filter(([name]) => name === family).map(([, source, descriptors]) => ({
          descriptors: descriptors ?? null,
          sourceKind: typeof source === 'string' ? 'CSS' : 'binary',
          byteLength: typeof source === 'string' ? new TextEncoder().encode(source).byteLength : source.byteLength,
        }));
        console.log(`${label} glyphDiff=0 ${JSON.stringify({
          glyph, family, fontString: glyphProbe?.font ?? null,
          command: text ? { x: text.x, y: text.y, w: rect?.w ?? null, h: rect?.h ?? null, clip: text.clip ?? null } : null,
          rectInsideViewport, fonts, controlWorker: controlGlyphMetrics ?? null,
        })}`);
      }
      return {
        dpr: request.dpr, zoom: request.zoom, viewport: request.viewport,
        frozenChart: Boolean(displayList.grid?.frozenRows && displayList.grid.frozenCols &&
          displayList.charts?.some((chart) => !chart.placeholder)),
        merges: frame.mergedRanges.length,
        hasText: displayList.commands.some((command) => command.op === 'text' && command.text.length > 0),
        fixtureText: displayList.commands.some((command) => command.op === 'text' &&
          (fixture === 'mixed' ? command.text === mixedText : command.fontFamily === missingFamily)),
        fontBytes: offThread.fontBytes,
        transferredBytes: offThread.transferredBytes, copiedBytes: offThread.copiedBytes,
        pageFamilies: replay.fonts.map(([name]) => name),
        workerFamilies: offThread.loadedFamilies,
        scriptFaces,
        hasPicture: picture !== undefined,
        fontFamily, glyphDiff,
        pictureRgba: picturePixel === undefined ? [] : [...page.data.slice(picturePixel, picturePixel + 4)],
        page: pageComparison,
        worker: compareXlsxPixels(main, offThread),
      };
    },
    async pngEqual() {
      const target = { sheet: 0, range: 'A1' };
      const empty = { fonts: [] };
      const bold = { fonts: [{ family: syntheticFamily, bytes: new Uint8Array(await loadFontBytes(syntheticBoldUrl)) }] };
      const regular = { fonts: [{ family: syntheticFamily, bytes: new Uint8Array(await loadFontBytes(syntheticFontUrl)) }] };
      const workerEmpty = await editor.renderPng(target, empty);
      const workerBold = await editor.renderPng(target, bold);
      style?.remove();
      await initWasm(undefined, { png: false });
      const workbook = openWorkbook(file);
      try {
        const referenceEmpty = await workbook.renderPng(target, empty);
        const referenceBold = await workbook.renderPng(target, bold);
        const referenceRegular = await workbook.renderPng(target, regular);
        const equal = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((byte, index) => byte === b[index]);
        return workerEmpty[0] === 137 && workerEmpty[1] === 80 && workerEmpty[2] === 78 && workerEmpty[3] === 71
          && equal(workerEmpty, referenceEmpty) && equal(workerBold, referenceBold)
          && !equal(referenceRegular, referenceEmpty) && !equal(referenceRegular, referenceBold)
          && !equal(referenceBold, referenceEmpty);
      } finally { workbook.dispose(); }
    },
    close() {
      root.unmount();
      capture.dispose();
      style?.remove();
      return !xlsxSessionPaintPixels.has(canvas);
    },
  };
}

const fixture = new URLSearchParams(location.search).get('fixture') as XlsxPaintFixture;
const fixtureLabel = `[xlsx-worker-paint] ${fixture} dpr=${devicePixelRatio}`;
const mountStage = `${fixtureLabel} mount/load`;
console.log(mountStage);
(globalThis as Record<symbol, unknown>)[xlsxSessionPaint] = true;
window.__xlsxWorkerPaint = withDeadline(mount(fixture), mountStage);
void window.__xlsxWorkerPaint.catch(() => {});
