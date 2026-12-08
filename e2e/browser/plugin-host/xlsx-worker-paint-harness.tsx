import { createRoot } from 'react-dom/client';
import JSZip from 'jszip';
import type { XlsxAsyncEditorApi } from '@betteroffice/xlsx-react';
import { XlsxEditor } from '../../../packages/xlsx-react/src/XlsxEditor';
import chartsUrl from '../../../packages/xlsx/test-fixtures/charts.xlsx?url';
import sampleUrl from '../../../packages/xlsx/test-fixtures/sample.xlsx?url';
import showcaseUrl from '../../../apps/demo/public/showcase.xlsx?url';
import syntheticFontUrl from '../../../crates/betteroffice-fonts/tests/fixtures/Synthetic-Regular.ttf?url';
import type { FontFaceLoader } from '../../../shared/fontFaceRequest';
import { pngFontsWorkbook } from '../../xlsx-png-fonts';
import { compareXlsxPixels, installXlsxFrameCapture, replayXlsxFrame, type XlsxFrameReplay, type XlsxRgba } from './xlsx-frame-capture';
import type { XlsxWorkerPaintReply } from './xlsx-worker-paint-worker';
import type { XlsxPaintFixture } from './xlsx-worker-paint-types';

const fixtureUrls = { charts: chartsUrl, sample: sampleUrl, showcase: showcaseUrl };
const officeRels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relationships = (id: string, type: string, target: string) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="${officeRels}/${type}" Target="${target}"/></Relationships>`;
const rtlText = 'ש 123';
const hebrewFamily = 'bo-xlsx-editor-Noto Sans Hebrew';
const calibriGlyph = 'A';
const pictureColor = '#238d61';

async function solidPng() {
  const canvas = new OffscreenCanvas(8, 8);
  const context = canvas.getContext('2d')!;
  context.fillStyle = pictureColor;
  context.fillRect(0, 0, canvas.width, canvas.height);
  return (await canvas.convertToBlob({ type: 'image/png' })).arrayBuffer();
}

async function syntheticWorkbook(fixture: 'picture' | 'rtl') {
  const zip = await JSZip.loadAsync(await pngFontsWorkbook());
  const path = 'xl/worksheets/sheet1.xml';
  const sheet = await zip.file(path)!.async('string');
  if (fixture === 'rtl') {
    zip.file(path, sheet.replace('<cols>', '<sheetViews><sheetView workbookViewId="0" rightToLeft="1"/></sheetViews><cols>')
      .replace('日本語 नमस्ते', rtlText));
  } else {
    zip.file(path, sheet.replace('ABCABC', calibriGlyph).replace('日本語 नमस्ते', 'anchored picture')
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
  if (fixture === 'picture' || fixture === 'rtl') return syntheticWorkbook(fixture);
  const response = await fetch(fixtureUrls[fixture]);
  if (!response.ok) throw new Error(`${fixture} fetch failed: ${response.status}`);
  return new Uint8Array(await response.arrayBuffer());
}

function paintInWorker(worker: Worker, replay: XlsxFrameReplay): Promise<XlsxRgba> {
  return new Promise((resolve, reject) => {
    const onMessage = ({ data }: MessageEvent<XlsxWorkerPaintReply>) => {
      clear();
      if ('error' in data) reject(new Error(data.error));
      else resolve(data.pixels);
    };
    const onError = (event: Event) => {
      clear();
      reject(new Error(event instanceof ErrorEvent ? event.message : 'Paint worker message could not be decoded'));
    };
    const clear = () => {
      worker.removeEventListener('message', onMessage);
      worker.removeEventListener('error', onError);
      worker.removeEventListener('messageerror', onError);
    };
    worker.addEventListener('message', onMessage);
    worker.addEventListener('error', onError);
    worker.addEventListener('messageerror', onError);
    try { worker.postMessage(replay); } catch (error) { clear(); reject(error); }
  });
}

async function mount(fixture: XlsxPaintFixture) {
  const capture = installXlsxFrameCapture();
  const file = await loadWorkbook(fixture);
  let loadFontFace: FontFaceLoader | undefined;
  if (fixture === 'picture' || fixture === 'rtl') {
    const response = await fetch(syntheticFontUrl);
    if (!response.ok) throw new Error(`Synthetic font fetch failed: ${response.status}`);
    const bytes = await response.arrayBuffer();
    loadFontFace = async ({ family, bold, italic }) =>
      family.trim().toLowerCase() === 'calibri' && !bold && !italic ? bytes : null;
  }
  const root = createRoot(document.getElementById('worker-paint-root')!);
  const editor = await new Promise<XlsxAsyncEditorApi>((resolve, reject) => {
    root.render(<XlsxEditor file={file} experimentalWorkerOpen readOnly showToolbar={false} loadFontFace={loadFontFace}
      onReady={(api) => { resolve(api); }} onError={reject} />);
  });
  const scroll = document.querySelector<HTMLElement>('[data-testid="xlsx-scroll"]')!;
  const canvas = scroll.querySelector('canvas')!;
  let worker: Worker | undefined;

  async function waitForPaint(zoom: number, x: number, y: number) {
    const deadline = performance.now() + 120_000;
    while (performance.now() < deadline) {
      const error = document.querySelector('[data-testid="xlsx-error"]');
      if (error) throw new Error(error.textContent ?? 'XLSX editor failed');
      const paint = capture.latest(canvas);
      const request = paint?.frame.request;
      if (paint && request && !paint.frame.provisional && !paint.list.conditionalPending && paint.picturesReady &&
        canvas.dataset.defaultFonts === 'settled' && document.fonts.status === 'loaded' &&
        request.dpr === devicePixelRatio && request.zoom === zoom && request.sheet === 0 &&
        request.viewport.x === x && request.viewport.y === y &&
        request.width === scroll.clientWidth && request.height === scroll.clientHeight &&
        canvas.width === Math.round(request.width * request.dpr) && canvas.height === Math.round(request.height * request.dpr)) return;
      await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
    }
    throw new Error(`${fixture} timed out waiting for a settled worker frame at zoom ${zoom}, viewport ${x},${y}`);
  }

  return {
    async compare(zoom: number, scrolled: boolean) {
      if (editor.commands.getState('zoom').value !== zoom) {
        const result = await editor.commands.execute('zoom', { scale: zoom });
        if (!result.ok) throw new Error(`${fixture} zoom failed: ${result.failure.message}`);
      }
      const top = scrolled ? 17 : 0;
      scroll.scrollTo(0, top);
      if (scroll.scrollLeft !== 0 || scroll.scrollTop !== top) throw new Error(`${fixture} could not scroll to 0,${top}`);
      await waitForPaint(zoom, 0, top / zoom);
      const { frame, replay, page, fontFor } = capture.snapshot(canvas);
      const { displayList, request } = frame;
      const picture = displayList.commands.find((command) => command.op === 'image');
      const picturePixel = picture && ((Math.floor((picture.y + picture.h / 2) * replay.scale) * replay.width +
        Math.floor((picture.x + picture.w / 2) * replay.scale)) * 4);
      const glyph = fixture === 'picture' ? calibriGlyph : fixture === 'rtl' ? rtlText : null;
      const family = fixture === 'rtl' ? hebrewFamily : 'Calibri';
      const command = displayList.commands.find((cmd) => cmd.op === 'text' && cmd.text === glyph);
      const fontFamily = command?.op === 'text' && replay.fonts.some(([name]) => name === family) &&
        fontFor(command).includes(`"${family}"`) ? family : null;
      const clip = { list: displayList, scale: replay.scale };
      const main = replayXlsxFrame(replay);
      worker ??= new Worker(new URL('./xlsx-worker-paint-worker.ts', import.meta.url), { type: 'module' });
      const offThread = await paintInWorker(worker, replay);
      const glyphDiff = fontFamily ? compareXlsxPixels(page, await paintInWorker(worker, {
        ...replay, fonts: replay.fonts.filter(([name]) => name !== fontFamily),
      }), clip).unexpectedPixels : 0;
      return {
        dpr: request.dpr, zoom: request.zoom, viewport: request.viewport,
        frozenChart: Boolean(displayList.grid?.frozenRows && displayList.grid.frozenCols &&
          displayList.charts?.some((chart) => !chart.placeholder)),
        merges: frame.mergedRanges.length,
        hasText: displayList.commands.some((command) => command.op === 'text' && command.text.length > 0),
        fontFamily, glyphDiff,
        pictureRgba: picturePixel === undefined ? [] : [...page.data.slice(picturePixel, picturePixel + 4)],
        page: compareXlsxPixels(page, main, clip),
        worker: compareXlsxPixels(main, offThread),
      };
    },
    close() { worker?.terminate(); root.unmount(); capture.dispose(); },
  };
}

const fixture = new URLSearchParams(location.search).get('fixture') as XlsxPaintFixture;
window.__xlsxWorkerPaint = mount(fixture);
