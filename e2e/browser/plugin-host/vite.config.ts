import { createRequire } from 'node:module';
import { basename, dirname, resolve } from 'node:path';
import { defineConfig, type Plugin } from 'vite';
import { docxFontsPlugin } from '../../../scripts/office-quality/renderer.mjs';
import { xlsx } from '../../../scripts/compare/sheets/gen.mjs';

const root = resolve(import.meta.dirname, '../../..');
const fromReact = createRequire(resolve(root, 'packages/docx-react/package.json'));
const tailwind = fromReact('tailwindcss');
const autoprefixer = fromReact('autoprefixer');
const paintCapture = '?xlsx-paint';
const paintCaptureImports = new Map([
  ['xlsx-worker-paint-harness.tsx', '../../../packages/xlsx-react/src/XlsxEditor'],
  [`XlsxEditor.tsx${paintCapture}`, './worker/XlsxWorkerEditor'],
  [`XlsxWorkerEditor.tsx${paintCapture}`, './XlsxPeerlessWorkerEditor'],
]);

const sourceSessionWorker: Plugin = {
  name: 'source-session-worker',
  enforce: 'pre',
  resolveId(source, importer) {
    if (source !== '#session-worker' || !importer) return null;
    const format = /\/packages\/(docx|pptx|xlsx)\/src\//.exec(importer)?.[1];
    if (!format) return null;
    return resolve(root, 'packages', format, 'src', format === 'docx' ? 'yrs' : 'session', 'sessionWorker.missing.ts');
  },
};

/** Serves the plugin-host harnesses against the package sources. */
export default defineConfig({
  root: import.meta.dirname,
  optimizeDeps: { entries: ['*.html', '!xlsx-worker-paint.html'] },
  define: { 'globalThis.__DOCX_PEERLESS_HARNESS__': JSON.stringify(process.env.DOCX_PEERLESS_HARNESS === '1') },
  plugins: [
    sourceSessionWorker,
    docxFontsPlugin(),
    {
      name: 'main-document-load-probe',
      enforce: 'pre',
      configureServer(server) {
        let wmedia: ReturnType<typeof xlsx> | undefined;
        server.middlewares.use('/xlsx-worker-paint-wmedia.xlsx', (_, response) => {
          response.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
          response.end(wmedia ??= xlsx('wmedia'));
        });
      },
      resolveId(source, importer) {
        if (importer && paintCaptureImports.get(basename(importer)) === source) {
          return `${resolve(dirname(importer), `${source}.tsx`)}${paintCapture}`;
        }
      },
      transform(source, id) {
        const file = id.split('?')[0];
        if (id.endsWith(`/xlsx-react/src/worker/XlsxPeerlessWorkerEditor.tsx${paintCapture}`)) {
          const paint = 'paintDisplayList(context, list, request.dpr * request.zoom, undefined, { resolveImage });';
          if (!source.includes(paint)) this.error('Update the XLSX worker frame capture for publish()');
          return source.replace(paint, `${paint}
            globalThis.__captureXlsxFrame?.(canvas, source.painted, list, context, resolveImage);`);
        }
        if (file.endsWith('/pptx/src/wasm/loader.ts')) {
          const construction = 'renderer = construct(() => new PptxRenderer());';
          if (!source.includes(construction)) this.error('Update the main-thread presentation engine capture');
          return source.replace(construction, `${construction} globalThis.__pptxMainEngineProbe?.capture();`);
        }
        if (file.endsWith('/xlsx/src/wasm/loader.ts')) {
          const wrapping = /(function wrapWorkbookDocument\([\s\S]*?\): WorkbookHandle \{)/;
          if (!wrapping.test(source)) this.error('Update the main-thread workbook capture for loader.ts');
          return source.replace(wrapping, '$1 globalThis.__xlsxMainEngineProbe?.capture();');
        }
        if (file.endsWith('/DocxEditor/peerless/PeerlessDocxEditor.tsx')) {
          const tracked = 'const trackedChanges = controller.trackedChanges();';
          if (!source.includes(tracked)) this.error('Update the peerless sidebar probe');
          return source.replace(tracked, `${tracked}
            useEffect(() => {
              if (!globalThis.__proposalSidebar || !commentReview?.value || !trackedChanges ||
                  trackedChanges !== controller.trackedChanges()) return;
              if (workerRevisionRequest(commentReview) && revisionRead?.version !== commentReview.version) return;
              globalThis.__proposalSidebar(trackedChanges.ids.size, trackedChanges.entries.length);
            }, [commentReview, revisionRead, trackedChanges]);`);
        }
        if (file.endsWith('/docx-react/src/components/DocxEditor.tsx')) {
          const open = 'workerRevisionsRef.current = () => setShowCommentsSidebar(true);';
          if (!source.includes(open)) this.error('Update the legacy sidebar probe');
          return source.replace(open, `${open}
            useEffect(() => {
              globalThis.__proposalSidebar?.(trackedChanges.length, trackedChanges.length);
            }, [trackedChanges]);`);
        }
        if (file.endsWith('/DocxEditor/hooks/useYrsCoreSession.ts')) {
          const creation = /const (\w+) = await yrs\.createYrsSession\([^;]+\);/g;
          if (!creation.test(source)) {
            this.error('Update the main-document session capture for useYrsCoreSession.ts');
          }
          return source.replace(creation, (statement, session) =>
            `${statement} globalThis.__workerProposalTest?.captureSession(${session});`
          );
        }
      },
    },
  ],
  resolve: {
    alias: [
      {
        find: /^@betteroffice\/docx-react$/,
        replacement: resolve(root, 'packages/docx-react/src/index.ts'),
      },
      {
        find: /^@betteroffice\/docx-react\/mini-toolbar$/,
        replacement: resolve(root, 'packages/docx-react/src/mini-toolbar.ts'),
      },
      {
        find: /^@betteroffice\/docx-react\/styles\.css$/,
        replacement: resolve(root, 'packages/docx-react/src/styles/editor.css'),
      },
      {
        find: /^@betteroffice\/docx-i18n\/(runtime|en)$/,
        replacement: resolve(root, 'packages/docx-i18n/src/$1.ts'),
      },
      {
        find: /^@betteroffice\/docx-i18n$/,
        replacement: resolve(root, 'packages/docx-i18n/src/index.ts'),
      },
      { find: /^@betteroffice\/docx$/, replacement: resolve(root, 'packages/docx/src/core.ts') },
      { find: /^@betteroffice\/docx\/(.*)$/, replacement: resolve(root, 'packages/docx/src/$1') },
      {
        find: /^@betteroffice\/pptx-react$/,
        replacement: resolve(root, 'packages/pptx-react/src/index.ts'),
      },
      {
        find: /^@betteroffice\/pptx-i18n\/(editor|proposals|runtime)$/,
        replacement: resolve(root, 'packages/pptx-i18n/src/$1.ts'),
      },
      {
        find: /^@betteroffice\/pptx-i18n$/,
        replacement: resolve(root, 'packages/pptx-i18n/src/index.ts'),
      },
      { find: /^@betteroffice\/pptx$/, replacement: resolve(root, 'packages/pptx/src/index.ts') },
      { find: /^@betteroffice\/pptx\/(.*)$/, replacement: resolve(root, 'packages/pptx/src/$1') },
      {
        find: /^@betteroffice\/xlsx-react$/,
        replacement: resolve(root, 'packages/xlsx-react/src/index.ts'),
      },
      {
        find: /^@betteroffice\/xlsx-i18n\/(runtime|en)$/,
        replacement: resolve(root, 'packages/xlsx-i18n/src/$1.ts'),
      },
      {
        find: /^@betteroffice\/xlsx-i18n$/,
        replacement: resolve(root, 'packages/xlsx-i18n/src/index.ts'),
      },
      { find: /^@betteroffice\/xlsx$/, replacement: resolve(root, 'packages/xlsx/src/index.ts') },
      { find: /^@betteroffice\/xlsx\/(.*)$/, replacement: resolve(root, 'packages/xlsx/src/$1') },
    ],
  },
  css: {
    postcss: {
      plugins: [
        tailwind({ config: resolve(root, 'packages/docx-react/tailwind.config.js') }),
        autoprefixer(),
      ],
    },
  },
  server: { fs: { allow: [root] } },
  worker: { format: 'es', plugins: () => [sourceSessionWorker] },
});
