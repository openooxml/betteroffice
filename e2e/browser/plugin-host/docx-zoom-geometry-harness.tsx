import { createFontProvider } from '@betteroffice/fonts';
import { createRoot } from 'react-dom/client';
import { useEffect, useRef, useState } from 'react';
import JSZip from 'jszip';
import {
  DocxEditor,
  defineDocxPlugin,
  type DocxEditorRef,
  type DocxGeometryTarget,
  type DocxPluginContext,
  type DocxPluginGeometry,
} from '@betteroffice/docx-react';
import { setGoogleFontsEnabled } from '@betteroffice/docx/utils';
import fontUrl from '../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf?url';
import '../../../packages/docx-react/src/styles/editor.css';

type Rect = { x: number; y: number; width: number; height: number };

interface ZoomEvent {
  type: string;
  layoutId: string | null;
  layoutZoom: number | null;
  geometryPresent: boolean | null;
  viewportNull: boolean | null;
}

interface ZoomRead {
  ok: boolean;
  code: string | null;
  layoutId: string | null;
  zoom: number | null;
  rect: (Rect & { pageIndex: number }) | null;
  pageRect: Rect | null;
}

type Which = 'held' | 'fresh' | 'evented';

interface ZoomGeometryApi {
  ready(): boolean;
  whenLayoutComplete(): Promise<number>;
  target(): Promise<DocxGeometryTarget | null>;
  read(which: Which): Promise<ZoomRead>;
  setZoom(zoom: number): void;
  setWidth(px: number): void;
  setHidden(hidden: boolean): void;
  editText(): Promise<unknown>;
  events(): ZoomEvent[];
}

const engine = new URLSearchParams(window.location.search).get('engine');
const inThread = engine === 'in-thread';
const legacySync = engine === 'legacy-sync';
setGoogleFontsEnabled(false);

const probe = {
  editor: null as DocxEditorRef | null,
  wrapper: null as HTMLDivElement | null,
  held: null as DocxPluginGeometry | null,
  fresh: null as DocxPluginGeometry | null,
  evented: null as DocxPluginGeometry | null,
  events: [] as ZoomEvent[],
};

function failureCode(result: { ok: boolean; failure?: { code: string } } | undefined): string {
  return result && !result.ok && result.failure ? result.failure.code : 'layout-unavailable';
}

const api: ZoomGeometryApi = {
  ready() {
    return !!probe.editor && !!probe.held && !!probe.fresh &&
      !!document.querySelector('canvas[data-page-index="0"]');
  },
  whenLayoutComplete() {
    if (!probe.editor) return Promise.reject(new Error('Editor is not ready'));
    return probe.editor.whenLayoutComplete();
  },
  async target() {
    const editor = probe.editor;
    if (!editor) return null;
    const read = await editor.readParagraphs({ story: 'body', view: 'accepted' });
    if (!read.ok) return null;
    const paragraph = read.paragraphs.find((candidate) => candidate.text.includes('brown fox'));
    if (!paragraph) return null;
    const start = paragraph.text.indexOf('brown fox');
    return {
      kind: 'range',
      version: read.version,
      range: {
        story: 'body',
        view: 'accepted',
        start: { paraId: paragraph.paraId, offset: start },
        end: { paraId: paragraph.paraId, offset: start + 'brown fox'.length },
      },
    };
  },
  async read(which) {
    const geometry = probe[which];
    if (!geometry) {
      return { ok: false, code: 'layout-unavailable', layoutId: null, zoom: null, rect: null, pageRect: null };
    }
    const base = { layoutId: geometry.layout.id, zoom: geometry.layout.zoom };
    const target = await api.target();
    if (!target) return { ok: false, code: 'missing-target', ...base, rect: null, pageRect: null };
    const [batched] = await geometry.readAnchorGeometries([target]);
    const single = geometry.getAnchorGeometry(target);
    const ok = !!batched?.ok && single.ok;
    const answer = batched?.ok ? batched : single;
    return {
      ok,
      code: ok ? null : batched?.ok ? failureCode(single) : failureCode(batched),
      ...base,
      rect: answer.ok ? answer.rects[0] ?? answer.anchor : null,
      pageRect: answer.ok ? answer.pageRect : null,
    };
  },
  setZoom(zoom) {
    probe.editor?.setZoom(zoom);
  },
  setWidth(px) {
    if (probe.wrapper) probe.wrapper.style.width = `${px}px`;
  },
  setHidden(hidden) {
    if (probe.wrapper) probe.wrapper.style.display = hidden ? 'none' : '';
  },
  async editText() {
    const editor = probe.editor;
    if (!editor) return { ok: false };
    const read = await editor.readParagraphs({ story: 'body', view: 'accepted' });
    if (!read.ok) return read;
    const paragraph = read.paragraphs.find((candidate) => candidate.text.includes('brown fox'));
    if (!paragraph) return { ok: false };
    return editor.applyEdits({
      expectVersion: read.version,
      steps: [{
        op: 'insertText',
        target: { kind: 'paragraph', story: 'body', paraId: paragraph.paraId },
        at: 'end',
        text: '!',
      }],
    });
  },
  events() {
    return [...probe.events];
  },
};

(window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry = api;

function ZoomOverlay({ geometry }: { context: DocxPluginContext<null>; geometry: DocxPluginGeometry }) {
  useEffect(() => {
    probe.held = geometry;
  }, [geometry.layout.id, geometry.layout.version, geometry.layout.zoom]);
  useEffect(() => {
    probe.fresh = geometry;
  }, [geometry]);
  return null;
}

const plugin = defineDocxPlugin({
  id: 'probe.zoom-geometry',
  createState: () => null,
  onEvent(context, event) {
    if (event.type === 'layout-change') {
      probe.events.push({
        type: event.type,
        layoutId: event.layout?.id ?? null,
        layoutZoom: event.layout?.zoom ?? null,
        geometryPresent: context.geometry !== null,
        viewportNull: null,
      });
      probe.evented = context.geometry;
      return;
    }
    if (event.type === 'viewport-change') {
      probe.events.push({
        type: event.type,
        layoutId: null,
        layoutZoom: null,
        geometryPresent: null,
        viewportNull: event.viewport === null,
      });
      return;
    }
    probe.events.push({ type: event.type, layoutId: null, layoutZoom: null, geometryPresent: null, viewportNull: null });
  },
  overlay: ZoomOverlay,
});

const PLUGINS = [plugin];
const faces = [{ family: 'Liberation Sans', src: fontUrl }];
const fonts = createFontProvider();

function escapeXml(text: string) {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function paragraph(text: string) {
  return `<w:p><w:r><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

async function buildDocument() {
  const filler = Array.from({ length: 60 }, (_, index) =>
    paragraph(`Filler paragraph ${index + 1} keeps the document moving through several pages with ordinary prose that wraps across lines and gives the layout more body text to place on each page.`));
  const body = [
    paragraph('The quick brown fox jumps over the lazy dog.'),
    ...filler,
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/><w:docGrid w:linePitch="360"/></w:sectPr>',
  ].join('');
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`);
  return zip.generateAsync({ type: 'arraybuffer' });
}

function Harness() {
  const [buffer, setBuffer] = useState<ArrayBuffer | null>(null);
  const editor = useRef<DocxEditorRef | null>(null);
  useEffect(() => {
    void buildDocument().then(setBuffer);
  }, []);
  if (!buffer) return null;
  return (
    <div
      ref={(element) => { probe.wrapper = element; }}
      style={{ width: 1000, height: '100%', margin: '0 auto' }}
    >
      {legacySync ? (
        <DocxEditor
          ref={(value) => { editor.current = value; probe.editor = value; }}
          documentBuffer={buffer}
          legacySyncApi
          plugins={PLUGINS}
          fonts={faces}
          measurementFontProvider={fonts}
        />
      ) : (
        <DocxEditor
          ref={(value) => { editor.current = value; probe.editor = value; }}
          documentBuffer={buffer}
          experimentalWorkerOpen={inThread ? false : undefined}
          plugins={PLUGINS}
          fonts={faces}
          measurementFontProvider={inThread ? undefined : fonts}
        />
      )}
    </div>
  );
}

createRoot(document.getElementById('root')!).render(<Harness />);
