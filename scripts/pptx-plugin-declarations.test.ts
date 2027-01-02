import { expect, test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import {
  copyFileSync,
  cpSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';

const root = resolve(import.meta.dir, '..');
const declarationMode = process.env.BETTEROFFICE_PACKAGE_DECLARATIONS;
const PACKAGES = ['fonts', 'pptx-i18n', 'pptx', 'pptx-react'];
const LINKED = ['react', 'react-dom', '@types/react', '@types/react-dom', 'csstype'];

const CONSUMER = `import {
  PptxEditor,
  PptxPluginToolbar,
  ToolbarCommandButton,
  definePptxPlugin,
  usePptxCommand,
  type PptxPluginContext,
  type PptxAnchorGeometryResult,
  type PptxGeometryTarget,
  type PptxPluginRect,
  type PptxPluginGrant,
  type PptxPluginNavigationResult,
  type BundledFontFace,
  type PptxBundledFont,
} from '@betteroffice/pptx-react';
import { resolveMetricCompatFace } from '@betteroffice/fonts';
import { en, type LocaleStrings } from '@betteroffice/pptx-i18n';
import enDefault, { en as enSubpath } from '@betteroffice/pptx-i18n/en';
import { createT, deepMerge, editorEn } from '@betteroffice/pptx-i18n/editor';
import {
  createT as createRuntimeT,
  deepMerge as mergeRuntimeStrings,
  type TFunction,
} from '@betteroffice/pptx-i18n/runtime';
import { proposalEn } from '@betteroffice/pptx-i18n/proposals';

const english: LocaleStrings[] = [en, enSubpath, enDefault];
const proposalLabel: string = proposalEn.proposals.layoutChanged;
const translated: string = createT(en)('proposals.layoutChanged');
const runtimeT: TFunction = createRuntimeT(
  mergeRuntimeStrings(enDefault, { toolbar: { save: 'Save presentation' } }) as LocaleStrings,
);
void [english, proposalLabel, translated, deepMerge(editorEn, proposalEn), runtimeT('toolbar.save')];

type State = { count: number };

function Panel({ context }: { context: PptxPluginContext<State> }) {
  const mark = usePptxCommand('plugin:acme.review/mark');
  return <button onClick={() => void mark.execute()}>{context.state.count} {mark.label}</button>;
}

export const review = definePptxPlugin<State>({
  id: 'acme.review',
  createState: () => ({ count: 0 }),
  async onEvent(context, event) {
    const focused: boolean = context.snapshot.focused;
    const locale: string = context.snapshot.locale;
    void [focused, locale];
    const viewport: PptxPluginRect | undefined = context.geometry?.viewport;
    void viewport;
    switch (event.type) {
      case 'focus-change': {
        const focused: boolean = event.focused;
        void focused;
        break;
      }
      case 'locale-change': {
        const locale: string = event.locale;
        void locale;
        break;
      }
      case 'viewport-change': {
        const viewport: PptxPluginRect | null = event.viewport;
        void viewport;
        break;
      }
    }
    if (event.type === 'selection-change' && event.selection?.target.kind === 'text') {
      const target: PptxGeometryTarget = {
        ...event.selection.target, kind: 'range', version: event.version, slideId: event.selection.slideId,
      };
      const anchor: PptxAnchorGeometryResult | undefined = context.geometry?.getAnchorGeometry({ kind: 'selection' });
      const anchors: PptxAnchorGeometryResult[] | undefined = await context.geometry?.readAnchorGeometries([target, { kind: 'selection' }]);
      if (anchor?.ok) {
        const rects: readonly PptxPluginRect[] = anchor.rects;
        const caret: PptxPluginRect = anchor.anchor;
        const pageRect: PptxPluginRect = anchor.pageRect;
        const version: string = anchor.version;
        const layoutId: string = anchor.layoutId;
        void [rects, caret, pageRect, version, layoutId];
      } else if (anchor) {
        const code: 'stale-version' | 'missing-target' | 'layout-unavailable' = anchor.failure.code;
        const message: string = anchor.failure.message;
        void [code, message];
      }
      void anchors;
      const result: PptxPluginNavigationResult = await context.navigation.selectText(
        { slideId: event.selection.slideId, ...event.selection.target },
        { expectVersion: event.version }
      );
      void result;
    }
    if (event.type !== 'document-change') return;
    const read = await context.read.readContent();
    if (read.ok) context.setState({ count: read.slides.length }, read.version);
  },
  panel: { title: 'Review', placement: 'right', render: Panel },
  overlay: ({ geometry }) => (
    <div style={{ left: geometry.toOverlayRect({ space: 'slide-emu', rect: { x: 0, y: 0, width: 1, height: 1 } })?.x }} />
  ),
  commands: [{ id: 'mark', label: 'Mark', mutatesDocument: false, execute: () => ({ ok: true, status: 'executed' }) }],
  toolbar: ['mark'],
});

const grant: PptxPluginGrant = { document: 'write', editBatches: true, commands: ['zoom'] };
// @ts-expect-error edit batches need document: 'write'
const invalid: PptxPluginGrant = { editBatches: true };
void invalid;

const face: BundledFontFace | undefined = resolveMetricCompatFace('Arial', false, false);
const bundled: PptxBundledFont[] = face ? [{ face, baseUrl: 'https://example.test/fonts/' }] : [];

export const editor = (
  <PptxEditor
    fonts={bundled}
    plugins={[review]}
    pluginGrants={{ 'acme.review': grant }}
    onPluginError={(error) => console.error(error.phase)}
    toolbar={
      <>
        <PptxPluginToolbar />
        <ToolbarCommandButton id="plugin:acme.review/mark" />
        <ToolbarCommandButton id="bold" />
      </>
    }
  />
);
`;

function run(command: string[], cwd: string) {
  const result = spawnSync(process.execPath, command, {
    cwd,
    encoding: 'utf8',
    env: { ...process.env, NODE_OPTIONS: '--max-old-space-size=8192' },
  });
  if (result.status !== 0) throw new Error(result.stdout + result.stderr);
}

test.skipIf(declarationMode === 'skip')('the PPTX plugin API and the demo plugin typecheck against built declarations', () => {
  const directory = mkdtempSync(join(tmpdir(), 'betteroffice-pptx-plugins-'));
  try {
    for (const name of PACKAGES) {
      const source = join(root, 'packages', name);
      const manifest = JSON.parse(readFileSync(join(source, 'package.json'), 'utf8'));
      const destination = join(directory, 'node_modules', manifest.name);
      mkdirSync(destination, { recursive: true });
      writeFileSync(join(destination, 'package.json'), JSON.stringify(manifest));
      if (declarationMode === 'prebuilt') cpSync(join(source, 'dist'), join(destination, 'dist'), { recursive: true });
      else run(['x', 'tsdown', '--out-dir', join(destination, 'dist')], source);
    }
    for (const name of LINKED) {
      const target = join(directory, 'node_modules', name);
      mkdirSync(dirname(target), { recursive: true });
      symlinkSync(join(root, 'node_modules', name), target, 'dir');
    }
    writeFileSync(join(directory, 'package.json'), JSON.stringify({ type: 'module' }));
    writeFileSync(join(directory, 'consumer.tsx'), CONSUMER);
    copyFileSync(
      join(root, 'apps/demo/app/pptx/ReviewPlugin.tsx'),
      join(directory, 'ReviewPlugin.tsx')
    );
    writeFileSync(
      join(directory, 'tsconfig.json'),
      JSON.stringify({
        compilerOptions: {
          target: 'ES2022',
          module: 'NodeNext',
          moduleResolution: 'NodeNext',
          lib: ['ES2022', 'DOM', 'DOM.Iterable'],
          jsx: 'react-jsx',
          strict: true,
          skipLibCheck: false,
          noEmit: true,
          types: [],
        },
        files: ['consumer.tsx', 'ReviewPlugin.tsx'],
      })
    );
    const tsc = createRequire(join(root, 'packages/pptx-react/package.json')).resolve(
      'typescript/bin/tsc'
    );
    const check = spawnSync(process.execPath, [tsc, '-p', directory], {
      cwd: directory,
      encoding: 'utf8',
    });
    const declarations = readFileSync(
      join(directory, 'node_modules/@betteroffice/pptx-react/dist/index.d.ts'),
      'utf8'
    );
    expect({
      status: check.status,
      output: check.stdout + check.stderr,
      privateImports: declarations.match(/from ['"](?:\.\.?\/|[^'"]*shared\/)[^'"]*['"]/g),
    }).toEqual({ status: 0, output: '', privateImports: null });
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
}, 180_000);
