import { expect, mock, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { createDocxWorkerEditSession } from '@betteroffice/docx/worker';
import type { DocxFontEnvironment, ResidentEngineWorkerClient, YrsResidentFontRegistration } from '@betteroffice/docx/yrs';
import { applyFrameDelta, decodeFrameDelta } from '@betteroffice/docx/layout/render';
import type { DocxCommandAck, DocxCommandEnvelope, DocxCommandConnection } from '@betteroffice/docx/worker';
import { createRustMeasureSource, type ResidentFontRequirement, type RustTextEngine } from '@betteroffice/docx/layout/measure/rustMeasureSource';
import type { EmbeddedFontFace, FontDefinition } from '@betteroffice/docx/utils';
import { buildCommandFrame } from '../../../../../docx/src/yrs/residentCommandFrame';
import { registerCommandFonts } from '../../../../../docx/src/yrs/residentCommandFonts';
import { stageCommandPresentation } from '../../../../../docx/src/yrs/residentCommandPresentation';
import { openCommandEngine, closeCommandEngines } from '../../../../../docx/src/yrs/residentCommandTestSupport';
import { projectCommandEchoContext } from '../../../../../docx/src/yrs/residentCommandViewProjection';
import { EchoGlyphSources } from '../../../../../docx/src/yrs/residentEchoGlyphSource';
import { buildGlyphPath, parseOutlineJson } from '../../../../../../shared/glyphCache';
import { customWorkerFontFaces, fontEnvironmentForRegistrations, uncoveredFontRequirements, type prepareWorkerFontEnvironment } from './workerFonts';
import { createEchoPainter, type PeerlessEchoIntent } from './echoPainter';
import { createFramePresentation } from './framePresentation';
import { admitInputIntents, createInputAdmission } from './inputAdmission';
import { randomId } from '../../../../../../shared/randomId';
import { normalizeInputEvent } from './inputEvents';
import { createPeerlessViewStore } from './viewStore';
import { decodeSvgMedia } from './svgMedia';

type DocxCommandInitRequest = Parameters<ResidentEngineWorkerClient['commandInit']>[0];
type FontEnvironmentOptions = Parameters<typeof prepareWorkerFontEnvironment>[0];
const editorSource = readFileSync(`${import.meta.dir}/PeerlessDocxEditor.tsx`, 'utf8');

function fontSignatureSource(): string {
  const start = editorSource.indexOf('function fontEnvironmentSignature(');
  return start === -1 ? '' : editorSource.slice(start, editorSource.indexOf('\n}', start) + 2);
}

async function openFontConnection(hold = false, fontKeys: readonly string[] = ['face'], getRasterScale?: () => number,
  configured: { fonts?: FontDefinition[]; embedded?: EmbeddedFontFace[]; fill?: FontEnvironmentOptions['fill']; hostSource?: boolean; provider?: object;
    requirements?: ResidentFontRequirement[]; measureSource?: typeof createRustMeasureSource } = {}) {
  const source = editorSource;
  const start = source.indexOf('    signal.throwIfAborted();', source.indexOf('const openResident ='));
  const end = source.indexOf('\n  }, [', start);
  const transpiler = new Bun.Transpiler({ loader: 'tsx' });
  const body = transpiler.transformSync(`${fontSignatureSource()}\nasync function open(input, signal, getRasterScale, resume) {${source.slice(start, end).replace(
    'const fonts: YrsResidentFontRegistration[] = [];',
    'const fonts: YrsResidentFontRegistration[] = []; observeFonts(fonts);',
  )} }`);
  const registerFont = mock(() => 70);
  const registerSubstituteFont = mock((base: number) => base);
  const getRustTextEngine = mock(async () => ({ registerFont, registerSubstituteFont, clearFonts() {} }));
  const controller = new AbortController();
  const order: string[] = [];
  const resolveDefaultFontProvider = mock((_runtime: unknown, _standIns: boolean) => { order.push('fonts'); return new Promise<never>(() => {}); });
  let destroyed = false;
  let cleared = false;
  let collector: RustTextEngine | undefined;
  let measureOptions: { bundled?: unknown; runtime?: unknown } | undefined;
  const reportRecoverableError = mock((_error: Error) => {});
  const setEmbeddedFaces = mock((_faces: EmbeddedFontFace[]) => {});
  let collected: YrsResidentFontRegistration[] | undefined;
  let init: DocxCommandInitRequest | undefined;
  let ready: () => void = () => {};
  const initialized = new Promise<void>((resolve) => { ready = resolve; });
  const initialize = async (value: DocxCommandInitRequest) => {
    init = value;
    ready();
    if (hold) await new Promise((_, reject) => controller.signal.addEventListener('abort', () => reject(new Error('aborted')), { once: true }));
  };
  const client = {
    onFontEnvironment: () => () => {}, onMemory: () => () => {}, onFontRequirementsHint: () => () => {},
    fontRuntime: {}, prewarm: async () => { order.push('prewarm'); }, openSource: async () => ({ document: { package: { document: { comments: [] }, settings: {} } } }), fontRequirements: async () => JSON.stringify(configured.requirements ?? []),
    async commandInit(value: DocxCommandInitRequest) {
      await initialize(value);
      return { session: 'fonts', incarnation: 1, epoch: 1 };
    },
    destroy() { destroyed = true; },
  };
  const connection = { initial: { session: 'fonts', incarnation: 1, epoch: 1 }, client: { dispose: async () => client.destroy() } };
  const createDocxCommandConnection = mock(async (_client: unknown, value: DocxCommandInitRequest | typeof connection.initial) => {
    if ('fonts' in value) await initialize(value);
    return connection;
  });
  const dependencies = {
    workerCollaboration: { begin() {}, openOptions: undefined },
    active: { current: null },
    releaseResident: { current: null }, openedAs: { current: { generation: '' } }, randomId,
    takePreloadedResidentEngineWorker: () => null,
    controller: { fontChoices() {} }, fontSource: { current: null }, fontAbort: { current: null }, fontJob: { current: null },
    refreshFonts: { current() {} },
    fontEnvironmentForRegistrations,
    worker: { current: null },
    sourceComments: { current: [] },
    renderEnvironment: { current: { theme: null, requested: '' } },
    ResidentEngineWorkerClient: function () { return client; },
    decodeDocxHostJson: () => ({ document: { package: { document: { comments: [] }, settings: {} } } }),
    buildResidentRegionLayoutRequest: () => ({}),
    getRustTextEngine, hasConfiguredFontSource: () => configured.hostSource === true, resolveDefaultFontProvider,
    observeFonts: (fonts: YrsResidentFontRegistration[]) => { collected = fonts; },
    reportRecoverableError,
    createRustMeasureSource: configured.measureSource ?? ((options: { engine: RustTextEngine; bundled?: unknown; runtime?: unknown }) => {
      const { engine } = options;
      measureOptions = options;
      collector = engine;
      let ids: number[] = [];
      return {
        setCompat() {}, setEmbeddedFaces,
        async prepareFontRequirements() {
          ids = [engine.registerFont(Uint8Array.of(11, 12))];
          ids.push(engine.registerSubstituteFont!(ids[0], 'Calibri'));
          ids.push(engine.registerFont(Uint8Array.of(21, 22)));
        },
        measurementConfigForRequirements: () => ({ fontChains: Object.fromEntries(fontKeys.map((key) => [key, ids])) }),
        coverageCheck: () => () => true,
        clear() { cleared = true; },
      };
    }),
    extractEmbeddedFontFaces: async () => configured.embedded ?? [],
    customWorkerFontFaces,
    decodeSvgMedia,
    createDocxCommandConnection,
    discardCommandPresentation: () => {},
    settings: { current: { readOnly: false, fonts: configured.fonts, preloadFontScripts: configured.fill, measurementFontProvider: configured.provider } }, identity: {}, retained: {}, retainedObjects: {}, pageIndexes: {}, prepared: {}, geometrySources: {},
  };
  const open = new Function(...Object.keys(dependencies), `${body}\nreturn open;`)(...Object.values(dependencies)) as
    (bytes: Uint8Array, signal: AbortSignal, getRasterScale?: () => number) => Promise<typeof connection>;
  const result = open(Uint8Array.of(1), controller.signal, getRasterScale);
  await Promise.race([initialized, result]);
  return { result, controller, order, resolveDefaultFontProvider, fontRuntime: client.fontRuntime, get init() { return init; }, registerFont, registerSubstituteFont,
    getRustTextEngine, get collector() { return collector; }, get collected() { return collected; },
    get measureOptions() { return measureOptions; }, reportRecoverableError, setEmbeddedFaces,
    get fontSource() { return dependencies.fontSource.current as unknown as { signature: string }; },
    cleared: () => cleared, destroyed: () => destroyed };
}

test('the open does not wait for the default font module it starts', async () => {
  const opened = await openFontConnection();
  expect(opened.order).toEqual(['fonts', 'prewarm']);
  expect(opened.resolveDefaultFontProvider).toHaveBeenCalledTimes(1);
  const [runtime, standIns] = opened.resolveDefaultFontProvider.mock.calls[0]!;
  expect(runtime).toBe(opened.fontRuntime);
  expect(opened.measureOptions?.runtime).toBe(opened.fontRuntime);
  expect(standIns).toBe(true);
});

test.each([{ hostSource: true }, { provider: {} }])('a font source of the host is not read early: %o', async (configured) => {
  const opened = await openFontConnection(false, undefined, undefined, configured);
  expect(opened.order).toEqual(['prewarm']);
});

function fontUpdates(signature = '[[],[]]', wholeFaces: false | 'pending' = false,
  beforePrepare?: (options: FontEnvironmentOptions) => Promise<void>) {
  const update = editorSource.slice(editorSource.indexOf('  const updateFontEnvironment ='), editorSource.indexOf('  const onReady ='));
  const applied = editorSource.slice(editorSource.indexOf('    fontEnvironmentApplied:'), editorSource.indexOf('\n  const revealParagraph'));
  const body = new Bun.Transpiler({ loader: 'tsx' }).transformSync(`function createUpdates() {
    ${fontSignatureSource()}
    ${update}
    const callbacks = { ${applied}
    return { update: updateFontEnvironment, pick: prepareFontFamily.current, apply: callbacks.fontEnvironmentApplied };
  }`);
  const settings = { current: { preloadFontScripts: undefined as FontEnvironmentOptions['fill'] } };
  const fontSource = { current: { signature, wholeFaces, requirements: [], families: [], layoutInput: '{}',
    document: { package: {} }, initial: { faces: [] } } };
  const fills = new WeakMap<DocxFontEnvironment, FontEnvironmentOptions['fill']>();
  const sent: FontEnvironmentOptions['fill'][] = [];
  const dependencies = {
    settings, fontSource, fontJob: { current: null }, fontAbort: { current: null }, pickedFonts: { current: new WeakMap() },
    fontRefresh: { current: { pending: false, pick: null } }, refreshFonts: { current() {} }, prepareFontFamily: { current: null },
    worker: { current: { fontRequirements: async () => '[]' } },
    active: { current: { binding: { admission: {}, session: { async flush() {} }, commands: {
      submit({ payload }: { payload: DocxFontEnvironment }, { onSubmitted }: { onSubmitted(ticket: { ack: Promise<{ status: string }> }): void }) {
        sent.push(fills.get(payload));
        onSubmitted({ ack: Promise.resolve({ status: 'applied' }) });
        return { status: 'submitted' };
      },
    } } } },
    useCallback: (callback: unknown) => callback, reportRecoverableError: mock(() => {}), uncoveredFontRequirements,
    extractEmbeddedFontFaces: async () => [],
    prepareWorkerFontEnvironment: async (options: FontEnvironmentOptions): Promise<DocxFontEnvironment> => {
      await beforePrepare?.(options);
      const payload = { faces: [], chains: {}, families: [] };
      fills.set(payload, options.progressive ? options.fill : undefined);
      return payload;
    },
  };
  const hooks = new Function(...Object.keys(dependencies), `${body}\nreturn createUpdates();`)(...Object.values(dependencies)) as {
    update(requirementsChanged?: boolean): void;
    pick(family: string): Promise<DocxFontEnvironment>;
    apply(environment: DocxFontEnvironment): void;
  };
  return { ...hooks, settings: settings.current, sent };
}

const settleFontUpdates = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

test('reordering or repeating preload scripts does not resend the font environment', async () => {
  const opened = await openFontConnection(false, undefined, undefined, { fill: ['cjk-kr', 'cjk-jp', 'cjk-kr'] });
  const connection = await opened.result;
  try {
    const fonts = fontUpdates(opened.fontSource.signature);
    fonts.settings.preloadFontScripts = ['cjk-jp', 'cjk-kr'];
    fonts.update();
    await settleFontUpdates();
    expect(fonts.sent).toEqual([]);
  } finally { await connection.client.dispose(); opened.controller.abort(); }
});

test('changing preload scripts after a whole-face reload does not resend fonts', async () => {
  const fonts = fontUpdates('[[],["cjk-jp"]]', 'pending');
  fonts.settings.preloadFontScripts = ['cjk-jp'];
  fonts.update(true);
  await settleFontUpdates();
  expect(fonts.sent).toEqual([undefined]);
  fonts.settings.preloadFontScripts = ['cjk-kr'];
  fonts.update();
  await settleFontUpdates();
  expect(fonts.sent).toEqual([undefined]);
});

test.each([false, true])('a font pick preserves preload updates it interrupts (preparation fails: %s)', async (fails) => {
  const started = Promise.withResolvers<void>();
  let first = true;
  const fonts = fontUpdates(undefined, false, async ({ families, signal }) => {
    if (families.includes('Picked')) {
      if (fails) throw new Error('font unavailable');
    } else if (first) {
      first = false;
      started.resolve();
      await new Promise<never>((_, reject) => signal.addEventListener('abort', () => reject(signal.reason), { once: true }));
    }
  });
  fonts.settings.preloadFontScripts = ['cjk-kr'];
  fonts.update();
  await started.promise;
  const picked = fonts.pick('Picked');
  if (fails) {
    await expect(picked).rejects.toThrow('font unavailable');
    await settleFontUpdates();
    expect(fonts.sent).toEqual([['cjk-kr']]);
  } else {
    fonts.apply(await picked);
    fonts.settings.preloadFontScripts = undefined;
    fonts.update();
    await settleFontUpdates();
    expect(fonts.sent).toEqual([undefined]);
  }
});

test('no font provider: the font fallback warning never reaches onError', async () => {
  const opened = await openFontConnection();
  const connection = await opened.result;
  try {
    expect(opened.measureOptions).toBeDefined();
    expect(opened.measureOptions!.bundled).toBeUndefined();
    expect('onWarning' in opened.measureOptions!).toBe(false);
    expect(opened.reportRecoverableError).not.toHaveBeenCalled();
  } finally { await connection.client.dispose(); opened.controller.abort(); }
});

test('command preflight opens with a 404 URL font without fetching it', async () => {
  const embedded: EmbeddedFontFace = {
    family: 'Custom', data: Uint8Array.of(1, 2).buffer, weight: 'normal', style: 'normal', subsetted: false,
  };
  const fetchFont = spyOn(globalThis, 'fetch').mockResolvedValue(new Response(null, { status: 404 }));
  try {
    const opened = await openFontConnection(false, ['custom|0|0'], undefined, {
      fonts: [{ family: 'Custom', src: '/fonts/custom.ttf' }], embedded: [embedded],
    });
    const connection = await opened.result;
    try {
      expect(opened.setEmbeddedFaces).toHaveBeenCalledWith([embedded]);
      expect(fetchFont).not.toHaveBeenCalled();
    } finally { await connection.client.dispose(); opened.controller.abort(); }
  } finally { fetchFont.mockRestore(); }
});

test('command init receives the latest raster scale', async () => {
  let scale = 2;
  const opening = openFontConnection(false, ['face'], () => scale);
  scale = 3;
  const opened = await opening;
  const connection = await opened.result;
  try { expect(opened.init!.rasterScale).toBe(3); }
  finally { await connection.client.dispose(); opened.controller.abort(); }
});

test('repeated_open_allocates_no_main_fonts', async () => {
  for (let cycle = 0; cycle < 2; cycle += 1) {
    const opened = await openFontConnection();
    const connection = await opened.result;
    expect(opened.cleared()).toBe(true);
    expect(opened.collected).toEqual([]);
    expect(() => opened.collector!.registerFont(Uint8Array.of(1))).toThrow();
    await connection.client.dispose();
    opened.controller.abort();
    expect(opened.registerFont).not.toHaveBeenCalled();
    expect(opened.registerSubstituteFont).not.toHaveBeenCalled();
    expect(opened.getRustTextEngine).not.toHaveBeenCalled();
    expect(opened.destroyed()).toBe(true);
  }
});

test('command_init_receives_collected_font_slots', async () => {
  const opened = await openFontConnection();
  const connection = await opened.result;
  const init: Parameters<ResidentEngineWorkerClient['commandInit']>[0] = opened.init!;
  expect(init.fonts).toEqual([Uint8Array.of(11, 12), { substituteOf: 0, family: 'Calibri' }, Uint8Array.of(21, 22)]);
  expect(init.fontRegistrationSlots).toEqual({ fontChains: { face: [0, 1, 2] } });
  await connection.client.dispose();
  opened.controller.abort();
});

test('command init draws a missing family with the face its font table hints at', async () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const chainOf = async (family: string, alternates?: string[]) => {
    const key = `${family.toLowerCase()}|0|0`;
    const opened = await openFontConnection(false, undefined, undefined, { measureSource: createRustMeasureSource,
      requirements: [{ key, family, bold: false, italic: false, ...(alternates && { alternates }) }] });
    const connection = await opened.result;
    const { fonts, fontRegistrationSlots } = opened.init!;
    if (!fontRegistrationSlots || typeof fontRegistrationSlots !== 'object') throw new Error('Font registration slots missing');
    const drawn = fontRegistrationSlots.fontChains[key]!.map((slot) => {
      const font = fonts[slot]!;
      return font instanceof Uint8Array ? { bytes: font } : { bytes: fonts[font.substituteOf], measuredAs: font.family };
    });
    await connection.client.dispose();
    opened.controller.abort();
    return drawn;
  };
  try {
    const calibri = await chainOf('Calibri');
    expect((await chainOf('Garden'))[0]!.bytes).not.toEqual(calibri[0]!.bytes);
    expect((await chainOf('Garden', ['Calibri']))[0]).toEqual(calibri[0]!);
    expect((await chainOf('Calibri', ['Arial']))[0]).toEqual(calibri[0]!);
  } finally { warn.mockRestore(); }
});

test('command_init_receives_display_font_slots', async () => {
  const opened = await openFontConnection();
  const connection = await opened.result;
  try {
    expect(JSON.parse(opened.init!.extras).fontChains).toEqual({ face: [0, 1, 2] });
  } finally {
    await connection.client.dispose();
    opened.controller.abort();
  }
});

test('typed_input_draws_on_page_canvas_with_authoritative_frame_held', async () => {
  const opened = await openFontConnection(false, ['calibri|0|0', 'liberation sans|0|0']);
  const openedConnection = await opened.result;
  const cleanups: (() => void | Promise<void>)[] = [];
  try {
    const init = opened.init!;
    const arm = await openCommandEngine(['abcd']);
    cleanups.push(closeCommandEngines);
    const font = new Uint8Array(readFileSync(new URL('../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
    arm.engine.clearFonts();
    const registered = registerCommandFonts(arm.engine, init.fonts.map((item) => item instanceof Uint8Array ? font : item));
    const slots = init.fontRegistrationSlots;
    if (!slots || typeof slots !== 'object') throw new Error('Font registration slots missing');
    arm.engine.layoutDocumentWithRegionsRetained(registered.remap(JSON.stringify({
      bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] }, renderEnv: {},
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, ...JSON.parse(init.layoutInput).measurement },
    }), slots.fontChains));
    const bytes = arm.engine.buildDisplayListFrame(registered.remap(init.extras, slots.fontChains), 0);
    const delta = decodeFrameDelta(bytes);
    const retained = applyFrameDelta(null, delta);
    const layout = { frame: retained, layoutRevision: init.layoutRevision };
    const sources = new EchoGlyphSources(arm.engine, 1);
    const echoContext = projectCommandEchoContext({ engine: arm.engine, selection: arm.state.selection, layout,
      glyphs: sources.provider(1) });
    expect(echoContext?.glyphs).toBeDefined();
    const echoGlyphSets = sources.unsent(echoContext);
    class RecordingPath {
      commands: string[] = [];
      moveTo(...values: number[]) { this.commands.push(`M${values}`); }
      lineTo(...values: number[]) { this.commands.push(`L${values}`); }
      quadraticCurveTo(...values: number[]) { this.commands.push(`Q${values}`); }
      bezierCurveTo(...values: number[]) { this.commands.push(`C${values}`); }
      closePath() { this.commands.push('Z'); }
    }
    const scope = globalThis as { Path2D?: unknown };
    const previousPath = scope.Path2D;
    scope.Path2D = RecordingPath;
    cleanups.push(() => { scope.Path2D = previousPath; });
    const glyphChars = new Map<string, string>();
    for (const set of echoGlyphSets) {
      [...set.alphabet].forEach((char, index) => {
        const outline = set.outlines[set.glyphIds[index]!];
        if (!outline) return;
        const path = buildGlyphPath(parseOutlineJson(outline).cmds, () => new RecordingPath() as unknown as Path2D);
        glyphChars.set((path as unknown as RecordingPath).commands.join(' '), char);
      });
    }
    const bitmap = (width: number, height: number, text: string) => ({ width, height, text, close() {} }) as unknown as ImageBitmap;
    const staged = await stageCommandPresentation({ layout, pixelRatio: 1, echoContext,
      pages: retained.pages.map(({ pageId, pageIndex }) => ({ pageId: pageId.toString(), pageIndex })),
      async rasterizePage() { return bitmap(retained.pages[0]!.page.width, retained.pages[0]!.page.height, 'abcd'); },
      async rasterizeBackground({ rect }) { return bitmap(rect.width, rect.height, ''); },
    });
    const candidate = buildCommandFrame({ frame: bytes, metadata: delta, coversThroughSeq: 0,
      caret: arm.engine.residentCaretSnapshot(), layoutRevision: init.layoutRevision,
      echoContext, echoGlyphSets, stagedPresentation: staged.value,
    }).value;
    const identity = { session: init.session, incarnation: init.incarnation, epoch: init.epoch };
    const initial: DocxCommandConnection['initial'] = { ...identity, version: 0, throughSeq: 0, outcomes: [],
      selection: arm.state.selection,
      editState: { readOnly: false, toolbar: null, effectiveFormatting: null, storedMarks: null,
        canUndo: false, canRedo: false, hyperlink: null, tableContext: null },
      frame: candidate,
    };
    let pixels = '';
    const texts: string[] = [];
    const canvas = { width: retained.pages[0]!.page.width, height: retained.pages[0]!.page.height,
      getContext: () => ({ save() {}, restore() {}, setTransform() {}, transform() {}, beginPath() {}, rect() {}, clip() {}, fillRect() {},
        translate() {}, scale() {}, clearRect() { pixels = ''; },
        getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }),
        drawImage(image: ImageBitmap & { text: string }) { pixels = image.text; if (!image.text) texts.push(''); },
        fill(path: RecordingPath) {
          pixels += glyphChars.get(path.commands.join(' ')) ?? '?';
          texts.push(texts.pop()! + (glyphChars.get(path.commands.join(' ')) ?? '?'));
        },
        fillText() { throw new Error('the echo paints glyph outlines only'); },
        getImageData: () => ({ width: canvas.width, height: canvas.height }) as ImageData, putImageData() {},
      }),
    } as unknown as HTMLCanvasElement;
    const viewStore = createPeerlessViewStore({ identity, version: 0, throughSeq: 0, presentedThroughSeq: -1,
      workerSelection: initial.selection, anchors: null, editState: initial.editState, geometry: null });
    cleanups.push(() => viewStore.dispose());
    const canvasForPage = (page: { pageId: string }) => page.pageId === retained.pages[0]!.pageId.toString() ? canvas : null;
    const painter = createEchoPainter({ canvasForPage });
    cleanups.push(() => painter.dispose());
    const presentation = createFramePresentation({ viewStore, echoPainter: painter, canvasForPage,
      requestFullFrame() { throw new Error('Unexpected full frame request'); },
      prepareGeometry(frame) { return { identity, coversThroughSeq: frame.coversThroughSeq, frameEpoch: frame.revision,
        layoutRevision: frame.payload.layoutRevision, caret: null, selectionRects: [],
        pages: retained.pages.map(({ pageId, pageIndex, page }) => ({ page: { pageId: pageId.toString(), pageIndex },
          bounds: { x: 0, y: 0, width: page.width, height: page.height }, transform: [1, 0, 0, 1, 0, 0] as const })),
      }; },
    });
    cleanups.push(() => presentation.dispose());
    const commands: DocxCommandEnvelope[] = [];
    let acknowledge: ((ack: DocxCommandAck) => void) | undefined;
    const queued: (() => void)[] = [];
    const connection: DocxCommandConnection = { initial, requestFullFrame: async () => initial,
      client: { failure: undefined, onFailure: () => () => {}, dispose: async () => {},
        call: { checkpoint: async () => ({ state: new Uint8Array(), epoch: 1, version: 0, throughSeq: 0 }),
          edit(command) { commands.push(command); return new Promise((resolve) => { acknowledge = resolve; }); },
        },
      },
    };
    const session = createDocxWorkerEditSession<Uint8Array, PeerlessEchoIntent>({ source: Uint8Array.of(1), connection,
      echo: presentation.hooks, maxRecoveryAttempts: 0, checkpointPolicy: () => false, now: () => 0,
      enqueue(callback) { queued.push(callback); },
      recovery: { reopen: async () => { throw new Error('Unexpected recovery'); } },
    });
    cleanups.push(() => session.dispose());
    const admission = createInputAdmission({ session, viewStore, echoPainter: painter });
    cleanups.push(() => admission.dispose());
    expect(pixels).toBe('abcd');
    const normalized = normalizeInputEvent({ source: 'beforeinput', inputType: 'insertText', data: 'A',
      isComposing: false, eventId: 1, inputTime: 0 }, { composing: false, compositionId: null,
      lastHandledEventId: null, trailingCompositionText: null });
    admitInputIntents(admission, normalized.intents, { source: 'typing', fence: normalized.fence });
    const ticket = admission.getSnapshot().tail!;
    while (queued.length) queued.shift()!();
    expect(commands.map(({ kind, payload }) => ({ kind, payload }))).toEqual([{ kind: 'insertText', payload: { text: 'A' } }]);
    expect(texts).toEqual(['Aabcd']);
    expect(pixels).toBe('Aabcd');
    acknowledge!({ ...initial, frame: undefined, version: 1, throughSeq: ticket.seq!,
      outcomes: [{ seq: ticket.seq!, status: 'applied' }] });
    expect((await ticket.ack).status).toBe('applied');
    await Promise.resolve();
    expect(session.state.throughSeq).toBe(ticket.seq!);
    expect(viewStore.getSnapshot().geometry?.coversThroughSeq).toBe(0);
    expect(session.state.presentedThroughSeq).toBe(0);
    expect(pixels).toBe('Aabcd');
    expect(texts).toEqual(['Aabcd']);
  } finally {
    for (const cleanup of cleanups.reverse()) await cleanup();
    await openedConnection.client.dispose();
    opened.controller.abort();
  }
}, 20_000);

test('editor_collected_buffers_dispose_on_abort', async () => {
  const opened = await openFontConnection(true);
  expect(opened.init!.fonts.length).toBeGreaterThan(0);
  opened.controller.abort();
  expect(opened.collected).toEqual([]);
  await expect(opened.result).rejects.toThrow();
  expect(opened.cleared()).toBe(true);
  expect(() => opened.collector!.registerFont(Uint8Array.of(1))).toThrow();
  expect(opened.destroyed()).toBe(true);
});
