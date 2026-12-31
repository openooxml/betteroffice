import { expect, test } from 'bun:test';
import type { EditorHostProps } from '../../../shared/host-contracts/editor';
import type { PptxLegacyEditorProps, PptxWorkerViewerProps } from './PptxEditor';
import type { PptxWorkerEditorProps } from './worker/PptxWorkerEditor';
import { createElement, createRef, memo } from 'react';
import type { ComponentProps } from 'react';
import type { FontDefinition } from '@betteroffice/fonts/options';
import type { AsyncCollaborationReplica, CollaborationReplica, PptxFontFace, PresentationHandle } from '@betteroffice/pptx';
import type { PresentationCommandEvents, PresentationSessionEvents } from '@betteroffice/pptx/worker';
import { PptxEditor } from './PptxEditor';
import { definePptxPlugin } from './plugins/definePptxPlugin';
import type { PptxAsyncEditorProps, PptxEditorApi, PptxEditorProps, PptxWorkerViewerApi } from './PptxEditor';
import type { PptxAsyncEditorAccess, PptxAsyncEditorApi } from './worker/createPeerlessEditorApi';
import type { BundledFontFace, PptxBundledFont, PptxCommandAdmissionCode } from './index';
import type { PptxInThreadEditorProps } from './PptxEditor';
import type { PptxWorkerEditorApi } from './worker/createWorkerEditorApi';

type Equal<A, B> = (<T>() => T extends A ? 1 : 2) extends
  (<T>() => T extends B ? 1 : 2) ? true : false;
function assertType<T extends true>(_value?: T): void {}

test('shares the editor host contract and accepts every input on each route', () => {
  type Contract = EditorHostProps<PptxAsyncEditorApi, void | (() => void)>;
  assertType<Equal<Pick<PptxAsyncEditorProps, keyof Contract>, Contract>>();
  type Input<Props extends Pick<Contract, 'file' | 'onError'>> = Pick<Props, 'file' | 'onError'>;
  type Expected = Pick<Contract, 'file' | 'onError'>;
  assertType<Equal<Input<PptxEditorProps>, Expected>>();
  assertType<Equal<Input<PptxAsyncEditorProps>, Expected>>();
  assertType<Equal<Input<PptxInThreadEditorProps>, Expected>>();
  assertType<Equal<Input<PptxLegacyEditorProps>, Expected>>();
  assertType<Equal<Input<PptxWorkerEditorProps>, Expected>>();
  assertType<Equal<Input<PptxWorkerViewerProps>, Expected>>();
});

test('default and in-thread async props preserve async contextual APIs', () => {
  const ref = createRef<PptxAsyncEditorApi>();
  const check = () => [
    <PptxEditor ref={(api) => { assertType<Equal<typeof api, PptxAsyncEditorApi | null>>(); }} />,
    <PptxEditor experimentalWorkerOpen={false} ref={ref} />,
    // @ts-expect-error
    <PptxEditor legacySyncApi ref={ref} />,
    // @ts-expect-error
    <PptxEditor legacySyncApi experimentalWorkerOpen readOnly ref={ref} />,
    <PptxEditor fonts={[]} onReady={(api) => {
      assertType<Equal<typeof api, PptxAsyncEditorApi>>();
      assertType<Equal<ReturnType<typeof api.goToSlide>, Promise<boolean>>>();
      assertType<Equal<ReturnType<typeof api.clearSelection>, Promise<void>>>();
      assertType<Equal<ReturnType<typeof api.save>, Promise<Uint8Array>>>();
      assertType<Equal<ReturnType<typeof api.saveAsync>, Promise<Uint8Array>>>();
      // @ts-expect-error
      api.handle;
    }} />,
    <PptxEditor fonts={[]} experimentalWorkerOpen={false} onReady={(api) => {
      assertType<Equal<typeof api, PptxAsyncEditorApi>>();
      assertType<Equal<ReturnType<typeof api.save>, Promise<Uint8Array>>>();
    }} />,
    <PptxEditor fonts={[]} readOnly onChange={() => {}} onReady={(api) => {
      assertType<Equal<typeof api, PptxAsyncEditorApi>>();
    }} />,
    <PptxEditor fonts={[]} collaboration={{ clientId: 1, onReplica: (replica) => {
      assertType<Equal<typeof replica, AsyncCollaborationReplica | null>>();
    } }} />,
  ];
  expect(check).toBeFunction();
});

test('plugin props preserve async and legacy contextual APIs', () => {
  const plugins = [definePptxPlugin({ id: 'review', createState: () => null })];
  const check = () => [
    <PptxEditor fonts={[]} plugins={plugins} pluginGrants={{}} onPluginError={() => {}}
      onReady={(api) => { assertType<Equal<typeof api, PptxAsyncEditorApi>>(); }} />,
    <PptxEditor fonts={[]} experimentalWorkerOpen={false} plugins={plugins}
      onReady={(api) => { assertType<Equal<typeof api, PptxAsyncEditorApi>>(); }} />,
    { fonts: [], plugins, pluginGrants: {}, onPluginError: () => {} } satisfies PptxAsyncEditorProps,
    { fonts: [], plugins } satisfies PptxEditorProps,
    <PptxEditor legacySyncApi fonts={[]} plugins={plugins}
      onReady={(api) => { assertType<Equal<typeof api, PptxEditorApi>>(); }} />,
    <PptxEditor legacySyncApi experimentalWorkerOpen fonts={[]} plugins={plugins}
      onReady={(api) => { assertType<Equal<typeof api, PptxWorkerEditorApi>>(); }} />,
    <PptxEditor legacySyncApi experimentalWorkerOpen={false} fonts={[]} plugins={plugins}
      onReady={(api) => { assertType<Equal<typeof api, PptxEditorApi>>(); }} />,
  ];
  expect(check).toBeFunction();
});

test('only legacy sync props expose sync contextual APIs', () => {
  const check = () => [
    <PptxEditor legacySyncApi fonts={[]} onReady={(api) => {
      assertType<Equal<typeof api, PptxEditorApi>>();
      assertType<Equal<ReturnType<typeof api.save>, Uint8Array>>();
    }} />,
    <PptxEditor legacySyncApi experimentalWorkerOpen fonts={[]} onReady={(api) => {
      assertType<Equal<typeof api, PptxWorkerEditorApi>>();
      assertType<Equal<ReturnType<typeof api.goToSlide>, boolean>>();
    }} />,
    <PptxEditor legacySyncApi fonts={[]} experimentalWorkerOpen={false} onReady={(api) => {
      assertType<Equal<typeof api, PptxEditorApi>>();
      api.handle.snapshot();
      api.save();
    }} />,
    <PptxEditor legacySyncApi fonts={[]} readOnly onReady={(api) => {
      assertType<Equal<typeof api, PptxEditorApi>>();
    }} />,
    <PptxEditor legacySyncApi experimentalWorkerOpen fonts={[]} readOnly onReady={(api) => {
      assertType<Equal<typeof api, PptxWorkerViewerApi>>();
    }} />,
    <PptxEditor legacySyncApi fonts={[]} collaboration={{ clientId: 1, onReplica: (replica) => {
      assertType<Equal<typeof replica, CollaborationReplica | null>>();
    } }} onReady={(api) => { assertType<Equal<typeof api, PptxEditorApi>>(); }} />,
  ];
  expect(check).toBeFunction();
});

test('exported union narrows and forwards through React wrappers', () => {
  assertType<Equal<ComponentProps<typeof PptxEditor>, PptxEditorProps>>();
  assertType<Equal<Parameters<typeof PptxEditor>, [PptxEditorProps]>>();
  const Wrapped = memo(PptxEditor);
  function Forward(props: PptxEditorProps) { return <PptxEditor {...props} />; }
  const check = (props: PptxEditorProps) => {
    if (!props.legacySyncApi) {
      assertType<Equal<typeof props, PptxAsyncEditorProps>>();
      props.onReady?.({} as PptxAsyncEditorApi);
    }
    const options: PptxEditorProps = { fonts: [], onReady: (api) => {
      assertType<Equal<typeof api, PptxAsyncEditorApi>>();
      return () => api.focus();
    } };
    return [<Forward {...options} />, <Wrapped fonts={[]} onReady={(api) => {
      assertType<Equal<typeof api, PptxAsyncEditorApi>>();
    }} />, createElement<PptxAsyncEditorProps>(PptxEditor, { fonts: [], onReady: (api) => {
      assertType<Equal<typeof api, PptxAsyncEditorApi>>();
    } }), createElement(PptxEditor, options), <PptxEditor {...props} />];
  };
  expect(check).toBeFunction();
});

test('rejects sync callbacks without a literal legacy opt-in', () => {
  const check = (flag: boolean, sync: (api: PptxEditorApi) => void) => [
    // @ts-expect-error
    <PptxEditor fonts={[]} onReady={sync} />,
    // @ts-expect-error
    <PptxEditor fonts={[]} experimentalWorkerOpen={false} onReady={sync} />,
    // @ts-expect-error
    <PptxEditor fonts={[]} legacySyncApi={flag} onReady={sync} />,
    // @ts-expect-error
    { fonts: [], onReady: sync } satisfies PptxEditorProps,
  ];
  expect(check).toBeFunction();
});

test('async editor parity types', () => {
  const check = () => [
    <PptxEditor fonts={[]} collaboration={{ onReplica: (replica) => {
      assertType<Equal<typeof replica, AsyncCollaborationReplica | null>>();
    } }} />,
    <PptxEditor fonts={[]} collaboration={{ clientId: 7 }} />,
  ];
  assertType<Equal<AsyncCollaborationReplica['encodeStateAsUpdateChunks'],
    ((remoteStateVector: Uint8Array, maxChunkBytes: number) => Promise<Uint8Array[]>) | undefined>>();
  assertType<Equal<AsyncCollaborationReplica['applyUpdateChunks'],
    ((updates: readonly Uint8Array[]) => Promise<unknown>) | undefined>>();
  assertType<Equal<Awaited<ReturnType<PptxAsyncEditorApi['exportStructured']>>, ReturnType<PresentationHandle['exportStructured']>>>();
  assertType<Equal<Awaited<ReturnType<PptxAsyncEditorApi['exportMarkdown']>>, ReturnType<PresentationHandle['exportMarkdown']>>>();
  assertType<Equal<PptxAsyncEditorApi['exportStructured'], PptxAsyncEditorAccess['exportStructured']>>();
  assertType<Equal<PptxAsyncEditorAccess['renderPng'], PresentationHandle['renderPng']>>();
  assertType<Equal<Extract<'svg-decode', keyof PresentationCommandEvents | keyof PresentationSessionEvents>, never>>();
  assertType<Equal<PptxCommandAdmissionCode, 'input-failed' | 'document-replaced' | 'target-changed' | 'gesture-active'
    | 'editor-unavailable' | 'read-only' | 'invalid-arguments'>>();
  expect(check).toBeFunction();
});

test('public editor prop types accept byte faces and bundled descriptors', () => {
  type Fonts = ReadonlyArray<PptxFontFace | PptxBundledFont>;
  type FontOptions = readonly (FontDefinition | PptxFontFace | PptxBundledFont)[] | undefined;
  assertType<Equal<PptxAsyncEditorProps['fonts'], FontOptions>>();
  assertType<Equal<PptxInThreadEditorProps['fonts'], FontOptions>>();
  assertType<Equal<import('./worker/PptxWorkerEditor').PptxWorkerEditorProps['fonts'], FontOptions>>();
  assertType<Equal<PptxBundledFont['face'], BundledFontFace>>();
  const face: BundledFontFace = { family: 'Noto Sans JP', file: 'NotoSansJP-Regular.ttf.zst',
    weight: 400, style: 'normal', byteLength: 1 };
  const fonts: Fonts = [{ face, baseUrl: new URL('https://example.test/fonts/') },
    { family: 'Host Sans', bytes: new Uint8Array() }];
  const check = () => [<PptxEditor fonts={fonts} />, <PptxEditor fonts={fonts} experimentalWorkerOpen={false} />,
    <PptxEditor legacySyncApi fonts={fonts} />, <PptxEditor legacySyncApi fonts={fonts} experimentalWorkerOpen />];
  expect(check).toBeFunction();
});
