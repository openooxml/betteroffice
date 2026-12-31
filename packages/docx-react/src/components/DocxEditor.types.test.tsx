import { expect, test } from 'bun:test';
import { runInNewContext } from 'node:vm';
import { toArrayBuffer } from '../../../docx/src/utils/docxInput';
import type { EditorHostProps } from '../../../../shared/host-contracts/editor';
import type { DocxEditorRef } from './DocxEditor';
import { memo, type ComponentProps } from 'react';
import { DocxEditor } from './DocxEditor';
import type { DocxAsyncEditorProps, DocxEditorBaseProps, DocxEditorProps, DocxInThreadEditorProps, DocxLegacyEditorProps } from '../index';
import { LEGACY_SYNC_API_PROP } from './DocxEditor/peerless/contracts';

type Equal<A, B> = (<T>() => T extends A ? 1 : 2) extends
  (<T>() => T extends B ? 1 : 2) ? true : false;
function assertType<T extends true>(_value?: T): void {}

test('shares the editor host contract and accepts every input on each route', () => {
  type Contract = EditorHostProps<DocxEditorRef, void | (() => void)>;
  type Host = Pick<DocxAsyncEditorProps, keyof Contract>;
  assertType<Equal<Omit<Host, 'onReady'>, Omit<Contract, 'onReady'>>>();
  assertType<Equal<Host['onReady'], Contract['onReady'] | EditorHostProps<DocxEditorRef, void>['onReady']>>();
  const callbacks: DocxEditorProps[] = [
    { onReady: api => api.getZoom() },
    { onReady: api => api.onDocumentChange(() => {}) },
  ];
  expect(callbacks).toHaveLength(2);
  type Input<Props extends Pick<Contract, 'file' | 'onError'>> = Pick<Props, 'file' | 'onError'>;
  type Expected = Pick<Contract, 'file' | 'onError'>;
  assertType<Equal<Input<DocxEditorProps>, Expected>>();
  assertType<Equal<Input<DocxAsyncEditorProps>, Expected>>();
  assertType<Equal<Input<DocxEditorBaseProps>, Expected>>();
  assertType<Equal<Input<DocxInThreadEditorProps>, Expected>>();
  assertType<Equal<Input<DocxLegacyEditorProps>, Expected>>();
});

test('preserves buffers and copies only the visible bytes of views into private memory', async () => {
  const buffer = new ArrayBuffer(4);
  expect(await toArrayBuffer(buffer)).toBe(buffer);
  const foreign: Uint8Array = runInNewContext('new Uint8Array(4)');
  for (const bytes of [new Uint8Array(buffer), new Uint8Array(new SharedArrayBuffer(4)), foreign, Buffer.alloc(4)]) {
    bytes.set([0, 1, 2, 3]);
    const copy = await toArrayBuffer(bytes.subarray(1, 3));
    bytes.fill(0);
    expect(copy).toBeInstanceOf(ArrayBuffer);
    expect(new Uint8Array(copy)).toEqual(Uint8Array.of(1, 2));
  }
});

test('copies a buffer from another window into a buffer of this one', async () => {
  const foreign: ArrayBuffer = runInNewContext('new Uint8Array([1, 2]).buffer');
  expect(foreign).not.toBeInstanceOf(ArrayBuffer);
  const copy = await toArrayBuffer(foreign);
  expect(copy).toBeInstanceOf(ArrayBuffer);
  expect(new Uint8Array(copy)).toEqual(Uint8Array.of(1, 2));
});

test('reads a foreign Blob without a global Blob constructor and rejects unsupported inputs', async () => {
  const blob: Blob = runInNewContext('({ arrayBuffer: async () => new Uint8Array([5]).buffer })');
  const original = Object.getOwnPropertyDescriptor(globalThis, 'Blob');
  try {
    Reflect.deleteProperty(globalThis, 'Blob');
    expect(new Uint8Array(await toArrayBuffer(blob))).toEqual(Uint8Array.of(5));
    const invalid = { arrayBuffer: true } as unknown as Blob;
    await expect(toArrayBuffer(invalid)).rejects.toThrow(new TypeError('Unsupported DocxInput type: object'));
  } finally {
    if (original) Object.defineProperty(globalThis, 'Blob', original);
  }
});

test('Document callbacks require a literal sync opt-in', () => {
  const onChange: NonNullable<DocxEditorBaseProps['onChange']> = () => {};
  const check = (flag: boolean) => [
    <DocxEditor />,
    <DocxEditor onDocumentChange={() => {}} />,
    <DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }} onChange={onChange} />,
    <DocxEditor experimentalWorkerOpen={false} onChange={onChange} />,
    // @ts-expect-error
    <DocxEditor onChange={onChange} />,
    // @ts-expect-error
    <DocxEditor {...{ [LEGACY_SYNC_API_PROP]: flag }} onChange={onChange} />,
    // @ts-expect-error
    { onChange } satisfies DocxEditorProps,
    // @ts-expect-error
    { experimentalWorkerOpen: true, onChange } satisfies DocxEditorProps,
    // @ts-expect-error
    <DocxEditor experimentalWorkerOpen={flag} onChange={onChange} />,
  ];
  const asyncProps: DocxAsyncEditorProps = { onDocumentChange() {} };
  const legacy: DocxLegacyEditorProps = { [LEGACY_SYNC_API_PROP]: true, onChange };
  const inThread: DocxInThreadEditorProps = { experimentalWorkerOpen: false, onChange };
  expect([asyncProps, legacy, inThread]).toHaveLength(3);
  expect(check).toBeFunction();
});

test('experimentalWorkerOpen accepts a computed boolean', () => {
  const check = (flag: boolean) => (
    <DocxEditor experimentalWorkerOpen={flag} documentBuffer={null} onDocumentChange={() => {}} onSave={() => {}} />
  );
  expect(check).toBeFunction();
});

test('the exported props union forwards through React wrappers', () => {
  const Wrapped = memo(DocxEditor);
  function Forward(props: DocxEditorProps) { return <DocxEditor {...props} />; }
  const check = (props: ComponentProps<typeof DocxEditor>) => [<Wrapped {...props} />, <Forward {...props} />];
  expect(check).toBeFunction();
});

test('file and fileName are accepted on every props variant', () => {
  const onChange: NonNullable<DocxEditorBaseProps['onChange']> = () => {};
  const check = (bytes: Uint8Array, blob: Blob, upload: File, buffer: ArrayBuffer) => [
    <DocxEditor file={bytes} fileName="a.docx" />,
    <DocxEditor file={blob} />,
    <DocxEditor file={upload} fileName={upload.name} onDocumentChange={() => {}} />,
    <DocxEditor file={null} />,
    <DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }} file={buffer} fileName="a.docx" onChange={onChange} />,
    <DocxEditor experimentalWorkerOpen={false} file={buffer} fileName="a.docx" onChange={onChange} />,
    // @ts-expect-error
    <DocxEditor file="a.docx" />,
  ];
  const asyncProps: DocxAsyncEditorProps = { file: new Uint8Array(), fileName: 'a.docx' };
  const legacy: DocxLegacyEditorProps = { [LEGACY_SYNC_API_PROP]: true, file: new ArrayBuffer(0), fileName: 'a.docx' };
  const inThread: DocxInThreadEditorProps = { experimentalWorkerOpen: false, file: new Blob(), fileName: 'a.docx' };
  expect([asyncProps, legacy, inThread]).toHaveLength(3);
  expect(check).toBeFunction();
});
