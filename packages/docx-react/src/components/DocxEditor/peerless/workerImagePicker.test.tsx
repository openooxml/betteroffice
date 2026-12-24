import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { toast } from 'sonner';
import type { DocxEditorRef } from '../../DocxEditor';
import { pickPicture, pictureCases, pictureSource } from '../internals/pictureSize.testing';
import { useWorkerFileIO } from './useWorkerFileIO';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, renderHook, waitFor } = await import('@testing-library/react');
const originalImage = globalThis.Image;
afterEach(() => { cleanup(); globalThis.Image = originalImage; });
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

for (const { shared, fits } of pictureCases) {
  test(`worker Insert checks picture size (shared=${shared}, fits=${fits})`, async () => {
    const focus = mock(() => {});
    const insert = mock(async (_image: Readonly<Record<string, unknown>>) => ({ ok: true as const, status: 'executed' as const }));
    const hook = renderHook(() => useWorkerFileIO({ collaboration: shared ? {} : undefined },
      { focus } as unknown as DocxEditorRef, async () => {}, () => ({})));
    const before = toast.getHistory().length;
    hook.result.current.pickImage(insert);
    pickPicture(pictureSource(fits), file => hook.result.current.imageChange({ currentTarget: { files: [file] } } as never));
    await Promise.resolve();
    const refused = shared && !fits;
    expect(insert).toHaveBeenCalledTimes(refused ? 0 : 1);
    expect(focus).toHaveBeenCalledTimes(refused ? 0 : 1);
    expect(toast.getHistory().slice(before)).toEqual(refused
      ? [expect.objectContaining({ title: 'The command could not be completed.' })] : []);
  });
}

test('worker image picker decodes the picked file into the hybrid image payload', async () => {
  globalThis.Image = class {
    naturalWidth = 1224;
    naturalHeight = 800;
    onload: (() => void) | null = null;
    set src(_value: string) { queueMicrotask(() => this.onload?.()); }
  } as never;
  const focus = mock(() => {});
  const insert = mock(async (_image: Readonly<Record<string, unknown>>) => ({ ok: true as const, status: 'executed' as const }));
  const hook = renderHook(() => useWorkerFileIO({}, { focus } as unknown as DocxEditorRef, async () => {}, () => ({})));
  const input = document.createElement('input');
  input.type = 'file';
  hook.result.current.imageInput.current = input;
  const click = mock(() => {});
  input.click = click;
  hook.result.current.pickImage(insert);
  expect(click).toHaveBeenCalledTimes(1);
  const event = { currentTarget: { files: [new File(['image'], 'pixel.png', { type: 'image/png' })], value: 'chosen' } };
  hook.result.current.imageChange(event as never);
  expect(event.currentTarget.value).toBe('');
  await waitFor(() => expect(insert).toHaveBeenCalledWith({ src: 'data:image/png;base64,aW1hZ2U=', alt: 'pixel.png',
    width: 612, height: 400, wrapType: 'inline', displayMode: 'inline', distTop: 0, distBottom: 0, distLeft: 0, distRight: 0 }));
  expect(focus).toHaveBeenCalledTimes(1);
});
