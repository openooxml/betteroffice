import { deck, open } from './worker/peerlessTestHarness';
import type { PptxAsyncEditorApi } from './worker/createPeerlessEditorApi';
import { describe, expect, jest, mock, test } from 'bun:test';
import { act, waitFor } from '@testing-library/react';
import type { AutosaveInfo, AutosaveState } from '@betteroffice/shared/autosave/autosave';

/** The states a host chip renders, with repeats collapsed as a repaint would show them. */
function transitions(states: AutosaveState[]): AutosaveState[] {
  return states.filter((state, index) => state !== states[index - 1]);
}

async function insertSlide(api: { commands: { execute(id: string, args: unknown): Promise<{ ok: boolean }> } }) {
  await act(async () => {
    expect(await api.commands.execute('insertSlide', { layoutPartPath: null })).toMatchObject({ ok: true });
  });
}

describe('PptxEditor autosave', () => {
  test('writes a burst of edits once, through onSave, and reports every state', async () => {
    const saved = mock((_bytes: Uint8Array) => {});
    const states: AutosaveState[] = [];
    const sizes: number[] = [];
    const initial = await open({
      autosave: { idleMs: 3_000, maxMs: 10_000 },
      onSave: saved,
      onSaveState: (state, info) => {
        states.push(state);
        if (state === 'saved') sizes.push(info.bytes ?? 0);
      },
    });

    expect(states).toContain('idle');
    expect(saved).not.toHaveBeenCalled();

    await insertSlide(initial.api);
    await insertSlide(initial.api);
    await insertSlide(initial.api);
    expect(states).toContain('dirty');

    await waitFor(() => expect(transitions(states)).toEqual(['idle', 'dirty', 'saving', 'saved']), { timeout: 15_000 });
    expect(saved).toHaveBeenCalledTimes(1);

    const bytes = saved.mock.calls[0]![0];
    expect(bytes.byteLength).toBeGreaterThan(0);
    expect(sizes).toEqual([bytes.byteLength]);
    expect(transitions(states)).toEqual(['idle', 'dirty', 'saving', 'saved']);
  }, 30_000);

  test('saves once when the slide hydrates after all postponements', async () => {
    const saved = mock((_bytes: Uint8Array) => {});
    const states: AutosaveState[] = [];
    const autosave = { idleMs: 20, retryMs: 20, maxMs: 500 };
    const { api, stage } = await open({ autosave, onSave: saved, onSaveState: (state) => states.push(state) });
    const resize = (width: number) => {
      Object.defineProperty(stage, 'clientWidth', { configurable: true, value: width });
      window.dispatchEvent(new Event('resize'));
    };
    const width = stage.clientWidth;
    act(() => resize(0));
    expect(api.hydrated).toBe(false);

    await insertSlide(api);
    await waitFor(() => {
      expect(states.filter((state) => state === 'saving')).toHaveLength(4);
      expect(states[states.length - 1]).toBe('dirty');
    }, { timeout: 10_000 });
    expect(saved).not.toHaveBeenCalled();

    await act(async () => { resize(width); await api.whenHydrated(); });
    expect(api.hydrated).toBe(true);
    await waitFor(() => {
      expect(saved).toHaveBeenCalledTimes(1);
      expect(states[states.length - 1]).toBe('saved');
    }, { timeout: 10_000 });
    await new Promise((resolve) => setTimeout(resolve, 200));
    expect(saved).toHaveBeenCalledTimes(1);
    expect(states[states.length - 1]).toBe('saved');
  }, 30_000);

  test('arms again after a save, so a later edit is written too', async () => {
    const saved = mock((_bytes: Uint8Array) => {});
    const initial = await open({
      autosave: { idleMs: 100, maxMs: 10_000 },
      onSave: saved,
    });

    await insertSlide(initial.api);
    await waitFor(() => expect(saved).toHaveBeenCalledTimes(1), { timeout: 10_000 });

    await insertSlide(initial.api);
    await waitFor(() => expect(saved).toHaveBeenCalledTimes(2), { timeout: 10_000 });
  }, 30_000);

  test('saves edits after autosave is enabled on a ready editor', async () => {
    const saved = mock((_bytes: Uint8Array) => {});
    const initial = await open({ onSave: saved });
    initial.view.rerender(initial.ui(undefined, false, { autosave: { idleMs: 20, maxMs: 500 } }));

    await insertSlide(initial.api);

    await waitFor(() => expect(saved).toHaveBeenCalledTimes(1), { timeout: 10_000 });
  }, 30_000);

  test('drops a dirty deck when another deck opens in the same editor', async () => {
    const saved = mock((_bytes: Uint8Array) => {});
    const onSaveState = mock((_state: AutosaveState, _info: AutosaveInfo) => {});
    const initial = await open({ autosave: false, onSave: saved, onSaveState });
    await insertSlide(initial.api);
    await waitFor(() => expect(onSaveState).toHaveBeenCalledWith('dirty', expect.anything()), { timeout: 10_000 });

    const file = initial.bytes.slice();
    const onReady = mock(() => {});
    initial.view.rerender(initial.ui(undefined, false, { file, onReady }));
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1), { timeout: 10_000 });

    const now = new Date();
    jest.useFakeTimers();
    jest.setSystemTime(now);
    try {
      initial.view.rerender(initial.ui(undefined, false, { file, onReady, autosave: { idleMs: 100 } }));
      await act(async () => { jest.advanceTimersByTime(100); });
      expect(onSaveState).not.toHaveBeenCalledWith('saving', expect.anything());
      expect(saved).not.toHaveBeenCalled();
    } finally {
      jest.useRealTimers();
    }
  }, 30_000);

  test('drops a pending save and runs ready cleanup when a Blob replaces the deck', async () => {
    const saved = mock(() => {});
    const state = mock(() => {});
    const initial = await open({ autosave: false, onSave: saved, onSaveState: state });
    const file = await deck();
    const dispose = mock(() => {});
    const ready = mock((_api: PptxAsyncEditorApi) => dispose);
    initial.view.rerender(initial.ui(undefined, false, { file, onReady: ready }));
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 10_000 });
    await insertSlide(ready.mock.calls[0]![0]);
    expect(state).toHaveBeenCalledWith('dirty', expect.anything());
    const autosave = { idleMs: 300 };
    const next = new Blob([file.slice()]);
    const opened = mock(() => {});
    initial.view.rerender(initial.ui(undefined, false, { file, onReady: ready, autosave }));
    initial.view.rerender(initial.ui(undefined, false, { file: next, onReady: opened, autosave }));
    expect(dispose).toHaveBeenCalledTimes(1);
    await waitFor(() => expect(opened).toHaveBeenCalledTimes(1), { timeout: 10_000 });
    await act(async () => { await new Promise((resolve) => setTimeout(resolve, 600)); });
    expect(saved).not.toHaveBeenCalled();
    expect(state).not.toHaveBeenCalledWith('saving', expect.anything());
  }, 30_000);

  test('holds an edit while autosave is false and saves it once when it is true again', async () => {
    const saved = mock((_bytes: Uint8Array) => {});
    const initial = await open({ autosave: { idleMs: 300, maxMs: 10_000 }, onSave: saved });

    await insertSlide(initial.api);
    initial.view.rerender(initial.ui(undefined, false, { autosave: false }));
    await new Promise((resolve) => setTimeout(resolve, 600));
    expect(saved).not.toHaveBeenCalled();

    initial.view.rerender(initial.ui(undefined, false, { autosave: true }));
    await waitFor(() => expect(saved).toHaveBeenCalledTimes(1), { timeout: 10_000 });
    await new Promise((resolve) => setTimeout(resolve, 2_500));
    expect(saved).toHaveBeenCalledTimes(1);
  }, 30_000);

  test('holds an edit without onSave and saves it once onSave arrives', async () => {
    const onSaveState = mock((_state: AutosaveState, _info: AutosaveInfo) => {});
    const autosave = { idleMs: 20, maxMs: 500 };
    const initial = await open({ autosave, onSaveState });

    await insertSlide(initial.api);
    await waitFor(() => expect(onSaveState).toHaveBeenCalledWith('dirty', expect.anything()), { timeout: 10_000 });
    await new Promise((resolve) => setTimeout(resolve, 200));
    expect(onSaveState).not.toHaveBeenCalledWith('saving', expect.anything());

    const saved = mock((_bytes: Uint8Array) => {});
    initial.view.rerender(initial.ui(undefined, false, { autosave, onSaveState, onSave: saved }));
    await waitFor(() => expect(saved).toHaveBeenCalledTimes(1), { timeout: 10_000 });
  }, 30_000);

  test('keeps an edit unsaved when the host takes onSave away while a save runs', async () => {
    const autosave = { idleMs: 20, maxMs: 500 };
    const states: AutosaveState[] = [];
    const taken = mock((_bytes: Uint8Array) => {});
    const saved = mock((_bytes: Uint8Array) => {});
    let away = false;
    const onSaveState = (state: AutosaveState) => {
      states.push(state);
      if (state !== 'saving' || away) return;
      away = true;
      queueMicrotask(() => initial.view.rerender(initial.ui(undefined, false, { onSave: undefined })));
    };
    const initial = await open({ autosave, onSaveState, onSave: taken });
    await insertSlide(initial.api);
    await waitFor(() => expect(transitions(states).slice(-2)).toEqual(['saving', 'dirty']), { timeout: 10_000 });
    expect(taken).not.toHaveBeenCalled();
    expect(states).not.toContain('saved');

    initial.view.rerender(initial.ui(undefined, false, { autosave, onSaveState, onSave: saved }));
    await waitFor(() => expect(saved).toHaveBeenCalledTimes(1), { timeout: 10_000 });
    expect(transitions(states).filter((state) => state === 'saving')).toHaveLength(2);
  }, 30_000);

  test('holds an edit while read-only and saves it once editable again', async () => {
    const saved = mock((_bytes: Uint8Array) => {});
    const initial = await open({ autosave: { idleMs: 300, maxMs: 10_000 }, onSave: saved });

    await insertSlide(initial.api);
    initial.view.rerender(initial.ui(true));
    await new Promise((resolve) => setTimeout(resolve, 600));
    expect(saved).not.toHaveBeenCalled();

    initial.view.rerender(initial.ui(false));
    await waitFor(() => expect(saved).toHaveBeenCalledTimes(1), { timeout: 10_000 });
  }, 30_000);

  test('keeps autosave inactive in a collaboration session', async () => {
    const onSaveState = mock(() => {});
    const initial = await open({ collaboration: { clientId: 7 }, autosave: true, onSave: mock(() => {}), onSaveState });

    await insertSlide(initial.api);

    expect(onSaveState).not.toHaveBeenCalled();
  }, 30_000);

  test('saves nothing without the policy, and nothing after unmount', async () => {
    const quiet = mock((_bytes: Uint8Array) => {});
    const withoutPolicy = await open({ onSave: quiet });
    await insertSlide(withoutPolicy.api);
    await new Promise((resolve) => setTimeout(resolve, 2_500));
    expect(quiet).not.toHaveBeenCalled();
    withoutPolicy.view.unmount();

    const torn = mock((_bytes: Uint8Array) => {});
    const unmounted = await open({ autosave: { idleMs: 400, maxMs: 10_000 }, onSave: torn });
    await insertSlide(unmounted.api);
    unmounted.view.unmount();
    await new Promise((resolve) => setTimeout(resolve, 900));
    expect(torn).not.toHaveBeenCalled();
  }, 30_000);
});
