/**
 * Autosave against the real in-thread editor: the host sets a policy, edits the
 * deck through the editor's own commands, and the deck's `save()` writes the
 * bytes the host sees in `onSave`, with no download and no host timer.
 */
import { open } from './worker/peerlessTestHarness';
import { describe, expect, mock, test } from 'bun:test';
import { act, waitFor } from '@testing-library/react';
import type { AutosaveState } from '../../../shared/autosave/autosave';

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
      autosave: { idleMs: 1_000, maxMs: 10_000 },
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

    await waitFor(() => expect(saved).toHaveBeenCalledTimes(1), { timeout: 10_000 });
    // One quiet moment, one write: the three edits above never each caused a save.
    await new Promise((resolve) => setTimeout(resolve, 1_200));
    expect(saved).toHaveBeenCalledTimes(1);

    const bytes = saved.mock.calls[0]![0];
    expect(bytes.byteLength).toBeGreaterThan(0);
    expect(sizes).toEqual([bytes.byteLength]);
    expect(transitions(states)).toEqual(['idle', 'dirty', 'saving', 'saved']);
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

  test('saves nothing without the policy, and nothing after unmount', async () => {
    const quiet = mock((_bytes: Uint8Array) => {});
    const withoutPolicy = await open({ onSave: quiet });
    await insertSlide(withoutPolicy.api);
    await new Promise((resolve) => setTimeout(resolve, 600));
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