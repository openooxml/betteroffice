import { describe, expect, test } from 'bun:test';
import {
  createPptxCommandController,
  pptxCommandController,
  type PptxCommandScope,
  type PptxPluginCommandBinding,
} from './createPptxCommandStore';
import { isPluginCommandId, normalizeChord } from './descriptors';
import { defaultShortcutTable } from './shortcutTable';
import { matchesChord } from '@betteroffice/shared/keyboard/match';
import { testBinding } from './testing';
import type { PptxCommandFailureCode, PptxCommandId, PptxPluginCommandId } from './types';

function setup(initial = {}) {
  const harness = testBinding(initial);
  const controller = createPptxCommandController();
  controller.attach(harness.binding);
  return { harness, controller, store: controller.store };
}

function scope(granted: readonly string[], pluginId = 'acme') {
  const listeners = new Set<() => void>();
  const state = { granted: new Set(granted), gesture: false, write: true, ended: null as PptxCommandFailureCode | null };
  const value: PptxCommandScope = {
    gesture: () => state.gesture,
    deny(id) {
      if (state.ended) return state.ended;
      if (isPluginCommandId(id))
        return id.startsWith(`plugin:${pluginId}/`) ? null : 'permission-denied';
      if (id === 'bold' && !state.write) return 'permission-denied';
      return state.granted.has(id) ? null : 'permission-denied';
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
  };
  return {
    value,
    state,
    changed: () => {
      for (const listener of listeners) listener();
    },
  };
}

function contributed(
  id: PptxPluginCommandId,
  mutatesDocument: boolean,
  runs: string[]
): PptxPluginCommandBinding {
  return {
    descriptor: {
      id,
      label: id,
      mutatesDocument,
      shortcuts: [{ chord: 'Mod+Shift+M', args: null }],
    },
    state: () => ({ enabled: true, active: runs.length > 0 }),
    execute: async () => {
      runs.push(id);
      return { ok: true, status: 'executed' };
    },
  };
}

describe('scoped command stores', () => {
  test('refuse ungranted commands and built-in mutations outside a gesture', async () => {
    const { store, controller, harness } = setup();
    const plugin = scope(['zoom', 'bold']);
    const scoped = controller.scoped(plugin.value);
    expect(controller.scoped(plugin.value)).toBe(scoped);
    expect(pptxCommandController(scoped)?.store).toBe(scoped);
    expect(scoped.getState('italic').disabledReason?.code).toBe('permission-denied');
    expect(scoped.getState('bold').enabled).toBe(true);
    expect(scoped.getState('bold')).toBe(scoped.getState('bold'));
    expect(store.getState('bold').enabled).toBe(true);
    expect(await scoped.execute('italic', null)).toMatchObject({
      ok: false,
      failure: { code: 'permission-denied' },
    });
    expect(await scoped.execute('bold', null)).toMatchObject({
      ok: false,
      failure: { code: 'unsupported-policy' },
    });
    expect(await scoped.execute('zoom', { scale: 2 })).toEqual({ ok: true, status: 'executed' });
    expect(harness.calls.map((call) => call.id)).toEqual(['zoom']);

    harness.update({ readOnly: true });
    controller.refresh();
    expect(scoped.getState('bold').disabledReason?.code).toBe('read-only');
  });

  test('admit built-in mutations from a gesture with a write grant', async () => {
    const { controller, harness } = setup();
    const plugin = scope(['bold']);
    const scoped = controller.scoped(plugin.value);
    expect(scoped.getState('bold').enabled).toBe(true);
    plugin.state.gesture = true;
    const pending = scoped.execute('bold', null);
    plugin.state.gesture = false;
    expect(await pending).toEqual({ ok: true, status: 'executed' });
    expect(harness.calls.map((call) => call.id)).toEqual(['bold']);
    expect(await scoped.execute('bold', null)).toMatchObject({
      ok: false, failure: { code: 'unsupported-policy' },
    });
    plugin.state.gesture = true;
    plugin.state.write = false;
    expect(await scoped.execute('bold', null)).toMatchObject({
      ok: false, failure: { code: 'permission-denied' },
    });
    expect(harness.calls).toHaveLength(1);
  });

  test('retain gesture admission across the input queue and recheck the write grant', async () => {
    const { controller, harness } = setup();
    const plugin = scope(['bold']);
    const scoped = controller.scoped(plugin.value);
    let admit!: () => void;
    harness.state.admission = () => new Promise<void>((resolve) => (admit = resolve));
    plugin.state.gesture = true;
    const pending = scoped.execute('bold', null);
    plugin.state.gesture = false;
    admit();
    expect(await pending).toEqual({ ok: true, status: 'executed' });
    plugin.state.gesture = true;
    const revoked = scoped.execute('bold', null);
    plugin.state.write = false;
    plugin.state.gesture = false;
    admit();
    expect(await revoked).toMatchObject({ ok: false, failure: { code: 'permission-denied' } });
    expect(harness.calls).toHaveLength(1);
  });

  test('check the grant again once the command is admitted', async () => {
    const { controller, harness } = setup();
    const plugin = scope(['tool', 'redo']);
    const scoped = controller.scoped(plugin.value);
    let admit!: () => void;
    harness.state.admission = () => new Promise<void>((resolve) => (admit = resolve));
    const pending = scoped.execute('tool', { value: 'textBox' });
    plugin.state.granted.delete('tool');
    plugin.changed();
    admit();
    expect(await pending).toMatchObject({ ok: false, failure: { code: 'permission-denied' } });
    const ended = scoped.execute('tool', { value: 'select' });
    plugin.state.granted.add('tool');
    plugin.state.ended = 'document-replaced';
    admit();
    expect(await ended).toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
    expect(scoped.getState('tool').disabledReason?.code).toBe('plugin-unavailable');
    expect(harness.calls).toEqual([]);
  });

  test('deferred and prepared commands act for the scope that opened them', async () => {
    const { controller, harness } = setup();
    const plugin = scope(['fontSize']);
    const scoped = controller.scoped(plugin.value);
    const scopedController = pptxCommandController(scoped)!;
    const pending = scopedController.prepare('fontSize');
    expect(await pending.execute({ points: 18 })).toMatchObject({
      ok: false,
      failure: { code: 'unsupported-policy' },
    });
    const zoom = scope(['zoom']);
    const deferred = pptxCommandController(controller.scoped(zoom.value))!.defer('zoom', {
      scale: 1,
    });
    zoom.state.granted.clear();
    expect(await deferred.complete(() => ({ ok: true, status: 'executed' }))).toMatchObject({
      ok: false,
      failure: { code: 'permission-denied' },
    });
    expect(harness.calls).toEqual([]);
  });
});

describe('contributed commands', () => {
  test('are registered under their namespace and gated by the editor', async () => {
    const { store, controller, harness } = setup();
    const runs: string[] = [];
    const mark = 'plugin:acme/mark' as const;
    const stamp = 'plugin:acme/stamp' as const;
    controller.setPluginCommands(
      [contributed(mark, false, runs), contributed(stamp, true, runs)],
      [stamp, 'plugin:gone/x', mark]
    );
    expect(controller.pluginToolbar()).toEqual([stamp, mark]);
    expect(controller.pluginShortcuts().map((binding) => binding.id)).toEqual([mark, stamp]);
    expect(store.getDescriptor(mark)).toMatchObject({ label: mark, mutatesDocument: false });
    expect(store.getDescriptor('plugin:acme/none')).toBeNull();
    expect(store.getState('plugin:acme/none').disabledReason?.code).toBe('unsupported-command');

    harness.state.admission = () => new Promise<void>(() => {});
    expect(await store.execute(mark, null)).toEqual({ ok: true, status: 'executed' });
    expect(store.getState(mark).active).toBe(true);

    harness.update({ readOnly: true });
    controller.refresh();
    expect(store.getState(stamp).disabledReason?.code).toBe('read-only');
    expect(store.getState(mark).enabled).toBe(true);
    expect(await store.execute(stamp, null)).toMatchObject({
      ok: false,
      failure: { code: 'read-only' },
    });
    expect(runs).toEqual([mark]);
  });

  test('run only from their own plugin scope', async () => {
    const { controller } = setup();
    const runs: string[] = [];
    const mark = 'plugin:acme/mark' as const;
    controller.setPluginCommands([contributed(mark, false, runs)], [mark]);
    const own = controller.scoped(scope([], 'acme').value);
    const other = controller.scoped(scope([], 'other').value);
    expect(await other.execute(mark, null)).toMatchObject({
      ok: false,
      failure: { code: 'permission-denied' },
    });
    expect(await own.execute(mark, null)).toEqual({ ok: true, status: 'executed' });
    expect(runs).toEqual([mark]);
  });

  test('chords normalize, and built-in chords are reserved', () => {
    expect(normalizeChord('Shift+Mod+b')).toBe('Mod+Shift+b');
    expect(normalizeChord('Ctrl+B')).toBeNull();
    expect(normalizeChord('Mod++')).toBe('Mod+=');
    const plus = {
      key: '+',
      code: 'Equal',
      ctrlKey: true,
      metaKey: false,
      shiftKey: false,
      altKey: false,
    };
    expect(matchesChord('Mod+=', plus as KeyboardEvent, false)).toBe(true);
    expect(matchesChord('Mod++', plus as KeyboardEvent, false)).toBe(true);
    const defaults = defaultShortcutTable().owners;
    expect(defaults.has('Mod++') || defaults.has('Mod+=')).toBe(false);
    expect(defaults.has('Mod+b')).toBe(true);
    expect(defaults.has('Mod+Shift+z')).toBe(true);
    expect(defaults.has(normalizeChord('Mod+Shift+M')!)).toBe(false);
    const ids: unknown[] = ['plugin:acme/mark', 'plugin:acme/', 'plugin:/x', 'bold'];
    expect(ids.map(isPluginCommandId)).toEqual([true, false, false, false]);
    const builtIn: PptxCommandId = 'bold';
    expect(isPluginCommandId(builtIn)).toBe(false);
  });
});
