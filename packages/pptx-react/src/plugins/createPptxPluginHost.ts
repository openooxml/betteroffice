import { pluginActivationId } from '@betteroffice/shared/plugin-host/gesture';
import type { PresentationHandle } from '@betteroffice/pptx';
import type { TranslationKey } from '@betteroffice/pptx-i18n';
import {
  createPluginRuntime,
  type PluginInvocation,
  type PluginRuntime,
  type RuntimeActivation,
  type RuntimePhase,
} from '@betteroffice/shared/plugin-host/runtime';
import {
  UNAVAILABLE_PPTX_COMMANDS,
  type PptxCommandController,
  type PptxCommandScope,
  type PptxPluginCommandBinding,
} from '../commands/createPptxCommandStore';
import { isPluginCommandId, normalizeChord } from '../commands/descriptors';
import { EDITING_CHORDS, inputKeepsChord } from '../commands/shortcutKeys';
import { hostPluginChords, releasedChord, shortcutOwner } from '../commands/shortcutTable';
import { commandReason } from '../commands/evaluate';
import type {
  PptxCommandStore,
  PptxPluginCommandId,
  PptxPluginCommandResult,
} from '../commands/types';
import {
  createPluginClients,
  pluginCommandScope,
  scopedCommandStore,
  type PptxPluginEditorAccess,
  type PptxPluginClients,
} from './createPluginClients';
import { definitionProblem, pluginDefinition } from './definePptxPlugin';
import type { SelectionCaret } from './geometry';
import type {
  PptxPlugin,
  PptxPluginCommand,
  PptxPluginContext,
  PptxPluginDefinition,
  PptxPluginError,
  PptxPluginErrorPhase,
  PptxPluginEvent,
  PptxPluginGeometry,
  PptxPluginGrant,
  PptxPluginLayout,
  PptxPluginRect,
  PptxPluginSelection,
  PptxPluginSnapshot,
} from './types';

type Definition = PptxPluginDefinition<unknown>;
type Context = PptxPluginContext<unknown>;

export type PptxPluginActivation = RuntimeActivation<Definition, Context>;

/** The editor as the plugin host reaches it; members are read at call time. */
export interface PptxPluginHostAccess extends PptxPluginEditorAccess {
  translate(key: TranslationKey): string;
  /** Geometry of the presented frame that shows the current version, or null. */
  geometry(selection?: PptxPluginSelection, caretHint?: SelectionCaret): PptxPluginGeometry | null;
}

export type PptxPluginDocument = Pick<PresentationHandle, 'version' | 'onUpdate'>;
export type PptxPluginViewAccess = Pick<PptxPluginHostAccess, 'commands' | 'translate' | 'geometry'>;
export type PptxPluginClientFactory = (invocation: PluginInvocation<PptxPluginSnapshot>, grant: () => PptxPluginGrant,
  store: PptxCommandStore) => PptxPluginClients;

export interface PptxPluginHost {
  setPlugins(plugins: readonly PptxPlugin[] | undefined): void;
  setGrants(grants: Readonly<Record<string, PptxPluginGrant>> | undefined): void;
  setReporter(report: ((error: PptxPluginError) => void) | undefined): void;
  /** Starts a document generation over `handle`. */
  open(handle: PptxPluginDocument): void;
  close(reason: 'document-replaced' | 'unmounted'): void;
  generation(): string | null;
  version(): string;
  selectionChanged(selection: PptxPluginSelection, caretHint?: SelectionCaret): void;
  focusChanged(focused: boolean): void;
  /** The focus tracker's re-check; opening and closing run it, since either can replace the surface. */
  setFocusCheck(check: (() => void) | null): void;
  localeChanged(locale: string): void;
  modeChanged(readOnly: boolean): void;
  layoutChanged(layout: PptxPluginLayout | null): void;
  /**
   * The id of the layout plugins may use now. It clears in the same step as a committed change,
   * a replaced presentation or a new paint, before React renders.
   */
  layoutId(): string | null;
  /** Geometry moved without a new frame, as on resize. */
  geometryChanged(): void;
  activations(): readonly PptxPluginActivation[];
  subscribe(listener: () => void): () => void;
  /** The restricted command store an activation's React contributions see. */
  commandStore(activation: PptxPluginActivation): PptxCommandStore;
  /** Publishes contributed commands, shortcuts and toolbar entries to the editor's commands. */
  syncCommands(): void;
  guard<T>(
    pluginId: string,
    phase: PptxPluginErrorPhase,
    call: (context: Context) => T,
    fallback: T
  ): T;
  fail(pluginId: string, phase: PptxPluginErrorPhase, error: unknown): void;
}

const ENABLED = Object.freeze({ enabled: true as const });

function checkedState(value: unknown) {
  const state = value as {
    enabled?: unknown;
    disabledReason?: { code?: unknown; message?: unknown };
  };
  if (!state || typeof state.enabled !== 'boolean') {
    throw new TypeError('A command getState must return a CommandState');
  }
  if (
    !state.enabled &&
    (typeof state.disabledReason?.code !== 'string' ||
      typeof state.disabledReason.message !== 'string')
  ) {
    throw new TypeError('A disabled command state needs a disabledReason');
  }
  return value as ReturnType<NonNullable<PptxPluginCommand<unknown>['getState']>>;
}

function checkedResult(value: unknown): PptxPluginCommandResult {
  const result = value as { ok?: unknown } | null | undefined;
  return result && typeof result.ok === 'boolean'
    ? (value as PptxPluginCommandResult)
    : { ok: true, status: 'executed' };
}

function sameLayout(a: PptxPluginLayout | null, b: PptxPluginLayout | null): boolean {
  return a === b || (!!a && !!b && a.id === b.id && a.version === b.version);
}

function sameCaret(a: SelectionCaret | undefined, b: SelectionCaret | undefined): boolean {
  return a?.focusLine === b?.focusLine && a?.affinity === b?.affinity;
}

function readVersion(handle: PptxPluginDocument): string | null {
  try {
    return handle.version();
  } catch {
    return null;
  }
}

export function createPptxPluginHost(access: PptxPluginHostAccess): PptxPluginHost;
export function createPptxPluginHost(access: PptxPluginViewAccess, clients: PptxPluginClientFactory): PptxPluginHost;
export function createPptxPluginHost(access: PptxPluginHostAccess | PptxPluginViewAccess, clients?: PptxPluginClientFactory): PptxPluginHost {
  const createClients: PptxPluginClientFactory = clients ?? ((invocation, grant, store) => {
    if (!('handle' in access)) throw new TypeError('Plugin clients require document access');
    return createPluginClients(invocation, access, grant, store);
  });
  let reporter: ((error: PptxPluginError) => void) | undefined;
  let focusCheck: (() => void) | null = null;
  let handle: PptxPluginDocument | null = null;
  let detachUpdates: (() => void) | null = null;
  let installed = false;
  let generations = 0;
  let viewport: PptxPluginRect | null = null;
  let commandSignature: string | null = null;
  const state = {
    version: '',
    readOnly: false,
    focused: false,
    locale: 'en',
    selection: null as PptxPluginSelection,
    caretHint: undefined as SelectionCaret | undefined,
    layout: null as PptxPluginLayout | null,
  };
  const activationScopes = new WeakMap<object, PptxCommandScope>();
  const identities = new WeakMap<object, number>();
  let nextIdentity = 0;
  const identity = (value: object): number => {
    let id = identities.get(value);
    if (id === undefined) {
      nextIdentity += 1;
      id = nextIdentity;
      identities.set(value, id);
    }
    return id;
  };
  const unknownPlugins = new WeakSet<object>();
  const reportedConflicts = new Set<string>();

  const report = (error: PptxPluginError): void => {
    if (!reporter) {
      console.error(`[PptxEditor] plugin "${error.pluginId}" failed (${error.phase})`, error.error);
      return;
    }
    try {
      reporter(error);
    } catch (reporterError) {
      console.error('[PptxEditor] onPluginError threw', reporterError);
    }
  };

  const controller = (): PptxCommandController | null => access.commands();

  const scopeFor = (invocation: PluginInvocation<PptxPluginSnapshot>): PptxCommandScope => {
    const grant = () => runtime.grant(invocation.pluginId) as PptxPluginGrant;
    if (invocation.signal !== invocation.lifetimeSignal) {
      return pluginCommandScope(invocation, grant, runtime.subscribe);
    }
    let scope = activationScopes.get(invocation.activation);
    if (!scope) {
      scope = pluginCommandScope(invocation, grant, runtime.subscribe);
      activationScopes.set(invocation.activation, scope);
    }
    return scope;
  };

  const createContext = (invocation: PluginInvocation<PptxPluginSnapshot>): Context => {
    const pluginId = invocation.pluginId;
    const clients = createClients(
      invocation,
      () => runtime.grant(pluginId) as PptxPluginGrant,
      scopedCommandStore(controller(), scopeFor(invocation))
    );
    const caretHint = state.caretHint;
    const geometry = access.geometry(invocation.snapshot.selection, caretHint);
    const getAnchorGeometry: PptxPluginGeometry['getAnchorGeometry'] = (target) => {
      if (!geometry || invocation.refusal() || target.kind === 'selection' &&
        (JSON.stringify(invocation.snapshot.selection) !== JSON.stringify(state.selection) ||
          !sameCaret(caretHint, state.caretHint))) {
        return { ok: false, failure: { code: 'layout-unavailable', message: 'The plugin context is no longer current.' } };
      }
      return geometry.getAnchorGeometry(target);
    };
    return {
      pluginId,
      snapshot: invocation.snapshot,
      get state() {
        return invocation.state() as Readonly<unknown>;
      },
      signal: invocation.signal,
      lifetimeSignal: invocation.lifetimeSignal,
      read: clients.read,
      commands: clients.commands,
      edits: clients.edits,
      geometry: geometry && invocation.snapshot.layout?.id === geometry.layout.id ? {
        layout: geometry.layout,
        get viewport() { return geometry.viewport; },
        getAnchorGeometry,
        readAnchorGeometries: (targets) => Promise.resolve(targets.map(getAnchorGeometry)),
        toOverlayRect: geometry.toOverlayRect,
        getShapeRect: geometry.getShapeRect,
        getPositionAtPoint: geometry.getPositionAtPoint,
      } : null,
      navigation: clients.navigation,
      setState: (next, atVersion) => invocation.setState(next, atVersion),
      onCleanup: (cleanup) => invocation.onCleanup(cleanup),
      run: (action) => invocation.run((next) => action(createContext(next))),
    };
  };

  const runtime: PluginRuntime<
    Definition,
    Context,
    PptxPluginEvent,
    PptxPluginErrorPhase | RuntimePhase
  > = createPluginRuntime<
    Definition,
    Context,
    PptxPluginEvent,
    PptxPluginSnapshot,
    PptxPluginErrorPhase
  >({
    context: (invocation) => createContext(invocation),
    snapshot: (pluginId, generation) => ({
      generation,
      version: state.version,
      readOnly: state.readOnly,
      focused: state.focused,
      locale: state.locale,
      grant: runtime.grant(pluginId) as PptxPluginGrant,
      selection: state.selection,
      layout: state.layout,
    }),
    currentVersion: () => (handle && runtime.generation() !== null ? readVersion(handle) : null),
    loadEvent: (snapshot, reason) => ({
      type: 'load',
      generation: snapshot.generation,
      version: snapshot.version,
      reason,
    }),
    grantsEvent: (snapshot, grant) => ({
      type: 'grants-change',
      generation: snapshot.generation,
      grant: grant as PptxPluginGrant,
    }),
    validate: definitionProblem,
    report,
  });

  const notify = (event: PptxPluginEvent): void => runtime.notify(event);
  const notifyViewport = (): void => {
    const generation = runtime.generation();
    const geometry = state.layout ? access.geometry() : null;
    const next = geometry && sameLayout(geometry.layout, state.layout) ? geometry.viewport ?? null : null;
    if (viewport === next || (viewport && next && viewport.x === next.x && viewport.y === next.y &&
      viewport.width === next.width && viewport.height === next.height)) return;
    viewport = next ? { ...next } : null;
    if (generation) notify({ type: 'viewport-change', generation, viewport });
  };

  const documentChanged = (): void => {
    const generation = runtime.generation();
    const version = handle ? readVersion(handle) : null;
    if (!generation || !version || version === state.version) return;
    state.version = version;
    notify({ type: 'document-change', generation, version });
    if (state.layout && state.layout.version !== version) {
      state.layout = null;
      notify({ type: 'layout-change', generation, layout: null });
      notifyViewport();
    }
  };

  /** Observes committed changes only while plugins are installed. */
  const observe = (): void => {
    if (!installed || !handle) {
      detachUpdates?.();
      detachUpdates = null;
      return;
    }
    if (detachUpdates) return;
    state.version = readVersion(handle) ?? state.version;
    try {
      detachUpdates = handle.onUpdate(documentChanged);
    } catch (error) {
      console.error('[PptxEditor] observing presentation changes for plugins failed', error);
    }
  };

  const closeHandle = (): void => {
    detachUpdates?.();
    detachUpdates = null;
    handle = null;
  };

  const commandState = (pluginId: string, command: PptxPluginCommand<unknown>) =>
    runtime.guard(
      pluginId,
      'command-state',
      (context) => checkedState(command.getState ? command.getState(context) : ENABLED),
      {
        enabled: false,
        disabledReason: commandReason('plugin-unavailable', { translate: access.translate }),
      }
    );

  const executeCommand = async (
    pluginId: string,
    command: PptxPluginCommand<unknown>
  ): Promise<PptxPluginCommandResult> => {
    const outcome = await runtime.invoke(pluginId, 'command', (context) =>
      command.execute(context)
    );
    if (outcome.ok) return checkedResult(outcome.value);
    const code = outcome.reason === 'failed' ? 'command-failed' : outcome.reason;
    return { ok: false, failure: commandReason(code, { translate: access.translate }) };
  };

  return {
    setPlugins(plugins) {
      const definitions: Definition[] = [];
      for (const plugin of plugins ?? []) {
        const definition = pluginDefinition(plugin);
        if (definition) {
          definitions.push(definition);
          continue;
        }
        if (plugin !== null && typeof plugin === 'object') {
          if (unknownPlugins.has(plugin)) continue;
          unknownPlugins.add(plugin);
        }
        report({
          pluginId: typeof plugin?.id === 'string' ? plugin.id : '',
          generation: runtime.generation(),
          phase: 'definition',
          error: new TypeError('Plugins must be created with definePptxPlugin'),
        });
      }
      installed = definitions.length > 0;
      observe();
      runtime.setPlugins(definitions);
    },

    setGrants: (grants) => runtime.setGrants(grants),

    setReporter(next) {
      reporter = next;
    },

    open(next) {
      closeHandle();
      handle = next;
      state.version = readVersion(next) ?? '';
      state.layout = null;
      state.selection = null;
      state.caretHint = undefined;
      observe();
      viewport = null;
      generations += 1;
      runtime.open(`presentation-${generations}`);
      focusCheck?.();
    },

    close(reason) {
      closeHandle();
      state.layout = null;
      runtime.close(reason);
      focusCheck?.();
    },

    generation: () => runtime.generation(),
    version: () => state.version,

    selectionChanged(selection, caretHint) {
      const selectionChanged = JSON.stringify(selection) !== JSON.stringify(state.selection);
      if (!selectionChanged && sameCaret(caretHint, state.caretHint)) return;
      state.caretHint = caretHint ? { ...caretHint } : undefined;
      if (!selectionChanged) {
        runtime.touch();
        return;
      }
      state.selection = selection;
      const generation = runtime.generation();
      if (generation) {
        notify({ type: 'selection-change', generation, version: state.version, selection });
      }
    },

    focusChanged(focused) {
      if (focused === state.focused) return;
      state.focused = focused;
      const generation = runtime.generation();
      if (generation) notify({ type: 'focus-change', generation, focused });
    },

    setFocusCheck(check) {
      focusCheck = check;
    },

    localeChanged(locale) {
      if (locale === state.locale) return;
      state.locale = locale;
      const generation = runtime.generation();
      if (generation) notify({ type: 'locale-change', generation, locale });
    },

    modeChanged(readOnly) {
      if (readOnly === state.readOnly) return;
      state.readOnly = readOnly;
      const generation = runtime.generation();
      if (generation) notify({ type: 'mode-change', generation, readOnly });
    },

    layoutChanged(next) {
      const layout = next && next.version === state.version ? next : null;
      if (sameLayout(layout, state.layout)) return;
      state.layout = layout;
      const generation = runtime.generation();
      if (generation) notify({ type: 'layout-change', generation, layout });
      notifyViewport();
    },

    layoutId: () => (runtime.generation() === null ? null : state.layout?.id ?? null),

    geometryChanged() {
      notifyViewport();
      runtime.touch();
    },

    activations: () => runtime.activations(),
    subscribe: (listener) => runtime.subscribe(listener),

    commandStore(activation) {
      const scope = activationScopes.get(activation.activation);
      return scope ? scopedCommandStore(controller(), scope) : UNAVAILABLE_PPTX_COMMANDS;
    },

    syncCommands() {
      const commands = controller();
      if (!commands) return;
      const bindings: PptxPluginCommandBinding[] = [];
      const toolbar: PptxPluginCommandId[] = [];
      const claimed = new Map<string, string>();
      const parts: string[] = [];
      for (const entry of runtime.activations()) {
        const definition = entry.plugin;
        parts.push(`${entry.pluginId}:${identity(definition)}:${identity(entry.activation)}`);
        for (const command of definition.commands ?? []) {
          const id: PptxPluginCommandId = `plugin:${entry.pluginId}/${command.id}`;
          const shortcuts: { chord: string; args: null }[] = [];
          const hostChords = hostPluginChords(commands, id);
          for (const chord of hostChords ?? []) {
            claimed.set(chord, id);
            shortcuts.push({ chord, args: null });
          }
          for (const chord of hostChords ? [] : (command.shortcuts ?? [])) {
            const canonical = normalizeChord(chord)!;
            const held = shortcutOwner(commands, canonical);
            const editing = inputKeepsChord(canonical) ||
              (EDITING_CHORDS.has(canonical) && !releasedChord(commands, canonical));
            const owner =
              held !== undefined && isPluginCommandId(held)
                ? held
                : editing
                  ? 'text editing'
                  : held !== undefined
                    ? 'a built-in command'
                    : claimed.get(canonical);
            if (!owner) {
              claimed.set(canonical, id);
              shortcuts.push({ chord, args: null });
              continue;
            }
            const key = `${entry.pluginId}\u0000${canonical}`;
            if (reportedConflicts.has(key)) continue;
            reportedConflicts.add(key);
            report({
              pluginId: entry.pluginId,
              generation: entry.generation,
              phase: 'definition',
              error: new Error(
                `Shortcut ${chord} of ${id} is already used by ${owner}; it was not bound`
              ),
            });
          }
          bindings.push({
            descriptor: Object.freeze({
              id,
              label: command.label,
              mutatesDocument: command.mutatesDocument,
              shortcuts: Object.freeze(shortcuts),
            }),
            activationId: pluginActivationId(entry.activation),
            state: () => commandState(entry.pluginId, command),
            execute: () => executeCommand(entry.pluginId, command),
          });
        }
        for (const local of definition.toolbar ?? [])
          toolbar.push(`plugin:${entry.pluginId}/${local}`);
      }
      parts.push(`shortcuts:${commands.shortcutRevision()}`);
      const signature = parts.join('|');
      if (signature === commandSignature) {
        commands.refresh();
        return;
      }
      commandSignature = signature;
      commands.setPluginCommands(bindings, toolbar);
    },

    guard: (pluginId, phase, call, fallback) => runtime.guard(pluginId, phase, call, fallback),
    fail: (pluginId, phase, error) => runtime.fail(pluginId, phase, error),
  };
}
