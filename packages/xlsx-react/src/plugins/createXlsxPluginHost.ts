import { pluginActivationId } from '@betteroffice/shared/plugin-host/gesture';
import type { WorkbookHandle } from '@betteroffice/xlsx';
import type { TranslationKey } from '@betteroffice/xlsx-i18n';
import {
  createPluginRuntime,
  type PluginInvocation,
  type PluginRuntime,
  type RuntimeActivation,
  type RuntimePhase,
} from '@betteroffice/shared/plugin-host/runtime';
import {
  UNAVAILABLE_XLSX_COMMANDS,
  type XlsxCommandController,
  type XlsxCommandScope,
  type XlsxPluginCommandBinding,
} from '../commands/createXlsxCommandStore';
import { gridOwnsChord, isPluginCommandId, normalizeChord } from '../commands/descriptors';
import { commandReason } from '../commands/evaluate';
import type {
  XlsxCommandStore,
  XlsxPluginCommandId,
  XlsxPluginCommandResult,
} from '../commands/types';
import {
  createPluginClients,
  pluginCommandScope,
  scopedCommandStore,
  type XlsxPluginEditorAccess,
} from './createPluginClients';
import { definitionProblem, pluginDefinition } from './defineXlsxPlugin';
import {
  checkedRowDecorations,
  type RowDecorationEntry,
  type RowDecorationSet,
} from './rowDecorations';
import type { XlsxPluginDocumentAccess } from './createPluginDocumentAccess';
import type {
  XlsxPlugin,
  XlsxPluginCellCommit,
  XlsxPluginCellRef,
  XlsxPluginCommand,
  XlsxPluginCommitDecision,
  XlsxPluginContext,
  XlsxPluginDefinition,
  XlsxPluginEditGateContext,
  XlsxPluginError,
  XlsxPluginErrorPhase,
  XlsxPluginEvent,
  XlsxPluginGeometry,
  XlsxPluginGrant,
  XlsxPluginLayout,
  XlsxPluginRowDecorations,
  XlsxPluginSelection,
  XlsxPluginSnapshot,
} from './types';

type Definition = XlsxPluginDefinition<unknown>;
type Context = XlsxPluginContext<unknown>;

export type XlsxPluginActivation = RuntimeActivation<Definition, Context>;

/** A typed commit after every plugin saw it: the input to write, or the first refusal. */
export type XlsxPluginCommitOutcome = { ok: true; input: string } | { ok: false; message: string | null };

/** One gate pass over a typed edit, which may cover the cells of a clear. */
export interface XlsxPluginEditGate {
  /** False when a plugin makes `cell` read-only for typed edits. */
  cellEditable(cell: XlsxPluginCellRef): boolean;
  /** Runs a typed commit through the plugins in installation order; each sees the kind of its input. */
  beforeCellCommit(commit: Omit<XlsxPluginCellCommit, 'kind'>): XlsxPluginCommitOutcome;
}

/** The editor as the plugin host reaches it; members are read at call time. */
export type XlsxPluginHostAccess = (XlsxPluginEditorAccess | XlsxPluginDocumentAccess) & {
  translate(key: TranslationKey): string;
  /** Geometry of the painted frame that shows the current version, or null. */
  geometry(): XlsxPluginGeometry | null;
}

export interface XlsxPluginHost {
  setPlugins(plugins: readonly XlsxPlugin[] | undefined): void;
  setGrants(grants: Readonly<Record<string, XlsxPluginGrant>> | undefined): void;
  setReporter(report: ((error: XlsxPluginError) => void) | undefined): void;
  /** Starts a document generation over `handle`. */
  open(handle: object): void;
  close(reason: 'document-replaced' | 'unmounted'): void;
  generation(): string | null;
  version(): string;
  selectionChanged(selection: XlsxPluginSelection, identity?: string): string;
  selectionUnsettled(generation?: string | null): void;
  selectionSettled(source: 'pointer' | 'touch' | 'keyboard', generation?: string | null): void;
  focusChanged(focused: boolean): void;
  /** The focus tracker's re-check; opening and closing run it, since either can replace the surface. */
  setFocusCheck(check: (() => void) | null): void;
  localeChanged(locale: string): void;
  modeChanged(readOnly: boolean): void;
  proposalsChanged(signature: string): void;
  previewVersion(): number;
  layoutChanged(layout: XlsxPluginLayout | null): void;
  /**
   * The id of the layout plugins may use now. It clears in the same step as a committed change,
   * a replaced workbook or a new paint, before React renders.
   */
  layoutId(): string | null;
  /** Geometry changed without a new layout, as when the overlay layer mounts. */
  geometryChanged(): void;
  activations(): readonly XlsxPluginActivation[];
  subscribe(listener: () => void): () => void;
  /** The restricted command store an activation's React contributions see. */
  commandStore(activation: XlsxPluginActivation): XlsxCommandStore;
  /** Publishes contributed commands, shortcuts and toolbar entries to the editor's commands. */
  syncCommands(): void;
  guard<T>(
    pluginId: string,
    phase: XlsxPluginErrorPhase,
    call: (context: Context) => T,
    fallback: T
  ): T;
  fail(pluginId: string, phase: XlsxPluginErrorPhase, error: unknown): void;
  /** Whether a ready plugin gates typed edits, or one that gates them is still starting. */
  gatesEdits(): boolean;
  /**
   * Whether the running activation of a plugin that gates edits has not loaded the open
   * workbook yet: edits are refused until it is ready.
   */
  editGateStarting(): boolean;
  /** Starts a gate pass for one typed edit, which may cover the cells of a clear. */
  openGate(): XlsxPluginEditGate;
  /**
   * The row decoration sets computed at the current version, in installation order. Hooks run
   * again only after a new activation, a state change or a document change; the result keeps
   * its identity while no set changed.
   */
  rowDecorations(): readonly RowDecorationSet[];
  /**
   * Sends `row-decoration-activate` to the activation that showed `entry`, only while its
   * current set, at the current version, still has that item on that row.
   */
  activateRowDecoration(entry: RowDecorationEntry): void;
}

export interface XlsxPluginHostOptions {
  /** False when the editor cannot gate typed edits; plugins that define gate hooks are then ended. */
  editGate?: boolean;
}

/** Why a plugin that gates edits is ended in an editor that cannot gate them. */
export const EDIT_GATE_UNSUPPORTED = 'edit gating is not supported in the legacy worker editor';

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
  return value as ReturnType<NonNullable<XlsxPluginCommand<unknown>['getState']>>;
}

function checkedResult(value: unknown): XlsxPluginCommandResult {
  const result = value as { ok?: unknown } | null | undefined;
  return result && typeof result.ok === 'boolean'
    ? (value as XlsxPluginCommandResult)
    : { ok: true, status: 'executed' };
}

/** The decision as a plain object, each field read once. */
function checkedDecision(value: unknown): XlsxPluginCommitDecision {
  if (value !== null && typeof value === 'object') {
    const decision = value as { action?: unknown; input?: unknown; message?: unknown };
    const action = decision.action;
    if (action === 'accept') return { action };
    if (action === 'replace') {
      const input = decision.input;
      if (typeof input === 'string') return { action, input };
    }
    if (action === 'refuse') {
      const message = decision.message;
      if (message === undefined) return { action };
      if (typeof message === 'string') return { action, message };
    }
  }
  throw new TypeError('beforeCellCommit must return an accept, replace or refuse decision');
}

function commitKind(input: string): XlsxPluginCellCommit['kind'] {
  if (input === '') return 'clear';
  return input.startsWith('=') ? 'formula' : 'value';
}

function sameLayout(a: XlsxPluginLayout | null, b: XlsxPluginLayout | null): boolean {
  return a === b || (!!a && !!b && a.id === b.id && a.version === b.version);
}

function readVersion(handle: WorkbookHandle): string | null {
  try {
    return handle.version();
  } catch {
    return null;
  }
}

export function createXlsxPluginHost(
  access: XlsxPluginHostAccess,
  clientFactory: typeof createPluginClients = createPluginClients,
  { editGate = true }: XlsxPluginHostOptions = {}
): XlsxPluginHost {
  let reporter: ((error: XlsxPluginError) => void) | undefined;
  let focusCheck: (() => void) | null = null;
  let handle: object | null = null;
  let detachUpdates: (() => void) | null = null;
  let installed = false;
  let generations = 0;
  let selectionIdentity = 'null';
  const selectionIdentities = new WeakMap<XlsxPluginSnapshot, string>();
  let settledSelection: string | null = null;
  let settleEvent: Extract<XlsxPluginEvent, { type: 'selection-settle' }> | null = null;
  let settleDelivered = false;
  const invalidateSettle = () => {
    if (settleEvent && !settleDelivered) settledSelection = null;
    settleEvent = null;
  };
  let commandSignature: string | null = null;
  const state = {
    version: '',
    readOnly: false,
    focused: false,
    locale: 'en',
    selectionSettled: true,
    selection: null as XlsxPluginSelection,
    layout: null as XlsxPluginLayout | null,
    proposals: JSON.stringify({ proposals: [], staleFor: {}, version: null }),
    previewVersion: 0,
  };
  const activationScopes = new WeakMap<object, XlsxCommandScope>();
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
  const decorationCache = new WeakMap<object, {
    definition: Definition;
    hook: Definition['rowDecorations'];
    state: unknown;
    version: string;
    value: XlsxPluginRowDecorations | null;
  }>();
  let definitionsById: ReadonlyMap<string, Definition> = new Map();
  const definitionOf = (entry: XlsxPluginActivation): Definition =>
    definitionsById.get(entry.pluginId) ?? entry.plugin;
  let decorationSets: readonly RowDecorationSet[] = Object.freeze([]);
  const reportedConflicts = new Set<string>();

  let gatingPlugins: readonly string[] = [];

  const report = (error: XlsxPluginError): void => {
    if (!reporter) {
      console.error(`[XlsxEditor] plugin "${error.pluginId}" failed (${error.phase})`, error.error);
      return;
    }
    try {
      reporter(error);
    } catch (reporterError) {
      console.error('[XlsxEditor] onPluginError threw', reporterError);
    }
  };

  const controller = (): XlsxCommandController | null => access.commands();

  const scopeFor = (invocation: PluginInvocation<XlsxPluginSnapshot>): XlsxCommandScope => {
    const grant = () => runtime.grant(invocation.pluginId) as XlsxPluginGrant;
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

  const createContext = (invocation: PluginInvocation<XlsxPluginSnapshot>): Context => {
    const pluginId = invocation.pluginId;
    const clients = clientFactory(
      invocation,
      access,
      () => runtime.grant(pluginId) as XlsxPluginGrant,
      scopedCommandStore(controller(), scopeFor(invocation))
    );
    const geometry = access.geometry();
    const point = geometry?.getPositionAtPoint ?? null;
    const selection = selectionIdentities.get(invocation.snapshot);
    const selectionCurrent = () => selection === selectionIdentity;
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
        getCellRect: (target) => invocation.refusal() ? null : geometry.getCellRect(target),
        getRangeRect: (target) => invocation.refusal() ? null : geometry.getRangeRect(target),
        getAnchorGeometry: (target) => invocation.refusal() || (target.kind === 'selection' && !selectionCurrent())
          ? { ok: false, failure: { code: 'layout-unavailable', message: 'The plugin context is no longer current' } }
          : geometry.getAnchorGeometry(target),
        readAnchorGeometries: async (targets) => {
          if (invocation.refusal()) return targets.map(() => ({ ok: false as const,
            failure: { code: 'layout-unavailable' as const, message: 'The plugin context is no longer current' } }));
          const answers = await geometry.readAnchorGeometries(targets);
          return answers.map((answer, index) => invocation.refusal() ||
            (targets[index]!.kind === 'selection' && !selectionCurrent())
            ? { ok: false as const, failure: { code: 'layout-unavailable' as const,
                message: 'The plugin context is no longer current' } } : answer);
        },
        getPositionAtPoint: point && ((clientX, clientY) => invocation.refusal() ? null : point(clientX, clientY)),
      } : null,
      navigation: clients.navigation,
      setState: (next, atVersion) => invocation.setState(next, atVersion),
      onCleanup: (cleanup) => invocation.onCleanup(cleanup),
      run: (action) => invocation.run((next) => action(createContext(next))),
    };
  };

  const snapshotOf = (pluginId: string, generation: string): XlsxPluginSnapshot => {
    const snapshot: XlsxPluginSnapshot = {
      generation,
      version: state.version,
      readOnly: state.readOnly,
      focused: state.focused,
      locale: state.locale,
      grant: runtime.grant(pluginId) as XlsxPluginGrant,
      selection: state.selection,
      selectionSettled: state.selectionSettled,
      layout: state.layout,
    };
    selectionIdentities.set(snapshot, selectionIdentity);
    return snapshot;
  };

  const runtime: PluginRuntime<
    Definition,
    Context,
    XlsxPluginEvent,
    XlsxPluginErrorPhase | RuntimePhase
  > = createPluginRuntime<
    Definition,
    Context,
    XlsxPluginEvent,
    XlsxPluginSnapshot,
    XlsxPluginErrorPhase
  >({
    context: (invocation) => createContext(invocation),
    snapshot: (pluginId, generation) => snapshotOf(pluginId, generation),
    currentVersion: () => (handle && runtime.generation() !== null
      ? 'identity' in access ? access.currentVersion(handle) : readVersion(handle as WorkbookHandle) : null),
    loadEvent: (snapshot, reason) => ({
      type: 'load',
      generation: snapshot.generation,
      version: snapshot.version,
      reason,
    }),
    grantsEvent: (snapshot, grant) => ({
      type: 'grants-change',
      generation: snapshot.generation,
      grant: grant as XlsxPluginGrant,
    }),
    eventCurrent: (event, snapshot) => {
      if (event.type !== 'selection-settle') return true;
      const current = event === settleEvent && event.version === snapshot.version &&
        settledSelection === selectionIdentities.get(snapshot) &&
        JSON.stringify(event.selection) === JSON.stringify(snapshot.selection);
      if (event === settleEvent) {
        if (current) settleDelivered = true;
        else invalidateSettle();
      }
      return current;
    },
    validate: definitionProblem,
    report,
  });

  const notify = (event: XlsxPluginEvent): void => {
    if (event.type === 'selection-change' || event.type === 'document-change') invalidateSettle();
    runtime.notify(event);
  };

  const documentChanged = (): void => {
    const generation = runtime.generation();
    if (!('identity' in access)) {
      const version = handle ? readVersion(handle as WorkbookHandle) : null;
      if (!generation || !version || version === state.version) return;
      state.version = version;
      notify({ type: 'document-change', generation, version });
      if (state.layout && state.layout.version !== version) {
        state.layout = null;
        notify({ type: 'layout-change', generation, layout: null });
      }
      return;
    }
    const version = handle ? access.version(handle) : null;
    if (handle && access.identity() !== handle) {
      closeHandle();
      state.layout = null;
      runtime.close('document-replaced');
      return;
    }
    if (!generation || !version) return;
    if (version !== state.version) {
      state.version = version;
      notify({ type: 'document-change', generation, version });
      if (state.layout && state.layout.version !== version) {
        state.layout = null;
        notify({ type: 'layout-change', generation, layout: null });
      }
    }
    if (handle && access.selection) binding.selectionChanged(access.selection(handle));
    if (handle && access.readOnly) binding.modeChanged(access.readOnly(handle));
  };

  /** Observes committed changes only while plugins are installed. */
  const observe = (): void => {
    if (!installed || !handle) {
      detachUpdates?.();
      detachUpdates = null;
      return;
    }
    if (detachUpdates) return;
    state.version = ('identity' in access ? access.version(handle) : readVersion(handle as WorkbookHandle)) ?? state.version;
    if ('identity' in access) {
      state.selection = access.selection ? access.selection(handle) : null;
      if (access.readOnly) state.readOnly = access.readOnly(handle);
    }
    try {
      detachUpdates = 'identity' in access ? access.subscribe(handle, documentChanged)
        : (handle as WorkbookHandle).onUpdate(documentChanged);
    } catch (error) {
      console.error('[XlsxEditor] observing workbook changes for plugins failed', error);
    }
  };

  const closeHandle = (): void => {
    detachUpdates?.();
    detachUpdates = null;
    handle = null;
  };

  const commandState = (pluginId: string, command: XlsxPluginCommand<unknown>) =>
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
    command: XlsxPluginCommand<unknown>
  ): Promise<XlsxPluginCommandResult> => {
    const outcome = await runtime.invoke(pluginId, 'command', (context) =>
      command.execute(context)
    );
    if (outcome.ok) return checkedResult(outcome.value);
    const code = outcome.reason === 'failed' ? 'command-failed' : outcome.reason;
    return { ok: false, failure: commandReason(code, { translate: access.translate }) };
  };

  const failing = new WeakSet<object>();

  /** Ends the activations of plugins that gate edits when the editor cannot gate them. */
  const refuseEditGate = (): void => {
    if (editGate || runtime.generation() === null) return;
    for (const pluginId of gatingPlugins) runtime.fail(pluginId, 'edit-gate', new Error(EDIT_GATE_UNSUPPORTED));
  };

  /** Gate hooks of ready plugins in installation order, without ones already failing. */
  const gates = () =>
    runtime.activations().filter((entry) =>
      !failing.has(entry.activation) &&
      (definitionOf(entry).cellEditable !== undefined || definitionOf(entry).beforeCellCommit !== undefined)
    );

  const gateContext = (context: Context): XlsxPluginEditGateContext<unknown> => Object.freeze({
    pluginId: context.pluginId,
    get snapshot() {
      return snapshotOf(context.pluginId, context.snapshot.generation);
    },
    get state() {
      return context.state;
    },
    read: context.read,
  });

  /**
   * Runs one gate hook with the pass's context of its plugin; a throw or a malformed result
   * quarantines the plugin and yields null.
   */
  const runGate = <T>(
    entry: XlsxPluginActivation,
    contexts: Map<object, XlsxPluginEditGateContext<unknown>>,
    call: (context: XlsxPluginEditGateContext<unknown>) => T
  ): T | null => {
    try {
      let context = contexts.get(entry.activation);
      if (!context) {
        context = gateContext(entry.context);
        contexts.set(entry.activation, context);
      }
      return call(context);
    } catch (error) {
      failing.add(entry.activation);
      queueMicrotask(() => {
        if (runtime.activations().some((current) => current.activation === entry.activation)) {
          runtime.fail(entry.pluginId, 'edit-gate', error);
        }
      });
      return null;
    }
  };

  const binding: XlsxPluginHost = {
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
          error: new TypeError('Plugins must be created with defineXlsxPlugin'),
        });
      }
      installed = definitions.length > 0;
      observe();
      runtime.setPlugins(definitions);
      definitionsById = runtime.registered();
      gatingPlugins = [...definitionsById.values()]
        .filter((definition) => definition.cellEditable !== undefined || definition.beforeCellCommit !== undefined)
        .map((definition) => definition.id);
      refuseEditGate();
    },

    setGrants: (grants) => runtime.setGrants(grants),

    setReporter(next) {
      reporter = next;
    },

    open(next) {
      closeHandle();
      handle = next;
      state.version = ('identity' in access ? access.version(next) : readVersion(next as WorkbookHandle)) ?? '';
      state.layout = null;
      state.selectionSettled = true;
      selectionIdentity = 'null';
      settledSelection = null;
      settleEvent = null;
      state.proposals = JSON.stringify({ proposals: [], staleFor: {}, version: null });
      state.previewVersion = 0;
      state.selection = 'identity' in access && access.selection ? access.selection(next) : null;
      selectionIdentity = JSON.stringify(state.selection);
      if ('identity' in access && access.readOnly) state.readOnly = access.readOnly(next);
      observe();
      generations += 1;
      runtime.open(`workbook-${generations}`);
      refuseEditGate();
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
    previewVersion: () => state.previewVersion,

    proposalsChanged(signature) {
      if (state.proposals === signature) return;
      state.proposals = signature;
      state.previewVersion += 1;
      const generation = runtime.generation();
      if (generation) notify({ type: 'proposal-change', generation, version: state.version,
        previewVersion: state.previewVersion });
    },

    selectionChanged(selection, identity = JSON.stringify(selection)) {
      const moved = identity !== selectionIdentity;
      selectionIdentity = identity;
      if (JSON.stringify(selection) === JSON.stringify(state.selection)) {
        if (moved) { invalidateSettle(); runtime.touch(); }
        return identity;
      }
      state.selection = selection;
      const generation = runtime.generation();
      if (generation) {
        notify({ type: 'selection-change', generation, version: state.version, selection });
      }
      return identity;
    },

    selectionUnsettled(expected = runtime.generation()) {
      if (!expected || runtime.generation() !== expected || !state.selectionSettled) return;
      state.selectionSettled = false;
      invalidateSettle();
      runtime.touch();
    },

    selectionSettled(source, expected = runtime.generation()) {
      if (!expected || runtime.generation() !== expected) return;
      const changed = !state.selectionSettled;
      state.selectionSettled = true;
      const key = selectionIdentity;
      if (key === settledSelection) {
        if (changed) runtime.touch();
        return;
      }
      settledSelection = key;
      settleDelivered = false;
      settleEvent = { type: 'selection-settle', generation: expected, version: state.version,
        selection: structuredClone(state.selection), source };
      notify(settleEvent);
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
    },

    layoutId: () => (runtime.generation() === null ? null : state.layout?.id ?? null),

    geometryChanged: () => runtime.touch(),

    activations: () => runtime.activations(),
    subscribe: (listener) => runtime.subscribe(listener),

    commandStore(activation) {
      const scope = activationScopes.get(activation.activation);
      return scope ? scopedCommandStore(controller(), scope) : UNAVAILABLE_XLSX_COMMANDS;
    },

    syncCommands() {
      const commands = controller();
      if (!commands) return;
      const bindings: XlsxPluginCommandBinding[] = [];
      const toolbar: XlsxPluginCommandId[] = [];
      const claimed = new Map<string, string>();
      const parts: string[] = [];
      for (const entry of runtime.activations()) {
        const definition = entry.plugin;
        parts.push(`${entry.pluginId}:${identity(definition)}:${identity(entry.activation)}`);
        for (const command of definition.commands ?? []) {
          const id: XlsxPluginCommandId = `plugin:${entry.pluginId}/${command.id}`;
          const shortcuts: { chord: string; args: null }[] = [];
          const hostChords = commands.hostPluginChords(id);
          for (const chord of hostChords ?? []) {
            claimed.set(chord, id);
            shortcuts.push({ chord, args: null });
          }
          for (const chord of hostChords ? [] : (command.shortcuts ?? [])) {
            const canonical = normalizeChord(chord)!;
            const held = commands.shortcutOwner(canonical);
            const owner =
              held !== undefined
                ? isPluginCommandId(held)
                  ? held
                  : gridOwnsChord(canonical)
                    ? 'the grid'
                    : 'a built-in command'
                : gridOwnsChord(canonical) && !commands.releasedChord(canonical)
                  ? 'the grid'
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

    gatesEdits: () => runtime.generation() !== null && (gates().length > 0 || binding.editGateStarting()),

    editGateStarting() {
      if (!editGate || runtime.generation() === null) return false;
      for (const [id, definition] of definitionsById) {
        if (definition.cellEditable === undefined && definition.beforeCellCommit === undefined) continue;
        const status = runtime.activationState(id);
        if (status === 'loading' || (status === 'ready' && !runtime.activations().some((entry) => entry.pluginId === id))) {
          return true;
        }
      }
      return false;
    },

    openGate() {
      documentChanged();
      const contexts = new Map<object, XlsxPluginEditGateContext<unknown>>();
      const active = gates();
      return {
        cellEditable(cell) {
          for (const entry of active) {
            const hook = definitionOf(entry).cellEditable;
            if (!hook || failing.has(entry.activation)) continue;
            const editable = runGate(entry, contexts, (context) => {
              const value: unknown = hook(context, { ...cell });
              if (typeof value !== 'boolean') throw new TypeError('cellEditable must return a boolean');
              return value;
            });
            if (editable === false) return false;
          }
          return true;
        },
        beforeCellCommit(commit) {
          let input = commit.input;
          for (const entry of active) {
            const hook = definitionOf(entry).beforeCellCommit;
            if (!hook || failing.has(entry.activation)) continue;
            const next = { ...commit, input, kind: commitKind(input) };
            const decision = runGate(entry, contexts, (context) => checkedDecision(hook(context, next)));
            if (decision?.action === 'refuse') return { ok: false, message: decision.message ?? null };
            if (decision?.action === 'replace') input = decision.input;
          }
          return { ok: true, input };
        },
      };
    },

    rowDecorations() {
      const next: RowDecorationSet[] = [];
      for (const entry of runtime.activations()) {
        const plugin = definitionOf(entry);
        const hook = plugin.rowDecorations;
        if (!hook) continue;
        const current = entry.context.state;
        let cached = decorationCache.get(entry.activation);
        if (!cached || cached.definition !== plugin || cached.hook !== hook || cached.state !== current ||
            cached.version !== state.version) {
          const value = runtime.guard(entry.pluginId, 'row-decorations',
            (context) => checkedRowDecorations(plugin.rowDecorations!(context)), null);
          cached = { definition: plugin, hook, state: current, version: state.version, value };
          decorationCache.set(entry.activation, cached);
        }
        const value = cached.value;
        if (value && value.version === state.version && value.items.length) {
          next.push({ pluginId: entry.pluginId, key: entry.key, activationId: pluginActivationId(entry.activation), items: value.items });
        }
      }
      const same = next.length === decorationSets.length && next.every((set, index) =>
        set.key === decorationSets[index].key && set.items === decorationSets[index].items);
      if (!same) decorationSets = Object.freeze(next);
      return decorationSets;
    },

    activateRowDecoration({ pluginId, key, item }) {
      const current = binding.rowDecorations()
        .find((set) => set.key === key && set.pluginId === pluginId)?.items
        .find((candidate) => candidate.id === item.id);
      if (!current || current.sheetId !== item.sheetId || current.row !== item.row) return;
      const entry = runtime.activations().find((candidate) => candidate.key === key);
      const plugin = entry && definitionOf(entry);
      if (!entry || !plugin?.onEvent) return;
      void runtime.invoke(pluginId, 'event', (context) => plugin.onEvent!(context, {
        type: 'row-decoration-activate',
        generation: entry.generation,
        id: item.id,
        sheetId: item.sheetId,
        row: item.row,
      }));
    },
  };
  return binding;
}
