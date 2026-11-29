type AssetState =
  | { state: 'fetching'; promise: Promise<ArrayBuffer> }
  | { state: 'ok'; bytes: ArrayBuffer };

interface Entry {
  state: AssetState | undefined;
  leases: number;
}

const sharedKey = Symbol.for('betteroffice.fonts.assets.v5');
type AssetRegistry = { unscoped: Map<string, Entry>; scoped: WeakMap<object, Map<string, Entry>> };
type FontAssetScope = { [sharedKey]?: AssetRegistry };
const registry: AssetRegistry = (globalThis as FontAssetScope)[sharedKey] ??= { unscoped: new Map(), scoped: new WeakMap() };

export function acquire(key: string, scope?: object) {
  let assets = registry.unscoped;
  if (scope !== undefined) {
    const existing = registry.scoped.get(scope);
    assets = existing ?? new Map();
    if (!existing) registry.scoped.set(scope, assets);
  }
  const entry = assets.get(key) ?? { state: undefined, leases: 0 };
  assets.set(key, entry);
  entry.leases++;

  let held: Entry | undefined = entry;
  return {
    async read(fetch: () => Promise<ArrayBuffer>): Promise<ArrayBuffer> {
      const current = held;
      if (!current) throw new Error('Font asset lease has been released');
      if (!current.state) {
        const promise = Promise.resolve().then(fetch);
        const fetching = { state: 'fetching', promise } as const;
        current.state = fetching;
        void promise.then((bytes) => {
          if (current.state === fetching) current.state = { state: 'ok', bytes };
        }, () => {
          if (current.state === fetching) current.state = undefined;
        });
      }
      const state = current.state;
      return (state.state === 'ok' ? state.bytes : await state.promise).slice(0);
    },
    invalidate(): void {
      if (held?.state?.state === 'ok') held.state = undefined;
    },
    release(): void {
      const current = held;
      if (!current) return;
      held = undefined;
      if (--current.leases === 0) {
        current.state = undefined;
        assets.delete(key);
      }
    },
  };
}
