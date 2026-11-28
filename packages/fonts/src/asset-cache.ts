type AssetState =
  | { state: 'fetching'; promise: Promise<ArrayBuffer> }
  | { state: 'ok'; bytes: ArrayBuffer };

interface Entry {
  state: AssetState | undefined;
  leases: number;
}

const sharedKey = Symbol.for('betteroffice.fonts.assets.v4');
type FontAssetScope = { [sharedKey]?: Map<string, Entry> };
const assets = (globalThis as FontAssetScope)[sharedKey] ??= new Map<string, Entry>();

export function acquire(key: string) {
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
