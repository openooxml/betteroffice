import { GlobalRegistrator } from "@happy-dom/global-registrator";
import { afterAll, afterEach, beforeEach, describe, expect, it, jest, mock } from "bun:test";
import { startTransition, Suspense, use } from "react";
import { useAutosave, type UseAutosaveOptions } from "./useAutosave";
import type { AutosaveInfo, AutosaveState } from "./autosave";

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, render } = await import("@testing-library/react");

afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});
beforeEach(() => {
  jest.useFakeTimers();
  emit = () => {};
  version = undefined;
});
afterEach(() => {
  cleanup();
  jest.useRealTimers();
});

let emit: (version: string) => void = () => {};
let version: string | undefined;

type Options = Omit<UseAutosaveOptions, "subscribe" | "version">;

function Host({ options, document }: { options: Options; document?: object }) {
  useAutosave({
    ...options,
    subscribe: (changed) => {
      emit = changed;
      return () => { emit = () => {}; };
    },
    version: () => version,
  }, document);
  return null;
}

async function advance(ms: number) {
  await act(async () => { jest.advanceTimersByTime(ms); });
}

describe("useAutosave", () => {
  it("reports idle on mount, then dirty, saving and saved", async () => {
    const save = mock(async () => 128);
    const states: AutosaveState[] = [];
    const infos: AutosaveInfo[] = [];
    render(<Host options={{ autosave: { idleMs: 10, maxMs: 1_000 }, save,
      onSaveState: (state, info) => { states.push(state); infos.push(info); } }} />);

    expect(states).toEqual(["idle"]);
    act(() => emit("v1"));
    expect(states).toEqual(["idle", "dirty"]);

    await advance(10);
    expect(states).toEqual(["idle", "dirty", "saving", "saved"]);
    expect(save).toHaveBeenCalledTimes(1);
    expect(infos.at(-1)).toMatchObject({ bytes: 128, version: "v1" });
  });

  it("holds a change while autosave is false and saves it once when it is true again", async () => {
    const save = mock(async () => 16);
    const view = render(<Host options={{ autosave: { idleMs: 10 }, save }} />);
    act(() => emit("v1"));
    view.rerender(<Host options={{ autosave: false, save }} />);
    await advance(1_000);
    expect(save).not.toHaveBeenCalled();

    view.rerender(<Host options={{ autosave: true, save }} />);
    await advance(60_000);
    expect(save).toHaveBeenCalledTimes(1);
  });

  it("holds a change while the editor cannot save and saves it once it can", async () => {
    const save = mock(async () => 16);
    const view = render(<Host options={{ autosave: { idleMs: 10 }, blocked: true, save }} />);
    act(() => emit("v1"));
    await advance(1_000);
    expect(save).not.toHaveBeenCalled();

    view.rerender(<Host options={{ autosave: { idleMs: 10 }, blocked: false, save }} />);
    await advance(10);
    expect(save).toHaveBeenCalledTimes(1);
  });

  it("reports a save that settles while paused, and starts no new one until released", async () => {
    let finish = (_bytes: number) => {};
    const save = mock(async () => 16);
    save.mockImplementationOnce(() => new Promise<number>((resolve) => { finish = resolve; }));
    const states: AutosaveState[] = [];
    const options = { autosave: { idleMs: 10 }, save, onSaveState: (state: AutosaveState) => states.push(state) };
    const view = render(<Host options={options} />);
    act(() => emit("v1"));
    await advance(10);
    expect(save).toHaveBeenCalledTimes(1);

    view.rerender(<Host options={{ ...options, autosave: false }} />);
    act(() => emit("v2"));
    await act(async () => { finish(8); });
    expect(states).toContain("saved");
    await advance(1_000);
    expect(save).toHaveBeenCalledTimes(1);
    expect(states.at(-1)).toBe("dirty");

    view.rerender(<Host options={options} />);
    await advance(10);
    expect(save).toHaveBeenCalledTimes(2);
  });

  it("reads the policy when it schedules, without starting over", async () => {
    const save = mock(async () => 8);
    const states: AutosaveState[] = [];
    const onSaveState = (state: AutosaveState) => states.push(state);
    const view = render(<Host options={{ autosave: { idleMs: 200 }, save, onSaveState }} />);
    view.rerender(<Host options={{ autosave: { idleMs: 100 }, save, onSaveState }} />);
    act(() => emit("v1"));

    await advance(100);
    expect(save).toHaveBeenCalledTimes(1);
    expect(states).toEqual(["idle", "dirty", "saving", "saved"]);
  });

  it("marks dirty when it starts on a document changed since it opened", async () => {
    const save = mock(async () => 8);
    const states: AutosaveState[] = [];
    version = "v2";
    render(<Host options={{ autosave: { idleMs: 10 }, opened: "v1", save, onSaveState: (state) => states.push(state) }} />);

    expect(states).toEqual(["idle", "dirty"]);
    await advance(10);
    expect(save).toHaveBeenCalledTimes(1);
  });

  it("stays idle when it starts on the version the document opened at", async () => {
    const save = mock(async () => 8);
    version = "v1";
    render(<Host options={{ autosave: { idleMs: 10 }, opened: "v1", save }} />);
    await advance(1_000);
    expect(save).not.toHaveBeenCalled();
  });

  it("drops the pending change when the document is replaced", async () => {
    const save = mock(async () => 8);
    const view = render(<Host document={{}} options={{ autosave: { idleMs: 100 }, save }} />);
    act(() => emit("first"));

    view.rerender(<Host document={{}} options={{ autosave: { idleMs: 100 }, save }} />);
    await advance(1_000);
    expect(save).not.toHaveBeenCalled();

    act(() => emit("second"));
    await advance(100);
    expect(save).toHaveBeenCalledTimes(1);
  });

  it("drops a pending change on unmount, with no save and no state after it", async () => {
    const save = mock(async () => 16);
    const states: AutosaveState[] = [];
    const view = render(<Host options={{ autosave: { idleMs: 20 }, save, onSaveState: (state) => states.push(state) }} />);
    act(() => emit("v1"));
    view.unmount();
    await advance(1_000);
    expect(save).not.toHaveBeenCalled();
    expect(states).toEqual(["idle", "dirty"]);
  });

  it("saves to the destination of the last committed render", async () => {
    const kept = mock(async () => 8);
    const dropped = mock(async () => 8);
    const never = new Promise<never>(() => {});
    function Loading() { use(never); return null; }
    const page = (save: Options["save"], loading = false) => <Suspense fallback={null}>
      <Host options={{ autosave: { idleMs: 20 }, save }} />{loading && <Loading />}
    </Suspense>;
    const view = render(page(kept));
    act(() => emit("v1"));
    await act(async () => { startTransition(() => view.rerender(page(dropped, true))); });
    await advance(1_000);
    expect(kept).toHaveBeenCalledTimes(1);
    expect(dropped).not.toHaveBeenCalled();
  });

  it("calls the latest onSaveState", () => {
    const save = mock(async () => 8);
    const first = mock((_state: AutosaveState, _info: AutosaveInfo) => {});
    const second = mock((_state: AutosaveState, _info: AutosaveInfo) => {});
    const view = render(<Host options={{ autosave: { idleMs: 5_000 }, save, onSaveState: first }} />);
    view.rerender(<Host options={{ autosave: { idleMs: 5_000 }, save, onSaveState: second }} />);
    act(() => emit("v1"));
    expect(second).toHaveBeenCalledWith("dirty", expect.anything());
    expect(first).not.toHaveBeenCalledWith("dirty", expect.anything());
  });
});
