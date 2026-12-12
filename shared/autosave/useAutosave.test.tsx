import { GlobalRegistrator } from "@happy-dom/global-registrator";
import { afterAll, beforeEach, describe, expect, it, mock } from "bun:test";
import { useAutosave, type AutosaveHandle, type UseAutosaveOptions } from "./useAutosave";
import type { AutosaveInfo, AutosaveState } from "./autosave";

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, render, waitFor } = await import("@testing-library/react");

afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});
beforeEach(() => cleanup());

let handle: AutosaveHandle | null = null;

function Host({ options }: { options: UseAutosaveOptions }) {
  handle = useAutosave(options);
  return null;
}

describe("useAutosave", () => {
  it("does nothing at all when the host does not opt in", async () => {
    const save = mock(async () => 4);
    const states: AutosaveState[] = [];
    const view = render(<Host options={{ save, onSaveState: (state) => states.push(state) }} />);

    act(() => handle?.changed("v1"));
    await new Promise((resolve) => setTimeout(resolve, 50));

    expect(save).not.toHaveBeenCalled();
    expect(states).toEqual([]);
    expect(handle?.hasPendingChanges()).toBe(false);

    view.unmount();
  });

  it("reports idle on mount, then dirty, saving and saved", async () => {
    const save = mock(async () => 128);
    const states: AutosaveState[] = [];
    const infos: AutosaveInfo[] = [];
    render(
      <Host
        options={{
          autosave: { idleMs: 10, maxMs: 1_000 },
          save,
          onSaveState: (state, info) => {
            states.push(state);
            infos.push(info);
          },
        }}
      />
    );

    await waitFor(() => expect(states).toEqual(["idle"]));
    act(() => handle?.changed("v1"));
    expect(states).toEqual(["idle", "dirty"]);

    await waitFor(() => expect(states).toEqual(["idle", "dirty", "saving", "saved"]));
    expect(save).toHaveBeenCalledTimes(1);
    expect(infos.at(-1)).toMatchObject({ bytes: 128, version: "v1" });
  });

  it("honours the host's pause and saves once released", async () => {
    const save = mock(async () => 16);
    const states: AutosaveState[] = [];
    const view = render(
      <Host options={{ autosave: { idleMs: 10, maxMs: 500 }, autosavePaused: true, save, onSaveState: (s) => states.push(s) }} />
    );
    act(() => handle?.changed("v1"));
    await new Promise((resolve) => setTimeout(resolve, 60));
    expect(save).not.toHaveBeenCalled();
    expect(states.at(-1)).toBe("dirty");

    view.rerender(
      <Host options={{ autosave: { idleMs: 10, maxMs: 500 }, autosavePaused: false, save, onSaveState: (s) => states.push(s) }} />
    );
    await waitFor(() => expect(save).toHaveBeenCalledTimes(1));
  });

  it("saves nothing once the editor unmounts", async () => {
    const save = mock(async () => 16);
    const view = render(<Host options={{ autosave: { idleMs: 20, maxMs: 500 }, save }} />);
    act(() => handle?.changed("v1"));
    view.unmount();
    await new Promise((resolve) => setTimeout(resolve, 60));
    expect(save).not.toHaveBeenCalled();
  });

  it("flushes on demand before the idle window", async () => {
    const save = mock(async () => 32);
    render(<Host options={{ autosave: { idleMs: 10_000, maxMs: 60_000 }, save }} />);
    act(() => handle?.changed("v1"));
    await act(async () => {
      await handle?.flush();
    });
    expect(save).toHaveBeenCalledTimes(1);
    expect(handle?.hasPendingChanges()).toBe(false);
  });

  it("calls the latest onSaveState without restarting the timer", async () => {
    const save = mock(async () => 8);
    const first = mock((_state: AutosaveState, _info: AutosaveInfo) => {});
    const second = mock((_state: AutosaveState, _info: AutosaveInfo) => {});
    const view = render(<Host options={{ autosave: { idleMs: 5_000, maxMs: 60_000 }, save, onSaveState: first }} />);
    view.rerender(<Host options={{ autosave: { idleMs: 5_000, maxMs: 60_000 }, save, onSaveState: second }} />);
    act(() => handle?.changed("v1"));
    await waitFor(() => expect(second).toHaveBeenCalledWith("dirty", expect.anything()));
    expect(save).not.toHaveBeenCalled();
  });
});
