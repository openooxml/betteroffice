import { describe, expect, it, jest, mock } from "bun:test";
import {
  AUTOSAVE_DEFAULTS,
  createAutosaveController,
  resolveAutosavePolicy,
  systemAutosaveTimers,
  type AutosaveController,
  type AutosaveInfo,
  type AutosaveState,
  type AutosaveTimers,
} from "./autosave";

/** A clock the test advances by hand, draining microtasks so async settles land. */
function fakeClock() {
  let time = 0;
  let nextHandle = 1;
  const pending = new Map<number, { at: number; callback: () => void }>();
  const timers: AutosaveTimers = {
    now: () => time,
    setTimeout: (callback, ms) => {
      const handle = nextHandle++;
      pending.set(handle, { at: time + ms, callback });
      return handle;
    },
    clearTimeout: (handle) => {
      pending.delete(handle as number);
    },
  };
  const drain = async () => {
    for (let turn = 0; turn < 10; turn++) await Promise.resolve();
  };
  return {
    timers,
    now: () => time,
    pending: () => pending.size,
    async advance(ms: number) {
      const target = time + ms;
      for (;;) {
        const due = [...pending.entries()]
          .filter(([, timer]) => timer.at <= target)
          .sort((a, b) => a[1].at - b[1].at)[0];
        if (!due) break;
        pending.delete(due[0]);
        time = due[1].at;
        due[1].callback();
        await drain();
      }
      time = target;
      await drain();
    },
  };
}

function recorder() {
  const states: AutosaveState[] = [];
  const infos: AutosaveInfo[] = [];
  return {
    states,
    infos,
    onState(state: AutosaveState, info: AutosaveInfo) {
      states.push(state);
      infos.push(info);
    },
  };
}

describe("resolveAutosavePolicy", () => {
  it("is off unless the host asks for it", () => {
    expect(resolveAutosavePolicy(undefined)).toBeNull();
    expect(resolveAutosavePolicy(false)).toBeNull();
  });

  it("enables the defaults for true", () => {
    expect(resolveAutosavePolicy(true)).toEqual(AUTOSAVE_DEFAULTS);
  });

  it("merges the host's policy field by field", () => {
    expect(resolveAutosavePolicy({ idleMs: 250 })).toEqual({ ...AUTOSAVE_DEFAULTS, idleMs: 250 });
  });

  it("clamps a cap below the idle window and ignores nonsense", () => {
    expect(resolveAutosavePolicy({ idleMs: 500, maxMs: 100 })).toEqual({ ...AUTOSAVE_DEFAULTS, idleMs: 500, maxMs: 500 });
    expect(resolveAutosavePolicy({ idleMs: -1, retryMs: Number.NaN })).toEqual(AUTOSAVE_DEFAULTS);
  });
});

describe("createAutosaveController", () => {
  it("reports idle once, then dirty, saving and saved", async () => {
    const clock = fakeClock();
    const seen = recorder();
    const save = mock(async () => 512);
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, maxMs: 1_000 })!,
      save,
      onState: seen.onState,
      timers: clock.timers,
    });

    controller.start();
    controller.start();
    expect(seen.states).toEqual(["idle"]);

    controller.changed("v1");
    expect(seen.states).toEqual(["idle", "dirty"]);
    expect(save).not.toHaveBeenCalled();

    await clock.advance(99);
    expect(save).not.toHaveBeenCalled();

    await clock.advance(1);
    expect(save).toHaveBeenCalledTimes(1);
    expect(seen.states).toEqual(["idle", "dirty", "saving", "saved"]);
    expect(seen.infos.at(-1)).toMatchObject({ bytes: 512, version: "v1", at: 100 });
    expect(controller.hasPendingChanges()).toBe(false);
  });

  it("saves a burst of edits exactly once", async () => {
    const clock = fakeClock();
    const save = mock(async () => 8);
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, maxMs: 5_000 })!,
      save,
      timers: clock.timers,
    });

    for (let edit = 0; edit < 6; edit++) {
      controller.changed(`v${edit}`);
      await clock.advance(10);
    }
    expect(save).not.toHaveBeenCalled();

    await clock.advance(100);
    expect(save).toHaveBeenCalledTimes(1);
  });

  it("saves at the cap even when edits never stop", async () => {
    const clock = fakeClock();
    const save = mock(async () => 8);
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 500, maxMs: 1_000 })!,
      save,
      timers: clock.timers,
    });

    controller.changed("v0");
    for (let edit = 1; edit <= 9; edit++) {
      await clock.advance(100);
      controller.changed(`v${edit}`);
    }
    expect(clock.now()).toBe(900);
    expect(save).not.toHaveBeenCalled();
    await clock.advance(100);
    expect(clock.now()).toBe(1_000);
    expect(save).toHaveBeenCalledTimes(1);
  });

  it("measures the cap of a follow-up save from the first change made during the previous save", async () => {
    const clock = fakeClock();
    let release = () => {};
    const save = mock(async () => 8);
    save.mockImplementationOnce(() => new Promise<number>((resolve) => { release = () => resolve(8); }));
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, maxMs: 1_000 })!,
      save,
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(100);
    expect(save).toHaveBeenCalledTimes(1);

    await clock.advance(1_350);
    controller.changed("v2");
    await clock.advance(50);
    release();
    await clock.advance(0);
    expect(save).toHaveBeenCalledTimes(1);

    await clock.advance(50);
    expect(save).toHaveBeenCalledTimes(2);
    expect(controller.hasPendingChanges()).toBe(false);
  });

  it("never runs two saves at once and saves the trailing change after the first", async () => {
    const clock = fakeClock();
    let calls = 0;
    let inFlight = 0;
    let peak = 0;
    let release = () => {};
    const save = mock(async () => {
      calls += 1;
      inFlight += 1;
      peak = Math.max(peak, inFlight);
      if (calls === 1) {
        await new Promise<void>((resolve) => {
          release = resolve;
        });
      }
      inFlight -= 1;
      return 16;
    });
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, maxMs: 5_000 })!,
      save,
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(100);
    expect(save).toHaveBeenCalledTimes(1);

    controller.changed("v2");
    controller.changed("v3");
    release();
    await clock.advance(0);
    await clock.advance(100);

    expect(peak).toBe(1);
    expect(save).toHaveBeenCalledTimes(2);
    expect(controller.hasPendingChanges()).toBe(false);
  });

  it("reports error and retries with backoff, then stops", async () => {
    const clock = fakeClock();
    const seen = recorder();
    const failure = new Error("disk full");
    const save = mock(async () => {
      throw failure;
    });
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, maxMs: 1_000, retryMs: 100, maxRetries: 2 })!,
      save,
      onState: seen.onState,
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(100);
    expect(save).toHaveBeenCalledTimes(1);
    expect(seen.infos.at(-1)).toMatchObject({ error: failure, failures: 1 });

    await clock.advance(100);
    expect(save).toHaveBeenCalledTimes(2);
    await clock.advance(200);
    expect(save).toHaveBeenCalledTimes(3);

    await clock.advance(60_000);
    expect(save).toHaveBeenCalledTimes(3);
    expect(seen.states.at(-1)).toBe("error");
    expect(controller.hasPendingChanges()).toBe(true);
    expect(clock.pending()).toBe(0);

    // A fresh edit starts a new cycle instead of spinning on the failed one.
    controller.changed("v2");
    await clock.advance(100);
    expect(save).toHaveBeenCalledTimes(4);
  });

  it("stays dirty and bounded while the editor cannot save yet", async () => {
    const clock = fakeClock();
    const seen = recorder();
    const save = mock(async () => null);
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, maxMs: 5_000, retryMs: 100, maxRetries: 2 })!,
      save,
      onState: seen.onState,
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(100);
    await clock.advance(5_000);

    expect(save).toHaveBeenCalledTimes(3);
    expect(seen.states).not.toContain("saved");
    expect(seen.states.at(-1)).toBe("dirty");
    expect(controller.hasPendingChanges()).toBe(true);
    expect(clock.pending()).toBe(0);
  });

  it("retries the latest edit once after an older save fails", async () => {
    const clock = fakeClock();
    let fail = (_cause: Error) => {};
    const save = mock(async () => 4);
    save.mockImplementationOnce(() => new Promise<number>((_, reject) => { fail = reject; }));
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, retryMs: 100 })!,
      save,
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(100);
    controller.changed("v2");
    fail(new Error("v1 failed"));
    await clock.advance(0);
    await clock.advance(1_000);

    expect(save).toHaveBeenCalledTimes(2);
    expect(controller.hasPendingChanges()).toBe(false);
  });

  it("saves the pending change when a pause is released after postponements are exhausted", async () => {
    const clock = fakeClock();
    const save = mock(async (): Promise<number | null> => null);
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, retryMs: 100, maxRetries: 1 })!,
      save,
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(1_000);
    expect(save).toHaveBeenCalledTimes(2);
    expect(clock.pending()).toBe(0);

    save.mockImplementation(async () => 8);
    controller.setPaused(true);
    controller.setPaused(false);
    await clock.advance(1_000);
    expect(save).toHaveBeenCalledTimes(3);
    expect(controller.hasPendingChanges()).toBe(false);
  });

  it("keeps the retry deadline when a pause is released after a failure", async () => {
    const clock = fakeClock();
    const save = mock(async () => 4);
    save.mockImplementationOnce(async () => {
      throw new Error("save failed");
    });
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, maxMs: 5_000, retryMs: 1_000 })!,
      save,
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(100);
    expect(save).toHaveBeenCalledTimes(1);
    controller.setPaused(true);
    await clock.advance(100);
    controller.setPaused(false);
    await clock.advance(899);
    expect(save).toHaveBeenCalledTimes(1);

    await clock.advance(1);
    expect(save).toHaveBeenCalledTimes(2);
    expect(controller.hasPendingChanges()).toBe(false);
  });

  it("starts no save when the host pauses while the save is being announced", async () => {
    const clock = fakeClock();
    const seen = recorder();
    const save = mock(async () => 4);
    let pauseOnSaving = true;
    const controller: AutosaveController = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, maxMs: 1_000 })!,
      save,
      onState: (state, info) => {
        seen.onState(state, info);
        if (state === "saving" && pauseOnSaving) controller.setPaused(true);
      },
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(1_000);
    expect(save).not.toHaveBeenCalled();
    expect(seen.states).toEqual(["dirty", "saving", "dirty"]);
    expect(controller.hasPendingChanges()).toBe(true);

    pauseOnSaving = false;
    controller.setPaused(false);
    await clock.advance(0);
    expect(save).toHaveBeenCalledTimes(1);
    expect(controller.hasPendingChanges()).toBe(false);
  });

  it("saves the change when a pause made while the save is announced is released before it starts", async () => {
    const clock = fakeClock();
    const save = mock(async () => 4);
    let pauseOnSaving = true;
    const controller: AutosaveController = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, maxMs: 1_000 })!,
      save,
      onState: (state) => {
        if (state !== "saving" || !pauseOnSaving) return;
        pauseOnSaving = false;
        controller.setPaused(true);
        queueMicrotask(() => controller.setPaused(false));
      },
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(1_000);
    expect(save).toHaveBeenCalledTimes(1);
    expect(controller.hasPendingChanges()).toBe(false);
  });

  it.each(["failure", "postponement"])("requires a new edit after %s retries are exhausted", async (result) => {
    const clock = fakeClock();
    const save = mock(async () => {
      if (result === "failure") throw new Error("save failed");
      return null;
    });
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, retryMs: 100, maxRetries: 1 })!,
      save,
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(1_000);
    expect(save).toHaveBeenCalledTimes(2);
    await clock.advance(1_000);
    expect(save).toHaveBeenCalledTimes(2);

    controller.changed("v2");
    await clock.advance(1_000);
    expect(save).toHaveBeenCalledTimes(4);
  });

  it("does not restart exhausted failure retries when a pause is released", async () => {
    const clock = fakeClock();
    const save = mock(async () => {
      throw new Error("save failed");
    });
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, retryMs: 100, maxRetries: 1 })!,
      save,
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(1_000);
    expect(save).toHaveBeenCalledTimes(2);
    controller.setPaused(true);
    controller.setPaused(false);
    await clock.advance(1_000);
    expect(save).toHaveBeenCalledTimes(2);
  });

  it.each(["failure", "postponement"])("renews the %s retry budget on an edit before exhaustion", async (result) => {
    const clock = fakeClock();
    const save = mock(async () => {
      if (result === "failure") throw new Error("save failed");
      return null;
    });
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, retryMs: 100, maxRetries: 1 })!,
      save,
      timers: clock.timers,
    });

    controller.changed("v1");
    await clock.advance(100);
    controller.changed("v2");
    await clock.advance(1_000);

    expect(save).toHaveBeenCalledTimes(3);
  });

  it("holds changes while paused and saves once released", async () => {
    const clock = fakeClock();
    const seen = recorder();
    const save = mock(async () => 4);
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, maxMs: 400 })!,
      save,
      onState: seen.onState,
      timers: clock.timers,
    });

    controller.setPaused(true);
    controller.changed("v1");
    await clock.advance(10_000);
    expect(save).not.toHaveBeenCalled();
    expect(seen.states).toEqual(["dirty"]);

    controller.setPaused(false);
    await clock.advance(100);
    expect(save).toHaveBeenCalledTimes(1);
    expect(seen.states).toEqual(["dirty", "saving", "saved"]);
  });

  it("flushes on demand, before the idle window is up", async () => {
    const clock = fakeClock();
    const save = mock(async () => 4);
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 10_000, maxMs: 60_000 })!,
      save,
      timers: clock.timers,
    });

    controller.changed("v1");
    await controller.flush();
    expect(save).toHaveBeenCalledTimes(1);
    expect(controller.hasPendingChanges()).toBe(false);

    // Nothing left to save: flushing an idle editor is a no-op.
    await controller.flush();
    expect(save).toHaveBeenCalledTimes(1);
  });

  it("disposes without saving the pending change", async () => {
    const clock = fakeClock();
    const save = mock(async () => 4);
    const controller = createAutosaveController({
      policy: resolveAutosavePolicy({ idleMs: 100, maxMs: 1_000 })!,
      save,
      timers: clock.timers,
    });

    controller.changed("v1");
    expect(clock.pending()).toBe(1);
    controller.dispose();
    expect(clock.pending()).toBe(0);

    await clock.advance(10_000);
    expect(save).not.toHaveBeenCalled();

    // A change after teardown is ignored rather than arming a timer.
    controller.changed("v2");
    await clock.advance(10_000);
    expect(save).not.toHaveBeenCalled();
  });

  it("works on the platform timers with fake timers installed", async () => {
    jest.useFakeTimers();
    jest.setSystemTime(new Date("2026-12-10T12:00:00Z"));
    try {
      const seen = recorder();
      const save = mock(async () => 2);
      const controller = createAutosaveController({
        policy: resolveAutosavePolicy({ idleMs: 1_000, maxMs: 5_000 })!,
        save,
        onState: seen.onState,
        timers: systemAutosaveTimers,
      });

      controller.start();
      controller.changed("v1");
      jest.advanceTimersByTime(999);
      for (let turn = 0; turn < 10; turn++) await Promise.resolve();
      expect(save).not.toHaveBeenCalled();

      jest.advanceTimersByTime(1);
      for (let turn = 0; turn < 10; turn++) await Promise.resolve();

      expect(save).toHaveBeenCalledTimes(1);
      expect(seen.states).toEqual(["idle", "dirty", "saving", "saved"]);
      expect(seen.infos.at(-1)?.at).toBe(new Date("2026-12-10T12:00:01Z").getTime());
    } finally {
      jest.useRealTimers();
    }
  });
});
