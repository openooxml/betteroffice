import type { XlsxAsyncEditorApi as Editor } from "@betteroffice/xlsx-react";
import type { XlsxEditStep } from "@betteroffice/xlsx";
import { publishEditor } from "@/components/live/editors";
import { connect, presence, type Side } from "./collaboration";

const addresses = { cups: "B2", price: "B3", staff: "B4" };
export type Input = keyof typeof addresses;
type Changes = Partial<Record<Input, number>>;
export type Opening = Record<Input | "profit", number>;
type Numbers = Record<keyof Opening, number | null>;
type Select = (sheet: string, version: string, row: number) => Promise<boolean>;
type Notice = { message: string; miraAction?: string };
type EditNotice = Notice & { localVersion?: string };
export type View = {
  numbers: Numbers;
  delta?: number;
  ready: boolean;
  busy: boolean;
  failed: boolean;
  turn: boolean;
  miraSheet?: string;
} & Notice;

const played = "daybreak.mira";

const errorText = (error: unknown) => error instanceof Error ? error.message : "The workbook could not be updated.";

function profitChange(before: number | null | undefined, after: number | null) {
  if (before == null || after === null) return undefined;
  return (Math.round(after * 100) - Math.round(before * 100)) / 100;
}

async function read(editor: Editor, sheetId: string) {
  const result = await editor.readCells({ ranges: [{ sheetId, range: { kind: "a1", a1: "B2:B5" } }] });
  if (!result.ok) throw new Error(result.failure.message);
  const [cups, price, staff, profit] = result.ranges[0].cells.map(([{ value }]) =>
    value.kind === "number" && Number.isFinite(value.value) ? value.value : null,
  );
  const { limitedCells, cycleCells, unevaluatedCells } = result.calculation;
  const incomplete = limitedCells.length || cycleCells.length || unevaluatedCells?.length;
  return { version: result.version, numbers: { cups, price, staff, profit: incomplete ? null : profit } };
}

export class Room {
  readonly peers = presence();
  private editors: Partial<Record<Side, Editor>> = {};
  private link?: ReturnType<typeof connect>;
  private stopWatchingSheets?: () => void;
  private sheet = "";
  private version = "";
  private reported = "";
  private editing?: Side;
  private last?: Numbers;
  private pending: Changes = {};
  private dirty = false;
  private running = false;
  private stopped = false;
  private highlight?: Input;
  private saving = false;
  private timer?: number;
  private downloadUrl?: string;
  readonly select: Partial<Record<Side, Select>> = {};

  constructor(private update: (patch: Partial<View>) => void) {}

  stop = () => {
    if (!this.stopped) this.update({ turn: true });
    this.stopped = true;
    window.clearTimeout(this.timer);
  };

  takeSheet(side: Side) {
    this.stop();
    this.editing = side;
    this.highlight = undefined;
    this.pending = {};
  }

  private disconnect() {
    this.stop();
    this.stopWatchingSheets?.();
    this.stopWatchingSheets = undefined;
    this.link?.close();
    this.link = undefined;
    publishEditor("xlsx", null);
    if (this.downloadUrl) URL.revokeObjectURL(this.downloadUrl);
  }

  fail = () => {
    this.disconnect();
    this.update({ failed: true, ready: false, busy: false, miraAction: undefined, message: "Could not connect both editors. Try opening the workbook again." });
  };

  error = (error: Error) => {
    const { you, mira } = this.editors;
    if (!you || !mira || you.failure || mira.failure) this.fail();
    else {
      this.stop();
      this.update({ miraAction: undefined, message: error.message });
    }
  };

  open(side: Side, editor: Editor) {
    this.editors[side] = editor;
    const { you, mira } = this.editors;
    if (you && mira) {
      const current = () => this.editors.you === you && this.editors.mira === mira;
      void this.start(you, mira, current).catch(() => { if (current()) this.fail(); });
    }
    return () => {
      if (this.editors[side] !== editor) return;
      delete this.editors[side];
      this.disconnect();
      this.update({ ready: false, busy: false });
    };
  }

  private watchSheets(sheets: { sheetId: string; name: string }[]) {
    let otherSheet: string | undefined;
    const watch = () => {
      const yourSheet = this.peers.mira.provider.peers[0]?.cursor?.sheet;
      const miraSheet = this.peers.you.provider.peers[0]?.cursor?.sheet;
      const next = !yourSheet || yourSheet === miraSheet ? undefined : miraSheet;
      if (next === otherSheet) return;
      otherSheet = next;
      this.update({ miraSheet: sheets.find((entry) => entry.sheetId === next)?.name });
    };
    const offYou = this.peers.you.provider.onAwareness(watch);
    const offMira = this.peers.mira.provider.onAwareness(watch);
    this.stopWatchingSheets = () => { offYou(); offMira(); };
  }

  private async start(you: Editor, mira: Editor, current: () => boolean) {
    await Promise.all([you.whenHydrated(), mira.whenHydrated()]);
    if (!current()) return;
    const catalog = await you.readCells({ ranges: [] });
    if (!catalog.ok) throw new Error(catalog.failure.message);
    const sheet = catalog.sheets.find((entry) => entry.name === "Year");
    if (!sheet || !current()) throw new Error("Missing Year sheet.");
    this.sheet = sheet.sheetId;
    const [first, miraVersion] = await Promise.all([read(you, this.sheet), mira.version()]);
    if (!current()) return;
    await Promise.allSettled([
      this.select.you?.(this.sheet, first.version, 3),
      this.select.mira?.(this.sheet, miraVersion, 2),
    ]);
    if (!current()) return;
    if (you.failure || mira.failure) return this.fail();
    this.reported = this.version = first.version;
    this.last = first.numbers;
    this.link = connect(you, mira, this.fail);
    this.update({
      ready: true, failed: false, numbers: { ...first.numbers, ...this.pending },
      delta: undefined, miraAction: undefined, miraSheet: undefined, message: "",
    });
    this.watchSheets(catalog.sheets);
    publishEditor("xlsx", you);
    void this.drain();
    if (new URLSearchParams(location.search).has("still")) return this.stop();
    try {
      if (sessionStorage.getItem(played)) return this.stop();
      sessionStorage.setItem(played, "1");
    } catch {}
    if (!this.stopped) {
      const instant = matchMedia("(prefers-reduced-motion: reduce)").matches;
      this.timer = window.setTimeout(() => void this.demonstrate(mira, instant), instant ? 0 : 1400);
    }
  }

  private async demonstrate(mira: Editor, instant: boolean, second = false) {
    if (this.stopped || !this.link) return;
    try {
      const version = await mira.version();
      if (this.stopped) return;
      const selected = await this.select.mira?.(this.sheet, version, second ? 2 : 1);
      if (this.stopped) return;
      if (!selected) throw new Error("Mira could not select the cell. You can still change the numbers.");
      this.timer = window.setTimeout(async () => {
        if (this.stopped) return;
        const changes = second ? { price: 4.2 } : { cups: 120 };
        const applied = await this.drain({ changes, version });
        if (applied && !this.stopped && !instant && !second) {
          this.timer = window.setTimeout(() => void this.demonstrate(mira, false, true), 2300);
        } else if (!this.stopped) this.stop();
      }, instant ? 0 : 320);
    } catch (error) {
      if (!this.stopped) this.update({ miraAction: undefined, message: errorText(error) });
      this.stop();
    }
  }

  change(input: Input, value: number) {
    this.stop();
    this.editing = undefined;
    this.highlight = input;
    this.pending[input] = value;
    this.update({ busy: true });
    void this.drain();
  }

  changed = ({ version }: { version: string }) => {
    if (!this.link || version === this.version) return;
    this.reported = version;
    this.dirty = true;
    if (!this.running) {
      this.stop();
      void this.drain();
    }
  };

  private async apply(editor: Editor, changes: Changes, expectVersion: string): Promise<EditNotice> {
    const steps = (Object.keys(changes) as Input[]).map((key): XlsxEditStep => ({
      op: "setCellValues",
      target: { sheetId: this.sheet, range: { kind: "a1", a1: addresses[key] } },
      values: [[{ kind: "number", value: changes[key]! }]],
    }));
    const start = performance.now();
    const result = await editor.applyEdits({ expectVersion, steps });
    const ms = performance.now() - start;
    if (!result.ok) {
      this.stop();
      if (editor === this.editors.you) this.pending = {};
      return { message: result.failure.code === "stale-version" ? "The sheet changed first. Kept its values." : result.failure.message };
    }
    if (!result.applied) return { message: "" };
    const { calculation } = result;
    const count = calculation.changed.length.toLocaleString("en-US") + (calculation.truncated ? "+" : "");
    const message = `${count} formula results changed in ${ms.toFixed(1)} ms`;
    if (editor === this.editors.you) return { message, localVersion: result.version };
    const miraAction = changes.cups !== undefined
      ? `set sales to ${changes.cups} cups a day`
      : `set the price to $${changes.price?.toFixed(2)}`;
    return { message, miraAction };
  }

  private async drain(script?: { changes: Changes; version: string }) {
    const { you, mira } = this.editors;
    const link = this.link;
    if (!you || !mira || !link || this.running) return false;
    this.running = true;
    try {
      while (script || this.dirty || Object.keys(this.pending).length) {
        const changes = script?.changes ?? this.pending;
        if (!script) this.pending = {};
        let notice: EditNotice = { message: "" };
        if (Object.keys(changes).length) {
          this.update({ busy: true });
          notice = await this.apply(script ? mira : you, changes, script?.version ?? this.version);
          if (link !== this.link) return false;
        }
        this.dirty = false;
        await link.flush();
        if (link !== this.link) return false;
        script = undefined;
        // Host reads commit pending input. Read the other replica while the visitor types.
        const mirrored = this.editing === "you";
        const reported = this.reported;
        const { version, numbers } = await read(mirrored ? mira : you, this.sheet);
        if (link !== this.link) return false;
        if (mirrored && reported !== this.reported) continue;
        if (!mirrored && this.reported === version) this.dirty = false;
        const nextVersion = mirrored ? reported : version;
        const delta = profitChange(this.last?.profit, numbers.profit);
        const changed = this.version !== nextVersion;
        this.version = nextVersion;
        this.last = numbers;
        if ((notice.localVersion && notice.localVersion !== nextVersion) || (notice.miraAction && this.editing)) {
          notice = { message: "" };
        }
        if (Object.values(numbers).includes(null)) notice = { message: "Check the inputs and profit in Year, cells B2 to B5." };
        this.update({
          numbers: { ...numbers, ...this.pending },
          ...(changed && { delta }),
          message: notice.message,
          miraAction: notice.miraAction,
        });
        if (this.highlight && !Object.keys(this.pending).length && notice.localVersion) {
          const row = Number(addresses[this.highlight].slice(1)) - 1;
          this.timer = window.setTimeout(() => {
            if (link === this.link && this.version === version) {
              void this.select.you?.(this.sheet, version, row).catch(this.error);
            }
          }, 120);
        }
      }
      return true;
    } catch (error) {
      if (link !== this.link) return false;
      this.stop();
      this.pending = {};
      this.update({ numbers: this.last, miraAction: undefined, message: errorText(error) });
      return false;
    } finally {
      this.running = false;
      if (link === this.link) this.update({ busy: this.saving });
    }
  }

  download = async () => {
    this.stop();
    const { you, mira } = this.editors;
    const link = this.link;
    if (!link || !you || !mira || this.saving) return;
    this.saving = true;
    this.update({ busy: true });
    try {
      await mira.version();
      await link.flush();
      if (link !== this.link) return;
      const bytes = await you.save();
      if (link !== this.link) return;
      if (this.downloadUrl) URL.revokeObjectURL(this.downloadUrl);
      this.downloadUrl = URL.createObjectURL(new Blob([bytes.slice()], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      }));
      const anchor = document.createElement("a");
      anchor.href = this.downloadUrl;
      anchor.download = "Daybreak Coffee.xlsx";
      anchor.click();
    } catch (error) {
      if (link === this.link) this.update({ miraAction: undefined, message: errorText(error) });
    } finally {
      this.saving = false;
      if (link === this.link) this.update({ busy: this.running });
    }
  };
}
