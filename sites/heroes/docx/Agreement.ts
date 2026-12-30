import type { DocxEditorRef as Editor } from "@betteroffice/docx-react";
import { changeValue, initial, intact, reply, settle, suggest, wasAccepted, type Change, type Field, type Peer } from "./negotiation";

type Answer = Change & { says: string };
type Offer = Change & { field: Field; value: number; base: number };
export type View = {
  values: typeof initial;
  busy: boolean;
  ready: boolean;
  answer?: Answer;
  message?: string;
  error?: string;
};

export class Agreement {
  private base = { ...initial };
  private values = { ...initial };
  private pending = new Map<Field, number>();
  private open = new Map<Field, Offer>();
  private issued = new Map<string, Offer | Answer>();
  private answer?: Answer;
  private peers?: { you: Editor; eva: Peer; point: (change: Change) => void };
  private writing = false;
  private lastWrite = 0;
  private nextWrite?: number;
  private nextReply?: number;
  private lastInput = 0;
  private waiting = false;

  constructor(private update: (patch: Partial<View>) => void) {}

  connect(you: Editor, eva: Peer, point: (change: Change) => void) {
    this.peers = { you, eva, point };
    this.update({ ready: true });
    this.schedule();
    const unsubscribe = you.onDocumentChange(() => {
      if (!this.writing && !this.pending.size && this.issued.size) {
        this.lastInput = performance.now();
        this.schedule();
        void this.refresh(you).catch(() => this.update({ error: "Could not read the changes. Try again." }));
      }
    });
    return () => {
      unsubscribe();
      this.peers = undefined;
      window.clearTimeout(this.nextWrite);
      window.clearTimeout(this.nextReply);
    };
  }

  private async refresh(you: Editor) {
    const { revisions } = await you.readRevisions();
    if (this.peers?.you !== you || this.writing || this.pending.size) return;
    const live = new Set(revisions.map(({ id }) => this.issued.get(id)));
    let changed = false;
    for (const [field, offer] of this.open) {
      if (live.has(offer)) continue;
      const accepted = await wasAccepted(you, field, offer);
      if (this.peers?.you !== you || this.writing || this.pending.size || this.open.get(field) !== offer) return;
      this.open.delete(field);
      this.base[field] = accepted ? offer.value : offer.base;
      this.values[field] = this.base[field];
      changed = true;
    }
    if (this.answer && !live.has(this.answer)) {
      this.answer = undefined;
      changed = true;
    }
    for (const change of live) {
      if (!change) continue;
      if ("says" in change) {
        if (this.answer === change) continue;
        this.answer = change;
      } else {
        if (this.open.get(change.field) === change) continue;
        this.open.set(change.field, change);
        this.base[change.field] = change.base;
        this.values[change.field] = change.value;
      }
      changed = true;
    }
    if (changed) this.update({ values: this.display(), answer: this.answer, message: "Review updated." });
  }

  change = (field: Field, value: number) => {
    this.pending.delete(field);
    this.pending.set(field, value);
    this.lastInput = performance.now();
    this.waiting = !this.answer;
    window.clearTimeout(this.nextReply);
    this.update({ values: this.display(), busy: true, error: undefined, message: undefined });
    this.schedule();
  };

  private display() {
    return { ...this.values, ...Object.fromEntries(this.pending) };
  }

  private schedule() {
    if (!this.peers || this.writing) return;
    window.clearTimeout(this.nextWrite);
    window.clearTimeout(this.nextReply);
    if (this.pending.size) {
      this.nextWrite = window.setTimeout(() => void this.write(), Math.max(0, this.lastWrite + 150 - performance.now()));
    } else if (this.waiting && !this.answer && this.open.size) {
      this.nextReply = window.setTimeout(() => void this.respond(), Math.max(0, this.lastInput + 900 - performance.now()));
    }
  }

  private async write() {
    const peers = this.peers;
    if (!peers || this.writing) return;
    this.writing = true;
    const batch = this.pending;
    this.pending = new Map();
    try {
      for (const [field, value] of batch) {
        if (value === this.values[field]) continue;
        const previous = this.open.get(field);
        if (previous) {
          await settle(peers.you, [previous], false);
          this.open.delete(field);
          this.values[field] = this.base[field];
        }
        if (value === this.base[field]) continue;
        const change = await changeValue(peers.you, field, this.base[field], value);
        if (!change) throw new Error();
        const offer = { ...change, field, value, base: this.base[field] };
        this.open.set(field, offer);
        for (const id of change.ids) this.issued.set(id, offer);
        this.values[field] = value;
      }
      if (peers !== this.peers) return;
      this.update({ values: this.display(), message: this.open.size ? "Your change is open." : "Back to the agreed terms." });
    } catch {
      this.waiting = false;
      this.update({ values: this.display(), error: "Could not change that value. Try again." });
    } finally {
      this.lastWrite = performance.now();
      this.finish();
    }
  }

  private finish() {
    this.writing = false;
    this.update({ busy: this.pending.size > 0 });
    this.schedule();
  }

  private async respond() {
    const peers = this.peers;
    const field = [...this.open.keys()].at(-1);
    if (!peers || !field || this.answer || this.writing || this.pending.size) return;
    this.waiting = false;
    const offer = reply(field, this.values[field], this.base[field]);
    if (!offer) return;
    this.writing = true;
    this.update({ busy: true });
    try {
      const { revisions } = await peers.you.readRevisions();
      const last = this.open.get(field);
      if (this.pending.size || !last || !intact(last, revisions) || this.peers !== peers ||
          revisions.some(item => item.author === "Eva")) return;
      const change = await suggest(peers.eva, "Eva", offer.find, offer.replaceWith);
      if (!change || this.peers !== peers) return;
      this.answer = { ...change, says: offer.says };
      for (const id of change.ids) this.issued.set(id, this.answer);
      this.update({ answer: this.answer });
      peers.point(change);
    } catch {
      this.update({ error: "Could not show Eva’s answer. Try again." });
    } finally {
      this.finish();
    }
  }

  decide = async (accept: boolean) => {
    if (!this.peers || this.writing || !this.answer || this.pending.size) return;
    this.writing = true;
    this.update({ busy: true, error: undefined });
    try {
      const chosen = accept ? [...this.open.values(), this.answer] : [this.answer];
      await settle(this.peers.you, chosen, accept);
      if (accept) {
        this.base = { ...this.values };
        this.open.clear();
      }
      this.answer = undefined;
      this.update({ answer: undefined, message: accept
        ? `Agreed. ${chosen.length} ${chosen.length === 1 ? "change" : "changes"} accepted.`
        : "Then your change stays open." });
    } catch {
      this.update({ error: "Could not finish the review. Try again." });
    } finally {
      this.finish();
    }
  };

  download = async () => {
    const peers = this.peers;
    if (!peers || this.answer || this.writing || this.pending.size) return;
    this.writing = true;
    this.update({ busy: true, error: undefined });
    try {
      const { revisions } = await peers.you.readRevisions();
      if (revisions.some(item => item.author === "Eva")) throw new Error();
      const bytes = await peers.you.save();
      if (!bytes || this.peers !== peers) throw new Error();
      const link = document.createElement("a");
      link.href = URL.createObjectURL(new Blob([bytes]));
      link.download = "booking-agreement.docx";
      setTimeout(() => URL.revokeObjectURL(link.href), 10_000);
      link.click();
    } catch {
      this.update({ error: "Download failed. Try again." });
    } finally {
      this.finish();
    }
  };
}
