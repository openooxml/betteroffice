import type { XlsxAsyncEditorApi } from "@betteroffice/xlsx-react";
import type {
  AsyncCollaborationReplica,
  AwarenessCursor,
  AwarenessListener,
  AwarenessPeer,
  CollaborationAwareness,
} from "@betteroffice/xlsx/collaboration";

export type Side = "you" | "mira";

class Presence implements CollaborationAwareness {
  peers: AwarenessPeer[] = [];
  private listeners = new Set<AwarenessListener>();
  private clock = 0;

  constructor(readonly setCursor: (cursor: AwarenessCursor | null) => void) {}

  receive(clientId: number, name: string, color: string, cursor: AwarenessCursor | null) {
    const previous = this.peers[0]?.cursor ?? null;
    if (previous?.sheet === cursor?.sheet &&
        previous?.anchor.row === cursor?.anchor.row && previous?.anchor.col === cursor?.anchor.col &&
        previous?.head.row === cursor?.head.row && previous?.head.col === cursor?.head.col) return;
    const now = Date.now();
    this.peers = cursor ? [{
      clientId, user: { name, color }, cursor, clock: ++this.clock, lastSeen: now, cursorMovedAt: now,
    }] : [];
    this.listeners.forEach((listener) => listener(this.peers));
  }

  onAwareness(listener: AwarenessListener) {
    this.listeners.add(listener);
    listener(this.peers);
    return () => { this.listeners.delete(listener); };
  }
}

export function presence() {
  const you: Presence = new Presence((cursor) => mira.receive(202, "You", "#077a45", cursor));
  const mira: Presence = new Presence((cursor) => you.receive(101, "Mira", "#6240ad", cursor));
  return { you: { clientId: 202, provider: you }, mira: { clientId: 101, provider: mira } };
}

export function connect(you: XlsxAsyncEditorApi, mira: XlsxAsyncEditorApi, fail: () => void) {
  if (!you.collaboration || !mira.collaboration) throw new Error("Collaboration is unavailable.");
  let closed = false;
  let pending = Promise.resolve();
  function forward(from: AsyncCollaborationReplica, to: AsyncCollaborationReplica) {
    return from.onUpdate((update, origin) => {
      if (closed || origin !== "local") return;
      const bytes = update.slice();
      pending = pending.then(async () => {
        if (!closed) await to.applyUpdate(bytes);
      }).catch(() => { if (!closed) fail(); });
    });
  }
  const offLeft = forward(you.collaboration, mira.collaboration);
  const offRight = forward(mira.collaboration, you.collaboration);
  return {
    flush: () => pending,
    close() {
      closed = true;
      offLeft();
      offRight();
    },
  };
}
