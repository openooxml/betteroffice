type WireEvent = { type: "open" } | { type: "message"; data: Uint8Array } | { type: "close" };

class End {
  private listeners = new Set<(event: WireEvent) => void>();
  private open = false;
  other!: End;

  connect() {
    this.open = true;
    this.emit({ type: "open" });
  }

  disconnect() {
    this.open = false;
    this.emit({ type: "close" });
  }

  send(data: Uint8Array) {
    const copy = data.slice();
    queueMicrotask(() => this.other.open && this.other.emit({ type: "message", data: copy }));
    return true;
  }

  onEvent(listener: (event: WireEvent) => void) {
    this.listeners.add(listener);
    return () => void this.listeners.delete(listener);
  }

  private emit(event: WireEvent) {
    this.listeners.forEach((listener) => listener(event));
  }
}

/** Two ends of a connection that never leaves the page. A server connection has the same four methods. */
export function wire(): [End, End] {
  const [left, right] = [new End(), new End()];
  left.other = right;
  right.other = left;
  return [left, right];
}
