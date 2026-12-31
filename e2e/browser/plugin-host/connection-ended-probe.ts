export interface ConnectionEndedProbe {
  status(): { status?: string; synced?: boolean; connects: number };
  end(full: boolean): void;
  open(): void;
  readOnly(): void;
  text(): Promise<string[]>;
  slidePoint(lineIndex: number): { x: number; y: number };
  localClock(): Promise<number>;
  relayClock(): number;
}

declare global {
  interface Window {
    __connectionEnded: ConnectionEndedProbe;
  }
}
