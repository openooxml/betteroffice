import type { PptxDocument } from './engine';
import type { PresentationHandle } from './loader';
import { presentationContexts } from './presentationContext';

type UpdateListDocument = PptxDocument & { applyUpdates(updates: Uint8Array, lengths: Uint32Array): void };

/** @internal Applies updates that follow each other in one step. When they are refused, nothing of them is applied. */
export function presentationApplyUpdates(handle: PresentationHandle, updates: readonly Uint8Array[]): void {
  const context = presentationContexts.get(handle);
  if (!context) throw new Error('Presentation updates are unavailable');
  const joined = new Uint8Array(updates.reduce((sum, update) => sum + update.byteLength, 0));
  let end = 0;
  for (const update of updates) { joined.set(update, end); end += update.byteLength; }
  const lengths = Uint32Array.from(updates, (update) => update.byteLength);
  context.wasmCall(() => (context.doc as UpdateListDocument).applyUpdates(joined, lengths), true);
}
