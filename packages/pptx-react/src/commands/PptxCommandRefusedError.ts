import type { PresentationCommandIntent, PresentationCommandOutcome } from '@betteroffice/pptx/worker';

/** An undo or redo that would have broken a shape, so that nothing of it is left. The version has moved. */
export const takenBack = ({ status, reason }: PresentationCommandOutcome): boolean => status === 'noop' && reason !== undefined;

/** A refused input that left the document unchanged and the editor usable. */
export class PptxCommandRefusedError extends Error {
  override readonly name = 'PptxCommandRefusedError';
  readonly code = 'command-refused';
  constructor(readonly operation: PresentationCommandIntent['kind'], readonly outcome: PresentationCommandOutcome) {
    super(`Presentation ${operation} refused: ${outcome.reason}`);
  }
}
