export const BASELINE_GENERATION_HEADER = "X-WOPI-Baseline-Generation";
export const BASELINE_GENERATION_PROTOCOL = "bo-wopi.generation.";
export const MAX_CLOSE_BODY_BYTES = 1024 * 1024;

/** What a copy of the document contains. A state vector does not tell what was deleted. */
export interface CopyState {
  stateVector: Uint8Array;
  /** An update with every deletion. */
  deletions: Uint8Array;
}

export function parseBaselineGeneration(value: string | null): number | null {
  if (value === null || !/^(0|[1-9]\d*)$/.test(value)) return null;
  const generation = Number(value);
  return Number.isSafeInteger(generation) ? generation : null;
}
